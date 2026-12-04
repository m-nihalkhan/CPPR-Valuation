"""
Daily refresh for the ETF valuation model.

  1. Reads the tickers on the Holdings sheet of CPPR_Valuation_Model.xlsx
  2. Pulls the latest official close on each stock's home exchange, plus shares, EPS (trailing + consensus), balance sheet and EBITDA from Yahoo Finance (yfinance)
  3. Checks every figure (see validate()) and writes the raw numbers into the Data sheet
     (the Valuation/Dashboard formulas do the rest in Excel)
  4. Writes data/valuation.json with the same metrics, for the Lovable dashboard

Run:  pip install -r requirements.txt
      python refresh.py
"""
import datetime as dt
import json
import math
import os
import pathlib
import time
from zoneinfo import ZoneInfo

import openpyxl
import pandas as pd
import yfinance as yf

import copper

ROOT = pathlib.Path(__file__).resolve().parent
WORKBOOK = ROOT / "CPPR_Valuation_Model.xlsx"
JSON_OUT = ROOT / "data" / "valuation.json"
FIRST = 5            # first data row on Holdings / Data
RETRIES = 3
PAUSE = 1.0          # seconds between tickers – be gentle with Yahoo

# Yahoo quotes some markets in sub-units (London in pence etc.)
SUBUNITS = {"GBp": ("GBP", 100), "GBX": ("GBP", 100), "ZAc": ("ZAR", 100), "ILA": ("ILS", 100)}

DATA_COLS = ["ticker", "status", "updated", "price", "ccy", "fin_ccy", "fx_fin_trade", "fx_trade_aud",
             "shares", "eps_ttm", "eps_fy0", "eps_fy1", "debt", "cash", "minority", "ebitda_ttm",
             "assets", "liabilities", "equity", "y_pe", "y_fpe", "y_ev_ebitda", "y_name",
             "stmt_date", "next_earnings", "close_date", "exchange",
             "n_analysts_fy0", "n_analysts_fy1", "checks", "y_source"]
DATA_HEADERS = {"stmt_date": "Latest statement period end", "next_earnings": "Next earnings date (Yahoo)",
                "close_date": "Close date (home exchange)", "exchange": "Exchange",
                "n_analysts_fy0": "Analysts – current FY EPS", "n_analysts_fy1": "Analysts – next FY EPS",
                "checks": "Data checks (see Cover)", "y_source": "Yahoo multiples source"}

# Companies whose Yahoo share count covers only the listed line. Whole-company totals (all share classes):
#   Jiangxi Copper: 2,075,247,405 Shanghai A shares + 1,387,482,000 Hong Kong H shares (company share capital, HKEX/etnet)
TOTAL_SHARES = {"0358.HK": 3_462_729_405}
DIAG_TICKERS = {"SFR.AX", "BOL.ST", "HBM.TO", "5711.T"}   # print Yahoo's raw valuation fields to the Actions log

# Trailing P/E, forward P/E and EV/EBITDA: Yahoo's published figure (Statistics page) is used when it exists;
# otherwise the model calculates it. Current P/E is always calculated (Yahoo doesn't publish it).
# Data checks (validate): differences between Yahoo's figure and the model's calculation are flagged.
CHECK_TOL = 0.30          # Yahoo's published multiple vs the model's calculation: more than 30% apart -> flagged
MAX_PE = 100              # P/E above this: earnings close to zero – kept but flagged
STALE_DAYS = 7            # close older than this many days: multiples removed (n/a) and flagged – never use old prices
STATS_MAX_AGE = 3         # Yahoo valuation-measure figures older than 3 days are not used (live quote fields instead)
ONE_OFF_TOL = 0.25       # one-off items, or trailing EPS x shares vs reported profit, more than 25% apart -> flagged
OLD_STMT_DAYS = 270       # latest financial statements older than ~9 months: flagged

# Fallback local closing hour if Yahoo doesn't say whether the market is still open
DEFAULT_CLOSE_HOUR = 17.5


def last_close(t, info, h=None):
    """Official close of the most recent *completed* session on the stock's home exchange.

    Uses the daily price history (unadjusted). If today's bar exists but that exchange is
    still open (or hasn't reached its close), today's bar is dropped so we never use a
    mid-session price. Returns (close, 'YYYY-MM-DD') or (None, None)."""
    if h is None:
        try:
            h = t.history(period="10d", interval="1d", auto_adjust=False)
        except Exception:
            return None, None
    if h is None or h.empty or "Close" not in h:
        return None, None
    h = h.dropna(subset=["Close"])
    tzname = info.get("exchangeTimezoneName")
    state = str(info.get("marketState") or "").upper()
    if tzname and not h.empty:
        now_local = dt.datetime.now(ZoneInfo(tzname))
        last_day = h.index[-1].date()
        if last_day >= now_local.date():
            if state in ("POST", "POSTPOST", "CLOSED"):
                pass                                    # today's session finished – keep it
            elif state in ("REGULAR", "PRE", "PREPRE"):
                h = h.iloc[:-1]                         # still trading / not started – drop it
            elif now_local.hour + now_local.minute / 60 < DEFAULT_CLOSE_HOUR:
                h = h.iloc[:-1]
    close = num(h["Close"].iloc[-1]) if not h.empty else None
    day = h.index[-1].date() if not h.empty else None
    # Yahoo's daily history can lag a day for some exchanges. If the quote shows a newer
    # official close and that market isn't trading right now, use the quote instead.
    q_price, q_time = num(info.get("regularMarketPrice")), info.get("regularMarketTime")
    if q_price and q_time and state != "REGULAR":
        try:
            q_dt = (dt.datetime.fromtimestamp(q_time, dt.timezone.utc) if isinstance(q_time, (int, float))
                    else q_time)
            q_day = q_dt.astimezone(ZoneInfo(tzname)).date() if tzname else q_dt.date()
            if day is None or q_day > day:
                close, day = q_price, q_day
        except Exception:
            pass
    if close is None:
        return None, None
    return close, day.isoformat()


SISTER_SUFFIXES = [(".TO", ".V"), (".V", ".TO"), (".V", ".CN"), (".TO", ".NE"), (".AX", ".NZ")]


def alternates(ticker):
    """Other exchange suffixes to try if a ticker returns nothing."""
    return [ticker[: -len(a)] + b for a, b in SISTER_SUFFIXES if ticker.endswith(a)]


def period_end(*dfs):
    """Most recent period-end date (YYYY-MM-DD) across yfinance statements, or None."""
    best = None
    for df in dfs:
        if df is None or getattr(df, "empty", True):
            continue
        try:
            d = max(df.columns).date().isoformat()
        except Exception:
            continue
        best = max(best, d) if best else d
    return best


def next_earnings_date(t):
    """Next scheduled earnings date from Yahoo's calendar, or None."""
    try:
        cal = t.calendar or {}
        dates = cal.get("Earnings Date") if isinstance(cal, dict) else None
        if dates:
            today = dt.date.today()
            fut = sorted(d for d in dates if hasattr(d, "isoformat") and d >= today)
            return fut[0].isoformat() if fut else None
    except Exception:
        pass
    return None

_fx_cache = {}


# --------------------------------------------------------------------------- helpers
def num(x):
    """float or None (drops NaN / inf / non-numbers)."""
    try:
        x = float(x)
    except (TypeError, ValueError):
        return None
    return x if math.isfinite(x) else None


def fx(a, b):
    """Units of currency b per 1 unit of currency a."""
    if not a or not b or a == b:
        return 1.0
    key = (a, b)
    if key not in _fx_cache:
        rate = None
        for sym, inv in ((f"{a}{b}=X", False), (f"{b}{a}=X", True)):
            try:
                p = num(yf.Ticker(sym).fast_info["last_price"])
                if p:
                    rate = 1 / p if inv else p
                    break
            except Exception:
                continue
        if rate is None:
            raise RuntimeError(f"No FX rate for {a}->{b}")
        _fx_cache[key] = rate
    return _fx_cache[key]


def latest(df, *names):
    """Most recent non-empty value of the first matching row label in a yfinance statement."""
    if df is None or getattr(df, "empty", True):
        return None
    for n in names:
        if n in df.index:
            s = df.loc[n].dropna()
            if len(s):
                return num(s.iloc[0])
    return None


def ttm(qdf, adf, *names):
    """Sum of the last 4 quarters; falls back to the latest annual figure."""
    if qdf is not None and not getattr(qdf, "empty", True):
        for n in names:
            if n in qdf.index:
                s = qdf.loc[n].dropna()
                if len(s) >= 4:
                    return float(s.iloc[:4].sum())
    return latest(adf, *names)


def eps_to_trading(eps, fx_ft, price, ref_pe):
    """Yahoo is inconsistent about whether EPS is in trading or financial currency for
    cross-listed stocks. Use Yahoo's own P/E (when available) to decide; otherwise assume
    the EPS is in the financial currency."""
    if eps is None:
        return None
    if fx_ft == 1:
        return eps
    if ref_pe and price and eps > 0:
        as_is, converted = price / eps, price / (eps * fx_ft)
        if abs(math.log(as_is / ref_pe)) <= abs(math.log(converted / ref_pe)):
            return eps
    return eps * fx_ft


# --------------------------------------------------------------------------- fetch
def yahoo_statistics(t, q_pe, q_fpe, q_ev_ebitda, price=None, share_counts=()):
    """Trailing P/E, forward P/E and EV/EBITDA exactly as shown on Yahoo Finance's Statistics page
    ('Valuation measures', Current column), via yfinance's get_valuation_measures. The quote-API
    fields (info['trailingPE'] etc.) can lag the page and Yahoo's quote-API EV/EBITDA mixes currencies,
    so they are used only as a fallback. Returns the y_* fields plus which source they came from."""
    as_of = None
    try:
        vm = (t.get_valuation_measures(freq="trailing", periods=1)
              if hasattr(t, "get_valuation_measures") else None)
        cur = vm["Current"] if vm is not None and not vm.empty and "Current" in vm else {}
        dates = [c for c in (vm.columns if vm is not None else []) if c != "Current"]
        if dates:
            as_of = dt.datetime.strptime(dates[0], "%m/%d/%Y").date()
    except Exception as e:
        print(f"  Statistics page unavailable for {t.ticker} ({type(e).__name__}) – using quote fields")
        cur = {}
    s_pe, s_fpe, s_ev, s_mcap = (num(cur.get(k)) if len(cur) else None
                                 for k in ("Trailing P/E", "Forward P/E", "Enterprise Value/EBITDA", "Market Cap"))
    got = any(v is not None for v in (s_pe, s_fpe, s_ev))
    print(f"  STATS {t.ticker} (as of {as_of}): trailing P/E {s_pe}, forward P/E {s_fpe}, EV/EBITDA {s_ev}, market cap {s_mcap}")
    # Freshness test: the Statistics-page market cap must match today's price x shares (within 15%).
    # If it doesn't, the page's figures are based on an old price – don't use them.
    stale = None
    if got and s_mcap and price:
        live = [price * n * k for n in share_counts if n for k in (1, 100, 0.01)]   # pence/pounds quoting
        if live and min(abs(s_mcap / m - 1) for m in live) > 0.15:
            stale = f"its market cap {s_mcap / 1e9:,.2f}bn doesn't match today's price x shares"
    if got and as_of and (dt.date.today() - as_of).days > STATS_MAX_AGE:
        stale = f"dated {as_of}"
    if stale:
        print(f"  Statistics page for {t.ticker} looks out of date ({stale}) – using quote fields")
        return {"y_pe": q_pe, "y_fpe": q_fpe, "y_ev_ebitda": q_ev_ebitda,
                "y_source": f"Quote API (Statistics page out of date: {stale})"}
    # field by field: the valuation-measures figure where it exists, otherwise Yahoo's live quote figure
    used = [n for n, v in (("trailing P/E", s_pe), ("forward P/E", s_fpe), ("EV/EBITDA", s_ev)) if v is not None]
    src = "Quote API"
    if s_ev is not None:        # starts with "Statistics page" only when EV/EBITDA came from it (Excel relies on this)
        src = f"Statistics page ({as_of or 'undated'}) for " + ", ".join(used)
    elif used:
        src = f"Quote API; Statistics page ({as_of or 'undated'}) for " + ", ".join(used)
    return {"y_pe": s_pe if s_pe is not None else q_pe, "y_fpe": s_fpe if s_fpe is not None else q_fpe,
            "y_ev_ebitda": s_ev if s_ev is not None else q_ev_ebitda, "y_source": src}


def fetch(ticker):
    t = yf.Ticker(ticker)
    info = t.info or {}
    try:   # daily prices: latest close + weekly closes for the 3-year copper beta
        hist = t.history(period=copper.HIST_PERIOD, interval="1d", auto_adjust=False)
    except Exception:
        hist = None
    price, close_date = last_close(t, info, hist)
    if price is None:   # no history – fall back to Yahoo's regular-session price
        price = num(info.get("regularMarketPreviousClose")) if str(info.get("marketState") or "").upper() == "REGULAR" \
            else (num(info.get("regularMarketPrice")) or num(info.get("currentPrice")))
        close_date = None
    if price is None:
        raise RuntimeError("no price")
    ccy = info.get("currency") or t.fast_info.get("currency")
    if ccy in SUBUNITS:
        ccy, div = SUBUNITS[ccy]
        price /= div
    fin_ccy = info.get("financialCurrency") or ccy
    if fin_ccy in SUBUNITS:
        fin_ccy = SUBUNITS[fin_ccy][0]
    fx_ft = fx(fin_ccy, ccy)
    fx_aud = fx(ccy, "AUD")

    bs = t.quarterly_balance_sheet
    if bs is None or bs.empty:
        bs = t.balance_sheet
    # Share count. Yahoo's sharesOutstanding can cover only the listed line (e.g. Hong Kong H shares,
    # not the Shanghai A shares), which understates market cap and EV. If another source shows a much
    # larger company total, use the total and note it.
    s_line = num(info.get("sharesOutstanding"))
    s_all = [x for x in (s_line, num(info.get("impliedSharesOutstanding")),
                         latest(bs, "Ordinary Shares Number", "Share Issued")) if x and x > 0]
    shares, share_note = (s_line or (s_all[0] if s_all else None)), None
    if ticker in TOTAL_SHARES:
        s_all.append(TOTAL_SHARES[ticker])
    if shares and s_all and max(s_all) > 1.5 * shares:
        share_note = (f"Share count: Yahoo lists {shares / 1e6:,.0f}m for this listing but {max(s_all) / 1e6:,.0f}m "
                      f"for the whole company (other share classes / dual listing) – company total used for market cap and EV")
        shares = max(s_all)

    y_pe, y_fpe = num(info.get("trailingPE")), num(info.get("forwardPE"))
    # Yahoo can return a different forward P/E from one request to the next (e.g. Boliden 16.4x / 9.2x),
    # so ask again and average the readings.
    reads = [y_fpe]
    for _ in range(FWD_READS - 1):
        try:
            reads.append(num((yf.Ticker(ticker).info or {}).get("forwardPE")))
        except Exception:
            pass
    reads = [v for v in reads if v is not None]
    fpe_note = None
    if reads:
        y_fpe = sum(reads) / len(reads)
        if max(reads) - min(reads) > 0.05 * max(abs(v) for v in reads):
            fpe_note = ("Yahoo returned different forward P/Es on repeat requests ("
                        + ", ".join(f"{v:.1f}x" for v in reads) + ") – averaged")
    if ticker in DIAG_TICKERS:     # which Yahoo field matches the website? (printed in the GitHub Actions log)
        print(f"  DIAG {ticker}: " + ", ".join(f"{k}={info.get(k)}" for k in (
            "currentPrice", "regularMarketPrice", "trailingPE", "forwardPE", "trailingEps", "epsTrailingTwelveMonths",
            "forwardEps", "epsForward", "epsCurrentYear", "priceEpsCurrentYear", "enterpriseToEbitda",
            "marketCap", "enterpriseValue", "financialCurrency", "currency")))
    eps_ttm = eps_to_trading(num(info.get("trailingEps")), fx_ft, price, y_pe)

    eps_fy0 = eps_fy1 = n_fy0 = n_fy1 = None
    try:
        est = t.earnings_estimate
        if est is not None and not est.empty and "avg" in est.columns:
            raw0 = num(est.loc["0y", "avg"]) if "0y" in est.index else None
            raw1 = num(est.loc["+1y", "avg"]) if "+1y" in est.index else None
            ref = raw1 if raw1 else raw0
            conv = eps_to_trading(ref, fx_ft, price, y_fpe)
            factor = (conv / ref) if (ref and conv) else fx_ft
            eps_fy0 = raw0 * factor if raw0 is not None else None
            eps_fy1 = raw1 * factor if raw1 is not None else None
            if "numberOfAnalysts" in est.columns:
                n_fy0 = num(est.loc["0y", "numberOfAnalysts"]) if "0y" in est.index else None
                n_fy1 = num(est.loc["+1y", "numberOfAnalysts"]) if "+1y" in est.index else None
    except Exception:
        pass

    q_is, a_is = t.quarterly_income_stmt, t.income_stmt
    ebitda = ttm(q_is, a_is, "EBITDA", "Normalized EBITDA")
    if ebitda is None:
        ebitda = num(info.get("ebitda"))
    # Independent earnings cross-check (financial currency, last 12 months): reported profit vs Yahoo's
    # "normalized income" (profit excluding one-off/unusual items). Yahoo's trailing P/E and the model both
    # use the same trailing EPS, so they can agree and both be distorted by a one-off gain or a bad EPS figure.
    earn = {"ni": ttm(q_is, a_is, "Net Income Common Stockholders", "Net Income"),
            "norm": ttm(q_is, a_is, "Normalized Income"),
            "eps_raw": num(info.get("trailingEps"))}

    return {
        "price": price, "ccy": ccy, "fin_ccy": fin_ccy, "fx_fin_trade": fx_ft, "fx_trade_aud": fx_aud,
        "shares": shares, "eps_ttm": eps_ttm, "eps_fy0": eps_fy0, "eps_fy1": eps_fy1,
        "debt": latest(bs, "Total Debt"),
        "cash": latest(bs, "Cash Cash Equivalents And Short Term Investments", "Cash And Cash Equivalents"),
        "minority": latest(bs, "Minority Interest"),
        "ebitda_ttm": ebitda,
        "assets": latest(bs, "Total Assets"),
        "liabilities": latest(bs, "Total Liabilities Net Minority Interest"),
        "equity": latest(bs, "Stockholders Equity", "Common Stock Equity"),
        **yahoo_statistics(t, y_pe, y_fpe, num(info.get("enterpriseToEbitda")), price, [shares] + s_all),
        "y_name": info.get("longName") or info.get("shortName"),
        "stmt_date": period_end(bs, q_is, a_is),
        "next_earnings": next_earnings_date(t),
        "close_date": close_date,
        "exchange": info.get("fullExchangeName") or info.get("exchange"),
        "weekly": copper.weekly_closes(hist),
        "n_analysts_fy0": int(n_fy0) if n_fy0 else None, "n_analysts_fy1": int(n_fy1) if n_fy1 else None,
        "_notes": [n for n in (share_note, fpe_note) if n],
        "_earn": earn,
    }


def fetch_copper(prev):
    """Copper price: the latest LME official cash settlement (US$/t) from Westmetall, with its date. The 3-year weekly history for the betas is LME copper
    (Bloomberg LMCADY file in the repo, extended with Westmetall LME cash settlement); Yahoo HG=F (COMEX) only if LME is unavailable.
    If Westmetall fails, the last good price (and its date) is reused and flagged as stale.
    Returns dict: price, day (ISO), label (for Excel), field, note (for email), weekly."""
    # Current copper price = latest LME official cash settlement (US$/t) from Westmetall – the same LME price the
    # betas are measured against. (COMEX / Google Finance is no longer used.)
    daily = copper.westmetall_lme_daily()
    price = day = None
    field = "Westmetall LME price unavailable"
    if daily is not None and len(daily):
        day, price = daily.index[-1].date(), float(daily.iloc[-1])
    stamp = dt.datetime.now(ZoneInfo("Australia/Sydney")).strftime("%d %b %Y %H:%M")
    if price is not None:
        kind = "LME cash settlement"
        old = (dt.date.today() - day).days > 5
        out = {"price": price, "day": day.isoformat(), "field": kind, "stale": old,
               "label": f"{day:%a %d %b %Y} ({kind}, Westmetall)" + (" – STALE" if old else ""),
               "note": f"{kind} for {day:%a %d %b %Y}, retrieved {stamp} Sydney" + (" (STALE: no newer LME price)" if old else "")}
    else:
        print(f"Copper: {field}")
        ok = isinstance(prev.get("price"), (int, float)) and prev.get("price") > 100   # ignore old US$/lb (COMEX) values
        out = {"price": prev.get("price") if ok else None, "day": prev.get("day") if ok else None,
               "field": "previous close", "stale": True,
               "label": (str(prev.get("label") or "").replace(" – STALE", "") + " – STALE") if ok else "unavailable",
               "note": (f"STALE – {field}; using the last good value: {str(prev.get('label') or '').replace(' – STALE', '')}"
                        if ok else f"Unavailable – {field}")}
    lme, lme_src = copper.lme_weekly()
    print(f"Copper beta history: {lme_src}")
    # Use LME only if it covers (almost) the whole 3-year window; otherwise betas would be missing or based on
    # a few months – fall back to COMEX for this run and say so.
    start = pd.Timestamp(dt.date.today()) - pd.Timedelta(weeks=copper.WEEKS + 1)
    n_lme = int((lme.index >= start).sum()) if lme is not None else 0
    if n_lme >= copper.WEEKS - 4:
        out["weekly"], out["beta_source"] = lme, lme_src
        return out
    out["weekly"] = None
    out["beta_source"] = (f"COMEX copper futures (Yahoo HG=F) – LME history incomplete ({n_lme} of {copper.WEEKS + 1} weeks: "
                          f"{lme_src}). Upload Weekly_Copper_prices.xlsx (Bloomberg LMCADY export) to the repo to use LME")
    print("Copper beta history: " + out["beta_source"])
    for attempt in range(RETRIES):
        try:
            hist = yf.Ticker(copper.COMEX_TICKER).history(period=copper.HIST_PERIOD, interval="1d", auto_adjust=False)
            out["weekly"] = copper.weekly_closes(hist)
            break
        except Exception as e:
            print(f"Copper history fetch failed ({e}); retrying")
            time.sleep(PAUSE * (attempt + 2) * 2)
    return out


# --------------------------------------------------------------------------- metrics (mirror of the Valuation sheet formulas)
FWD_TOL = 0.30   # forward P/E: model vs Yahoo this far apart (either way) -> flagged (still averaged)
FWD_READS = 3    # Yahoo's forward P/E is requested this many times and the readings averaged


def forward_pe(model, yahoo):
    """Forward P/E workflow: 1) calculate in the model (A$ price ÷ next-year consensus EPS in A$),
    2) check against Yahoo's published forward P/E, 3) if they differ, use the simple mean of the two,
    always – however far apart they are. If only one exists, use it. Returns (value, source)."""
    m = model if isinstance(model, (int, float)) else None
    y = yahoo if isinstance(yahoo, (int, float)) else None
    if m is not None and y is not None:
        return (m + y) / 2, "Average"
    if y is not None:
        return y, "Yahoo"
    return model, "Model"


def metrics(d, weight):
    def ratio(a, b):
        if a is None or b is None:
            return None
        return a / b if b != 0 else "NM"   # negative = loss-making, shown as a real number

    out = {"weight": weight}
    if not d or d.get("price") is None:
        return out
    p, f, aud, sh = d["price"], d["fx_fin_trade"], d["fx_trade_aud"], d.get("shares")
    eq = p * sh / 1e6 if sh else None
    nd = ((d.get("debt") or 0) - (d.get("cash") or 0)) * f / 1e6
    mi = (d.get("minority") or 0) * f / 1e6
    ev = eq + nd + mi if eq is not None else None
    ebitda = d["ebitda_ttm"] * f / 1e6 if d.get("ebitda_ttm") is not None else None
    def pick(yahoo, calc):
        y = num(yahoo)
        return (y, "Yahoo") if isinstance(y, (int, float)) else (calc, "Model")

    pe_t, pe_t_src = pick(d.get("y_pe"), ratio(p, d.get("eps_ttm")))
    pe_f, pe_f_src = forward_pe(ratio(p, d.get("eps_fy1")), num(d.get("y_fpe")))
    # Yahoo's EV/EBITDA divides an EV in the trading currency by EBITDA in the reporting currency, so it is
    # only usable when the two are the same currency; otherwise the model's (currency-matched) figure is used.
    usable = str(d.get("y_source") or "").startswith("Statistics page") or d.get("fin_ccy") == d.get("ccy")
    ev_e, ev_e_src = pick(d.get("y_ev_ebitda") if usable else None, ratio(ev, ebitda) if ev is not None else None)
    out.update({
        "price": p, "currency": d["ccy"], "price_aud": p * aud if aud else None, "fx_to_aud": aud,
        "equity_value_m": eq, "net_debt_m": nd, "minority_m": mi, "enterprise_value_m": ev,
        "ebitda_ttm_m": ebitda, "ev_ebitda": ev_e, "ev_ebitda_source": ev_e_src,
        "pe_trailing": pe_t, "pe_trailing_source": pe_t_src,
        "pe_current": ratio(p, d.get("eps_fy0")), "pe_current_source": "Model",
        "pe_forward": pe_f, "pe_forward_source": pe_f_src,
        "equity_value_aud_m": eq * aud if eq is not None else None,
        "enterprise_value_aud_m": ev * aud if ev is not None else None,
        "yahoo_pe": d.get("y_pe"), "yahoo_forward_pe": d.get("y_fpe"), "yahoo_ev_ebitda": d.get("y_ev_ebitda"),
    })
    return out


def harmonic(rows, key):
    w = [(r["weight"], r.get(key)) for r in rows if isinstance(r.get(key), (int, float)) and r.get(key) > 0]
    tw = sum(a for a, _ in w)
    return (tw / sum(a / m for a, m in w) if w else None), tw


# --------------------------------------------------------------------------- Data sheet formats
MIL = '#,##0.00,,"m";(#,##0.00,,"m");"-"'          # raw units shown in millions
NUM2 = '#,##0.00;(#,##0.00);"-"'
MULT = '0.00"x";[Red]-0.00"x";"-"'
FX4 = "0.0000"
DATA_FORMATS = {"price": NUM2, "fx_fin_trade": FX4, "fx_trade_aud": FX4, "shares": MIL,
                "eps_ttm": NUM2, "eps_fy0": NUM2, "eps_fy1": NUM2,
                "debt": MIL, "cash": MIL, "minority": MIL, "ebitda_ttm": MIL,
                "assets": MIL, "liabilities": MIL, "equity": MIL,
                "y_pe": MULT, "y_fpe": MULT, "y_ev_ebitda": MULT}


def style_data_sheet(ws, n):
    """Re-apply number formats every run, so the Data sheet always reads cleanly."""
    from openpyxl.styles import Alignment
    for i in range(n + 5):
        r = FIRST + i
        for c, k in enumerate(DATA_COLS, 1):
            cell = ws.cell(r, c)
            if k in DATA_FORMATS:
                cell.number_format = DATA_FORMATS[k]
                cell.alignment = Alignment(horizontal="right")


# --------------------------------------------------------------------------- data checks
def validate(rec, now):
    """Sanity-check one holding's figures every morning and record any issues in rec['checks']:
    Yahoo's published multiple vs the model's own calculation, single-analyst consensus, extreme P/Es,
    big forecast swings, stale prices and old statements."""
    notes = [n for n in (rec.pop("_notes", None) or []) if n]
    earn = rec.pop("_earn", None) or {}
    p = rec.get("price")
    if not isinstance(p, (int, float)) or p <= 0:
        rec["checks"] = "; ".join(notes) or None
        return

    def pe(e):
        return p / e if isinstance(e, (int, float)) and e else None

    # Yahoo's published multiple (used) vs the model's own calculation: flag if far apart
    f = num(rec.get("fx_fin_trade")) or 1
    sh = num(rec.get("shares"))
    ev = ebitda = None
    if sh and isinstance(rec.get("ebitda_ttm"), (int, float)):
        ev = p * sh + ((num(rec.get("debt")) or 0) - (num(rec.get("cash")) or 0) + (num(rec.get("minority")) or 0)) * f
        ebitda = rec["ebitda_ttm"] * f
    for label, ours, yk in (("Trailing P/E", pe(rec.get("eps_ttm")), "y_pe"),
                            ("Forward P/E", pe(rec.get("eps_fy1")), "y_fpe"),
                            ("EV/EBITDA", ev / ebitda if ev and ebitda else None, "y_ev_ebitda")):
        theirs = num(rec.get(yk))
        if (yk == "y_ev_ebitda" and not str(rec.get("y_source") or "").startswith("Statistics page")
                and rec.get("fin_ccy") != rec.get("ccy")):
            continue                       # Yahoo's figure mixes currencies here and isn't used
        if ours and theirs and ours > 0 and theirs > 0 and abs(ours / theirs - 1) > CHECK_TOL:
            if label == "Forward P/E":
                notes.append(f"Forward P/E: model {ours:.1f}x vs Yahoo {theirs:.1f}x – 30%+ apart (averaged)")
            else:
                notes.append(f"{label}: Yahoo publishes {theirs:.1f}x (used); the model's own calculation gives {ours:.1f}x")
    ev_used = num(rec.get("y_ev_ebitda")) if num(rec.get("y_ev_ebitda")) is not None else (ev / ebitda if ev and ebitda else None)
    if ev_used and ev_used > 100:
        notes.append(f"EV/EBITDA {ev_used:,.0f}x – EBITDA close to zero")
    # one-off items / EPS that doesn't match reported profit (trailing P/E may be distorted)
    pe_used = num(rec.get("y_pe")) if num(rec.get("y_pe")) is not None else pe(rec.get("eps_ttm"))
    ni, norm = num(earn.get("ni")), num(earn.get("norm"))
    if pe_used and pe_used > 0 and ni and ni > 0 and norm is not None and abs(ni - norm) > ONE_OFF_TOL * ni:
        kind = "gains" if ni > norm else "charges"
        tail = (f"trailing P/E on underlying earnings ≈ {pe_used * ni / norm:.1f}x vs {pe_used:.1f}x shown" if norm > 0
                else "underlying earnings are a loss")
        notes.append(f"Last-12-month profit includes one-off {kind} (reported {ni / 1e6:,.0f}m vs underlying "
                     f"{norm / 1e6:,.0f}m, {rec.get('fin_ccy')}) – {tail}")
    eps_t = num(rec.get("eps_ttm"))
    if eps_t and eps_t > 0 and ni and ni > 0 and sh:
        implied = eps_t / f * sh                       # trailing EPS x shares, in the financial currency
        if abs(implied / ni - 1) > ONE_OFF_TOL and min(abs(implied * k / ni - 1) for k in (1, 100, 0.01)) > ONE_OFF_TOL:
            notes.append(f"Trailing EPS doesn't match reported profit (EPS x shares ≈ {implied / 1e6:,.0f}m vs "
                         f"profit {ni / 1e6:,.0f}m, {rec.get('fin_ccy')}) – trailing P/E may be wrong; check latest results")
    # soft checks (kept, flagged)
    for key, nk, label in (("eps_fy0", "n_analysts_fy0", "Current-year"), ("eps_fy1", "n_analysts_fy1", "Next-year")):
        n = rec.get(nk)
        if rec.get(key) is not None and isinstance(n, (int, float)) and n < 2:
            notes.append(f"{label} consensus is a single analyst")
    for key, label in (("eps_ttm", "Trailing"), ("eps_fy0", "Current"), ("eps_fy1", "Forward")):
        v = pe(rec.get(key))
        if key != "eps_fy0" and isinstance(num(rec.get("y_pe" if key == "eps_ttm" else "y_fpe")), (int, float)):
            v = num(rec.get("y_pe" if key == "eps_ttm" else "y_fpe"))
        if v and v > MAX_PE:
            notes.append(f"{label} P/E {v:,.0f}x – earnings close to zero")
    t, f = rec.get("eps_ttm"), rec.get("eps_fy1")
    if isinstance(t, (int, float)) and isinstance(f, (int, float)) and t > 0 and f > 0 and max(t / f, f / t) > 4:
        notes.append("Earnings forecast to change more than 4x vs the last 12 months – check for one-off items")
    for key, limit, text in (("close_date", STALE_DAYS, "Price is {d} days old (close {v}) – multiples removed until a fresh price arrives"),
                             ("stmt_date", OLD_STMT_DAYS, "Latest financial statements are for the period to {v}")):
        v = rec.get(key)
        try:
            d = (now.date() - dt.date.fromisoformat(str(v)[:10])).days if v else None
        except ValueError:
            d = None
        if d is not None and d > limit:
            notes.append(text.format(d=d, v=str(v)[:10]))
            if key == "close_date":          # never value the fund on an old price
                for k in ("eps_ttm", "eps_fy0", "eps_fy1", "ebitda_ttm", "y_pe", "y_fpe", "y_ev_ebitda"):
                    rec[k] = None
    rec["checks"] = "; ".join(notes) if notes else "OK"


# --------------------------------------------------------------------------- model layout
NEG_MULT = '0.00"x";[Red]"–";"-"'      # negative multiple shown as a red dash (value kept in the cell)


def lme_units(wb):
    """Copper is now LME (US$/t): relabel US$/lb cells and use whole-dollar formats for copper prices."""
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and "US$/lb" in c.value and not c.value.startswith("="):
                    c.value = c.value.replace("US$/lb", "US$/t")
                if c.number_format in ('"US$"0.00', '"US$"0.0000'):
                    c.number_format = '"US$"#,##0'


def update_model_layout(wb):
    """Keep the workbook in line with the current design. Safe to run every day:
    NAV removed, negative multiples shown as red dashes, analyst counts and data checks on the
    Dashboard, Cover text (sources, checks, horizon) up to date."""
    from openpyxl.styles import Alignment, Font

    def clear_hide(ws, cols, first, last):
        for col in cols:
            for r in range(first, last + 1):
                ws[f"{col}{r}"].value = None
            ws.column_dimensions[col].hidden = True

    if "Valuation" in wb.sheetnames:
        va = wb["Valuation"]
        clear_hide(va, ("S", "T", "U", "AC", "AD"), 4, 154)
        # column R (was book NAV): the exchange and currency the forward P/E is in
        hdr = va["Q4"]
        va["R4"] = "Exchange (listing currency)"
        va["R4"].font, va["R4"].fill = hdr.font.copy(), hdr.fill.copy()
        va["R4"].alignment = hdr.alignment.copy()
        va["Q4"] = "Forward P/E (model/Yahoo)"
        va.column_dimensions["R"].hidden = False
        va.column_dimensions["R"].width = 22
        for r in range(5, 155):
            va[f"R{r}"] = (f'=IF(ISNUMBER($F{r}),IFERROR(INDEX(Data!$AA:$AA,$F{r})&" ("&INDEX(Data!$E:$E,$F{r})&")","n/a"),'
                           f'IF($C{r}="","","n/a"))')
            va[f"R{r}"].number_format = "General"
            va[f"R{r}"].font = va[f"C{r}"].font.copy()
            va[f"R{r}"].alignment = Alignment(horizontal="left")
        for r in range(5, 155):
            tail = f'"n/a"),IF($C{r}="","","n/a"))'
            calc_pe = lambda c: (f'IF(ISNUMBER(INDEX(Data!${c}:${c},$F{r})),IF(INDEX(Data!${c}:${c},$F{r})<>0,'
                                 f'$AJ{r}/INDEX(Data!${c}:${c},$F{r}),"NM"),"n/a")')
            yahoo_first = lambda y, calc: (f'=IF(ISNUMBER($F{r}),IFERROR(IF(ISNUMBER(INDEX(Data!${y}:${y},$F{r})),'
                                           f'INDEX(Data!${y}:${y},$F{r}),{calc}),' + tail)
            ev_calc = f'IF(ISNUMBER($M{r}),IF($M{r}<>0,$L{r}/$M{r},"NM"),"n/a")'
            # Yahoo's EV/EBITDA only when the company reports in its trading currency (otherwise Yahoo mixes currencies)
            va[f"N{r}"] = (f'=IF(ISNUMBER($F{r}),IFERROR(IF(AND(ISNUMBER(INDEX(Data!$V:$V,$F{r})),'
                           f'OR(LEFT(INDEX(Data!$AE:$AE,$F{r}),15)="Statistics page",INDEX(Data!$E:$E,$F{r})=INDEX(Data!$F:$F,$F{r}))),'
                           f'INDEX(Data!$V:$V,$F{r}),{ev_calc}),' + tail)
            va[f"O{r}"] = yahoo_first("T", calc_pe("J"))       # trailing: Yahoo, else price / trailing EPS
            # forward P/E workflow: model (A$ price ÷ next-FY EPS in A$) -> check vs Yahoo -> simple mean if they differ
            # (always, however far apart); whichever exists if only one does
            m = (f'IF(ISNUMBER(INDEX(Data!$L:$L,$F{r})),IF(INDEX(Data!$L:$L,$F{r})*$AI{r}<>0,'
                 f'$G{r}/(INDEX(Data!$L:$L,$F{r})*$AI{r}),"NM"),"n/a")')
            y = f'INDEX(Data!$U:$U,$F{r})'
            va[f"Q{r}"] = (f'=IF(ISNUMBER($F{r}),IFERROR(IF(AND(ISNUMBER({y}),ISNUMBER({m})),'
                           f'({m}+{y})/2,IF(ISNUMBER({y}),{y},{m})),' + tail)
            for col in ("N", "O", "P", "Q"):
                va[f"{col}{r}"].number_format = NEG_MULT
        va["B2"] = ("All formulas. Values in Australian dollars (latest Yahoo FX); m = millions. Negative multiple = "
                    "loss-making: shown as a red dash and excluded from ETF averages (reinstated automatically once positive). "
                    "All values in A$; multiples are ratios, so they are the same in any currency (price and earnings always matched). "
                    "Forward P/E: calculated here, checked against Yahoo's published figure – always the simple mean of the two "
                    "(whichever exists if only one does). Trailing P/E and EV/EBITDA: Yahoo's published figure where available, otherwise "
                    "calculated here; current P/E is always calculated. NM = zero denominator; n/a = no data.")
    if "Holdings" in wb.sheetnames:
        clear_hide(wb["Holdings"], ("H", "I"), 4, 154)
    if "Copper Sensitivity" in wb.sheetnames:
        cs = wb["Copper Sensitivity"]
        clear_hide(cs, ("W", "X"), 14, max(cs.max_row, 170))
        for c in range(1, 27):
            h = str(cs.cell(14, c).value or "")
            if "P/E" in h or "EV/EBITDA" in h:
                for r in range(15, cs.max_row + 1):
                    cs.cell(r, c).number_format = NEG_MULT
        if isinstance(cs["A2"].value, str):
            cs["A2"] = cs["A2"].value.replace("net debt, book NAV, FX", "net debt, FX")
        cs["A2"] = ("Type a copper price in the yellow cell. Each holding's share price moves by (copper beta × copper % change). "
                    "Earnings (EPS, EBITDA), net debt, FX and share counts are this morning's figures, updated every day from "
                    "the latest financial statements, analyst forecasts and FX rates on Yahoo Finance; the scenario changes only "
                    "the copper price, so it is a market-price sensitivity, not an earnings forecast. Actual figures (left) are never overwritten.")
        cs["B12"], cs["C12"] = "Horizon", "1 week"
        cs["D12"] = ("Estimated move in the same week as the copper move; betas from 3 years of weekly returns "
                     "(156 weeks). Earnings, debt and FX are this morning's figures (updated daily from the latest "
                     "statements and Yahoo Finance); the scenario changes only the copper price.")
        cs["B12"].font = Font(name="Arial", size=10, bold=True)
        cs["C12"].font = Font(name="Arial", size=10, bold=True, color="B8692E")
        cs["D12"].font = Font(name="Arial", size=9, italic=True, color="595959")
    if "Copper Scenarios" in wb.sheetnames:
        sc = wb["Copper Scenarios"]
        sc["A2"] = ("Horizon: 1 week – estimated share-price move in the same week as each copper move, using betas from "
                    "3 years of weekly returns (156 weeks). Estimated move = copper beta × copper move (floored at -100%). "
                    "Edit the yellow copper moves if you want different shocks.")
    if "Dashboard" in wb.sheetnames:
        d = wb["Dashboard"]
        for ref in ("F8", "F9", "F10", "F11"):
            d[ref].number_format = NEG_MULT
        d["E10"] = "Forward P/E (next FY est.)"
        d["H18"] = "Forward P/E (next FY est.)"
        d["B13"] = "Listed currency / exchange"
        d["C13"] = ('=IF($F$4="","",INDEX(Valuation!$H:$H,$F$4)&IFERROR(" – "&INDEX(Data!$AA:$AA,'
                    'MATCH($C$9,Data!$A:$A,0)),""))')
        look = ('IFERROR(IF(INDEX(Data!${c}:${c},MATCH($C$9,Data!$A:$A,0))="","–",'
                'INDEX(Data!${c}:${c},MATCH($C$9,Data!$A:$A,0))),"n/a")')
        d["E14"] = "Analyst consensus & data checks"
        d["E15"], d["F15"] = "Analysts – current FY EPS", '=IF($F$4="","",' + look.format(c="AB") + ")"
        d["E16"], d["F16"] = "Analysts – next FY EPS", '=IF($F$4="","",' + look.format(c="AC") + ")"
        d["E17"], d["F17"] = "Data checks", '=IF($F$4="","",' + look.format(c="AD") + ")"
        d["E18"], d["F18"] = None, None
        for ref in ("F15", "F16"):
            d[ref].number_format = "0"
        d["F17"].alignment = Alignment(wrap_text=True, vertical="top")
        for ref in ("H22", "I22", "H23", "I23"):
            d[ref].value = None
    if "Data" in wb.sheetnames:
        da = wb["Data"]
        src = da.cell(FIRST - 1, DATA_COLS.index("exchange") + 1)
        for k in ("n_analysts_fy0", "n_analysts_fy1", "checks", "y_source"):
            c = da.cell(FIRST - 1, DATA_COLS.index(k) + 1, DATA_HEADERS[k])
            c.font, c.fill = src.font.copy(), src.fill.copy()
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        da.column_dimensions["AD"].width = 70
    if "Cover" in wb.sheetnames:
        cv = wb["Cover"]
        cv["B20"], cv["C20"] = "Negative multiples", (
            "Loss-making companies have no meaningful P/E or EV/EBITDA. They are shown as a red dash, left out of the "
            "ETF averages, and reinstated automatically on the first morning they turn positive. The number stays in the cell.")
        cv["B21"], cv["C21"] = "Data checks", (
            "Every refresh, flagged: Yahoo's published P/E or EV/EBITDA more than 30% away from the model's own calculation, "
            "single-analyst consensus, P/E above 100x, earnings forecast to change more than 4x, prices older than 7 days, "
            "statements older than 9 months, and share counts that cover only one listing (company total used). "
            "Results: Data sheet, last column, and Dashboard.")
        cv["B23"], cv["C23"] = "'NM' / 'n/a'", "NM = zero denominator. n/a = no data."
        cv["B24"], cv["C24"] = "Freshness rules", (
            "Never valued on old data: prices are the latest completed close on each home exchange; a price more than 7 days "
            "old removes that holding's multiples (n/a) until a fresh one arrives; Yahoo Statistics-page figures are used only "
            "if their market cap matches today's price x shares (and they are dated within a month), otherwise the live quote "
            "fields are used and the reason recorded; financial statements more than 9 months old are flagged; the copper "
            "price is flagged STALE if the LME price from Westmetall is unavailable or more than 5 days old.")
        cv["C24"].alignment = Alignment(wrap_text=True, vertical="top")
        cv["C14"] = ("Yahoo Finance's published trailing P/E (Statistics page). If Yahoo has none: price ÷ EPS over the "
                     "last 12 months from the company's reported results.")
        cv["C15"] = ("Price ÷ analyst consensus EPS for the current financial year: the mean of the brokers' forecasts as "
                     "published by Yahoo Finance (estimate '0y'); analyst count on the Data sheet.")
        cv["C16"] = ("1) Calculated in the model: A$ price ÷ analyst consensus EPS for next financial year in A$ (Yahoo estimate "
                     "'+1y'). 2) Checked against Yahoo Finance's published forward P/E. 3) If they differ, the simple mean of the "
                     "two is always used, however far apart (Yahoo's figure is itself the average of 3 requests, as Yahoo can return "
                     "different figures from one request to the next). If only one exists, that one is used. Analyst count on the Data sheet.")
        cv["B26"], cv["C26"] = "Currency", ("All values in A$ (latest Yahoo FX). Multiples (P/E, EV/EBITDA) are ratios, so they "
                                            "are the same in any currency; price and earnings are always matched to one currency.")
        cv["C19"] = ("Yahoo Finance's EV/EBITDA exactly as shown on the Statistics page (Valuation measures, Current). If "
                     "Yahoo has none: enterprise value ÷ EBITDA, last 12 months, all in one currency.")
        cv["B27"], cv["C27"] = "Yahoo figures", ("Trailing P/E, forward P/E and EV/EBITDA are read from the same table as Yahoo "
                                                 "Finance's Statistics page (Valuation measures, Current). Source per stock: "
                                                 "Data sheet, last column.")
        cv["C31"] = "Cells for you to fill in or select (dropdowns, what-if copper price)."
        cv["C37"] = ("Yahoo Finance via the yfinance Python library: closing prices on each stock's home exchange, trailing EPS, "
                     "consensus EPS (mean of analysts' forecasts, which Yahoo licenses from third-party estimate providers), "
                     "latest financial statements (EBITDA, debt, cash, minorities, shares) and FX rates.")
        cv["B38"], cv["C38"] = "Copper", ("Price: LME copper official cash settlement (US$/t), Westmetall. Beta history: "
                                         "3 years of weekly closes, LME copper (Bloomberg LMCADY export in the repo, "
                                         "extended with Westmetall LME cash settlement for later weeks).")
        cv["C48"] = ("Copper Sensitivity sheet: type a copper price; share move = beta × copper % change. EPS, EBITDA, debt "
                     "and FX are the latest figures (refreshed daily from financial statements and Yahoo Finance); only the "
                     "copper price changes in the scenario – a market-price sensitivity, not an earnings forecast.")
        for ref in ("C20", "C21", "C37", "C38"):
            cv[ref].alignment = Alignment(wrap_text=True, vertical="top")


# --------------------------------------------------------------------------- main
def main():
    wb = openpyxl.load_workbook(WORKBOOK)
    ho, da, li = wb["Holdings"], wb["Data"], wb["Lists"]

    holdings = []
    for r in range(FIRST, ho.max_row + 1):
        etf, name, tk = ho.cell(r, 1).value, ho.cell(r, 2).value, ho.cell(r, 3).value
        if name and tk:
            holdings.append({"etf": str(etf).strip(), "company": name, "ticker": str(tk).strip(),
                             "country": ho.cell(r, 4).value, "mv": num(ho.cell(r, 6).value) or 0})

    # previous values, so a failed ticker keeps its last good data
    prev = {}
    for r in range(FIRST, da.max_row + 1):
        tk = da.cell(r, 1).value
        if tk:
            prev[tk] = {k: da.cell(r, i + 1).value for i, k in enumerate(DATA_COLS)}

    now = dt.datetime.now(ZoneInfo("Australia/Sydney"))
    stamp = now.strftime("%Y-%m-%d %H:%M %Z")
    rows, seen = {}, set()
    for h in holdings:
        tk = h["ticker"]
        if tk in seen:
            continue
        seen.add(tk)
        rec, err, used = None, None, tk
        for attempt in range(RETRIES):
            try:
                rec = fetch(tk)
                break
            except Exception as e:  # rate limit, bad ticker, missing data…
                err = e
                time.sleep(PAUSE * (attempt + 2) * 2)
        if not rec:   # wrong exchange suffix? try the sister listing (e.g. .TO <-> .V)
            for alt in alternates(tk):
                try:
                    rec, used = fetch(alt), alt
                    break
                except Exception as e:
                    err = e
        if rec:
            rec.update(ticker=tk, status="OK" if used == tk else f"OK (via {used} – update Holdings)",
                       updated=stamp)
            old = (prev.get(tk) or {}).get("stmt_date")
            # New financial statements picked up since the last run?
            rec["new_results"] = bool(old and rec.get("stmt_date") and str(rec["stmt_date"]) > str(old))
        elif tk in prev and isinstance(prev[tk].get("price"), (int, float)):
            rec = dict(prev[tk])
            rec["status"] = f"Stale – last good data {prev[tk].get('updated')}"
        else:
            rec = {"ticker": tk, "status": f"No data – check ticker ({type(err).__name__})", "updated": stamp}
        rows[tk] = rec
        print(f"{tk:12s} {rec['status']}")
        time.sleep(PAUSE)

    # ---- data checks (every morning)
    for tk, rec in rows.items():
        validate(rec, now)

    # ---- write Data sheet
    for r in range(FIRST, max(da.max_row, FIRST) + 1):
        for c in range(1, len(DATA_COLS) + 1):
            da.cell(r, c).value = None
    for i, tk in enumerate(rows):
        for c, k in enumerate(DATA_COLS, 1):
            da.cell(FIRST + i, c, rows[tk].get(k))
    da["C2"] = stamp
    style_data_sheet(da, len(rows))
    for c, k in enumerate(DATA_COLS, 1):
        if k in DATA_HEADERS and not da.cell(FIRST - 1, c).value:
            da.cell(FIRST - 1, c, DATA_HEADERS[k])

    # ---- ETF list for the dropdown
    etfs = sorted({h["etf"] for h in holdings})
    for r in range(5, 55):
        li.cell(r, 1).value = None
    for i, e in enumerate(etfs):
        li.cell(5 + i, 1, e)

    # ---- copper beta: weekly history, regression, Copper History / Returns sheets
    prev_weekly = copper.read_previous_weekly(wb)
    prev = {}
    if copper.HIST_SHEET in wb.sheetnames:
        h_ = wb[copper.HIST_SHEET]
        prev = {"price": h_["C2"].value, "label": h_["E2"].value, "day": h_["F2"].value}
    cu = fetch_copper(prev)
    cu_close, cu_weekly = cu["price"], cu["weekly"]
    if cu_weekly is None:
        cu_weekly = prev_weekly.get(copper.COPPER_TICKER)
    stock_weekly = {tk: rec.get("weekly") if rec.get("weekly") is not None else prev_weekly.get(tk)
                    for tk, rec in rows.items()}
    prices = copper.price_table(cu_weekly, stock_weekly, list(rows), dt.datetime.now(dt.timezone.utc))
    rets = copper.returns_table(prices)
    betas = {tk: copper.beta_stats(rets[tk], rets[copper.COPPER_TICKER]) for tk in rows}
    copper.write_sheets(wb, prices, cu_close, cu["label"], stamp, cu["day"], "Copper price: " + cu["note"] + ".",
                        cu.get("beta_source"))
    copper.update_beta_sheet(wb, len(rets))
    copper.init_scenario(wb, cu_close)
    update_model_layout(wb)
    lme_units(wb)
    whatif_price = copper.set_whatif(wb, os.environ.get("WHATIF_COPPER_PRICE"))
    copper.write_charts(wb, prices)
    copper.fill_beta_chart(wb, {h["ticker"]: {"company": h["company"], **betas.get(h["ticker"], {})} for h in holdings})
    print(f"Copper: {cu_close} US$/t – {cu['note']}; betas for "
          f"{sum(1 for b in betas.values() if b['copper_beta'] is not None)}/{len(betas)} tickers")

    wb.calculation.fullCalcOnLoad = True   # Excel recalculates everything on open
    wb.save(WORKBOOK)
    copper.add_sparklines(WORKBOOK, getattr(wb, "_copper_spark", None))   # openpyxl drops sparklines on save

    # ---- JSON for the Lovable dashboard
    out = {"updated": stamp, "source": "Yahoo Finance via yfinance", "etfs": {}}
    for e in etfs:
        hs = [h for h in holdings if h["etf"] == e]
        tot = sum(h["mv"] for h in hs) or 1
        items = []
        for h in hs:
            d = rows.get(h["ticker"])
            m = metrics(d if d and isinstance(d.get("price"), (int, float)) else None, h["mv"] / tot)
            m.update(company=h["company"], ticker=h["ticker"], country=h["country"],
                     status=(d or {}).get("status"),
                     checks=(d or {}).get("checks"),
                     analysts_current=(d or {}).get("n_analysts_fy0"), analysts_forward=(d or {}).get("n_analysts_fy1"),
                     last_updated=(d or {}).get("updated"),
                     statement_date=(d or {}).get("stmt_date"),
                     next_earnings_date=(d or {}).get("next_earnings"),
                     **betas.get(h["ticker"], {}),
                     close_date=(d or {}).get("close_date"),
                     exchange=(d or {}).get("exchange"),
                     new_results=bool((d or {}).get("new_results")))
            items.append(m)
        summary = {"holdings": len(items),
                   "with_data": sum(1 for x in items if x.get("price") is not None),
                   "loss_making": sum(1 for x in items if isinstance(x.get("pe_trailing"), (int, float)) and x["pe_trailing"] < 0),
                   "loss_making_weight": sum(x["weight"] for x in items
                                             if isinstance(x.get("pe_trailing"), (int, float)) and x["pe_trailing"] < 0),
                   "yahoo_published": {k: sum(1 for x in items if x.get(f"{k}_source") == "Yahoo")
                                       for k in ("pe_trailing", "pe_forward", "ev_ebitda")},
                   "market_value_aud": sum(h["mv"] for h in hs)}
        for key in ("pe_trailing", "pe_current", "pe_forward", "ev_ebitda"):
            summary[f"{key}_weighted"], summary[f"{key}_coverage"] = harmonic(items, key)
        horizon = (now.date() + dt.timedelta(days=14)).isoformat()
        summary["new_results"] = [x["company"] for x in items if x.get("new_results")]
        summary["upcoming_earnings"] = sorted(
            ({"company": x["company"], "date": str(x["next_earnings_date"])} for x in items
             if x.get("next_earnings_date") and str(x["next_earnings_date"]) <= horizon),
            key=lambda r: r["date"])
        summary.update(copper.etf_summary(items, cu_close, cu["note"], prices))
        summary["copper_beta_source"] = cu.get("beta_source")
        summary.update(copper_price_date=cu["day"], copper_price_field=cu["field"], copper_price_stale=cu["stale"])
        # single-price what-if box only when the WHATIF_COPPER_PRICE setting is used
        summary["copper_whatif"] = (copper.whatif_summary(items, summary["copper_beta_weighted"], cu_close, whatif_price)
                                    if os.environ.get("WHATIF_COPPER_PRICE") else None)
        out["etfs"][e] = {"summary": summary, "holdings": items}
    JSON_OUT.parent.mkdir(exist_ok=True)
    JSON_OUT.write_text(json.dumps(out, indent=2, default=str))
    ok = sum(1 for r in rows.values() if r["status"] == "OK")
    print(f"\nDone: {ok}/{len(rows)} tickers refreshed at {stamp}")


if __name__ == "__main__":
    main()
