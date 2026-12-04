"""
Morning valuation email.

Reads data/valuation.json (written by refresh.py), waits until the send time in
Sydney (default 08:00), then emails an HTML summary with the workbook attached.

Settings come from environment variables (GitHub → Settings → Secrets and variables → Actions):
  SMTP_USER       sender address, e.g. yourname@gmail.com            (secret)
  SMTP_PASSWORD   Gmail *app password* (not your normal password)     (secret)
  REPORT_TO       comma-separated recipients                          (secret or variable)
  DASHBOARD_URL   link to the published Lovable site (optional)       (variable)
  SMTP_HOST / SMTP_PORT   default smtp.gmail.com / 465
  SEND_AT         local send time HH:MM, default 08:00
  SEND_NOW=1      skip the wait (for testing)

If SMTP_USER / SMTP_PASSWORD / REPORT_TO are missing it prints a note and exits
without failing, so the daily refresh still works before email is set up.
"""
import datetime as dt
import json
import os
import pathlib
import smtplib
import ssl
import sys
import time
from email.message import EmailMessage
from html import escape
from zoneinfo import ZoneInfo

ROOT = pathlib.Path(__file__).resolve().parent
JSON_IN = ROOT / "data" / "valuation.json"
WORKBOOK = ROOT / "CPPR_Valuation_Model.xlsx"
TZ = ZoneInfo("Australia/Sydney")
MAX_WAIT_HOURS = 4     # never sit waiting longer than this


def wait_until_send_time():
    if os.environ.get("SEND_NOW") == "1":
        return
    hh, mm = (int(x) for x in os.environ.get("SEND_AT", "08:00").split(":"))
    now = dt.datetime.now(TZ)
    target = now.replace(hour=hh, minute=mm, second=0, microsecond=0)
    secs = (target - now).total_seconds()
    if 0 < secs <= MAX_WAIT_HOURS * 3600:
        print(f"Waiting {secs / 60:.0f} min until {target:%H:%M %Z} to send…", flush=True)
        time.sleep(secs)
    else:
        print("Send time already passed (or too far away) – sending now.")


# ---------------------------------------------------------------- email design
# Email clients ignore most CSS, so everything is tables + inline styles.
NAVY, COPPER, INK, MUTED, LINE, ZEBRA, BG = "#13294b", "#b8692e", "#1b2430", "#6b7686", "#e3e7ee", "#f7f9fc", "#eef1f6"
FONT = "font-family:'Segoe UI',Helvetica,Arial,sans-serif"
PANEL_TOP, PANEL_BOTTOM, TILE = "#283764", "#3a415d", "#c8d1d9"     # header panel (Canva design)
GUT = 28          # one left/right margin for every block in the email (px)
GAP = 8           # gap between tiles / columns (px)


def all_holdings_multiple(hs, key):
    """Weighted harmonic multiple over ALL holdings with data, loss-makers included
    (= total value / total earnings). None if the fund's total earnings are not positive."""
    num = [(x["weight"], x[key]) for x in hs if isinstance(x.get(key), (int, float)) and x[key] != 0]
    y = sum(w / m for w, m in num)
    return sum(w for w, _ in num) / y if y > 0 else None


def tile_cells(tiles):
    """Three tiles in a row whose outer edges sit exactly on the margins."""
    pads = [f"padding:0 {GAP // 2}px {GAP}px 0", f"padding:0 {GAP // 2}px {GAP}px", f"padding:0 0 {GAP}px {GAP // 2}px"]
    return "".join(f'<td width="33%" valign="top" style="{p}">{t}</td>' for p, t in zip(pads, tiles))


def two_col(left, right):
    """Two equal columns on the margins."""
    return (f'<tr><td style="padding:0 {GUT}px"><table width="100%" cellpadding="0" cellspacing="0"><tr>'
            f'<td width="50%" valign="top" style="padding-right:{GAP * 2}px">{left}</td>'
            f'<td width="50%" valign="top" style="padding-left:{GAP * 2}px">{right}</td></tr></table></td></tr>')


def label(text):
    return (f'<div style="{FONT};font-size:11px;letter-spacing:.06em;text-transform:uppercase;color:{MUTED};'
            f'padding-bottom:6px">{text}</div>')


RED_DASH = '<span style="color:#b42318;font-weight:600">&ndash;</span>'


def cell_x(v):
    """Multiple, with NM / n/a greyed out. Negative (loss-making) multiples are not meaningful:
    shown as a red dash and left out of every fund average."""
    if v == "NM":
        return f'<span style="color:#9aa3b0;font-style:italic">NM</span>'
    if isinstance(v, (int, float)):
        if v < 0:
            return RED_DASH
        return f"{v:.1f}x"
    return '<span style="color:#c3c9d2">n/a</span>'


def cell_src(x, key):
    """Multiple with a small * when the model calculated it because Yahoo publishes none."""
    v = x.get(key)
    src = x.get(f"{key}_source")
    sym = "*" if src == "Model" else ("&dagger;" if src == "Yahoo (30%+ apart)" else "")
    mark = (f'<sup style="color:{MUTED};font-size:9px">{sym}</sup>'
            if sym and isinstance(v, (int, float)) and v > 0 else "")
    return cell_x(v) + mark


EXCHANGES = {"Toronto": "TSX", "TSXV": "TSX Venture", "HKSE": "HKEX", "Stockholm": "Nasdaq Stockholm",
             "Tokyo": "Tokyo SE", "Warsaw": "Warsaw SE", "XETRA": "Xetra (Frankfurt)", "LSE": "LSE (London)"}


def exchange_name(x):
    return EXCHANGES.get(str(x), str(x)) if x else "n/a"


def aud(v, dp=2, prefix="A$"):
    if not isinstance(v, (int, float)):
        return '<span style="color:#c3c9d2">n/a</span>'
    if dp == 2 and abs(v) < 1:
        dp = 3
    return f"{prefix}{v:,.{dp}f}"


def nice_date(iso):
    try:
        return dt.date.fromisoformat(str(iso)[:10]).strftime("%a %d %b")
    except ValueError:
        return str(iso)


def tile(label_, value, sub):
    return (f'<table width="100%" cellpadding="0" cellspacing="0" style="background:#ffffff;border:1px solid {LINE};'
            f'border-top:3px solid {COPPER};border-radius:8px">'
            f'<tr><td style="padding:12px 14px 2px;{FONT};font-size:11px;letter-spacing:.06em;text-transform:uppercase;color:{MUTED}">{label_}</td></tr>'
            f'<tr><td style="padding:0 14px;{FONT};font-size:26px;font-weight:600;color:{NAVY};white-space:nowrap">{value}</td></tr>'
            f'<tr><td style="padding:4px 14px 12px;{FONT};font-size:11px;color:{MUTED};white-space:nowrap">{sub}</td></tr></table>')


def section(title, note=""):
    n = (f'<div style="{FONT};font-size:12px;font-weight:400;color:{MUTED};padding:4px 0 0 12px">{note}</div>'
         if note else "")
    return (f'<tr><td style="padding:32px {GUT}px 12px">'
            f'<table cellpadding="0" cellspacing="0"><tr>'
            f'<td width="4" bgcolor="{COPPER}" style="background:{COPPER};width:4px;font-size:0;line-height:0">&nbsp;</td>'
            f'<td style="padding-left:8px;{FONT};font-size:17px;font-weight:600;color:{NAVY}">{escape(title)}</td></tr></table>'
            f'{n}</td></tr>')


def callout(colour, bg, title, body):
    return (f'<tr><td style="padding:6px 28px"><table width="100%" cellpadding="0" cellspacing="0" '
            f'style="background:{bg};border-left:4px solid {colour};border-radius:4px"><tr><td style="padding:12px 16px;{FONT};font-size:13px;color:{INK}">'
            f'<b style="color:{colour}">{title}</b><br>{body}</td></tr></table></td></tr>')


def mini_rank(title, rows, key):
    body = "".join(
        f'<tr><td style="padding:6px 0;{FONT};font-size:13px;color:{INK};border-bottom:1px solid {LINE}">{escape(x["company"])}</td>'
        f'<td align="right" style="padding:6px 0;{FONT};font-size:13px;font-weight:600;color:{NAVY};border-bottom:1px solid {LINE}">{cell_x(x[key])}</td></tr>'
        for x in rows) or f'<tr><td style="{FONT};font-size:12px;color:{MUTED}">No data</td></tr>'
    return label(title) + f'<table width="100%" cellpadding="0" cellspacing="0">{body}</table>'


def pct(v, dp=1, colour=True):
    if not isinstance(v, (int, float)):
        return '<span style="color:#c3c9d2">n/a</span>'
    txt = f"{v * 100:+.{dp}f}%"
    if colour and v < 0:
        return f'<span style="color:#b42318">{txt}</span>'
    if colour and v > 0:
        return f'<span style="color:#1a7f37">{txt}</span>'
    return txt


def beta_txt(v):
    return f"{v:.2f}" if isinstance(v, (int, float)) else '<span style="color:#c3c9d2">n/a</span>'


def copper_note(s, wk):
    """One sub-line under the copper price: which day's close + weekly move (amber if stale)."""
    field = s.get("copper_price_field") or "previous close"
    day = nice_date(s.get("copper_price_date")) if s.get("copper_price_date") else "date unknown"
    if s.get("copper_price_stale"):
        return f'<span style="color:#9c5700">&#9888; stale &middot; {field} {day}</span>'
    return f'{field} {day} &middot; {pct(wk)} wk'


def copper_section(s):
    """Copper price, ETF copper beta and bear/bull scenarios."""
    if s.get("copper_beta_weighted") is None and s.get("copper_price") is None:
        return []
    weeks, window = s.get("copper_beta_weeks") or 156, s.get("copper_beta_window")
    out = [section("Copper sensitivity", "market-price sensitivity")]
    out.append(f'<tr><td style="padding:0 {GUT}px {GAP * 2}px"><table width="100%" cellpadding="0" cellspacing="0" '
               f'style="background:#fbf3ec;border-left:4px solid {COPPER};border-radius:4px"><tr>'
               f'<td style="padding:10px 14px;{FONT};font-size:13px;color:{INK};line-height:1.5">'
               f'<b>Horizon: 1 week.</b> Every move below is the estimated share-price move in the <b>same week</b> as the '
               f'copper move. Betas are estimated from <b>3 years of weekly returns</b> ({weeks} weeks'
               f'{", " + escape(window) if window else ""}). Valuations use this morning&rsquo;s earnings, debt and FX (refreshed every day from the latest financial statements, analyst forecasts and FX rates on Yahoo Finance); the scenario changes only the copper price.</td></tr></table></td></tr>')
    cu, wk = s.get("copper_price"), s.get("copper_week_change")
    cu_txt = f"US${cu:,.0f}" if isinstance(cu, (int, float)) else "n/a"
    cov = s.get("copper_beta_coverage")
    sc = s.get("copper_scenarios") or {}
    out.append(f'<tr><td style="padding:0 {GUT}px"><table width="100%" cellpadding="0" cellspacing="0"><tr>'
               + tile_cells([
                   tile("LME copper (US$/t)", cu_txt, copper_note(s, wk)),
                   tile("ETF copper beta", beta_txt(s.get("copper_beta_weighted")),
                        f'{cov * 100:.0f}% of fund covered' if isinstance(cov, (int, float)) else ""),
                   tile("If copper moves &plusmn;10% in a week", pct(sc.get("+10%"), 1, False),
                        f'ETF move that week &middot; &minus;10% copper: {pct(sc.get("-10%"), 1, False)}')])
               + '</tr></table></td></tr>')
    th = f'style="padding:8px 10px;{FONT};font-size:11px;color:#ffffff;background:{NAVY};text-align:right;white-space:nowrap"'
    td = f'style="padding:8px 10px;{FONT};font-size:12px;color:{INK};border-bottom:1px solid {LINE};text-align:right;white-space:nowrap"'
    tdl = f'style="padding:8px 10px;{FONT};font-size:12px;color:{INK};border-bottom:1px solid {LINE};text-align:left;white-space:nowrap"'
    heads = ["", "Bear<br>&minus;20%", "&minus;10%", "+10%", "Bull<br>+20%"]
    keys, shocks = ["-20%", "-10%", "+10%", "+20%"], [-0.2, -0.1, 0.1, 0.2]
    price_row = [f"US${cu * (1 + k):,.0f}" if isinstance(cu, (int, float)) else "n/a" for k in shocks]
    move_row = [f"<b>{pct(sc.get(k))}</b>" for k in keys]
    table = (f'<table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;border:1px solid {LINE}">'
             + "<tr>" + "".join(f"<th {th}>{h}</th>" for h in heads) + "</tr>"
             + f'<tr><td {tdl}>Copper price</td>' + "".join(f"<td {td}>{v}</td>" for v in price_row) + "</tr>"
             + f'<tr><td {tdl}>Est. ETF move (same week)</td>' + "".join(f"<td {td}>{v}</td>" for v in move_row) + "</tr></table>")
    top = s.get("copper_top_beta") or []
    top_rows = ""
    for t in top:
        flag = "" if t.get("flag") == "OK" else (f' <span style="font-size:10px;color:#9c5700">'
                                               f'({escape(str(t.get("flag")))})</span>')
        r2 = f'R&sup2; {t["r2"]:.2f}' if isinstance(t.get("r2"), (int, float)) else ""
        top_rows += (f'<tr><td style="padding:6px 0;{FONT};font-size:13px;color:{INK};border-bottom:1px solid {LINE}">'
                     f'{escape(t["company"])}{flag}</td>'
                     f'<td align="right" style="padding:6px 0;{FONT};font-size:13px;font-weight:600;color:{NAVY};'
                     f'border-bottom:1px solid {LINE};white-space:nowrap">&beta; {beta_txt(t.get("beta"))} '
                     f'<span style="font-weight:400;color:{MUTED};font-size:11px">{r2}</span></td></tr>')
    out.append(f'<tr><td style="height:{GAP * 2}px;font-size:0;line-height:0">&nbsp;</td></tr>')
    out.append(two_col(label("ETF scenarios &middot; 1-week horizon") + table,
                       label("Most copper-sensitive holdings") +
                       f'<table width="100%" cellpadding="0" cellspacing="0">{top_rows}</table>'))
    return out


def holdings_source():
    """Holdings source note from the model's Holdings sheet (cell A2)."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(WORKBOOK, read_only=True, data_only=True)
        v = wb["Holdings"]["A2"].value
        wb.close()
        return str(v).split(" Add rows")[0].replace("Source: ", "") if v else None
    except Exception:
        return None


def sources_block(data, s, hs):
    """'Sources & method' footer: where every figure comes from and how it is checked."""
    li = f'style="padding:3px 0;{FONT};font-size:11px;color:{MUTED};line-height:1.5"'
    a = f'style="color:{MUTED}"'
    yahoo = f'<a href="https://finance.yahoo.com" {a}>Yahoo Finance</a> (via the yfinance Python library)'
    items = [
        f'<b>Share prices:</b> {yahoo} &ndash; the latest official close on each stock&rsquo;s home exchange '
        f'(date shown under each price). Refreshed {escape(str(data.get("updated")))}.',
        f'<b>Forward P/E:</b> (1) calculated by the model: A$ price &divide; analyst consensus EPS for next financial year in A$; '
        f'(2) checked against the forward P/E on Yahoo Finance&rsquo;s Statistics page; (3) the simple mean of the two is always used, however far apart (Yahoo&rsquo;s figure is itself averaged over 3 requests, '
        f'as Yahoo can return different figures from one request to the next). If only one exists, that one is used.',
        f'<b>Trailing P/E and EV/EBITDA:</b> the figures Yahoo Finance publishes on each stock&rsquo;s '
        f'Statistics page (Valuation measures, Current column), used whenever available. '
        f'Where Yahoo has no figure (marked *), the model calculates it: '
        f'price &divide; EPS for the last 12 months (trailing), enterprise value &divide; EBITDA for the last 12 months.',
        f'<b>Current P/E:</b> Yahoo doesn&rsquo;t publish one, so the model calculates price &divide; analyst consensus EPS '
        f'for this financial year. Consensus = the average of brokers&rsquo; forecasts on Yahoo Finance&rsquo;s Analysis page '
        f'(Yahoo licenses these from third-party estimate providers); the number of analysts is in the attached model.',
        f'<b>Market cap and EV:</b> share count, debt, cash and minority interests from the latest financial statements via '
        f'{yahoo}; converted to A$ at Yahoo FX rates.',
        '<b>Negative multiples:</b> a loss-making company has no meaningful P/E or EV/EBITDA, so it is shown as a red dash '
        f'({RED_DASH}) and left out of the fund averages. This is re-checked every morning and the figure comes back '
        'automatically once earnings are positive.',
        '<b>Data checks:</b> every morning Yahoo&rsquo;s published multiples are compared with the model&rsquo;s own '
        'calculation and flagged if more than 30% apart. Single-analyst consensus, P/E above 100x, big forecast earnings '
        'swings, stale prices and old statements are also flagged.',
        '<b>Freshness:</b> prices are the latest completed close on each home exchange; a price more than 7 days old removes '
        'that holding&rsquo;s multiples until a fresh one arrives; Yahoo&rsquo;s Statistics-page figures are only used if they '
        'match today&rsquo;s price (market cap check), otherwise Yahoo&rsquo;s live quote figures are used.',
        '<b>Fund multiples:</b> weight-based harmonic average of the positive multiples (the small figure includes loss-makers).',
    ]
    if s.get("copper_price") is not None:
        items.append(
            f'<b>Copper price:</b> LME copper official cash settlement (US$ per tonne) from '
            f'<a href="https://www.westmetall.com/en/markdaten.php?action=table&amp;field=LME_Cu_cash" {a}>Westmetall</a>'
            f' &mdash; {escape(str(s.get("copper_price_source") or ""))}. The betas use the same LME copper price.')
        items.append('<b>Copper beta:</b> ordinary least squares regression of each holding&rsquo;s weekly return '
                     '(own currency, dividend-adjusted) on the weekly return of LME copper over the last '
                     f'3 years (156 weeks, Friday to Friday; {escape(str(s.get("copper_beta_source") or "Bloomberg LMCADY"))}). Horizon: the estimated share-price move in the same week as the '
                     'copper move. Valuations use this morning&rsquo;s earnings, debt and FX (refreshed every day from the latest financial statements, analyst forecasts and FX rates on Yahoo Finance); a copper scenario changes only the share price.')
    src = holdings_source()
    items.append(f'<b>Holdings and weights:</b> {escape(src)}' if src else
                 '<b>Holdings and weights:</b> ETF Shares CPPR full holdings table (Holdings sheet of the attached model).')
    body = "".join(f"<tr><td {li}>{i}</td></tr>" for i in items)
    return [section("Sources & method"),
            f'<tr><td style="padding:0 {GUT}px 8px"><table width="100%" cellpadding="0" cellspacing="0">{body}</table></td></tr>']


def checks_block(hs):
    """Holdings whose data failed or was flagged by this morning's checks."""
    rows = []
    for x in sorted(hs, key=lambda r: r.get("weight") or 0, reverse=True):
        notes = []
        if (x.get("status") or "OK") != "OK":
            notes.append(str(x["status"]))
        if x.get("checks") and x["checks"] != "OK":
            notes.append(str(x["checks"]))
        if notes:
            rows.append(f'<tr><td style="padding:5px 0;{FONT};font-size:12px;color:{INK};border-bottom:1px solid {LINE};'
                        f'vertical-align:top;white-space:nowrap;padding-right:14px"><b>{escape(x["company"])}</b></td>'
                        f'<td style="padding:5px 0;{FONT};font-size:12px;color:{MUTED};border-bottom:1px solid {LINE}">'
                        f'{escape("; ".join(notes))}</td></tr>')
    if not rows:
        return []
    return [section("Data checks", "flagged by this morning&rsquo;s checks"),
            f'<tr><td style="padding:0 {GUT}px"><table width="100%" cellpadding="0" cellspacing="0">{"".join(rows)}</table></td></tr>']


def holdings_table(hs):
    cols = [("#", "center"), ("Company", "left"), ("Weight", "right"), ("Price A$", "right"), ("Mkt cap A$m", "right"),
            ("EV A$m", "right"), ("Trail P/E", "right"), ("Curr P/E", "right"), ("Fwd P/E", "right"),
            ("EV/EBITDA", "right"), ("Cu &beta;", "right")]
    head = "".join(f'<th align="{a}" style="padding:9px 6px;{FONT};font-size:11px;font-weight:600;color:#ffffff;'
                   f'background:{NAVY};white-space:nowrap">{c}</th>' for c, a in cols)
    rows = []
    for i, x in enumerate(sorted(hs, key=lambda r: r.get("weight") or 0, reverse=True), 1):
        bg = ZEBRA if i % 2 == 0 else "#ffffff"
        td = f'style="padding:7px 6px;{FONT};font-size:12px;color:{INK};border-bottom:1px solid {LINE};white-space:nowrap"'
        badge = (f' <span style="background:{COPPER};color:#fff;font-size:9px;font-weight:600;padding:1px 5px;'
                 f'border-radius:8px;vertical-align:1px">NEW RESULTS</span>') if x.get("new_results") else ""
        name = (f'<span style="font-weight:600">{escape(x["company"])}</span>{badge}<br>'
                f'<span style="font-size:10px;color:{MUTED}">{escape(str(x.get("ticker") or ""))} · '
                f'{escape(exchange_name(x.get("exchange")))} ({escape(str(x.get("currency") or ""))})</span>')
        w = f'{x["weight"] * 100:.1f}%' if isinstance(x.get("weight"), (int, float)) else "n/a"
        cd = x.get("close_date")
        price = aud(x.get("price_aud")) + (f'<br><span style="font-size:10px;color:{MUTED}">close {nice_date(cd)}</span>' if cd else "")
        vals = [str(i), name, w, price, aud(x.get("equity_value_aud_m"), 0, ""),
                aud(x.get("enterprise_value_aud_m"), 0, ""), cell_src(x, "pe_trailing"), cell_x(x.get("pe_current")),
                cell_src(x, "pe_forward"),
                cell_src(x, "ev_ebitda"),
                beta_txt(x.get("copper_beta"))]
        rows.append(f'<tr style="background:{bg}">' + "".join(
            f'<td align="{a}" {td}>{v}</td>' for v, (_, a) in zip(vals, cols)) + "</tr>")
    return (f'<tr><td style="padding:0 {GUT}px"><table width="100%" cellpadding="0" cellspacing="0" '
            f'style="border-collapse:collapse;border:1px solid {LINE}"><tr>{head}</tr>{"".join(rows)}</table></td></tr>')


def build_html(data):
    dash = os.environ.get("DASHBOARD_URL", "").strip()
    today = dt.datetime.now(TZ).strftime("%A %d %B %Y")
    out = [f'<div style="background:{BG};padding:24px 0;margin:0"><table align="center" width="900" cellpadding="0" cellspacing="0" '
           f'style="background:#ffffff;border-radius:10px;overflow:hidden;box-shadow:0 1px 3px rgba(0,0,0,.08)">']

    for code, etf in data.get("etfs", {}).items():
        s, hs = etf["summary"], etf["holdings"]
        # -- header + ETF valuation snapshot on one navy panel (design from Canva mock-up)
        HFONT = "font-family:Lato,'Segoe UI',Helvetica,Arial,sans-serif"
        button = (f'<a href="{escape(dash)}" style="display:inline-block;background:{COPPER};color:#ffffff;{HFONT};'
                  f'font-size:13px;font-weight:600;text-decoration:none;padding:10px 18px;border-radius:6px">'
                  f'Open live dashboard &rarr;</a>') if dash else ""
        def cov(k):                       # small line: the all-holdings figure (loss-makers included)
            full = all_holdings_multiple(hs, k)
            return f'{cell_x(full)} incl. loss-makers' if full is not None else "n/a incl. loss-makers"
        fund = s.get("market_value_aud")

        def stile(label_, value, sub):
            return (f'<table width="100%" cellpadding="0" cellspacing="0" bgcolor="{TILE}" '
                    f'style="background:{TILE};border-radius:10px"><tr><td style="padding:14px 16px 4px;{HFONT};'
                    f'font-size:11px;letter-spacing:.06em;text-transform:uppercase;color:#4a5568">{label_}</td></tr>'
                    f'<tr><td style="padding:0 16px;{HFONT};font-size:26px;font-weight:700;color:{NAVY}">{value}</td></tr>'
                    f'<tr><td style="padding:2px 16px 14px;{HFONT};font-size:11px;color:#4a5568">{sub}</td></tr></table>')

        out.append(
            f'<tr><td bgcolor="{PANEL_TOP}" style="background-color:{PANEL_TOP};'
            f'background-image:linear-gradient(180deg,{PANEL_TOP} 0%,{PANEL_BOTTOM} 100%);padding:32px {GUT}px 26px">'
            f'<table width="100%" cellpadding="0" cellspacing="0"><tr><td>'
            f'<div style="{HFONT};font-size:24px;font-weight:400;color:#ffffff">Morning Valuation Model</div>'
            f'<div style="{HFONT};font-size:34px;font-weight:700;color:#ffffff;padding-top:8px;line-height:1.15">'
            f'{escape(code)} &ndash; Global Copper Miners</div>'
            f'<div style="{HFONT};font-size:14px;font-style:italic;color:#ffffff;padding-top:12px">{today} &nbsp;|&nbsp; '
            f'All values in AUD &nbsp;|&nbsp; <span style="white-space:nowrap">refreshed {escape(str(data.get("updated")))}</span></div>'
            f'</td><td align="right" valign="top">{button}</td></tr></table>'
            # section heading with white pill
            f'<table cellpadding="0" cellspacing="0" style="margin:32px 0 14px 0"><tr>'
            f'<td width="8" bgcolor="#ffffff" style="background:#ffffff;border-radius:4px;width:8px;height:30px;font-size:0;line-height:0">&nbsp;</td>'
            f'<td style="padding-left:12px;{HFONT};font-size:24px;font-weight:700;color:#ffffff">ETF Valuation Snapshot</td></tr></table>'
            # tiles
            f'<table width="100%" cellpadding="0" cellspacing="0"><tr>'
            + tile_cells([stile("Trailing P/E", cell_x(s.get("pe_trailing_weighted")), cov("pe_trailing")),
                          stile("Current P/E (FY0)", cell_x(s.get("pe_current_weighted")), cov("pe_current")),
                          stile("Forward P/E (FY1)", cell_x(s.get("pe_forward_weighted")), cov("pe_forward"))])
            + '</tr><tr>'
            + tile_cells([stile("EV / EBITDA", cell_x(s.get("ev_ebitda_weighted")), cov("ev_ebitda")),
                          stile("Loss-making", f'{s.get("loss_making")} holdings',
                                f'{(s.get("loss_making_weight") or 0) * 100:.0f}% of the fund &middot; P/E shown as &ndash;'),
                          stile("Fund value", f'A${fund / 1e6:,.1f}m' if isinstance(fund, (int, float)) else "n/a",
                                f'{s.get("holdings")} holdings')])
            + f'</tr></table>'
            f'<div style="{HFONT};font-size:12px;color:#c9d2e3;padding:6px 0 0">Headline = profitable holdings; small figure incl. loss-makers '
            f'&middot; {s.get("with_data")}/{s.get("holdings")} holdings with data &middot; '
            f'{s.get("loss_making")} loss-making (P/E shown as a red dash) &middot; Excel model attached</div>'
            f'</td></tr>')

        out.extend(copper_section(s))

        # -- highlights
        def lowest(key, n=5):
            v = [x for x in hs if isinstance(x.get(key), (int, float)) and x[key] > 0]
            return sorted(v, key=lambda x: x[key])[:n]
        out.append(section("Valuation highlights", "lowest positive multiples in the fund"))
        out.append(two_col(mini_rank("Cheapest on forward P/E", lowest("pe_forward"), "pe_forward"),
                           mini_rank("Cheapest on EV / EBITDA", lowest("ev_ebitda"), "ev_ebitda")))

        # -- all holdings
        out.append(section(f"All {len(hs)} holdings",
                           "Ranked by weight &middot; all values in A$ (multiples are ratios, so the same in any currency) "
                           "&middot; red &ndash; = loss-making (excluded from fund averages) &middot; Fwd P/E = average of the model "
                           "and Yahoo Finance; * = model only (no Yahoo "
                           "figure) &middot; Trail P/E and EV/EBITDA as on Yahoo&rsquo;s Statistics page, * = calculated by the model "
                           "&middot; Curr P/E calculated &middot; Cu &beta; = 3-year weekly copper beta &middot; n/a = no data"))
        out.append(holdings_table(hs))

        out.extend(checks_block(hs))

        out.extend(sources_block(data, s, hs))

    out.append('<tr><td style="padding:14px"></td></tr></table></div>')
    return "".join(out)


def main():
    user, pwd = os.environ.get("SMTP_USER"), os.environ.get("SMTP_PASSWORD")
    to = [a.strip() for a in os.environ.get("REPORT_TO", "").split(",") if a.strip()]
    if not (user and pwd and to):
        print("Email not configured (SMTP_USER / SMTP_PASSWORD / REPORT_TO missing) – skipping send.")
        return 0

    data = json.loads(JSON_IN.read_text())
    wait_until_send_time()

    msg = EmailMessage()
    today = dt.datetime.now(TZ).strftime("%a %d %b %Y")
    codes = ", ".join(data.get("etfs", {}).keys())
    msg["Subject"] = f"{codes} morning valuation update – {today}"
    msg["From"], msg["To"] = user, ", ".join(to)
    msg.set_content("This email is HTML – please view it in an HTML-capable mail client.")
    msg.add_alternative(build_html(data), subtype="html")
    if WORKBOOK.exists():
        msg.add_attachment(WORKBOOK.read_bytes(), maintype="application",
                           subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           filename=WORKBOOK.name)

    host, port = os.environ.get("SMTP_HOST", "smtp.gmail.com"), int(os.environ.get("SMTP_PORT", "465"))
    with smtplib.SMTP_SSL(host, port, context=ssl.create_default_context()) as s:
        s.login(user, pwd)
        s.send_message(msg)
    print(f"Sent to {len(to)} recipient(s).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
