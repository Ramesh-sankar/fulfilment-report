"""Generate the monthly Fulfillment Summary email from the demand register.

Reapplies the 'Oct Summary' formula logic to Sheet1, cross-checks the result
against the summary sheet's cached values, and renders an Outlook-safe,
inline-styled HTML email.

Usage:
    python generate_email.py --input Book2.xlsx --month Oct --out email.html
    python generate_email.py --input tracker.xlsx --sheet "2026 - Demand Tracker" \
        --from 2026-11-01 --to 2026-11-17 --greeting Vaikunth --out email.html
"""
from __future__ import annotations

import argparse
import html
import io
import json
import re
import sys
import calendar
from datetime import date

import openpyxl
import pandas as pd

# ---------------------------------------------------------------- config
class ReportError(Exception):
    """A problem the user can fix (bad sheet, missing column, empty period)."""


MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
SHORES = ["Offshore", "Onsite", "Nearshore"]
UPTICK, EROSION = "New billable", "Backfill billable"
BILLABLE = [UPTICK, EROSION]
POSITION_TYPES = [UPTICK, EROSION, "Practice Strategic",
                  "Newly Unbilled", "Replacement Unbilled"]
FFMT = ["External Fulfillment", "Internal Fulfillment"]
PLACEHOLDER_CUSTOMERS = {"Strategic"}  # label for Practice Strategic demand

NAVY, GREY, LIGHT, MUTED = "#1f3864", "#bfbfbf", "#eef2f8", "#595959"
GREEN, AMBER, RED = "#1e7b34", "#b45f06", "#c00000"
FONT = "Calibri,Arial,sans-serif"

# Column names in Sheet1 (header row 2)
C_CUST, C_DRR, C_TYPE = "Customer Name", "$ DRR", "Position Type"
C_STATUS, C_MONTH, C_SHORE = "Demand Status", "Action Month", "Offshore / Onsite"
C_PRACTICE, C_FFMT, C_REASON = "T &T Practice", "FFMT type", "Reason for cancellation"
C_DATE = "Action date (F/ C/ Hold)"       # used only for --from/--to runs
C_SOURCE = "Source"                       # External channel: TAG / Vendor
C_MOVE_SUFFIX = "FFMT Type - RMG"         # Internal movement type; column is "<Mon> FFMT Type - RMG"
NOT_TAGGED = "Not tagged"


# ---------------------------------------------------------------- data
def open_book(source) -> pd.ExcelFile:
    """Open the workbook once. `source` is a file path or the raw bytes of an .xlsx."""
    if isinstance(source, (bytes, bytearray)):
        source = io.BytesIO(source)
    try:
        return pd.ExcelFile(source, engine="openpyxl")
    except Exception as e:  # corrupt / not an xlsx
        raise ReportError(f"Could not open the workbook as .xlsx: {e}") from e


def load(xl: pd.ExcelFile, sheet: str = "Sheet1") -> pd.DataFrame:
    if sheet not in xl.sheet_names:
        raise ReportError(f"Sheet '{sheet}' not found. Sheets in this file: {', '.join(xl.sheet_names)}")
    probe = xl.parse(sheet, header=None, nrows=10)
    hdr = next((i for i, row in probe.iterrows()
                if C_CUST in row.astype(str).str.strip().tolist()), None)
    if hdr is None:
        raise ReportError(f"Sheet '{sheet}' has no '{C_CUST}' header in its first 10 rows.")
    df = xl.parse(sheet, header=hdr)
    df.columns = [str(c).strip() if isinstance(c, str) else c for c in df.columns]
    required = [C_CUST, C_DRR, C_TYPE, C_STATUS, C_MONTH, C_SHORE,
                C_PRACTICE, C_FFMT, C_REASON, C_SOURCE]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ReportError(f"Sheet '{sheet}' is missing columns: {missing}")
    for c in [C_CUST, C_TYPE, C_STATUS, C_MONTH, C_SHORE, C_PRACTICE]:
        df[c] = df[c].astype("string").str.strip()
    df[C_DRR] = pd.to_numeric(df[C_DRR], errors="coerce").fillna(0)
    df[C_FFMT] = df[C_FFMT].astype("string").str.strip().fillna("TBD (not tagged)")
    df.loc[~df[C_FFMT].isin(FFMT), C_FFMT] = "TBD (not tagged)"
    return df


def shore_table(df: pd.DataFrame, key: str, order: list[str] | None = None) -> pd.DataFrame:
    """Positions and DRR by `key` x shore, plus totals. Mirrors Tables 1-4."""
    rows = []
    groups = order if order else df[key].dropna().unique()
    for g in groups:
        sub = df[df[key] == g]
        row = {"name": g}
        for s in SHORES:
            ss = sub[sub[C_SHORE] == s]
            row[f"{s}_n"], row[f"{s}_d"] = len(ss), ss[C_DRR].sum()
        row["n"], row["d"] = len(sub), sub[C_DRR].sum()
        rows.append(row)
    t = pd.DataFrame(rows)
    if not order:  # rank by positions, DRR as tiebreak (workbook rule)
        t = t.sort_values(["n", "d"], ascending=False)
    return t.reset_index(drop=True)


def top3(df: pd.DataFrame, key: str, by: str = "d", exclude=()) -> pd.DataFrame:
    g = (df[~df[key].isin(exclude)]
         .groupby(key).agg(n=(C_DRR, "size"), d=(C_DRR, "sum")))
    return g.sort_values([by, "n" if by == "d" else "d"], ascending=False).head(3)


def group_table(df: pd.DataFrame, key: str) -> pd.DataFrame:
    """shore_table ordered by positions, with the untagged group always last."""
    sizes = df.groupby(key).agg(n=(C_DRR, "size"), d=(C_DRR, "sum")).sort_values(["n", "d"], ascending=False)
    order = [g for g in sizes.index if g != NOT_TAGGED] + ([NOT_TAGGED] if NOT_TAGGED in sizes.index else [])
    return shore_table(df, key, order)


def tagged(series: pd.Series) -> pd.Series:
    return series.astype("string").str.strip().replace("", pd.NA).fillna(NOT_TAGGED)


def normalise_reason(r) -> str:
    if pd.isna(r) or not str(r).strip():
        return "Not specified"
    s = str(r).strip()
    if re.search(r"invalid demand|duplicate|extra demand|jd was not", s, re.I):
        return "Invalid demand"
    if re.search(r"retain|extended|no replacement", s, re.I):
        return "Resource retained / no backfill needed"
    if re.search(r"profile", s, re.I):
        return "Profile fit / client expectations"
    if re.search(r"rfp", s, re.I):
        return "Lost RFP"
    if re.search(r"budget", s, re.I):
        return "Client budget constraints"
    if re.search(r"not respond|respond back", s, re.I):
        return "Client not responding"
    if re.search(r"delay|confirmation|eta|dec not|on hold", s, re.I):
        return "Project timing / start deferred"
    if re.search(r"not need|no requirement|not active requirement|not required|need this|priorit|scope|reorgan|reoganis|reoganiz|reoganiation|"
                 r"cancelled by client|closed|constraint|change in client", s, re.I):
        return "Client withdrew / changed requirement"
    return "Other"


def compute(df: pd.DataFrame, month: str, start: date | None = None, end: date | None = None) -> dict:
    if start:
        if C_DATE not in df.columns:
            raise ReportError(f"Date range needs column '{C_DATE}', which is missing.")
        d = pd.to_datetime(df[C_DATE], errors="coerce").dt.date
        in_period = (d >= start) & (d <= end)
        last_day = calendar.monthrange(start.year, start.month)[1]
        partial = not (start.day == 1 and end.day == last_day and start.month == end.month)
        period = (f"{month} {start.day}–{end.day}" if start.month == end.month
                  else f"{start:%d %b}–{end:%d %b}")
        cur_label = f"{period} (partial)" if partial else month
    else:
        in_period = df[C_MONTH] == month
        period = cur_label = month
    scope = df[in_period & (df[C_STATUS] == "Fulfilled")]
    bill = scope[scope[C_TYPE].isin(BILLABLE)]
    if bill.empty:
        raise ReportError(f"No fulfilled billable positions for {period}; email not generated.")
    up, er = bill[bill[C_TYPE] == UPTICK], bill[bill[C_TYPE] == EROSION]

    def shore_sum(d):
        return {s: d.loc[d[C_SHORE] == s, C_DRR].sum() for s in SHORES}

    def shore_cnt(d):
        return {s: int((d[C_SHORE] == s).sum()) for s in SHORES}

    # Sub-breakdowns of fulfillment type (leadership view, mirrors Sheet2 pivots)
    move_col = f"{month} {C_MOVE_SUFFIX}"
    ext_df = bill[bill[C_FFMT] == FFMT[0]].assign(**{C_SOURCE: lambda d: tagged(d[C_SOURCE])})
    channels = group_table(ext_df, C_SOURCE)
    chan_cust = {g: top3(ext_df[ext_df[C_SOURCE] == g], C_CUST, by="n") for g in channels["name"]}
    if move_col in df.columns:  # column is added per month; absent until RMG tags the month
        int_df = bill[bill[C_FFMT] == FFMT[1]].assign(_move=lambda d: tagged(d[move_col]))
        moves = group_table(int_df, "_move")
        move_cust = {g: top3(int_df[int_df["_move"] == g], C_CUST, by="n") for g in moves["name"]}
        move_untagged = int_df[int_df["_move"] == NOT_TAGGED]
    else:
        moves, move_cust, move_untagged = None, {}, bill.iloc[0:0]

    # Cancellation trend: current month and two prior months, billable demand
    mi = MONTHS.index(month)
    prior = [MONTHS[(mi - k) % 12] for k in (2, 1)]
    trend_months = prior + [cur_label]
    is_canc = (df[C_STATUS] == "Cancelled") & df[C_TYPE].isin(BILLABLE)
    canc = pd.concat([df[is_canc & df[C_MONTH].isin(prior)].assign(_period=lambda d: d[C_MONTH]),
                      df[is_canc & in_period].assign(_period=cur_label)])
    canc["reason"] = canc[C_REASON].map(normalise_reason)
    trend = []
    for m in trend_months:
        c = canc[canc["_period"] == m]
        trend.append({"m": m, "n": len(c), "d": c[C_DRR].sum(),
                      "up": int((c[C_TYPE] == UPTICK).sum()),
                      "er": int((c[C_TYPE] == EROSION).sum())})

    # Cancellations by customer: customers with cancellations in the current month
    cur = canc[canc["_period"] == cur_label]
    canc_cust = []
    for cu, g in cur.groupby(C_CUST):
        allm = canc[canc[C_CUST] == cu]
        canc_cust.append({"name": cu, "n": len(g), "d": g[C_DRR].sum(),
                          "by_month": [int((allm["_period"] == tm).sum()) for tm in trend_months],
                          "reason": g["reason"].value_counts().index[0]})
    canc_cust.sort(key=lambda r: (-r["n"], -r["d"]))

    return {
        "month": month, "period": period, "range": (start, end) if start else None,
        "year": (start or date.today()).year,
        "up": {"n": len(up), "d": up[C_DRR].sum(), "shore": shore_sum(up), "cnt": shore_cnt(up)},
        "er": {"n": len(er), "d": er[C_DRR].sum(), "shore": shore_sum(er), "cnt": shore_cnt(er)},
        "bill": {"n": len(bill), "d": bill[C_DRR].sum(), "shore": shore_sum(bill), "cnt": shore_cnt(bill)},
        "customers": shore_table(bill, C_CUST),
        "practices": shore_table(bill, C_PRACTICE),
        "ffmt": shore_table(bill, C_FFMT, FFMT + ["TBD (not tagged)"]),
        "ffmt_split": {f: {"up_n": int(((bill[C_FFMT] == f) & (bill[C_TYPE] == UPTICK)).sum()),
                           "up_d": bill.loc[(bill[C_FFMT] == f) & (bill[C_TYPE] == UPTICK), C_DRR].sum(),
                           "er_n": int(((bill[C_FFMT] == f) & (bill[C_TYPE] == EROSION)).sum()),
                           "er_d": bill.loc[(bill[C_FFMT] == f) & (bill[C_TYPE] == EROSION), C_DRR].sum()}
                       for f in FFMT + ["TBD (not tagged)"]},
        "ptypes": shore_table(scope[scope[C_TYPE].isin(POSITION_TYPES)], C_TYPE, POSITION_TYPES),
        "top_up_cust": top3(up, C_CUST), "top_er_cust": top3(er, C_CUST),
        "top_up_prac": top3(up, C_PRACTICE), "top_er_prac": top3(er, C_PRACTICE),
        "top_ext_cust": top3(bill[bill[C_FFMT] == FFMT[0]], C_CUST, by="n"),
        "top_int_cust": top3(bill[bill[C_FFMT] == FFMT[1]], C_CUST, by="n"),
        "untagged": bill[bill[C_FFMT] == "TBD (not tagged)"],
        "all_n": len(scope[scope[C_TYPE].isin(POSITION_TYPES)]),
        "trend": trend,
        "channels": channels, "chan_cust": chan_cust,
        "moves": moves, "move_cust": move_cust,
        "move_untagged": move_untagged, "move_col": move_col,
        "canc_cust": canc_cust,
        "reasons": canc["reason"].value_counts(),
        "canc_total": len(canc),
        "ref_errors": int((df.astype(str) == "#REF!").any().sum()),
    }


def validate(xl: pd.ExcelFile, k: dict) -> list[str]:
    """Compare computed headline figures with Oct Summary cached values."""
    if k["range"]:
        return ["date-range run - no summary sheet covers this period; validation skipped"]
    if "Oct Summary" not in xl.sheet_names:
        return ["'Oct Summary' sheet not found - validation skipped"]
    ws = xl.book["Oct Summary"]
    if str(ws["B4"].value).strip() != k["month"]:
        return [f"Summary sheet is set to {ws['B4'].value}; validation skipped for {k['month']}"]
    checks = {
        "Uptick positions": (ws["B11"].value, k["up"]["n"]),
        "Uptick DRR": (ws["C11"].value, k["up"]["d"]),
        "Erosion positions": (ws["B12"].value, k["er"]["n"]),
        "Erosion DRR": (ws["C12"].value, k["er"]["d"]),
        "Offshore DRR": (ws["D13"].value, k["bill"]["shore"]["Offshore"]),
        "Onsite DRR": (ws["E13"].value, k["bill"]["shore"]["Onsite"]),
        "Nearshore DRR": (ws["F13"].value, k["bill"]["shore"]["Nearshore"]),
        "All position types": (ws["H88"].value, k["all_n"]),
    }
    errors = [f"{name}: sheet={a} computed={b}" for name, (a, b) in checks.items()
              if a is None or abs(float(a) - float(b)) > 0.5]
    if errors:
        raise ReportError("VALIDATION FAILED\n  " + "\n  ".join(errors))
    k["validated"] = True
    return [f"{len(checks)} headline figures match Oct Summary"]


# ---------------------------------------------------------------- formatting
def money(v: float) -> str:
    return f"${v:,.0f}"


def money_k(v: float) -> str:
    return f"${v / 1000:,.1f}K"


def pct(a: float, b: float, dp: int = 0) -> str:
    return f"{(a / b * 100 if b else 0):.{dp}f}%"


def esc(s) -> str:
    return html.escape(str(s))


TD = f"border:1px solid {GREY};padding:5px 8px;font-size:13px;font-family:{FONT};color:#1a1a1a;"
TDR = TD + "text-align:right;white-space:nowrap;"
TH = (f"border:1px solid {GREY};padding:5px 8px;font-size:12px;font-family:{FONT};"
      f"background:{NAVY};color:#ffffff;text-align:center;font-weight:bold;")
P = f"font-family:{FONT};font-size:14px;line-height:1.5;color:#1a1a1a;margin:0 0 12px 0;"


def h2(num: str, text: str) -> str:
    return (f'<h2 style="font-family:{FONT};font-size:18px;color:{NAVY};'
            f'border-bottom:2px solid {NAVY};margin:28px 0 12px 0;padding-bottom:4px;">'
            f'{num}. {esc(text)}</h2>')


def table(head_rows: list[str], body_rows: list[str]) -> str:
    return ('<table role="table" cellpadding="0" cellspacing="0" width="100%" '
            'style="border-collapse:collapse;width:100%;margin:0 0 8px 0;">'
            f'<thead>{"".join(head_rows)}</thead><tbody>{"".join(body_rows)}</tbody></table>')


def shore_head(first: str, last: str = "% of DRR") -> list[str]:
    r1 = (f'<tr><th scope="col" rowspan="2" style="{TH}text-align:left;">{esc(first)}</th>'
          + "".join(f'<th scope="colgroup" colspan="2" style="{TH}">{s}</th>' for s in SHORES)
          + f'<th scope="colgroup" colspan="2" style="{TH}">Total</th>'
          f'<th scope="col" rowspan="2" style="{TH}">{last}</th></tr>')
    r2 = "<tr>" + "".join(f'<th scope="col" style="{TH}font-weight:normal;">{x}</th>'
                          for x in ["Pos.", "DRR"] * 4) + "</tr>"
    return [r1, r2]


def shore_rows(t: pd.DataFrame, total_d: float, total_n: int, share_by: str = "d",
               zebra: bool = True) -> list[str]:
    rows = []
    for i, r in t.iterrows():
        bg = f"background:{LIGHT};" if zebra and i % 2 else ""
        cells = "".join(
            f'<td style="{TDR}{bg}">{int(r[f"{s}_n"]) or "–"}</td>'
            f'<td style="{TDR}{bg}">{money(r[f"{s}_d"]) if r[f"{s}_d"] else "–"}</td>'
            for s in SHORES)
        share = pct(r["d"], total_d, 1) if share_by == "d" else pct(r["n"], total_n, 1)
        rows.append(f'<tr><th scope="row" style="{TD}{bg}text-align:left;font-weight:normal;">'
                    f'{esc(r["name"])}</th>{cells}'
                    f'<td style="{TDR}{bg}font-weight:bold;">{int(r["n"])}</td>'
                    f'<td style="{TDR}{bg}font-weight:bold;">{money(r["d"])}</td>'
                    f'<td style="{TDR}{bg}">{share}</td></tr>')
    tot = t[[c for c in t.columns if c != "name"]].sum()
    bg = "background:#d9e1f2;font-weight:bold;"
    cells = "".join(f'<td style="{TDR}{bg}">{int(tot[f"{s}_n"])}</td>'
                    f'<td style="{TDR}{bg}">{money(tot[f"{s}_d"])}</td>' for s in SHORES)
    rows.append(f'<tr><th scope="row" style="{TD}{bg}text-align:left;">Grand Total</th>{cells}'
                f'<td style="{TDR}{bg}">{int(tot["n"])}</td><td style="{TDR}{bg}">{money(tot["d"])}</td>'
                f'<td style="{TDR}{bg}">100%</td></tr>')
    return rows


def bar(parts: list[tuple[str, float, str]], total: float) -> str:
    """Stacked horizontal bar built from table cells (no images, Outlook-safe)."""
    cells = "".join(
        f'<td width="{max(1, round(v / total * 100))}%" style="background:{c};height:14px;'
        f'font-size:1px;line-height:1px;" title="{esc(label)}">&nbsp;</td>'
        for label, v, c in parts if v > 0)
    return (f'<table role="presentation" cellpadding="0" cellspacing="0" width="100%" '
            f'style="border-collapse:collapse;width:100%;"><tr>{cells}</tr></table>')


def kpi_tile(label: str, value: str, sub: str) -> str:
    return (f'<td width="25%" valign="top" style="padding:4px;">'
            f'<table role="presentation" cellpadding="0" cellspacing="0" width="100%" '
            f'style="border-collapse:collapse;border:1px solid {GREY};border-top:4px solid {NAVY};">'
            f'<tr><td style="padding:10px 12px;font-family:{FONT};">'
            f'<div style="font-size:12px;color:{MUTED};text-transform:uppercase;letter-spacing:0.5px;">{esc(label)}</div>'
            f'<div style="font-size:24px;font-weight:bold;color:{NAVY};margin:4px 0;">{esc(value)}</div>'
            f'<div style="font-size:12px;color:{MUTED};">{sub}</div></td></tr></table></td>')


def top3_block(title: str, t: pd.DataFrame, base: float, col: str = "% of DRR") -> str:
    rows = "".join(
        f'<tr><td style="{TD}">{i + 1}. {esc(name)}</td><td style="{TDR}">{int(r.n)}</td>'
        f'<td style="{TDR}">{money(r.d)}</td><td style="{TDR}">{pct(r.d, base)}</td></tr>'
        for i, (name, r) in enumerate(t.iterrows()))
    head = (f'<tr><th scope="col" style="{TH}text-align:left;">{esc(title)}</th>'
            f'<th scope="col" style="{TH}">Pos.</th><th scope="col" style="{TH}">DRR</th>'
            f'<th scope="col" style="{TH}">{col}</th></tr>')
    return table([head], [rows])


def group_customers(title: str, groups: dict) -> str:
    """One row per group listing its top customers by positions."""
    rows = "".join(
        f'<tr><th scope="row" style="{TD}text-align:left;font-weight:normal;">{esc(g)}</th>'
        f'<td style="{TD}">{esc(", ".join(f"{c} ({int(r.n)})" for c, r in t.iterrows())) or "–"}</td></tr>'
        for g, t in groups.items())
    head = (f'<tr><th scope="col" style="{TH}text-align:left;width:35%;">{esc(title)}</th>'
            f'<th scope="col" style="{TH}text-align:left;">Top customers (positions)</th></tr>')
    return table([head], [rows])


def callout(text: str, color: str = NAVY) -> str:
    return (f'<table role="presentation" cellpadding="0" cellspacing="0" width="100%" '
            f'style="border-collapse:collapse;margin:0 0 12px 0;"><tr>'
            f'<td style="border-left:4px solid {color};background:{LIGHT};padding:8px 12px;'
            f'font-family:{FONT};font-size:13px;line-height:1.5;color:#1a1a1a;">{text}</td></tr></table>')


# ---------------------------------------------------------------- render
def render(k: dict) -> str:
    m, up, er, bill = k["month"], k["up"], k["er"], k["bill"]
    cust, prac = k["customers"], k["practices"]
    reconciled = (f" and reconciled against the {m} Summary sheet" if k.get("validated")
                  else "; they were not cross-checked against a summary sheet")
    cust_ranked = cust[~cust["name"].isin(PLACEHOLDER_CUSTOMERS)]
    top_c, top_p = cust_ranked.head(3), prac.head(3)
    avg = lambda d, n: d / n if n else 0
    sh, cnt = bill["shore"], bill["cnt"]
    on_avg, off_avg = avg(sh["Onsite"], cnt["Onsite"]), avg(sh["Offshore"], cnt["Offshore"])
    ext, inn = k["ffmt"].iloc[0], k["ffmt"].iloc[1]
    split = k["ffmt_split"]
    ratio = up["d"] / er["d"] if er["d"] else float("inf")
    tr = k["trend"]
    ch, mv, cc = k["channels"], k["moves"], k["canc_cust"]
    period, cur_lbl = k["period"], tr[2]["m"]
    full_month = calendar.month_name[MONTHS.index(m) + 1]
    title = f"{full_month}’ {k['year']} - Fulfilment Summary" + (f" ({period})" if k["range"] else "")
    scope_txt = (f'Action date <b>{k["range"][0]:%d %b %Y}</b> to <b>{k["range"][1]:%d %b %Y}</b>'
                 if k["range"] else f"Action Month <b>{m}</b>")

    # ---- insights (each derived from computed values)
    others_n, others_d = bill["n"] - int(top_c["n"].sum()), bill["d"] - top_c["d"].sum()
    who = lambda t, first=True: (lambda xs: ", ".join(xs[:-1]) + " and " + xs[-1] if len(xs) > 1 else "".join(xs))(
        [f'{esc(n)} ({int(r.n)}{" positions" if i == 0 else ""}, {money(r.d)})' for i, (n, r) in enumerate(t.iterrows())])
    insights = [
        f'<b>Overall:</b> {k["period"]} fulfilled {bill["n"]} billable positions (New billable {up["n"]} plus '
        f'Backfill billable {er["n"]}) worth {money(bill["d"])} DRR. That averages '
        f'{money(avg(bill["d"], bill["n"]))} per position across {len(cust_ranked)} customers.',
        '<b>By shore:</b> ' + " ".join(
            f'{s} has {cnt[s]}{" positions" if i == 0 else ""} and {money(sh[s])} ({pct(cnt[s], bill["n"])}'
            f'{" of positions" if i == 0 else ""}).' for i, s in enumerate([x for x in SHORES if cnt[x]])),
        '<b>Top 3 customers:</b> ' + " ".join(
            f'{esc(r["name"])} has {int(r["n"])}{" positions" if i == 0 else ""} and {money(r["d"])}.'
            for i, (_, r) in enumerate(top_c.iterrows())),
        f'<b>Concentration:</b> The top 3 customers deliver {pct(top_c["n"].sum(), bill["n"])} of positions and '
        f'{pct(top_c["d"].sum(), bill["d"])} of DRR. The other {max(len(cust_ranked) - 3, 0)} customers add '
        f'{others_n} positions and {money(others_d)}.',
        f'<b>New billable:</b> {up["n"]} positions and {money(up["d"])} DRR, which is {pct(up["d"], bill["d"])} '
        f'of DRR. The top customers are {who(k["top_up_cust"])}.',
        f'<b>Backfill billable (erosion covered):</b> {er["n"]} positions and {money(er["d"])} DRR, which is '
        f'{pct(er["d"], bill["d"])} of DRR. The top customers are {who(k["top_er_cust"])}.',
    ]

    li = "".join(f'<li style="margin:0 0 8px 0;">{s}</li>' for s in insights)

    # ---- section 1: holistic summary
    def s1_row(label, d, n, bold=False, bg=""):
        w = "font-weight:bold;" if bold else ""
        return (f'<tr><th scope="row" style="{TD}{bg}{w}text-align:left;">{label}</th>'
                f'<td style="{TDR}{bg}{w}">{n}</td><td style="{TDR}{bg}{w}">{money(d["d"])}</td>'
                + "".join(f'<td style="{TDR}{bg}{w}">{money(d["shore"][s])}</td>' for s in SHORES)
                + "</tr>")

    def share_row(label, part):
        return (f'<tr><th scope="row" style="{TD}text-align:left;font-style:italic;font-weight:normal;">{label}</th>'
                f'<td style="{TDR}">–</td><td style="{TDR}">{pct(part["d"], bill["d"])}</td>'
                + "".join(f'<td style="{TDR}">{pct(part["shore"][s], sh[s])}</td>' for s in SHORES)
                + "</tr>")

    s1_head = [f'<tr><th scope="col" style="{TH}text-align:left;">Metric</th>'
               f'<th scope="col" style="{TH}">Positions</th><th scope="col" style="{TH}">DRR</th>'
               + "".join(f'<th scope="col" style="{TH}">{s} DRR</th>' for s in SHORES) + "</tr>"]
    s1 = table(s1_head, [
        s1_row("🟢 New billable – Uptick", up, up["n"]),
        s1_row("🟠 Backfill billable – Erosion covered", er, er["n"]),
        s1_row("Total billable fulfilled", bill, bill["n"], True, "background:#d9e1f2;"),
        share_row("Uptick share of DRR", up),
        share_row("Erosion share of DRR", er),
    ])
    mix = bar([("Uptick", up["d"], GREEN), ("Erosion covered", er["d"], AMBER)], bill["d"])
    shore_mix = bar([(s, sh[s], c) for s, c in zip(SHORES, [NAVY, "#5b9bd5", "#a9c4e8"])], bill["d"])
    legend = lambda items: "".join(
        f'<span style="font-family:{FONT};font-size:12px;color:{MUTED};margin-right:14px;">'
        f'<span style="color:{c};">■</span> {esc(t)}</span>' for t, c in items)

    # ---- section 3: ffmt 2b
    f_rows = []
    for f, v in split.items():
        tot = v["up_d"] + v["er_d"]
        f_rows.append(f'<tr><th scope="row" style="{TD}text-align:left;font-weight:normal;">{esc(f)}</th>'
                      f'<td style="{TDR}">{v["up_n"]}</td><td style="{TDR}">{money(v["up_d"])}</td>'
                      f'<td style="{TDR}">{v["er_n"]}</td><td style="{TDR}">{money(v["er_d"])}</td>'
                      f'<td style="{TDR}">{pct(v["er_d"], tot, 1)}</td></tr>')
    f_rows.append(f'<tr><th scope="row" style="{TD}background:#d9e1f2;font-weight:bold;text-align:left;">Grand Total</th>'
                  f'<td style="{TDR}background:#d9e1f2;font-weight:bold;">{up["n"]}</td>'
                  f'<td style="{TDR}background:#d9e1f2;font-weight:bold;">{money(up["d"])}</td>'
                  f'<td style="{TDR}background:#d9e1f2;font-weight:bold;">{er["n"]}</td>'
                  f'<td style="{TDR}background:#d9e1f2;font-weight:bold;">{money(er["d"])}</td>'
                  f'<td style="{TDR}background:#d9e1f2;font-weight:bold;">{pct(er["d"], bill["d"], 1)}</td></tr>')
    f_head = [f'<tr><th scope="col" style="{TH}text-align:left;">Type of fulfillment</th>'
              f'<th scope="col" style="{TH}">Uptick pos.</th><th scope="col" style="{TH}">Uptick DRR</th>'
              f'<th scope="col" style="{TH}">Erosion pos.</th><th scope="col" style="{TH}">Erosion DRR</th>'
              f'<th scope="col" style="{TH}">Erosion % of DRR</th></tr>']

    # ---- section 6: cancellation trend
    max_n = max(t["n"] for t in tr) or 1
    t_rows = "".join(
        f'<tr><th scope="row" style="{TD}text-align:left;font-weight:normal;">{t["m"]}</th>'
        f'<td style="{TDR}">{t["up"]}</td><td style="{TDR}">{t["er"]}</td>'
        f'<td style="{TDR}font-weight:bold;">{t["n"]}</td><td style="{TDR}">{money(t["d"])}</td>'
        f'<td style="{TD}width:35%;">{bar([("", t["n"], RED), ("", max_n - t["n"], "#f2f2f2")], max_n)}</td></tr>'
        for t in tr)
    t_head = [f'<tr><th scope="col" style="{TH}text-align:left;">Month</th>'
              f'<th scope="col" style="{TH}">New billable</th><th scope="col" style="{TH}">Backfill</th>'
              f'<th scope="col" style="{TH}">Total</th><th scope="col" style="{TH}">DRR cancelled</th>'
              f'<th scope="col" style="{TH}">Volume</th></tr>']
    cc_head = [f'<tr><th scope="col" style="{TH}text-align:left;">Customer</th>'
               + "".join(f'<th scope="col" style="{TH}">{t["m"]}</th>' for t in tr)
               + f'<th scope="col" style="{TH}">{period} DRR cancelled</th>'
               f'<th scope="col" style="{TH}text-align:left;">Main reason ({period})</th></tr>']
    cc_rows = "".join(
        f'<tr><th scope="row" style="{TD}text-align:left;font-weight:normal;">{esc(r["name"])}</th>'
        + "".join(f'<td style="{TDR}{"font-weight:bold;" if i == 2 else ""}">{v or "–"}</td>'
                  for i, v in enumerate(r["by_month"]))
        + f'<td style="{TDR}">{money(r["d"])}</td><td style="{TD}">{esc(r["reason"])}</td></tr>'
        for r in cc)
    cc_callout = (callout(f'<b>{esc(cc[0]["name"])}</b> accounts for {cc[0]["n"]} of {tr[2]["n"]} billable '
                          f'cancellations in {period} ({pct(cc[0]["n"], tr[2]["n"])}), across {len(cc)} customers.', RED)
                  if cc else "")
    reasons = k["reasons"]
    reason_txt = "; ".join(f"{esc(r)} {n} ({pct(n, k['canc_total'])})" for r, n in reasons.head(4).items())

    # ---- data-quality notes
    dq = []
    if len(k["untagged"]):
        u = k["untagged"]
        dq.append(f'{len(u)} billable position ({esc(", ".join(u[C_CUST].astype(str)))}, '
                  f'{money(u[C_DRR].sum())}) has no fulfillment type tagged. TA/RMG to update the FFMT type.')
    if len(k["move_untagged"]):
        u = k["move_untagged"]
        dq.append(f'{len(u)} Internal position(s) ({esc(", ".join(u[C_CUST].astype(str)))}, '
                  f'{money(u[C_DRR].sum())}) have no internal movement type ({esc(k["move_col"])}). RMG to update.')
    dq.append('"Strategic" is the customer label for Practice Strategic demand and is excluded from customer rankings.')
    if k["ref_errors"]:
        dq.append(f'{k["ref_errors"]} column(s) in the source register contain #REF! errors '
                  f'(not used in this report).')
    dq_li = "".join(f'<li style="margin:0 0 4px 0;">{s}</li>' for s in dq)

    ptypes = k["ptypes"]
    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="color-scheme" content="light only"><title>{esc(title)}</title></head>
<body style="margin:0;padding:0;background:#f4f6f9;">
<table role="presentation" cellpadding="0" cellspacing="0" width="100%" style="border-collapse:collapse;background:#f4f6f9;">
<tr><td align="center" style="padding:16px 8px;">
<table role="presentation" cellpadding="0" cellspacing="0" width="760" style="border-collapse:collapse;width:100%;max-width:760px;background:#ffffff;">
<tr><td style="background:{NAVY};padding:18px 24px;font-family:{FONT};color:#ffffff;">
<div style="font-size:22px;font-weight:bold;">{esc(title)}</div>
<div style="font-size:13px;opacity:0.9;">Customer · Shore · Fulfillment Type · Position Type &nbsp;|&nbsp; Generated {date.today():%d %b %Y}</div>
</td></tr>
<tr><td style="padding:20px 24px;">

<p style="{P}">Hi {esc(k["greeting"])},</p>
<p style="{P}">Below is the fulfillment summary for <b>{period}</b>. It covers all positions with Demand Status <b>Fulfilled</b> and {scope_txt}.</p>
<p style="{P}font-size:13px;color:{MUTED};"><i><b>Uptick</b> = New billable fulfilled. <b>Erosion covered</b> = Backfill billable fulfilled. <b>DRR</b> = daily revenue rate ($) per position.</i></p>

<table role="presentation" cellpadding="0" cellspacing="0" width="100%" style="border-collapse:collapse;margin:8px 0 4px 0;"><tr>
{kpi_tile("Billable DRR", money_k(bill["d"]), f'{bill["n"]} positions')}
{kpi_tile("Uptick DRR", money_k(up["d"]), f'{pct(up["d"], bill["d"])} of DRR · {up["n"]} pos.')}
{kpi_tile("Erosion covered", money_k(er["d"]), f'{pct(er["d"], bill["d"])} of DRR · {er["n"]} pos.')}
{kpi_tile("Avg DRR / position", money(avg(bill["d"], bill["n"])), f'{k["all_n"]} fulfilled, all types')}
</tr></table>

{h2("1", "Key insights")}
<ul style="font-family:{FONT};font-size:14px;line-height:1.5;color:#1a1a1a;margin:0 0 8px 0;padding-left:20px;">{li}</ul>

{h2("2", "Holistic DRR summary – Uptick vs Erosion covered")}
{s1}
<p style="{P}font-size:12px;color:{MUTED};margin:12px 0 4px 0;">DRR mix: Uptick vs Erosion covered</p>
{mix}
<div style="margin:4px 0 10px 0;">{legend([(f"Uptick {pct(up['d'], bill['d'])}", GREEN), (f"Erosion covered {pct(er['d'], bill['d'])}", AMBER)])}</div>
<p style="{P}font-size:12px;color:{MUTED};margin:4px 0 4px 0;">DRR mix by shore</p>
{shore_mix}
<div style="margin:4px 0 10px 0;">{legend([(f"{s} {pct(sh[s], bill['d'])}", c) for s, c in zip(SHORES, [NAVY, "#5b9bd5", "#a9c4e8"])])}</div>

{h2("3", "Fulfillment by customer & shore")}
{callout(f'Top 3 customers ({esc(", ".join(top_c["name"]))}) hold <b>{pct(top_c["n"].sum(), bill["n"])}</b> of positions and <b>{pct(top_c["d"].sum(), bill["d"])}</b> of DRR across {len(cust_ranked)} customers.')}
{table(shore_head("Customer"), shore_rows(cust, bill["d"], bill["n"]))}
<table role="presentation" cellpadding="0" cellspacing="0" width="100%" style="border-collapse:collapse;margin-top:8px;"><tr>
<td width="50%" valign="top" style="padding-right:6px;">{top3_block("Top Uptick customers", k["top_up_cust"], up["d"])}</td>
<td width="50%" valign="top" style="padding-left:6px;">{top3_block("Top Erosion customers", k["top_er_cust"], er["d"])}</td>
</tr></table>

{h2("4", "Fulfillment by practice & shore")}
{callout(f'Top 3 practices ({esc(", ".join(top_p["name"]))}) hold <b>{pct(top_p["n"].sum(), bill["n"])}</b> of positions and <b>{pct(top_p["d"].sum(), bill["d"])}</b> of DRR.')}
{table(shore_head("Practice"), shore_rows(prac, bill["d"], bill["n"]))}
<table role="presentation" cellpadding="0" cellspacing="0" width="100%" style="border-collapse:collapse;margin-top:8px;"><tr>
<td width="50%" valign="top" style="padding-right:6px;">{top3_block("Top Uptick practices", k["top_up_prac"], up["d"])}</td>
<td width="50%" valign="top" style="padding-left:6px;">{top3_block("Top Erosion practices", k["top_er_prac"], er["d"])}</td>
</tr></table>

{h2("5", "Type of fulfillment – External vs Internal")}
{callout(f'External: <b>{int(ext["n"])}</b> positions / {money(ext["d"])} ({pct(ext["n"], bill["n"])}) &nbsp;·&nbsp; Internal: <b>{int(inn["n"])}</b> positions / {money(inn["d"])} ({pct(inn["n"], bill["n"])}). Top External customers: {esc(", ".join(k["top_ext_cust"].index))}. Top Internal customers: {esc(", ".join(k["top_int_cust"].index))}.')}
{table(shore_head("Type of fulfillment", "% of positions"), shore_rows(k["ffmt"], bill["d"], bill["n"], "n", zebra=False))}
<p style="{P}font-size:12px;color:{MUTED};margin:12px 0 4px 0;">Uptick vs Erosion covered by fulfillment type</p>
{table(f_head, f_rows)}
<p style="{P}font-size:12px;color:{MUTED};margin:12px 0 4px 0;">External fulfillment by channel</p>
{table(shore_head("Channel", "% of External"), shore_rows(ch, bill["d"], int(ext["n"]), "n", zebra=False))}
{group_customers("Channel", k["chan_cust"])}
<p style="{P}font-size:12px;color:{MUTED};margin:12px 0 4px 0;">Internal fulfillment by movement type</p>
{(table(shore_head("Movement type", "% of Internal"), shore_rows(mv, bill["d"], int(inn["n"]), "n", zebra=False))
  + group_customers("Movement type", k["move_cust"])) if mv is not None else
 f'<p style="{P}font-size:13px;">Not available yet: the register has no “{esc(k["move_col"])}” column. RMG to tag internal movement types for this period.</p>'}

{h2("6", "All position types fulfilled")}
{callout(f'<b>{k["all_n"]}</b> positions fulfilled across all types. Practice Strategic and Unbilled positions carry $0 DRR, so their share is shown by positions.')}
{table(shore_head("Position type", "% of positions"), shore_rows(ptypes, bill["d"], k["all_n"], "n", zebra=False))}

{h2("7", f"Cancellation trend – {tr[0]['m']} to {cur_lbl} (billable demand)")}
{table(t_head, [t_rows])}
<p style="{P}font-size:12px;color:{MUTED};margin:12px 0 4px 0;">Cancellations by customer (customers with {period} cancellations)</p>
{cc_callout}
{table(cc_head, [cc_rows]) if cc else ""}
<p style="{P}font-size:13px;margin-top:8px;"><b>Top reasons ({k["canc_total"]} cancellations):</b> {reason_txt}.</p>

<h3 style="font-family:{FONT};font-size:14px;color:{NAVY};margin:24px 0 6px 0;">Data quality notes</h3>
<ul style="font-family:{FONT};font-size:12px;line-height:1.5;color:{MUTED};margin:0;padding-left:20px;">{dq_li}</ul>

<p style="{P}margin-top:24px;">Regards,</p>
</td></tr>
<tr><td style="background:{LIGHT};padding:10px 24px;font-family:{FONT};font-size:11px;color:{MUTED};">
Source: Demand &amp; Fulfillment register ({esc(k["sheet"])}). Figures are generated automatically{reconciled}.
</td></tr>
</table></td></tr></table></body></html>"""


def build_report(source, sheet: str = "Sheet1", month: str | None = None,
                 start: date | None = None, end: date | None = None,
                 greeting: str = "all") -> tuple[str, list[str]]:
    """Return (email_html, notes). `source` is a path or the bytes of an .xlsx."""
    if bool(start) != bool(end):
        raise ReportError("Give both a from-date and a to-date.")
    if start and start > end:
        raise ReportError("The from-date is after the to-date.")
    m = MONTHS[start.month - 1] if start else (month or "Oct")
    if start and month and month != m:
        raise ReportError(f"Month {month} conflicts with the date range starting {start}.")
    if start and start.month != end.month:
        raise ReportError("The date range must stay inside one month.")

    xl = open_book(source)
    df = load(xl, sheet)
    k = compute(df, m, start, end)
    k["greeting"], k["sheet"] = greeting or "all", sheet
    if k["bill"]["n"] == 0:
        raise ReportError(f"No fulfilled billable positions for {k['period']}; email not generated.")
    notes = [("OK: " if k.get("validated") else "Note: ") + msg for msg in validate(xl, k)]
    # British spelling in reader-facing text; data values keep the register spelling
    out = render(k).replace("Fulfillment", "Fulfilment").replace("fulfillment", "fulfilment")
    return out, notes


def run_json(source, sheet, month, start, end, greeting) -> str:
    """Browser entry point: never raises, always returns a JSON string."""
    try:
        if hasattr(source, "to_py"):      # JS Uint8Array handed over by Pyodide
            source = source.to_py()
        html_out, notes = build_report(
            bytes(source), sheet, month or None,
            date.fromisoformat(start) if start else None,
            date.fromisoformat(end) if end else None, greeting)
        return json.dumps({"ok": True, "html": html_out, "notes": notes})
    except ReportError as e:
        return json.dumps({"ok": False, "error": str(e)})
    except Exception as e:  # unexpected - still show something useful
        return json.dumps({"ok": False, "error": f"Unexpected error: {type(e).__name__}: {e}"})


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet", default="Sheet1", help="register sheet (default Sheet1)")
    ap.add_argument("--month", choices=MONTHS, help="whole-month run (default Oct)")
    ap.add_argument("--from", dest="start", type=date.fromisoformat, help="YYYY-MM-DD, inclusive")
    ap.add_argument("--to", dest="end", type=date.fromisoformat, help="YYYY-MM-DD, inclusive")
    ap.add_argument("--greeting", default="all", help='name after "Hi" (default: all)')
    ap.add_argument("--out", default="fulfillment_email.html")
    a = ap.parse_args()
    try:
        out, notes = build_report(a.input, a.sheet, a.month, a.start, a.end, a.greeting)
    except ReportError as e:
        sys.exit(str(e))
    for n in notes:
        print(n)
    with open(a.out, "w", encoding="utf-8") as fh:
        fh.write(out)
    print(f"✓ Wrote {a.out}")


if __name__ == "__main__":
    main()
