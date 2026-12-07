"""Shop Drawing Tracker - planned vs actual submissions with a weekly S-curve.

Usage
-----
    python tracker.py PLAN.xlsx ACONEX_EXPORT.xlsx
    python tracker.py PLAN.xlsx ACONEX_EXPORT.xlsx --as-of 2026-11-30 --out tracker.xlsx

* PLAN: the submission / recovery plan (same format as plan_compare).
* ACONEX_EXPORT: the document register export (same format as aconex_donuts).
  The FIRST revision date of each drawing is its actual submission date, and the
  LATEST revision gives its current status.

Output: an Excel workbook whose weekly table, dashboard and system summary are
live formulas on the Register sheet, so you can correct a date and everything
updates.
"""
from __future__ import annotations

import argparse
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
import yaml
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "aconex_donuts"))
sys.path.insert(0, str(HERE.parent / "plan_compare"))

from compare import read_plan  # noqa: E402  (plan_compare)
from parsers import classify_status, drop_zip_duplicates, read_export  # noqa: E402  (aconex_donuts)

WEEKDAYS = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"]


# --------------------------------------------------------------------------
# Data
# --------------------------------------------------------------------------
def _load_yaml(p: Path) -> dict:
    with open(p, encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def actuals_from_aconex(path, acfg: dict) -> pd.DataFrame:
    """One row per drawing: first submission date + latest status code."""
    df = drop_zip_duplicates(read_export(path, acfg))
    df["doc_no"] = df["doc_no"].str.replace(r"\s+", "", regex=True).str.upper()
    df["_dt"] = pd.to_datetime(df["date"], errors="coerce", dayfirst=True)
    df["_rk"] = df["revision"].str.extract(r"(\d+)(?!.*\d)", expand=False).fillna(-1).astype(int)
    df = df.sort_values(["doc_no", "_rk", "_dt"])
    first = df.groupby("doc_no")["_dt"].min().rename("actual_date")
    last = df.groupby("doc_no").tail(1).set_index("doc_no")
    out = pd.DataFrame({"actual_date": first,
                        "revision": last["revision"],
                        "status": last["status"]})
    out["status_code"] = out["status"].map(lambda s: classify_status(s, acfg["statuses"]))
    return out.reset_index()


def week_start(d: date, start_day: str) -> date:
    offset = (d.weekday() - WEEKDAYS.index(start_day.lower())) % 7
    return d - timedelta(days=offset)


# --------------------------------------------------------------------------
# Excel helpers
# --------------------------------------------------------------------------
NAVY = "1A237E"
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
HEAD_FONT = Font(bold=True, color="FFFFFF")
THIN = Border(*(Side(style="thin", color="BDBDBD"),) * 4)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
DATE_FMT = "DD-MMM-YY"


def _headers(ws, row, headers, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row, j, h)
        c.fill, c.font, c.border, c.alignment = HEAD_FILL, HEAD_FONT, THIN, CENTER
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w


def _cell(ws, r, c, v, fmt=None, bold=False):
    cell = ws.cell(r, c, v)
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = Font(bold=True)
    return cell


# --------------------------------------------------------------------------
# Workbook
# --------------------------------------------------------------------------
def build_workbook(reg: pd.DataFrame, weeks: list[date], as_of: date, cfg: dict,
                   status_labels: dict, out: Path):
    wb = Workbook()
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    g = cfg["groups"]
    n = len(reg)
    last = n + 1  # last data row on Register

    # ---------------- Register ----------------
    rs = wb.active
    rs.title = "Register"
    _headers(rs, 1, ["Drawing No", "Title", "System", "Planned date", "Planned week",
                     "Actual submission", "Actual week", "Rev", "Status code", "Status",
                     "Submitted?", "Overdue?"],
             [22, 46, 20, 12, 11, 12, 11, 6, 8, 26, 10, 10])
    for i, r in enumerate(reg.itertuples(), 2):
        _cell(rs, i, 1, r.doc_no)
        _cell(rs, i, 2, r.title)
        _cell(rs, i, 3, r.system)
        _cell(rs, i, 4, r.planned_date.date() if pd.notna(r.planned_date) else None, DATE_FMT)
        _cell(rs, i, 5, f'=IF(D{i}="","",D{i}-WEEKDAY(D{i},{_wd_type(cfg)})+1)', DATE_FMT)
        _cell(rs, i, 6, r.actual_date.date() if pd.notna(r.actual_date) else None, DATE_FMT)
        _cell(rs, i, 7, f'=IF(F{i}="","",F{i}-WEEKDAY(F{i},{_wd_type(cfg)})+1)', DATE_FMT)
        _cell(rs, i, 8, r.revision if isinstance(r.revision, str) else "")
        _cell(rs, i, 9, r.status_code if isinstance(r.status_code, str) else "")
        _cell(rs, i, 10, f'=IF(I{i}="","Not submitted",IFERROR(VLOOKUP(I{i},Lists!$A:$B,2,FALSE),I{i}))')
        _cell(rs, i, 11, f'=IF(F{i}="","No","Yes")')
        _cell(rs, i, 12, f'=IF(AND(D{i}<>"",D{i}<Dashboard!$C$3,F{i}=""),"Yes","No")')
    rs.freeze_panes = "B2"
    rs.auto_filter.ref = f"A1:L{last}"

    R = lambda col: f"Register!${col}$2:${col}${last}"  # noqa: E731

    # ---------------- Lists (status labels + groups) ----------------
    ls = wb.create_sheet("Lists")
    _headers(ls, 1, ["Code", "Label", "Group"], [8, 28, 14])
    group_of = {c: grp for grp, codes in g.items() for c in codes}
    for i, (code, label) in enumerate(status_labels.items(), 2):
        _cell(ls, i, 1, code)
        _cell(ls, i, 2, label)
        _cell(ls, i, 3, group_of.get(code, "other"))

    def count_codes(codes, extra=""):
        parts = [f'COUNTIFS({R("I")},"{c}"{extra})' for c in codes]
        return "+".join(parts) if parts else "0"

    # ---------------- Weekly ----------------
    ws = wb.create_sheet("Weekly")
    _headers(ws, 1, ["Week", "From", "To", "Planned", "Actual", "Cum. planned", "Cum. actual",
                     "Cum. planned %", "Cum. actual %", "Variance (cum.)"],
             [8, 12, 12, 10, 10, 13, 12, 14, 13, 14])
    for k, wk in enumerate(weeks, 2):
        _cell(ws, k, 1, f"W{k - 1:02d}")
        _cell(ws, k, 2, wk, DATE_FMT)
        _cell(ws, k, 3, f"=B{k}+6", DATE_FMT)
        _cell(ws, k, 4, f'=COUNTIFS({R("D")},">="&B{k},{R("D")},"<="&C{k})')
        _cell(ws, k, 5, f'=IF(B{k}>Dashboard!$C$3,NA(),COUNTIFS({R("F")},">="&B{k},{R("F")},"<="&C{k}))')
        _cell(ws, k, 6, f"=SUM($D$2:D{k})")
        _cell(ws, k, 7, f'=IF(B{k}>Dashboard!$C$3,NA(),SUM($E$2:E{k}))')
        _cell(ws, k, 8, f"=F{k}/Dashboard!$C$5", "0%")
        _cell(ws, k, 9, f'=IF(ISNA(G{k}),NA(),G{k}/Dashboard!$C$5)', "0%")
        _cell(ws, k, 10, f'=IF(ISNA(G{k}),NA(),G{k}-F{k})')
    nw = len(weeks) + 1
    ws.freeze_panes = "B2"

    # ---------------- By System ----------------
    ss = wb.create_sheet("By System")
    heads = ["System", "Total", "Submitted", "Approved", "Under review", "Revise (C)",
             "Rejected (D)", "Not submitted", "Overdue", "% submitted", "% approved"]
    _headers(ss, 1, heads, [24, 8, 11, 10, 12, 11, 12, 13, 9, 12, 11])
    systems = sorted(reg["system"].unique())
    for i, s in enumerate(systems + ["TOTAL"], 2):
        bold = s == "TOTAL"
        _cell(ss, i, 1, s, bold=bold)
        if bold:
            for j in range(2, 10):
                col = get_column_letter(j)
                _cell(ss, i, j, f"=SUM({col}2:{col}{i - 1})", bold=True)
        else:
            sysf = f',{R("C")},A{i}'
            _cell(ss, i, 2, f'=COUNTIFS({R("C")},A{i})')
            _cell(ss, i, 3, f'=COUNTIFS({R("C")},A{i},{R("K")},"Yes")')
            _cell(ss, i, 4, "=" + count_codes(g["approved"], sysf))
            _cell(ss, i, 5, "=" + count_codes(g["under_review"], sysf))
            _cell(ss, i, 6, "=" + count_codes(g["revise"], sysf))
            _cell(ss, i, 7, "=" + count_codes(g["rejected"], sysf))
            _cell(ss, i, 8, f"=B{i}-C{i}")
            _cell(ss, i, 9, f'=COUNTIFS({R("C")},A{i},{R("L")},"Yes")')
        _cell(ss, i, 10, f"=IF(B{i}=0,0,C{i}/B{i})", "0%", bold)
        _cell(ss, i, 11, f"=IF(B{i}=0,0,D{i}/B{i})", "0%", bold)
    tot_row = len(systems) + 2
    ss.freeze_panes = "B2"

    # ---------------- Overdue (static list, as of the run) ----------------
    od = wb.create_sheet("Overdue")
    od_rows = reg[reg["planned_date"].notna() & (reg["planned_date"].dt.date < as_of) & reg["actual_date"].isna()]
    od_rows = od_rows.sort_values("planned_date")
    _headers(od, 1, ["Drawing No", "Title", "System", "Planned date", "Days late"], [22, 46, 20, 12, 10])
    for i, r in enumerate(od_rows.itertuples(), 2):
        _cell(od, i, 1, r.doc_no)
        _cell(od, i, 2, r.title)
        _cell(od, i, 3, r.system)
        _cell(od, i, 4, r.planned_date.date(), DATE_FMT)
        _cell(od, i, 5, (as_of - r.planned_date.date()).days)
    od.cell(len(od_rows) + 3, 1, f"List as of {as_of:%d-%b-%Y}. Re-run the tool to refresh.").font = \
        Font(italic=True, color="757575")
    od.freeze_panes = "A2"

    # ---------------- Dashboard ----------------
    db = wb.create_sheet("Dashboard", 0)
    db.column_dimensions["A"].width = 2
    db.column_dimensions["B"].width = 30
    db.column_dimensions["C"].width = 14
    db["B1"] = f"{cfg.get('project_name', '')} - Shop Drawing Tracker"
    db["B1"].font = Font(bold=True, size=16, color=NAVY)
    kpis = [
        ("As of (edit me)", as_of, DATE_FMT),
        ("Current week starts", f"=C3-WEEKDAY(C3,{_wd_type(cfg)})+1", DATE_FMT),
        ("Drawings in plan", f"=COUNTA({R('A')})", None),
        ("Planned to date", f'=COUNTIFS({R("D")},"<"&C3)', None),
        ("Submitted", f'=COUNTIFS({R("K")},"Yes")', None),
        ("Approved (A/B)", "=" + count_codes(g["approved"]), None),
        ("Under review", "=" + count_codes(g["under_review"]), None),
        ("Revise & resubmit (C)", "=" + count_codes(g["revise"]), None),
        ("Rejected (D)", "=" + count_codes(g["rejected"]), None),
        ("Not submitted", "=C5-C7", None),
        ("Overdue (planned, not submitted)", f'=COUNTIFS({R("L")},"Yes")', None),
        ("% planned to date", "=C6/C5", "0%"),
        ("% submitted", "=C7/C5", "0%"),
        ("% approved", "=C8/C5", "0%"),
        ("Schedule variance (drawings)", "=C7-C6", None),
    ]
    for i, (label, val, fmt) in enumerate(kpis, 3):
        _cell(db, i, 2, label, bold=True)
        c = _cell(db, i, 3, val, fmt)
        c.alignment = Alignment(horizontal="center")
    db["C3"].fill = PatternFill("solid", fgColor="FFF9C4")
    db["C13"].fill = PatternFill("solid", fgColor="FFCDD2")

    # S-curve: weekly bars (planned vs actual) + cumulative lines on a 2nd axis
    bars = BarChart()
    bars.add_data(Reference(ws, min_col=4, max_col=5, min_row=1, max_row=nw), titles_from_data=True)
    bars.set_categories(Reference(ws, min_col=1, min_row=2, max_row=nw))
    bars.y_axis.title = "Drawings per week"
    bars.y_axis.majorGridlines = None
    bars.series[0].graphicalProperties.solidFill = "9FA8DA"
    bars.series[1].graphicalProperties.solidFill = "FFB74D"

    line = LineChart()
    line.add_data(Reference(ws, min_col=8, max_col=9, min_row=1, max_row=nw), titles_from_data=True)
    line.y_axis.axId = 200
    line.y_axis.title = "Cumulative %"
    line.y_axis.number_format = "0%"
    line.y_axis.scaling.min, line.y_axis.scaling.max = 0, 1
    line.y_axis.crosses = "max"
    line.series[0].graphicalProperties.line.solidFill = NAVY
    line.series[0].graphicalProperties.line.width = 28000
    line.series[1].graphicalProperties.line.solidFill = "E65100"
    line.series[1].graphicalProperties.line.width = 28000
    for s_ in line.series:
        s_.smooth = False
    for ax in (bars.x_axis, bars.y_axis, line.y_axis):
        ax.delete = False
    bars += line
    bars.title = "Planned vs actual - weekly and cumulative (S-curve)"
    bars.legend.position = "b"
    bars.height, bars.width = 10, 22
    db.add_chart(bars, "E2")

    st = BarChart()
    st.type, st.grouping, st.overlap = "bar", "stacked", 100
    st.title = "Status by system"
    for col in (4, 5, 6, 7, 8):
        st.add_data(Reference(ss, min_col=col, min_row=1, max_row=tot_row - 1), titles_from_data=True)
    st.set_categories(Reference(ss, min_col=1, min_row=2, max_row=tot_row - 1))
    for s, colr in zip(st.series, ["2E7D32", "FBC02D", "EF6C00", "C62828", "BDBDBD"]):
        s.graphicalProperties.solidFill = colr
    st.x_axis.delete = st.y_axis.delete = False
    st.legend.position = "b"
    st.height, st.width = 10, 22
    db.add_chart(st, "E23")

    db.cell(19, 2, "Yellow cell is the cut-off date. Change it and every sheet updates.").font = \
        Font(italic=True, color="757575")
    wb.save(out)


def _wd_type(cfg) -> int:
    """Excel WEEKDAY return_type so the week start day returns 1."""
    return {"monday": 2, "tuesday": 12, "wednesday": 13, "thursday": 14,
            "friday": 15, "saturday": 16, "sunday": 1}[cfg.get("week_start", "monday").lower()]


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
def main(argv=None):
    ap = argparse.ArgumentParser(description="Shop drawing tracker: planned vs actual with S-curve.")
    ap.add_argument("plan", help="Submission / recovery plan (.xlsx / .csv)")
    ap.add_argument("aconex", help="Aconex register export (.xlsx / .csv)")
    ap.add_argument("--config", default=HERE / "config.yaml")
    ap.add_argument("--as-of", help="Cut-off date YYYY-MM-DD (default: today)")
    ap.add_argument("--out", default="sd_tracker.xlsx")
    args = ap.parse_args(argv)

    cfg = _load_yaml(Path(args.config))
    base = Path(args.config).resolve().parent
    pcfg = _load_yaml(base / cfg["plan_config"])
    acfg = _load_yaml(base / cfg["aconex_config"])
    as_of = datetime.strptime(args.as_of, "%Y-%m-%d").date() if args.as_of else date.today()

    plan = read_plan(args.plan, pcfg)
    act = actuals_from_aconex(args.aconex, acfg)
    reg = plan.merge(act, on="doc_no", how="left")
    reg.loc[reg["actual_date"].dt.date > as_of, ["actual_date", "status_code", "revision"]] = None

    dates = pd.concat([reg["planned_date"], reg["actual_date"]]).dropna()
    first = week_start(dates.min().date(), cfg.get("week_start", "monday"))
    last = max(dates.max().date(), as_of)
    weeks = []
    while first <= last:
        weeks.append(first)
        first += timedelta(days=7)

    labels = {s["code"]: s["label"] for s in acfg["statuses"]}
    build_workbook(reg, weeks, as_of, cfg, labels, Path(args.out))

    not_in_plan = len(set(act["doc_no"]) - set(plan["doc_no"]))
    sub = reg["actual_date"].notna().sum()
    overdue = (reg["planned_date"].dt.date < as_of) & reg["actual_date"].isna()
    print(f"As of {as_of:%d-%b-%Y}: {len(reg)} drawings in plan, {sub} submitted, "
          f"{int(overdue.sum())} overdue, {len(weeks)} weeks")
    if not_in_plan:
        print(f"Note: {not_in_plan} drawing(s) in the Aconex export are not in the plan (not tracked).")
    print(f"Saved: {args.out}")


if __name__ == "__main__":
    main()
