"""Plan Compare - compare two submission / recovery plans drawing by drawing.

Usage
-----
    python compare.py OLD_PLAN.xlsx NEW_PLAN.xlsx
    python compare.py OLD.xlsx NEW.xlsx --out comparison.xlsx
    python compare.py OLD.xlsx NEW.xlsx --register register.csv   # explain removals

Every drawing gets one change category:

    Same date | Moved later | Moved earlier | Date added | Date removed |
    Removed from plan | New in plan

With --register (the cleaned register CSV from aconex_donuts), drawings that
left the plan get a reason such as "Now approved" or "Rejected - should be
re-planned".
"""
from __future__ import annotations

import argparse
import re
from pathlib import Path

import pandas as pd
import yaml
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent

CATEGORIES = [
    ("Same date",         "E8F5E9"),
    ("Moved earlier",     "C8E6C9"),
    ("Moved later",       "FFCDD2"),
    ("Date added",        "E3F2FD"),
    ("Date removed",      "FFE0B2"),
    ("New in plan",       "BBDEFB"),
    ("Removed from plan", "E0E0E0"),
]
FILL = {c: PatternFill("solid", fgColor=f) for c, f in CATEGORIES}


# --------------------------------------------------------------------------
# Reading
# --------------------------------------------------------------------------
def _norm_doc(s: str) -> str:
    return re.sub(r"\s+", "", str(s)).upper()


def read_plan(path: str | Path, cfg: dict) -> pd.DataFrame:
    path = Path(path)
    raw = pd.read_csv(path, header=None, dtype=object) if path.suffix.lower() == ".csv" \
        else pd.read_excel(path, header=None, dtype=object)

    cols = cfg["columns"]
    wanted = {a.lower() for a in cols["doc_no"]}
    hdr = next((i for i in range(min(30, len(raw)))
                if {str(v).strip().lower() for v in raw.iloc[i]} & wanted), None)
    if hdr is None:
        raise ValueError(f"{path.name}: no header row with any of {cols['doc_no']}")
    raw.columns = [str(c).strip() for c in raw.iloc[hdr]]
    df = raw.iloc[hdr + 1:]

    out = pd.DataFrame(index=df.index)
    for key, aliases in cols.items():
        m = next((a for a in aliases if a in df.columns), None)
        if m is None and key in ("doc_no", "planned_date"):
            raise ValueError(f"{path.name}: required column '{key}' not found. Tried: {aliases}")
        out[key] = df[m] if m else None

    out = out[out["doc_no"].notna() & (out["doc_no"].astype(str).str.strip() != "")]
    out["doc_no"] = out["doc_no"].map(_norm_doc)
    out["title"] = out["title"].fillna("").astype(str).str.strip()
    out["planned_date"] = pd.to_datetime(out["planned_date"], errors="coerce", dayfirst=True)

    if out["system"].isna().all():
        out["system"] = out["title"].map(lambda t: _system_from_title(t, cfg["systems"]))
    out["system"] = out["system"].fillna("Unassigned").astype(str).str.strip()

    dups = out["doc_no"].duplicated(keep="last").sum()
    if dups:
        print(f"Note: {path.name} lists {dups} drawing(s) more than once - the last row is used.")
    return out.drop_duplicates("doc_no", keep="last").reset_index(drop=True)


def _system_from_title(title: str, systems: list[dict]) -> str:
    t = title.lower()
    for s in systems:
        if any(k in t for k in s["keywords"]):
            return s["system"]
    return "Unassigned"


# --------------------------------------------------------------------------
# Comparison
# --------------------------------------------------------------------------
def compare(old: pd.DataFrame, new: pd.DataFrame, cfg: dict,
            register: pd.DataFrame | None = None) -> pd.DataFrame:
    tol = int(cfg.get("tolerance_days", 0))
    m = old.merge(new, on="doc_no", how="outer", suffixes=("_old", "_new"), indicator=True)

    m["title"] = m["title_new"].fillna("").where(m["title_new"].fillna("") != "", m["title_old"])
    m["system"] = m["system_new"].fillna(m["system_old"])
    m["shift_days"] = (m["planned_date_new"] - m["planned_date_old"]).dt.days

    def cat(r):
        if r["_merge"] == "left_only":
            return "Removed from plan"
        if r["_merge"] == "right_only":
            return "New in plan"
        o, n = pd.notna(r["planned_date_old"]), pd.notna(r["planned_date_new"])
        if o and not n:
            return "Date removed"
        if n and not o:
            return "Date added"
        if not o and not n:
            return "Same date"
        if abs(r["shift_days"]) <= tol:
            return "Same date"
        return "Moved later" if r["shift_days"] > 0 else "Moved earlier"

    m["change"] = m.apply(cat, axis=1)

    m["reason"] = ""
    if register is not None:
        reasons = cfg.get("register_reasons", {})
        reg = register.assign(doc_no=register["doc_no"].map(_norm_doc)).set_index("doc_no")["status_code"]
        gone = m["change"] == "Removed from plan"
        m.loc[gone, "reason"] = m.loc[gone, "doc_no"].map(
            lambda d: reasons.get(reg.get(d), f"Status {reg.get(d)}") if d in reg.index
            else "Not in register - check if renumbered")

    cols = ["doc_no", "title", "system", "planned_date_old", "planned_date_new", "shift_days", "change", "reason"]
    order = {c: i for i, (c, _) in enumerate(CATEGORIES)}
    m["_o"] = m["change"].map(order)
    return m.sort_values(["_o", "system", "doc_no"])[cols].reset_index(drop=True)


# --------------------------------------------------------------------------
# Excel output
# --------------------------------------------------------------------------
HEAD_FILL = PatternFill("solid", fgColor="1A237E")
HEAD_FONT = Font(bold=True, color="FFFFFF")
THIN = Border(*(Side(style="thin", color="BDBDBD"),) * 4)


def _table(ws, headers, rows, start_row=1, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(start_row, j, h)
        c.fill, c.font, c.border = HEAD_FILL, HEAD_FONT, THIN
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, row in enumerate(rows, start_row + 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.border = THIN
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(start_row + 1, 1)


def write_excel(res: pd.DataFrame, old_name: str, new_name: str, out: Path):
    wb = Workbook()

    # --- Summary -----------------------------------------------------------
    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "Plan comparison"
    ws["A1"].font = Font(bold=True, size=16, color="1A237E")
    ws["A2"] = f"Old plan: {old_name}"
    ws["A3"] = f"New plan: {new_name}"
    n_old = int((res["change"] != "New in plan").sum())
    n_new = int((res["change"] != "Removed from plan").sum())
    ws["A4"] = f"Drawings in old plan: {n_old}    New plan: {n_new}    Net change: {n_new - n_old:+d}"

    counts = res["change"].value_counts()
    rows = [[c, int(counts.get(c, 0))] for c, _ in CATEGORIES]
    _table(ws, ["Change", "Drawings"], rows, start_row=6, widths=[28, 12])
    ws.freeze_panes = None
    for i, (c, _) in enumerate(CATEGORIES, 7):
        ws.cell(i, 1).fill = FILL[c]

    later = res[res["change"] == "Moved later"]["shift_days"]
    r = 7 + len(CATEGORIES) + 1
    ws.cell(r, 1, "Average slip (moved later)").font = Font(bold=True)
    ws.cell(r, 2, round(float(later.mean()), 1) if len(later) else 0)
    ws.cell(r + 1, 1, "Largest slip (days)").font = Font(bold=True)
    ws.cell(r + 1, 2, int(later.max()) if len(later) else 0)

    ch = BarChart()
    ch.type, ch.title, ch.legend = "bar", "Drawings by change", None
    ch.add_data(Reference(ws, min_col=2, min_row=6, max_row=6 + len(CATEGORIES)), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=7, max_row=6 + len(CATEGORIES)))
    ch.y_axis.majorGridlines = None
    ch.height, ch.width = 8, 16
    ws.add_chart(ch, "D6")

    # --- By System ---------------------------------------------------------
    ws = wb.create_sheet("By System")
    cats = [c for c, _ in CATEGORIES]
    rows = []
    for system, g in res.groupby("system"):
        vc = g["change"].value_counts()
        q_old = int((g["change"] != "New in plan").sum())
        q_new = int((g["change"] != "Removed from plan").sum())
        rows.append([system, q_old, q_new, q_new - q_old] + [int(vc.get(c, 0)) for c in cats])
    tot = ["TOTAL"] + [sum(r[i] for r in rows) for i in range(1, len(rows[0]))] if rows else []
    _table(ws, ["System", "Old qty", "New qty", "Net"] + cats, rows + ([tot] if tot else []),
           widths=[26, 9, 9, 8] + [12] * len(cats))
    for j, c in enumerate(cats, 5):
        ws.cell(1, j).fill = FILL[c]
        ws.cell(1, j).font = Font(bold=True)
    last = len(rows) + 2
    for j in range(1, len(cats) + 5):
        ws.cell(last, j).font = Font(bold=True)

    # --- Drawing Changes / Slipped -----------------------------------------
    def drawing_sheet(name, df):
        ws = wb.create_sheet(name)
        rows = [[r.doc_no, r.title, r.system,
                 r.planned_date_old.date() if pd.notna(r.planned_date_old) else None,
                 r.planned_date_new.date() if pd.notna(r.planned_date_new) else None,
                 int(r.shift_days) if pd.notna(r.shift_days) else None,
                 r.change, r.reason] for r in df.itertuples()]
        _table(ws, ["Drawing No", "Title", "System", "Old date", "New date", "Shift (days)", "Change", "Reason"],
               rows, widths=[24, 46, 22, 12, 12, 11, 18, 34])
        for i, r in enumerate(df.itertuples(), 2):
            ws.cell(i, 7).fill = FILL[r.change]
            for j in (4, 5):
                ws.cell(i, j).number_format = "DD-MMM-YY"
        ws.auto_filter.ref = ws.dimensions

    drawing_sheet("Drawing Changes", res)
    drawing_sheet("Slipped", res[res["change"] == "Moved later"].sort_values("shift_days", ascending=False))
    wb.save(out)


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
def main(argv=None):
    ap = argparse.ArgumentParser(description="Compare two submission plans drawing by drawing.")
    ap.add_argument("old", help="Old / baseline plan (.xlsx / .csv)")
    ap.add_argument("new", help="New / revised plan (.xlsx / .csv)")
    ap.add_argument("--config", default=HERE / "config.yaml")
    ap.add_argument("--register", help="Cleaned register CSV from aconex_donuts --csv (explains removals)")
    ap.add_argument("--out", default="plan_comparison.xlsx")
    args = ap.parse_args(argv)

    with open(args.config, encoding="utf-8") as fh:
        cfg = yaml.safe_load(fh)
    old, new = read_plan(args.old, cfg), read_plan(args.new, cfg)
    register = pd.read_csv(args.register, dtype=str) if args.register else None

    res = compare(old, new, cfg, register)
    write_excel(res, Path(args.old).name, Path(args.new).name, Path(args.out))

    print(f"Old plan: {len(old)} drawings   New plan: {len(new)} drawings")
    for c, n in res["change"].value_counts().reindex([c for c, _ in CATEGORIES]).fillna(0).astype(int).items():
        print(f"  {c:<18} {n}")
    print(f"Saved: {args.out}")


if __name__ == "__main__":
    main()
