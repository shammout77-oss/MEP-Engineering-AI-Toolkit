"""Aconex Donuts - floor-by-floor submittal status donuts from an Aconex export.

Usage
-----
    python donuts.py EXPORT.xlsx                       # all disciplines
    python donuts.py EXPORT.xlsx --discipline ELV      # one discipline
    python donuts.py EXPORT.xlsx --out report.pdf --csv register.csv

Output: a PDF with one page per discipline per floor (one donut per system),
plus a summary page per discipline. Optionally, the cleaned register as CSV.
"""
from __future__ import annotations

import argparse
import math
from datetime import date
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.backends.backend_pdf import PdfPages  # noqa: E402
from matplotlib.patches import Patch  # noqa: E402

from parsers import build_register, load_config  # noqa: E402

HERE = Path(__file__).resolve().parent
PAGE = (11.69, 8.27)  # A4 landscape, inches
EMPTY = "#E0E0E0"


# --------------------------------------------------------------------------
# Drawing helpers
# --------------------------------------------------------------------------
def _donut(ax, counts: dict[str, int], statuses: list[dict], approved: list[str], title: str):
    total = sum(counts.values())
    colours = {s["code"]: s["colour"] for s in statuses}
    order = [s["code"] for s in statuses if counts.get(s["code"], 0) > 0]

    if total == 0:
        ax.pie([1], colors=[EMPTY], startangle=90, counterclock=False,
               wedgeprops=dict(width=0.32, edgecolor="white"))
        ax.text(0, 0, "No\nsubmissions", ha="center", va="center", fontsize=8, color="#757575")
    else:
        vals = [counts[c] for c in order]
        wedges, _ = ax.pie(vals, colors=[colours[c] for c in order], startangle=90,
                           counterclock=False, wedgeprops=dict(width=0.32, edgecolor="white", linewidth=1.5))
        for w, v in zip(wedges, vals):
            ang = math.radians((w.theta1 + w.theta2) / 2)
            ax.text(0.84 * math.cos(ang), 0.84 * math.sin(ang), str(v), ha="center", va="center",
                    fontsize=7.5, color="white", fontweight="bold")
        pct = 100 * sum(counts.get(c, 0) for c in approved) / total
        ax.text(0, 0.12, f"{total}", ha="center", va="center", fontsize=15, fontweight="bold", color="#212121")
        ax.text(0, -0.22, f"{pct:.0f}% approved", ha="center", va="center", fontsize=7.5, color="#424242")
    ax.set_title(title, fontsize=9.5, fontweight="bold", pad=4)
    ax.set_aspect("equal")


def _legend(fig, statuses: list[dict]):
    handles = [Patch(facecolor=s["colour"], label=s["label"]) for s in statuses]
    fig.legend(handles=handles, loc="lower center", ncol=len(handles), frameon=False, fontsize=8.5)


def _header(fig, project: str, heading: str):
    fig.text(0.03, 0.955, heading, fontsize=17, fontweight="bold", color="#1A237E")
    fig.text(0.97, 0.955, f"{project}  |  {date.today():%d-%b-%Y}", fontsize=9,
             ha="right", color="#616161")
    fig.add_artist(plt.Line2D([0.03, 0.97], [0.935, 0.935], color="#1A237E", linewidth=1.2))


# --------------------------------------------------------------------------
# Pages
# --------------------------------------------------------------------------
def floor_page(pdf, reg, cfg, discipline: str, floor: str):
    systems = [s["system"] for s in cfg["disciplines"][discipline]]
    sub = reg[(reg["discipline"] == discipline) & (reg["floor"] == floor)]

    n = len(systems)
    cols = min(4, n)
    rows = math.ceil(n / cols)
    fig = plt.figure(figsize=PAGE)
    _header(fig, cfg.get("project_name", ""), f"{discipline} - Level {floor}")

    top, bottom = 0.90, 0.10          # grid area between header and legend
    w, h = 0.94 / cols, (top - bottom) / rows
    for i, system in enumerate(systems):
        r, c = divmod(i, cols)
        ax = fig.add_axes([0.03 + c * w, top - (r + 1) * h + 0.01, w, h - 0.02])
        counts = sub[sub["system"] == system].groupby("status_code")["items"].sum().to_dict()
        _donut(ax, counts, cfg["statuses"], cfg["approved_codes"], system)

    _legend(fig, cfg["statuses"])
    pdf.savefig(fig)
    plt.close(fig)


def summary_page(pdf, reg, cfg, discipline: str):
    floors = [f["code"] for f in cfg["floors"]]
    systems = [s["system"] for s in cfg["disciplines"][discipline]]
    sub = reg[reg["discipline"] == discipline]
    approved = set(cfg["approved_codes"])

    fig = plt.figure(figsize=PAGE)
    _header(fig, cfg.get("project_name", ""), f"{discipline} - Summary (approved / submitted items)")
    ax = fig.add_axes([0.03, 0.1, 0.94, 0.8])
    ax.axis("off")

    cells, colours = [], []
    for system in systems + ["TOTAL"]:
        row, crow = [], []
        for fl in floors + ["All"]:
            m = sub.copy()
            if system != "TOTAL":
                m = m[m["system"] == system]
            if fl != "All":
                m = m[m["floor"] == fl]
            tot = int(m["items"].sum())
            ok = int(m[m["status_code"].isin(approved)]["items"].sum())
            row.append(f"{ok} / {tot}" if tot else "-")
            if not tot:
                crow.append("#FAFAFA")
            else:
                r = ok / tot
                crow.append("#C8E6C9" if r >= 0.8 else "#FFF9C4" if r >= 0.5 else "#FFCDD2")
        cells.append([system] + row)
        colours.append(["#EEEEEE"] + crow)

    tbl = ax.table(cellText=cells, cellColours=colours, colLabels=["System"] + floors + ["All"],
                   loc="upper center", cellLoc="center",
                   colWidths=[0.2] + [0.8 / (len(floors) + 1)] * (len(floors) + 1))
    tbl.auto_set_font_size(False)
    tbl.set_fontsize(9)
    tbl.scale(1, 1.6)
    for (r, c), cell in tbl.get_celld().items():
        cell.set_edgecolor("#BDBDBD")
        if r == 0 or c == 0 or r == len(systems) + 1:
            cell.set_text_props(fontweight="bold")
    fig.text(0.03, 0.05, "Green >= 80% approved   Yellow >= 50%   Red < 50%   "
             f"(approved = {', '.join(cfg['approved_codes'])})", fontsize=8, color="#616161")
    pdf.savefig(fig)
    plt.close(fig)


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
def main(argv=None):
    ap = argparse.ArgumentParser(description="Floor-by-floor submittal status donuts from an Aconex export.")
    ap.add_argument("export", help="Aconex register export (.xlsx / .xls / .csv)")
    ap.add_argument("--config", default=HERE / "config.yaml", help="Project config (default: config.yaml)")
    ap.add_argument("--discipline", help="Only this discipline, e.g. ELV")
    ap.add_argument("--out", help="Output PDF (default: <discipline>_donuts.pdf)")
    ap.add_argument("--csv", help="Also save the cleaned register to this CSV")
    args = ap.parse_args(argv)

    cfg = load_config(args.config)
    reg = build_register(args.export, cfg)

    disciplines = list(cfg["disciplines"])
    if args.discipline:
        match = [d for d in disciplines if d.lower() == args.discipline.lower()]
        if not match:
            ap.error(f"Unknown discipline '{args.discipline}'. Options: {', '.join(disciplines)}")
        disciplines = match

    out = Path(args.out or f"{disciplines[0] if args.discipline else 'All'}_donuts.pdf")
    floors = [f["code"] for f in cfg["floors"]]
    with PdfPages(out) as pdf:
        for d in disciplines:
            for fl in floors:
                if ((reg["discipline"] == d) & (reg["floor"] == fl)).any():
                    floor_page(pdf, reg, cfg, d, fl)
            summary_page(pdf, reg, cfg, d)

    if args.csv:
        reg.to_csv(args.csv, index=False)

    unassigned = reg[(reg["floor"] == "Unassigned") | (reg["system"] == "Unassigned")]
    print(f"Drawings (latest revision): {len(reg)}   Items counted: {int(reg['items'].sum())}")
    print(f"Saved: {out}" + (f"  and  {args.csv}" if args.csv else ""))
    if len(unassigned):
        print(f"Warning: {len(unassigned)} drawing(s) had no floor or system match - "
              "check them in the CSV and add keywords to config.yaml.")


if __name__ == "__main__":
    main()
