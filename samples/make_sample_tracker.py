"""Generate a FAKE Aconex export that matches samples/sample_plan_new.xlsx,
to test sd_tracker. Run make_sample_plans.py first.

    python samples/make_sample_tracker.py   -> samples/sample_aconex_for_tracker.xlsx

Cut-off for the sample is 30-Nov-2026. Known results are printed for checking.
"""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import Workbook

random.seed(23)
HERE = Path(__file__).resolve().parent
AS_OF = date(2026, 11, 30)

plan = pd.read_excel(HERE / "sample_plan_new.xlsx", skiprows=3)
plan["Planned Submission"] = pd.to_datetime(plan["Planned Submission"]).dt.date

wb = Workbook()
ws = wb.active
ws.append(["SAMPLE PROJECT - Document Register (FAKE DATA)"])
ws.append([])
ws.append(["Document No", "Revision", "Title", "Status", "Date Modified", "File Name"])

submitted = overdue = 0
for r in plan.itertuples():
    pd_ = r._4 if pd.notna(r._4) else None
    if pd_ is None:
        sub = random.random() < 0.3                 # undated drawings: a few submitted anyway
        first = AS_OF - timedelta(days=random.randint(5, 40)) if sub else None
    elif pd_ < AS_OF:
        sub = random.random() < 0.8
        first = min(pd_ + timedelta(days=random.randint(-3, 10)), AS_OF - timedelta(days=1)) if sub else None
    else:
        sub = random.random() < 0.1                 # early submissions
        first = AS_OF - timedelta(days=random.randint(1, 6)) if sub else None
    if not sub:
        overdue += pd_ is not None and pd_ < AS_OF
        continue
    submitted += 1
    revs = random.choices([0, 1, 2], [60, 30, 10])[0]
    d = first
    for k in range(revs + 1):
        if k == revs:
            st = random.choices(["A - Approved", "B - Approved with Comments", "C - Revise & Resubmit",
                                 "D - Rejected", "Under Review"], [25, 30, 15, 5, 25])[0]
        else:
            st = "C - Revise & Resubmit"
        ws.append([r._1, f"{k:02d}", r.Title, st, d.strftime("%d/%m/%Y"), f"{r._1}_R{k:02d}.pdf"])
        d = min(d + timedelta(days=random.randint(5, 12)), AS_OF - timedelta(days=1))

ws.append(["SMP-SD-9001", "00", "Extra drawing not in plan", "Under Review", "20/11/2026", "x.pdf"])
wb.save(HERE / "sample_aconex_for_tracker.xlsx")
print(f"Plan {len(plan)} drawings: submitted {submitted}, overdue {overdue} (as of {AS_OF:%d-%b-%Y}), "
      "1 extra drawing not in plan")
