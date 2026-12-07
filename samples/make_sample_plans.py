"""Generate two FAKE submission plans (+ a fake register) to test plan_compare.

    python samples/make_sample_plans.py

Creates in samples/:
    sample_plan_old.xlsx   baseline plan, 120 drawings
    sample_plan_new.xlsx   revised plan with known changes
    sample_register.csv    fake status register (explains removed drawings)

The known changes are printed so you can check the tool's output against them.
"""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

random.seed(11)
HERE = Path(__file__).resolve().parent

SYSTEMS = ["Small Power", "Lighting", "Cable Tray", "Fire Alarm", "Emergency Lighting",
           "HVAC Ductwork", "Drainage", "Water Supply", "Fire Fighting", "Builders Work"]
FLOORS = ["B2", "B1", "GF", "1F", "2F"]
start = date(2026, 10, 5)

old = []
for i in range(1, 121):
    system = random.choice(SYSTEMS)
    floor = random.choice(FLOORS)
    old.append({
        "Drawing No": f"SMP-SD-{i:04d}",
        "Title": f"{system} Layout - {floor} - Zone-0{random.randint(1, 5)}",
        "System": system,
        "Planned Submission": start + timedelta(days=7 * random.randint(0, 10)),
    })
old = pd.DataFrame(old)
new = old.copy()

ids = list(new.index)
random.shuffle(ids)
take = lambda n: [ids.pop() for _ in range(n)]  # noqa: E731

removed = take(10)
later = take(25)
earlier = take(7)
date_removed = take(3)
date_added = take(4)

for i in later:
    new.at[i, "Planned Submission"] += timedelta(days=7 * random.randint(1, 4))
for i in earlier:
    new.at[i, "Planned Submission"] -= timedelta(days=7)
for i in date_removed:
    new.at[i, "Planned Submission"] = None
for i in date_added:                       # blank in the OLD plan, dated in the new
    old.at[i, "Planned Submission"] = None

new = new.drop(index=removed)
extra = [{"Drawing No": f"SMP-SD-{i:04d}", "Title": f"{s} Layout - GF - Zone-06", "System": s,
          "Planned Submission": start + timedelta(days=70)}
         for i, s in zip(range(121, 129), random.choices(SYSTEMS, k=8))]
new = pd.concat([new, pd.DataFrame(extra)], ignore_index=True)

register = pd.DataFrame({
    "doc_no": [old.at[i, "Drawing No"] for i in removed[:8]],
    "status_code": ["A"] * 4 + ["B"] * 2 + ["UR"] * 2,   # last 2 removed: not in register
})


def save(df, name, title):
    with pd.ExcelWriter(HERE / name) as xw:
        pd.DataFrame([[title], ["FAKE DATA - for testing only"], []]).to_excel(
            xw, index=False, header=False)
        df.to_excel(xw, index=False, startrow=3)


save(old, "sample_plan_old.xlsx", "Sample Project - Submission Plan Rev 0")
save(new, "sample_plan_new.xlsx", "Sample Project - Recovery Plan Rev 1")
register.to_csv(HERE / "sample_register.csv", index=False)

print("Known changes: removed 10 (6 approved, 2 under review, 2 not in register), new 8,")
print(f"later 25, earlier 7, date removed 3, date added 4, same {120 - 10 - 25 - 7 - 3 - 4}")
