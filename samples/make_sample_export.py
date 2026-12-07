"""Generate a FAKE Aconex-style export for testing (no real project data).

    python samples/make_sample_export.py            -> samples/sample_export.xlsx

It deliberately includes the messy cases the tool must handle:
title rows above the header, several revisions per drawing, .zip duplicate
rows, and joined zones such as "Zone-03A & 03B".
"""
import random
from pathlib import Path

from openpyxl import Workbook

random.seed(7)
OUT = Path(__file__).resolve().parent / "sample_export.xlsx"

FLOORS = ["B2", "B1", "LGF", "GF", "1F", "2F", "RF"]
SYSTEMS = {
    "EL": ["Small Power Layout", "Lighting Layout", "Cable Tray Layout", "Containment Layout",
           "Earthing Layout", "Core Wall Coordination"],
    "ELV": ["Fire Alarm Layout", "PAVA Layout", "Emergency Lighting Layout", "CCTV Layout",
            "Access Control Layout", "Structured Cabling Layout", "BMS Layout"],
    "ME": ["HVAC Ductwork Layout", "Smoke Extract Ductwork", "Chilled Water Piping",
           "Drainage Layout", "Water Supply Layout", "Fire Fighting Layout"],
}
ZONES = ["Zone-01", "Zone-02", "Zone-03A & 03B", "Zone-04", "Zone-05 & 06"]
FINAL = ["A - Approved", "B - Approved with Comments", "C - Revise & Resubmit",
         "D - Rejected", "Under Review"]
WEIGHTS = [30, 30, 15, 5, 20]

wb = Workbook()
ws = wb.active
ws.title = "Register"
ws.append(["SAMPLE PROJECT - Document Register (FAKE DATA)"])
ws.append(["Exported from Aconex"])
ws.append([])
ws.append(["Document No", "Revision", "Title", "Status", "Date Modified", "File Name"])

n = 0
for disc, systems in SYSTEMS.items():
    for floor in FLOORS:
        if floor == "RF" and disc != "EL":
            continue
        for sysname in systems:
            if random.random() < 0.15:          # some systems not submitted yet
                continue
            for zone in random.sample(ZONES, k=random.randint(1, 3)):
                n += 1
                doc = f"SMP-{disc}-SD-{floor}-{n:04d}"
                title = f"{sysname} - {floor} - {zone}"
                final = random.choices(FINAL, WEIGHTS)[0]
                revs = random.randint(0, 2)
                for r in range(revs + 1):
                    status = final if r == revs else random.choice(["C - Revise & Resubmit", "D - Rejected"])
                    d = f"{random.randint(1, 28):02d}/{9 + r}/2026"
                    ws.append([doc, f"{r:02d}", title, status, d, f"{doc}_R{r:02d}.pdf"])
                    if random.random() < 0.08:  # .zip duplicate of the same revision
                        ws.append([doc, f"{r:02d}", title, status, d, f"{doc}_R{r:02d}.zip"])

for col, wdt in zip("ABCDEF", [24, 9, 48, 28, 14, 30]):
    ws.column_dimensions[col].width = wdt
wb.save(OUT)
print(f"Saved {OUT}  ({ws.max_row - 4} rows, {n} drawings)")
