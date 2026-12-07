# Plan Compare

Compares two **submission or recovery plans** (for example a subcontractor's Rev 0 and Rev 1)
**drawing by drawing**, and tells you exactly what changed.

## What each drawing is tagged as

| Change | Meaning |
|---|---|
| Same date | Planned date unchanged (within `tolerance_days`) |
| Moved earlier | New date is earlier |
| Moved later | New date is later. The slip in days is shown. |
| Date added | Had no date before, has one now |
| Date removed | Had a date before, blank now |
| New in plan | Drawing number not in the old plan |
| Removed from plan | Drawing number dropped from the new plan |

With `--register`, every **removed** drawing gets a reason: *Now approved*, *Submitted - under review*,
*Rejected - should be re-planned*, or *Not in register - check if renumbered*.

## Quick start

```bash
pip install -r ../requirements.txt
cd plan_compare

# Try it on the fake sample plans
python compare.py ../samples/sample_plan_old.xlsx ../samples/sample_plan_new.xlsx \
    --register ../samples/sample_register.csv

# Your own plans
python compare.py rev0.xlsx rev1.xlsx --out rev0_vs_rev1.xlsx
```

**Tip:** the register comes from the Aconex Donuts tool:
`python ../aconex_donuts/donuts.py export.xlsx --csv register.csv`

## Output workbook

| Sheet | Content |
|---|---|
| Summary | Count per change type, average and largest slip, bar chart |
| By System | Old qty, new qty, net change and change breakdown per system |
| Drawing Changes | Every drawing: old date, new date, shift, change, reason (filterable) |
| Slipped | Only the drawings moved later, biggest slip first |

## Use it on your project

Edit **`config.yaml`**:

- **`columns`**: your plan's column headers. Only the drawing number and planned date are required.
- **`systems`**: title keywords, used only when the plan has no System column
- **`tolerance_days`**: ignore small date shifts
- **`register_reasons`**: wording for each status code
