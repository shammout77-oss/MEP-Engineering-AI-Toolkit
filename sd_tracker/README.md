# SD Tracker (Shop Drawing Tracker)

Combines the **submission plan** with the **Aconex export** to build a live Excel tracker of
**planned vs actual** shop-drawing submissions, with a weekly **S-curve**.

## Inputs

| Input | Used for |
|---|---|
| Plan (`.xlsx` / `.csv`) | Drawing list, system, planned submission date (read like [Plan Compare](../plan_compare/)) |
| Aconex export | **Actual submission** = date of the drawing's FIRST revision. **Current status** = its LATEST revision (read like [Aconex Donuts](../aconex_donuts/)). |

## Quick start

```bash
pip install -r ../requirements.txt
cd sd_tracker

# Try it on the fake sample data
python tracker.py ../samples/sample_plan_new.xlsx ../samples/sample_aconex_for_tracker.xlsx --as-of 2026-11-30

# Your own files (cut-off = today)
python tracker.py recovery_plan.xlsx aconex_export.xlsx --out SD_Tracker.xlsx
```

## Output workbook

| Sheet | Content |
|---|---|
| **Dashboard** | KPIs (planned to date, submitted, approved, under review, C, D, overdue, % and variance), S-curve chart, status-by-system chart |
| **Weekly** | Monday–Sunday weeks: planned, actual, cumulative counts and %, variance |
| **By System** | Total, submitted, approved, under review, C, D, not submitted, overdue, % per system |
| **Register** | One row per planned drawing with planned and actual dates, weeks, revision and status |
| **Overdue** | Planned before the cut-off and not yet submitted, oldest first |
| **Lists** | Status codes, labels and groups |

The Dashboard, Weekly and By System sheets are **formulas on the Register**. Change the yellow
**As of** date or correct a date in the Register, and everything recalculates.

## Settings

`config.yaml` points to the Plan Compare and Aconex Donuts configs, so columns, systems and status
rules are defined **once** for the whole toolkit. It also sets:

- `week_start`: first day of the reporting week (default Monday)
- `groups`: which status codes count as approved, under review, revise and rejected

Aconex drawings that are not in the plan are reported in the console but not tracked.
