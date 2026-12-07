# MEP-Engineering-AI-Toolkit

[![Tests](https://github.com/shammout77-oss/MEP-Engineering-AI-Toolkit/actions/workflows/tests.yml/badge.svg)](https://github.com/shammout77-oss/MEP-Engineering-AI-Toolkit/actions/workflows/tests.yml)

Open-source tools for **MEP coordination, construction document control and technical reporting**,
built from day-to-day work on large UAE projects.

## Tools

| Tool | What it does | Status |
|---|---|---|
| [**Aconex Donuts**](aconex_donuts/) | Aconex register export → floor-by-floor submittal status donuts (PDF) + summary table | ✅ Ready |
| [**Plan Compare**](plan_compare/) | Compare two submission / recovery plans drawing by drawing → Excel (slips, removals with reasons, per-system changes) | ✅ Ready |
| [**SD Tracker**](sd_tracker/) | Plan + Aconex export → live Excel tracker: dashboard, weekly S-curve, status by system, overdue list | ✅ Ready |
| Snagging tracker | Room-wise MEP snag daily update | 🔜 Planned |

## How the tools connect

```
Aconex export ──► Aconex Donuts ──► status PDF + register.csv
                                              │
Old plan + New plan ──► Plan Compare ◄────────┘  (reasons for removed drawings)
Plan + Aconex export ──► SD Tracker   (planned vs actual, S-curve)
```

## Quick start

```bash
git clone https://github.com/shammout77-oss/MEP-Engineering-AI-Toolkit.git
cd MEP-Engineering-AI-Toolkit
pip install -r requirements.txt

cd aconex_donuts
python donuts.py ../samples/sample_export.xlsx --discipline ELV
```

## Sample output

All images below are made from the fake files in `samples/`.

**Aconex Donuts**: one donut per system, per floor, and a summary table per discipline.

![Aconex Donuts floor page](samples/preview_aconex_donuts_floor.png)

![Aconex Donuts summary page](samples/preview_aconex_donuts_summary.png)

**Plan Compare**: what moved, slipped, was added or removed between two plans.

![Plan Compare summary](samples/preview_plan_compare_summary.png)

**SD Tracker**: dashboard, weekly S-curve and status by system. Change the "As of" date and everything updates.

![SD Tracker dashboard](samples/preview_sd_tracker_dashboard.png)

## Install as a command (optional)

```bash
pip install .

mep-donuts samples/sample_export.xlsx --discipline ELV
mep-plan-compare old_plan.xlsx new_plan.xlsx
mep-sd-tracker plan.xlsx aconex_export.xlsx --as-of 2026-11-30
```

## Tests

```bash
pip install -r requirements.txt pytest
python -m pytest
```

The tests run all three tools on the fake sample files. They also run automatically on GitHub for every push and pull request.

## Data policy

This repository is public. **Only fake sample data is committed.** Don't add real project exports,
drawing numbers or client, consultant or subcontractor names. The `.gitignore` blocks common
export files outside `samples/`.

## License

MIT. See [LICENSE](LICENSE).
