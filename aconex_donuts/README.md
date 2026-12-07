# Aconex Donuts

Turns a raw **Aconex document-register export** into a **floor-by-floor submittal status report**:
one donut per system, one page per floor, plus a summary table per discipline.

![Sample output](../samples/sample_output_ELV.png)

## What it handles for you

| Messy real-world case | What the tool does |
|---|---|
| Title rows above the header | Finds the header row automatically |
| Several revisions of one drawing | Keeps only the **latest** revision |
| `.zip` duplicate rows | Dropped when they repeat a real drawing |
| Joined zones (`Zone-03A & 03B`) | Counted as **2 items**, one per zone |
| Different status wording | Mapped to A / B / C / D / Under Review via `config.yaml` |
| Drawings with no floor or system match | Listed as a warning, so nothing disappears silently |

## Quick start

```bash
pip install -r ../requirements.txt
cd aconex_donuts

# Try it on the fake sample data
python donuts.py ../samples/sample_export.xlsx --discipline ELV

# Your own export, all disciplines, plus the cleaned register as CSV
python donuts.py my_export.xlsx --out weekly_report.pdf --csv register.csv
```

| Option | Meaning |
|---|---|
| `--discipline ELV` | Only one discipline (`Electrical`, `ELV`, `Mechanical`, or your own) |
| `--out file.pdf` | Output PDF name |
| `--csv file.csv` | Save the cleaned, classified register |
| `--config my.yaml` | Use another project's config |

## Use it on your project

Everything project-specific is in **`config.yaml`**:

- **`columns`**: your Aconex column headers
- **`floors`**: floor codes and the patterns that identify them in titles or document numbers
- **`statuses`**: status categories, colours and matching rules (for example, move Revise & Resubmit into Rejected)
- **`disciplines`**: systems and the title keywords for each. Put the specific ones first, and use `exclude` to stop false matches.

Run with `--csv`, check the `floor` and `system` columns, and add keywords until the warning goes away.

## Files

| File | Purpose |
|---|---|
| `donuts.py` | Command-line tool that draws the PDF |
| `parsers.py` | Reading, cleaning and classification (reusable in other tools) |
| `config.yaml` | Project settings |
| `../samples/make_sample_export.py` | Builds the fake test export |
