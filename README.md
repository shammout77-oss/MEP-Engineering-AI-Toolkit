# MEP-Engineering-AI-Toolkit

Open-source tools for **MEP coordination, construction document control and technical reporting**,
built from day-to-day work on large UAE projects.

## Tools

| Tool | What it does | Status |
|---|---|---|
| [**Aconex Donuts**](aconex_donuts/) | Aconex register export → floor-by-floor submittal status donuts (PDF) + summary table | ✅ Ready |
| [**Plan Compare**](plan_compare/) | Compare two submission / recovery plans drawing by drawing → Excel (slips, removals with reasons, per-system changes) | ✅ Ready |
| Shop-drawing tracker | Mitigation plan → register, weekly S-curve and dashboard | 🔜 Planned |
| Snagging tracker | Room-wise MEP snag daily update | 🔜 Planned |

## Quick start

```bash
git clone https://github.com/shammout77-oss/MEP-Engineering-AI-Toolkit.git
cd MEP-Engineering-AI-Toolkit
pip install -r requirements.txt

cd aconex_donuts
python donuts.py ../samples/sample_export.xlsx --discipline ELV
```

## Data policy

This repository is public. **Only fake sample data is committed.** Don't add real project exports,
drawing numbers or client, consultant or subcontractor names. The `.gitignore` blocks common
export files outside `samples/`.

## License

MIT. See [LICENSE](LICENSE).
