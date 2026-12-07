"""Smoke and behaviour tests. They use only the fake files in samples/."""
import matplotlib

matplotlib.use("Agg")

import openpyxl  # noqa: E402
import pandas as pd  # noqa: E402
import pytest  # noqa: E402

from conftest import SAMPLES  # noqa: E402

import donuts  # noqa: E402
import compare  # noqa: E402
import tracker  # noqa: E402
import parsers  # noqa: E402


@pytest.fixture(scope="module")
def register_csv(tmp_path_factory):
    d = tmp_path_factory.mktemp("reg")
    csv = d / "register.csv"
    pdf = d / "elv.pdf"
    donuts.main([str(SAMPLES / "sample_export.xlsx"), "--discipline", "ELV",
                 "--out", str(pdf), "--csv", str(csv)])
    return pdf, csv


def test_donuts_creates_pdf_and_csv(register_csv):
    pdf, csv = register_csv
    assert pdf.exists() and pdf.stat().st_size > 10_000
    assert pdf.read_bytes().startswith(b"%PDF")
    df = pd.read_csv(csv)
    assert len(df) > 100
    assert {"floor", "system", "discipline"}.issubset(df.columns)


def test_register_has_no_duplicate_drawings(register_csv):
    df = pd.read_csv(register_csv[1])
    col = "doc_no" if "doc_no" in df.columns else df.columns[0]
    assert not df[col].duplicated().any()


def test_donuts_unknown_discipline_exits():
    with pytest.raises(SystemExit):
        donuts.main([str(SAMPLES / "sample_export.xlsx"), "--discipline", "Nope"])


def test_plan_compare_categories(tmp_path, register_csv):
    out = tmp_path / "cmp.xlsx"
    compare.main([str(SAMPLES / "sample_plan_old.xlsx"), str(SAMPLES / "sample_plan_new.xlsx"),
                  "--register", str(register_csv[1]), "--out", str(out)])
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Summary", "By System", "Drawing Changes", "Slipped"]
    ws = wb["Summary"]
    counts = {}
    for row in ws.iter_rows(values_only=True):
        if row[0] in dict(compare.CATEGORIES) or row[0] in [c for c, _ in compare.CATEGORIES]:
            counts[row[0]] = row[1]
    assert sum(counts.values()) == 128
    assert counts["Same date"] == 71
    assert counts["Moved later"] == 25


def test_plan_compare_same_file_has_no_changes(tmp_path):
    out = tmp_path / "same.xlsx"
    plan = SAMPLES / "sample_plan_old.xlsx"
    compare.main([str(plan), str(plan), "--out", str(out)])
    ws = openpyxl.load_workbook(out)["Summary"]
    values = {r[0]: r[1] for r in ws.iter_rows(values_only=True) if r[0]}
    assert values["Same date"] == 120
    assert values["Moved later"] == 0


def test_tracker_builds_dashboard(tmp_path):
    out = tmp_path / "trk.xlsx"
    tracker.main([str(SAMPLES / "sample_plan_new.xlsx"),
                  str(SAMPLES / "sample_aconex_for_tracker.xlsx"),
                  "--as-of", "2026-11-30", "--out", str(out)])
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Dashboard", "Register", "Lists", "Weekly", "By System", "Overdue"]
    texts = [str(c.value) for r in wb["Dashboard"].iter_rows() for c in r if c.value]
    assert any("Shop Drawing Tracker" in t for t in texts)


def test_tracker_week_start():
    from datetime import date
    assert tracker.week_start(date(2026, 11, 30), "monday") == date(2026, 11, 30)
    assert tracker.week_start(date(2026, 12, 3), "monday") == date(2026, 11, 30)


def test_sample_files_are_present():
    for name in ("sample_export.xlsx", "sample_plan_old.xlsx", "sample_plan_new.xlsx",
                 "sample_aconex_for_tracker.xlsx", "sample_register.csv"):
        assert (SAMPLES / name).exists()
