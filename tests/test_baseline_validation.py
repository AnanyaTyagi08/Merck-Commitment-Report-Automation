"""Tests for Story 3.1 baseline validation, using mock workbooks (no Merck data)."""

import shutil

import openpyxl
import pandas as pd
import pytest
from openpyxl.styles import Font
from openpyxl.styles.colors import Color

from src.baseline_validation import (
    color_category,
    font_rgb,
    generate_reports,
    main,
    normalize_value,
    read_report,
    report_date_from_filename,
    run_validation,
    theme_palette,
)
from src.excel_generator import highlight_overdue_rows

REPORT_DATE = pd.Timestamp("2026-09-01")
COLUMNS = [
    "Commitment ID",
    "Primary Product Family",
    "Commitment Lifecycle State",
    "Completed State Qualifier",
    "Country Name",
    "Commitment Due Date",
    "Working Due Date",
    "Metric Indicator",
]
RAW_ROWS = [
    ("K1", "Pembrolizumab", "Ongoing", "", "Canada", "2026-07-15", "2026-07-15", "Red"),
    ("K2", "Pembrolizumab", "Ongoing", "", "Canada", "2026-10-15", "2026-10-15", "Green"),
    ("K3", "Pembrolizumab", "Ongoing", "", "Japan", "2027-02-20", "2027-02-20", "Green"),
    ("K4", "Pembrolizumab", "Ongoing", "", "Canada", "2099-12-31", "2099-12-31", "Purple"),
    ("O1", "Other", "Ongoing", "", "United States", "2026-08-20", "2026-08-20", "Red"),
    ("O2", "Other", "Ongoing", "", "France", "2026-12-01", None, "Green"),
    ("O3", "Other", "Completed", "Submitted", "France", "2026-10-01", "2026-10-01", "Green"),
    ("O4", "Other", "Ongoing", "", "France", "2027-06-01", "2027-06-01", "Green"),
]


@pytest.fixture
def raw_export(tmp_path):
    """A raw file laid out like the VReg export: Coverpage, then Export with a junk row."""
    df = pd.DataFrame(RAW_ROWS, columns=COLUMNS)
    for column in ("Commitment Due Date", "Working Due Date"):
        df[column] = pd.to_datetime(df[column])
    path = tmp_path / "Sample raw data-01Sep26.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        pd.DataFrame({"Info": ["Cover page"]}).to_excel(writer, sheet_name="Coverpage")
        df.to_excel(writer, sheet_name="Export", index=False, startrow=1)
        writer.sheets["Export"]["A1"] = "VReg export"
    return path


# --- colors ---------------------------------------------------------------

@pytest.mark.parametrize(
    "rgb, expected",
    [
        ("FF0000", "red"),
        ("C00000", "red"),
        ("9C0006", "red"),
        ("800080", "purple"),
        ("7030A0", "purple"),
        ("000000", None),
        ("808080", None),
        ("00B050", "other"),
        (None, None),
    ],
)
def test_color_category(rgb, expected):
    assert color_category(rgb) == expected


def test_font_colors_resolve_rgb_indexed_and_theme(tmp_path):
    """Sponsor files may store red as a theme or indexed color, not plain RGB."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"].font = Font(color="FFFF0000")
    ws["A2"].font = Font(color=Color(indexed=10))
    ws["A3"].font = Font(color=Color(theme=5))  # accent2, red in the default theme
    ws["A4"].font = Font(color=Color(theme=7))  # accent4, purple in the default theme
    for row in range(1, 5):
        ws.cell(row, 1, "x")
    path = tmp_path / "colors.xlsx"
    wb.save(path)

    saved = openpyxl.load_workbook(path)
    palette = theme_palette(saved)
    sheet = saved.active
    found = [color_category(font_rgb(sheet.cell(r, 1).font.color, palette)) for r in range(1, 5)]
    assert found == ["red", "red", "red", "purple"]


# --- small helpers --------------------------------------------------------

def test_report_date_from_filename():
    name = "Sample Commitments Report-Keytruda-Ongoing-01Sep26 (1).xlsx"
    assert report_date_from_filename(name) == REPORT_DATE
    assert report_date_from_filename("Cleaned_Commitments.xlsx") is None


def test_normalize_value_treats_equal_looking_cells_as_equal():
    assert normalize_value(pd.Timestamp("2026-09-01 00:00:00").to_pydatetime()) == "2026-09-01"
    assert normalize_value("01-Sep-2026") == "2026-09-01"
    assert normalize_value("  Ongoing \n") == "Ongoing"
    assert normalize_value(5.0) == 5
    assert normalize_value("") is None


def test_highlight_overdue_rows_uses_report_date():
    wb = openpyxl.Workbook()
    ws = wb.active
    df = pd.DataFrame({"Working Due Date": [pd.Timestamp("2026-08-15")]})
    ws.append(["Working Due Date"])
    ws.append([df.iloc[0, 0]])

    highlight_overdue_rows(ws, df, header_row=1, today=pd.Timestamp("2026-08-01"))
    assert ws["A2"].font.color is None or ws["A2"].font.color.rgb != "FFFF0000"

    highlight_overdue_rows(ws, df, header_row=1, today=REPORT_DATE)
    assert ws["A2"].font.color.rgb == "FFFF0000"


def test_read_report_skips_cover_page_and_finds_header(raw_export, tmp_path):
    built, _ = generate_reports(raw_export, REPORT_DATE, tmp_path)
    keytruda = read_report(built["keytruda"])
    assert keytruda.header_row == 2
    assert keytruda.sheet_name == "Keytruda Sep 2026"
    assert [row[0] for row in keytruda.rows] == ["K1", "K2", "K3", "K4"]


# --- end to end -----------------------------------------------------------

def test_identical_samples_match_everything(raw_export, tmp_path):
    built, _ = generate_reports(raw_export, REPORT_DATE, tmp_path / "ours")
    samples = {}
    for key, path in built.items():
        samples[key] = tmp_path / f"Sample {key}-01Sep26.xlsx"
        shutil.copy(path, samples[key])

    results = run_validation(raw_export, samples, tmp_path / "out")

    assert results["report_date"] == "01-Sep-2026"
    for report in results["reports"].values():
        assert report["verdict"] == "Matches the sample", report["checks"]

    overdue = results["reports"]["overdue"]
    assert overdue["checks"][0]["generated"] == 5  # K1, O1, K2, O2 (filled date), K3
    assert overdue["colors"]["generated"]["red_rows"] == 2
    assert overdue["colors"]["generated"]["red_not_overdue"] == 0
    assert (tmp_path / "out" / "validation_report.md").is_file()
    assert (tmp_path / "out" / "validation_results.json").is_file()


def test_differences_are_reported(raw_export, tmp_path):
    built, _ = generate_reports(raw_export, REPORT_DATE, tmp_path / "ours")

    # Keytruda sample: cover page, blank A2 header, a changed value, a missing
    # row, an extra row, red as a theme color, and one purple row.
    wb = openpyxl.load_workbook(built["keytruda"])
    ws = wb.active
    wb.create_sheet("Coverpage", 0)
    ws["A2"] = None
    ids = {ws.cell(r, 1).value: r for r in range(3, ws.max_row + 1)}
    ws.cell(ids["K2"], 5, "Mexico")
    for cell in ws[ids["K1"]]:
        cell.font = Font(color=Color(theme=5))
    for cell in ws[ids["K4"]]:
        cell.font = Font(color="FF7030A0")
    ws.delete_rows(ids["K3"])
    ws.append(["K9", "Pembrolizumab", "Ongoing", None, "Canada", None, None, "Green"])
    ws.auto_filter.ref = "A2:C4"  # too short: misses columns and rows
    keytruda_sample = tmp_path / "Sample Keytruda-01Sep26.xlsx"
    wb.save(keytruda_sample)

    # Overdue sample: title row, no frozen rows, a renamed header, red as an
    # indexed color, and an extra sheet.
    wb = openpyxl.load_workbook(built["overdue"])
    ws = wb.active
    ws.insert_rows(1)
    ws["A1"] = "Overdue and due in the next 6 months"
    ws.freeze_panes = None
    ws.auto_filter.ref = f"A2:H{ws.max_row}"
    ws["H2"] = "Metric"
    for row in range(3, ws.max_row + 1):
        if ws.cell(row, 1).value in {"K1", "O1"}:
            for cell in ws[row]:
                cell.font = Font(color=Color(indexed=10))
    wb.create_sheet("Late")
    overdue_sample = tmp_path / "Sample Overdue-01Sep26.xlsx"
    wb.save(overdue_sample)

    results = run_validation(
        raw_export,
        {"keytruda": keytruda_sample, "overdue": overdue_sample},
        tmp_path / "out",
    )
    keytruda = results["reports"]["keytruda"]
    checks = {c["check"]: c for c in keytruda["checks"]}

    assert keytruda["verdict"] == "Needs review"
    assert checks["Row count"]["status"] == "match"  # one removed, one added
    assert checks["Column names"]["status"] == "differs"
    assert keytruda["header_differences"] == [
        {"column": "A", "generated": "Commitment ID", "sample": None}
    ]
    assert keytruda["values"]["ids_only_in_generated"] == 1
    assert keytruda["values"]["ids_only_in_sample"] == 1
    assert keytruda["values"]["mismatches_by_column"] == {"Country Name": 1}
    # Our Keytruda report has no red rows yet, so a red sample row is a difference.
    assert checks["Red rows"]["generated"] == 0
    assert checks["Red rows"]["sample"] == 1
    assert checks["Red rows"]["status"] == "differs"
    assert checks["Purple rows"]["generated"] == 0
    assert checks["Purple rows"]["sample"] == 1
    assert checks["Purple rows"]["status"] == "differs"
    profile = keytruda["colors"]["sample"]["purple_row_profile"]
    assert profile["Metric Indicator"] == {"Purple": 1}
    assert keytruda["colors"]["sample"]["purple_placeholder_year"] == 1
    assert checks["Frozen rows"]["status"] == "match"
    assert checks["Filters"]["status"] == "differs"
    assert checks["Filters"]["sample"] == "A2:C4"

    overdue = results["reports"]["overdue"]
    checks = {c["check"]: c for c in overdue["checks"]}
    assert checks["Row count"]["status"] == "match"
    assert overdue["header_differences"] == [
        {"column": "H", "generated": "Metric Indicator", "sample": "Metric"}
    ]
    assert checks["Data"]["status"] == "match"
    assert checks["Frozen rows"]["status"] == "differs"
    assert checks["Red rows"]["status"] == "match"
    assert overdue["colors"]["sample"]["red_and_overdue"] == 2
    assert overdue["layout"]["sample"]["all_sheets"] == ["Ongoing-Upcoming", "Late"]

    report_text = (tmp_path / "out" / "validation_report.md").read_text(encoding="utf-8")
    assert "Purple rows in the sample" in report_text
    assert 'Column A is "Commitment ID" in ours but blank in the sample.' in report_text
    assert "Mexico" in report_text


def test_cli_runs_and_rejects_missing_samples(raw_export, tmp_path, capsys):
    built, _ = generate_reports(raw_export, REPORT_DATE, tmp_path / "ours")
    sample = tmp_path / "Sample Keytruda-01Sep26.xlsx"
    shutil.copy(built["keytruda"], sample)

    exit_code = main(
        ["--raw", str(raw_export), "--keytruda-baseline", str(sample),
         "--out", str(tmp_path / "cli")]
    )
    assert exit_code == 0
    assert "Keytruda: Matches the sample" in capsys.readouterr().out

    with pytest.raises(SystemExit):
        main(["--raw", str(raw_export)])


def test_falls_back_to_whole_rows_when_ids_do_not_line_up(raw_export, tmp_path):
    """The sponsor's sample may use different Commitment IDs than the raw file."""
    built, _ = generate_reports(raw_export, REPORT_DATE, tmp_path / "ours")
    wb = openpyxl.load_workbook(built["keytruda"])
    ws = wb.active
    for row in range(3, ws.max_row + 1):
        ws.cell(row, 1, f"SAMPLE-{row}")
    ws.cell(ws.max_row, 3, "Submitted")  # one row no longer matches
    sample = tmp_path / "Sample Keytruda-01Sep26.xlsx"
    wb.save(sample)

    results = run_validation(raw_export, {"keytruda": sample}, tmp_path / "out")
    report = results["reports"]["keytruda"]
    data = {c["check"]: c for c in report["checks"]}["Data"]

    assert report["values"]["compared_by"] == "whole row"
    assert data["status"] == "differs"
    assert data["summary"] == "3 of 4 rows match"
    assert "the IDs don't line up" in data["note"]
    assert report["values"]["states_only_in_generated"] == {"Ongoing": 1}
    assert report["values"]["states_only_in_sample"] == {"Submitted": 1}


def test_names_a_column_that_breaks_every_row(raw_export, tmp_path):
    """If one column is renumbered in the sample, say so and compare without it."""
    built, _ = generate_reports(raw_export, REPORT_DATE, tmp_path / "ours")
    wb = openpyxl.load_workbook(built["overdue"])
    ws = wb.active
    for row in range(2, ws.max_row + 1):
        ws.cell(row, 1, f"SAMPLE-{row}")   # IDs don't line up
        ws.cell(row, 8, f"MK-{row}")       # every value in this column differs
    sample = tmp_path / "Sample Overdue-01Sep26.xlsx"
    wb.save(sample)

    results = run_validation(raw_export, {"overdue": sample}, tmp_path / "out")
    values = results["reports"]["overdue"]["values"]
    data = {c["check"]: c for c in results["reports"]["overdue"]["checks"]}["Data"]

    assert values["rows_identical_ignoring_id"] == 0
    assert values["columns_left_out"] == ["Metric Indicator"]
    assert values["rows_identical_without_left_out"] == 5
    assert data["summary"] == "0 of 5 rows match (5 without Metric Indicator)"
    assert "Metric Indicator (0%)" in data["note"]
