"""Compare generated reports with the sponsor's sample (baseline) workbooks.

Story 3.1 (C4MCRAT-19). For the Keytruda and the Overdue & next 6 months
reports, this checks row counts, column headers, data values, frozen top
rows, auto-filters, and red/purple font colors.

The reports are regenerated from the raw export on the sample's report
date (read from the sample file name, e.g. "01Sep26"), so both sides use
the same date window. Run it from the repo root:

    python -m src.baseline_validation --raw "Sample raw data ....xlsx"
        --keytruda-baseline "Sample Commitments Report-Keytruda-Ongoing-01Sep26.xlsx"
        --overdue-baseline "Sample Commitments Overdue and due in the next 6 months-01Sep26.xlsx"

Results go to resources/story3.1_validation/, which git ignores, because
they contain Merck data.
"""

import argparse
import colorsys
import hashlib
import json
import re
import subprocess
import warnings
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.utils.cell import coordinate_from_string

from src.excel_generator import (
    apply_sheet_layout,
    build_keytruda_workbook,
    highlight_overdue_rows,
)
from src.report_filenames import get_report_filenames
from src.transforms import (
    filter_grt_spmt_report,
    filter_keytruda_report,
    filter_overdue_and_six_months,
    filter_three_year_lookback,
    populate_working_due_date,
)

ID_COLUMN = "Commitment ID"
DUE_DATE_COLUMN = "Working Due Date"
STATE_COLUMN = "Commitment Lifecycle State"
LOW_OVERLAP = 0.2  # a column sharing under 20% of its values is treated as "different"
DEFAULT_OUTPUT_DIR = Path("resources/story3.1_validation")
MAX_EXAMPLES = 15
PLACEHOLDER_YEARS = {2098, 2099}

# Columns that may explain why the sample colors a row purple.
PURPLE_PROFILE_COLUMNS = (
    "Commitment Lifecycle State",
    "Completed State Qualifier",
    "Metric Indicator",
    "Country Name",
)

# Excel's theme color index order (light and dark are swapped vs. the XML).
THEME_ORDER = (
    "lt1", "dk1", "lt2", "dk2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
)
DRAWING_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

REPORT_LABELS = {
    "keytruda": "Keytruda",
    "overdue": "Overdue & next 6 months",
}


# ---------------------------------------------------------------------------
# Font colors
# ---------------------------------------------------------------------------

def theme_palette(workbook) -> list[str]:
    """Return the workbook's theme colors so theme-based fonts can be resolved."""
    theme_xml = getattr(workbook, "loaded_theme", None)
    if not theme_xml:
        return []
    scheme = ET.fromstring(theme_xml).find(f".//{DRAWING_NS}clrScheme")
    if scheme is None:
        return []

    palette = []
    for name in THEME_ORDER:
        element = scheme.find(f"{DRAWING_NS}{name}")
        value = None
        if element is not None and len(element):
            color = element[0]
            value = color.get("val") if color.tag.endswith("srgbClr") else color.get("lastClr")
        palette.append(value or "000000")
    return palette


def apply_tint(rgb: str, tint: float) -> str:
    """Lighten (tint > 0) or darken (tint < 0) a hex color like Excel does."""
    channels = [int(rgb[i:i + 2], 16) for i in (0, 2, 4)]
    if tint > 0:
        channels = [round(c + (255 - c) * tint) for c in channels]
    else:
        channels = [round(c * (1 + tint)) for c in channels]
    return "".join(f"{c:02X}" for c in channels)


def font_rgb(color, palette: list[str]) -> str | None:
    """Turn an openpyxl font color (rgb, indexed, or theme) into 6-digit hex."""
    if color is None:
        return None

    rgb = None
    if color.type == "rgb" and isinstance(color.rgb, str):
        rgb = color.rgb
    elif color.type == "indexed" and isinstance(color.indexed, int):
        if color.indexed < len(COLOR_INDEX):
            rgb = COLOR_INDEX[color.indexed]
    elif color.type == "theme" and isinstance(color.theme, int):
        if color.theme < len(palette):
            rgb = palette[color.theme]

    if not rgb or len(rgb) < 6:
        return None
    rgb = rgb[-6:].upper()
    return apply_tint(rgb, color.tint) if color.tint else rgb


def color_category(rgb: str | None) -> str | None:
    """Group a hex color as 'red', 'purple', 'other', or None (black/gray/none)."""
    if rgb is None:
        return None
    red, green, blue = (int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    hue, saturation, value = colorsys.rgb_to_hsv(red, green, blue)
    hue *= 360

    if saturation < 0.35 or value < 0.3:
        return None
    if hue < 20 or hue >= 330:
        return "red"
    if hue >= 250:
        return "purple"
    return "other"


def row_color(categories: Counter) -> str:
    """Label a row by the colors used in its cells."""
    has_red = categories["red"] > 0
    has_purple = categories["purple"] > 0
    if has_red and has_purple:
        return "red+purple"
    if has_red:
        return "red"
    if has_purple:
        return "purple"
    if categories["other"]:
        return "other"
    return ""


# ---------------------------------------------------------------------------
# Reading a report workbook
# ---------------------------------------------------------------------------

@dataclass
class ReportSheet:
    """Everything the checks need from one report worksheet."""

    path: Path
    sheet_names: list
    sheet_name: str
    header_row: int
    headers: list
    rows: list
    row_colors: list
    colored_cells: list
    filled_cells: list
    freeze_panes: str | None
    auto_filter: str | None
    conditional_formats: int
    headers_bold: bool
    due_date_formats: dict

    def column_index(self, name: str) -> int | None:
        for index, header in enumerate(self.headers):
            if clean_header(header) == name:
                return index
        return None


def clean_header(value) -> str | None:
    if value is None:
        return None
    text = " ".join(str(value).split())
    return text or None


def is_blank(value) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def find_header_row(ws, max_rows: int = 10) -> int | None:
    """Find the row holding the column names (it has 'Working Due Date')."""
    for row_number, values in enumerate(
        ws.iter_rows(min_row=1, max_row=max_rows, values_only=True), start=1
    ):
        if any(clean_header(value) == DUE_DATE_COLUMN for value in values):
            return row_number
    return None


def read_report(path: Path, sheet_name: str | None = None) -> ReportSheet:
    """Read data, layout, and font colors from a report workbook.

    Without sheet_name, picks the largest sheet that has a 'Working Due Date'
    header, which skips cover pages.
    """
    path = Path(path)
    workbook = load_workbook(path, data_only=True)
    try:
        palette = theme_palette(workbook)
        candidates = [workbook[sheet_name]] if sheet_name else workbook.worksheets

        best = None
        for ws in candidates:
            header_row = find_header_row(ws)
            if header_row is not None and (
                best is None or ws.max_row - header_row > best[0].max_row - best[1]
            ):
                best = (ws, header_row)
        if best is None:
            raise ValueError(f"No sheet in '{path.name}' has a '{DUE_DATE_COLUMN}' column.")
        ws, header_row = best

        headers = [cell.value for cell in ws[header_row]]
        while headers and is_blank(headers[-1]):
            headers.pop()
        width = len(headers)

        due_index = next(
            (i for i, h in enumerate(headers) if clean_header(h) == DUE_DATE_COLUMN), None
        )
        rows, colors, colored, filled = [], [], [], []
        due_formats = Counter()

        for cells in ws.iter_rows(min_row=header_row + 1, max_col=width):
            values = tuple(cell.value for cell in cells)
            if all(is_blank(value) for value in values):
                continue

            categories = Counter()
            filled_count = 0
            for cell in cells:
                if is_blank(cell.value):
                    continue
                categories[color_category(font_rgb(cell.font.color, palette))] += 1
                if cell.fill is not None and cell.fill.fill_type == "solid":
                    filled_count += 1

            rows.append(values)
            colors.append(row_color(categories))
            colored.append(categories["red"] + categories["purple"])
            filled.append(filled_count)
            if due_index is not None:
                due_formats[cells[due_index].number_format] += 1

        return ReportSheet(
            path=path,
            sheet_names=list(workbook.sheetnames),
            sheet_name=ws.title,
            header_row=header_row,
            headers=headers,
            rows=rows,
            row_colors=colors,
            colored_cells=colored,
            filled_cells=filled,
            freeze_panes=ws.freeze_panes,
            auto_filter=ws.auto_filter.ref or None,
            conditional_formats=sum(1 for _ in ws.conditional_formatting),
            headers_bold=all(
                bool(ws.cell(header_row, column).font.bold) for column in range(1, width + 1)
            ),
            due_date_formats=dict(due_formats),
        )
    finally:
        workbook.close()


# ---------------------------------------------------------------------------
# Comparing values
# ---------------------------------------------------------------------------

DATE_TEXT_FORMATS = ("%d-%b-%Y", "%Y-%m-%d", "%m/%d/%Y", "%d-%b-%y")


def normalize_value(value):
    """Make equal-looking cells compare equal (dates, spacing, 5.0 vs 5)."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if isinstance(value, str):
        text = " ".join(value.split())
        if not text:
            return None
        if len(text) <= 20:
            for fmt in DATE_TEXT_FORMATS:
                try:
                    return datetime.strptime(text, fmt).date().isoformat()
                except ValueError:
                    pass
        return text
    return value


def to_due_date(value) -> pd.Timestamp | None:
    parsed = pd.to_datetime(value, errors="coerce")
    return None if pd.isna(parsed) else pd.Timestamp(parsed).normalize()


def column_mapping(generated: list, sample: list) -> list[tuple[int, int, str]]:
    """Pair columns: by position when both have the same count, else by name."""
    if len(generated) == len(sample):
        return [
            (
                i,
                i,
                clean_header(generated[i]) or clean_header(sample[i]) or get_column_letter(i + 1),
            )
            for i in range(len(generated))
        ]

    sample_index = {
        clean_header(h).casefold(): i for i, h in enumerate(sample) if clean_header(h)
    }
    pairs = []
    for i, header in enumerate(generated):
        name = clean_header(header)
        if name and name.casefold() in sample_index:
            pairs.append((i, sample_index[name.casefold()], name))
    return pairs


def header_differences(generated: list, sample: list) -> list[dict]:
    differences = []
    for i in range(max(len(generated), len(sample))):
        ours = clean_header(generated[i]) if i < len(generated) else None
        theirs = clean_header(sample[i]) if i < len(sample) else None
        if ours != theirs:
            differences.append(
                {"column": get_column_letter(i + 1), "generated": ours, "sample": theirs}
            )
    return differences


def compare_values(generated: ReportSheet, sample: ReportSheet, mapping: list) -> dict:
    """Match rows by Commitment ID and compare every paired column."""
    id_pair = next(
        ((g, s) for g, s, name in mapping if name.casefold() == ID_COLUMN.casefold()), None
    )
    value_pairs = [(g, s, name) for g, s, name in mapping if (g, s) != id_pair]

    def signature(row, side, pairs=value_pairs):
        return tuple(normalize_value(row[pair[side]]) for pair in pairs)

    def states(rows: Counter, pairs: list) -> dict:
        position = next((i for i, pair in enumerate(pairs) if pair[2] == STATE_COLUMN), None)
        if position is None:
            return {}
        counts = Counter()
        for row_signature, count in rows.items():
            counts[str(row_signature[position])] += count
        return dict(counts.most_common())

    # How many of each column's values show up in the other file. A column that
    # shares almost nothing (for example a renumbered ID column) makes every
    # row look different, so we also compare rows without those columns.
    total = max(len(generated.rows), len(sample.rows)) or 1
    column_overlap = {}
    for g, s, name in value_pairs:
        ours = Counter(normalize_value(row[g]) for row in generated.rows)
        theirs = Counter(normalize_value(row[s]) for row in sample.rows)
        column_overlap[name] = round(sum((ours & theirs).values()) / total, 2)
    low_columns = [
        name for name, share in column_overlap.items() if share < LOW_OVERLAP
    ]
    if len(low_columns) > len(value_pairs) / 2:
        low_columns = []  # most columns differ, so the rows themselves are different

    gen_rows = Counter(signature(row, 0) for row in generated.rows)
    sample_rows = Counter(signature(row, 1) for row in sample.rows)
    result = {
        "compared_columns": len(value_pairs),
        "rows_identical_ignoring_id": sum((gen_rows & sample_rows).values()),
        "column_overlap": dict(sorted(column_overlap.items(), key=lambda item: item[1])),
        "columns_left_out": low_columns,
        "states_only_in_generated": states(gen_rows - sample_rows, value_pairs),
        "states_only_in_sample": states(sample_rows - gen_rows, value_pairs),
        "id_column_found": id_pair is not None,
    }

    if low_columns:
        kept = [pair for pair in value_pairs if pair[2] not in low_columns]
        gen_kept = Counter(signature(row, 0, kept) for row in generated.rows)
        sample_kept = Counter(signature(row, 1, kept) for row in sample.rows)
        result["rows_identical_without_left_out"] = sum((gen_kept & sample_kept).values())
        result["states_only_in_generated"] = states(gen_kept - sample_kept, kept)
        result["states_only_in_sample"] = states(sample_kept - gen_kept, kept)

    if id_pair is None:
        return result

    gen_ids, sample_ids = defaultdict(list), defaultdict(list)
    for number, row in enumerate(generated.rows):
        key = normalize_value(row[id_pair[0]])
        if key is not None:
            gen_ids[key].append(number)
    for number, row in enumerate(sample.rows):
        key = normalize_value(row[id_pair[1]])
        if key is not None:
            sample_ids[key].append(number)

    duplicated = {k for k, v in gen_ids.items() if len(v) > 1}
    duplicated |= {k for k, v in sample_ids.items() if len(v) > 1}
    matched = [k for k in gen_ids if k in sample_ids and k not in duplicated]

    mismatches = Counter()
    examples = []
    identical = 0
    color_pairs = Counter()
    for key in matched:
        gen_number, sample_number = gen_ids[key][0], sample_ids[key][0]
        gen_row, sample_row = generated.rows[gen_number], sample.rows[sample_number]
        same = True
        for g, s, name in value_pairs:
            ours, theirs = normalize_value(gen_row[g]), normalize_value(sample_row[s])
            if ours != theirs:
                same = False
                mismatches[name] += 1
                if len(examples) < MAX_EXAMPLES:
                    examples.append(
                        {"id": key, "column": name, "generated": ours, "sample": theirs}
                    )
        identical += same
        color_pairs[
            (sample.row_colors[sample_number] or "none", generated.row_colors[gen_number] or "none")
        ] += 1

    only_generated = sorted(set(gen_ids) - set(sample_ids), key=str)
    only_sample = sorted(set(sample_ids) - set(gen_ids), key=str)
    result.update(
        {
            "matched_ids": len(matched),
            "identical_matched_rows": identical,
            "ids_only_in_generated": len(only_generated),
            "ids_only_in_sample": len(only_sample),
            "examples_only_in_generated": only_generated[:MAX_EXAMPLES],
            "examples_only_in_sample": only_sample[:MAX_EXAMPLES],
            "duplicate_ids": len(duplicated),
            "mismatches_by_column": dict(mismatches.most_common()),
            "mismatch_examples": examples,
            "color_by_matched_id": {
                f"sample {theirs} -> ours {ours}": count
                for (theirs, ours), count in sorted(color_pairs.items())
            },
        }
    )
    return result


# ---------------------------------------------------------------------------
# Layout and color summaries
# ---------------------------------------------------------------------------

def layout_summary(sheet: ReportSheet) -> dict:
    """Frozen rows, filter range, and other layout facts for one sheet."""
    frozen_rows = 0
    if sheet.freeze_panes:
        _, freeze_row = coordinate_from_string(sheet.freeze_panes)
        frozen_rows = freeze_row - 1

    last_row = sheet.header_row + len(sheet.rows)
    filter_covers_data = False
    if sheet.auto_filter:
        min_col, min_row, max_col, max_row = range_boundaries(sheet.auto_filter)
        filter_covers_data = (
            min_col == 1
            and min_row == sheet.header_row
            and max_col >= len(sheet.headers)
            and max_row >= last_row
        )

    date_formats = Counter(sheet.due_date_formats)
    return {
        "sheet": sheet.sheet_name,
        "all_sheets": sheet.sheet_names,
        "header_row": sheet.header_row,
        "freeze_panes": sheet.freeze_panes,
        "frozen_rows": frozen_rows,
        "freezes_through_header": frozen_rows == sheet.header_row,
        "auto_filter": sheet.auto_filter,
        "expected_filter": f"A{sheet.header_row}:{get_column_letter(len(sheet.headers))}{last_row}",
        "filter_covers_data": filter_covers_data,
        "headers_bold": sheet.headers_bold,
        "conditional_format_rules": sheet.conditional_formats,
        "working_due_date_format": date_formats.most_common(1)[0][0] if date_formats else None,
    }


def color_summary(sheet: ReportSheet, report_date: pd.Timestamp) -> dict:
    """Count red/purple rows and check what the colors line up with."""
    due_index = sheet.column_index(DUE_DATE_COLUMN)
    report_day = pd.Timestamp(report_date).normalize()
    due_dates = [to_due_date(row[due_index]) if due_index is not None else None
                 for row in sheet.rows]
    overdue = [d is not None and d < report_day for d in due_dates]
    red = ["red" in color for color in sheet.row_colors]
    purple = ["purple" in color for color in sheet.row_colors]

    colored_rows = [i for i, color in enumerate(sheet.row_colors) if color in
                    ("red", "purple", "red+purple")]
    non_empty = [sum(not is_blank(v) for v in row) for row in sheet.rows]
    whole_rows = sum(sheet.colored_cells[i] == non_empty[i] for i in colored_rows)

    purple_rows = [i for i, flag in enumerate(purple) if flag]
    profile = {}
    for column in PURPLE_PROFILE_COLUMNS:
        index = sheet.column_index(column)
        if index is not None and purple_rows:
            values = Counter(str(normalize_value(sheet.rows[i][index])) for i in purple_rows)
            profile[column] = dict(values.most_common(5))

    return {
        "red_rows": sum(red),
        "purple_rows": sum(purple),
        "other_colored_rows": sheet.row_colors.count("other"),
        "rows_with_fill_color": sum(count > 0 for count in sheet.filled_cells),
        "overdue_rows": sum(overdue),
        "red_and_overdue": sum(r and o for r, o in zip(red, overdue)),
        "red_not_overdue": sum(r and not o for r, o in zip(red, overdue)),
        "overdue_not_red": sum(o and not r for r, o in zip(red, overdue)),
        "colored_rows_whole_row": whole_rows,
        "colored_rows_some_cells": len(colored_rows) - whole_rows,
        "purple_row_profile": profile,
        "purple_past_due": sum(overdue[i] for i in purple_rows),
        "purple_placeholder_year": sum(
            due_dates[i] is not None and due_dates[i].year in PLACEHOLDER_YEARS
            for i in purple_rows
        ),
    }


# ---------------------------------------------------------------------------
# Checks
# ---------------------------------------------------------------------------

def plural(count: int, word: str) -> str:
    """'1 row', '2 rows'."""
    return f"{count} {word}{'' if count == 1 else 's'}"


def is_are(count: int) -> str:
    return "is" if count == 1 else "are"


def count_phrase(count: int, word: str) -> str:
    """Like plural(), but says 'no red rows' for zero."""
    return f"no {word}s" if count == 0 else plural(count, word)


def join_words(items: list[str]) -> str:
    """'a', 'a and b', 'a, b, and c'."""
    if len(items) <= 2:
        return " and ".join(items)
    return ", ".join(items[:-1]) + f", and {items[-1]}"


def quoted(value) -> str:
    return f'"{value}"' if value else "blank"


def frozen_phrase(layout: dict) -> str:
    rows = layout["frozen_rows"]
    if not rows:
        return "doesn't freeze any rows"
    return "freezes the top row" if rows == 1 else f"freezes the top {rows} rows"


def past_due_sentence(owner: str, past_due: int, red: int, day: str) -> str:
    """e.g. "All of the sample's red rows are past due as of 01-Sep-2026." """
    if red == 1:
        verb = "is" if past_due else "isn't"
        return f"{owner[0].upper() + owner[1:]} red row {verb} past due as of {day}."
    if past_due == red:
        return f"All of {owner} red rows are past due as of {day}."
    if past_due == 0:
        return f"None of {owner} red rows are past due as of {day}."
    return f"{past_due} of {owner} {red} red rows are past due as of {day}."


def check(name: str, ok: bool, generated, sample, summary: str, notes=()) -> dict:
    """One check: the raw numbers, a short table cell, and plain sentences."""
    return {
        "check": name,
        "status": "match" if ok else "differs",
        "generated": generated,
        "sample": sample,
        "summary": summary,
        "note": " ".join(note for note in notes if note),
    }


def compare_report(
    generated: ReportSheet, sample: ReportSheet, report_date: pd.Timestamp
) -> dict:
    """Run every Story 3.1 check for one report."""
    mapping = column_mapping(generated.headers, sample.headers)
    headers = header_differences(generated.headers, sample.headers)
    values = compare_values(generated, sample, mapping)
    gen_layout, sample_layout = layout_summary(generated), layout_summary(sample)
    gen_colors = color_summary(generated, report_date)
    sample_colors = color_summary(sample, report_date)
    day = f"{report_date:%d-%b-%Y}"
    checks = []

    # Row count
    ours, theirs = len(generated.rows), len(sample.rows)
    same = ours == theirs
    checks.append(check(
        "Row count", same, ours, theirs,
        f"Match ({ours})" if same else f"Different ({ours} vs {theirs})",
        [] if same else [f"Our report has {ours} rows and the sample has {theirs}."],
    ))

    # Column names
    checks.append(check(
        "Column names", not headers, len(generated.headers), len(sample.headers),
        f"Match ({len(generated.headers)})" if not headers
        else f"Different ({plural(len(headers), 'column')})",
        [
            f"Column {d['column']} is {quoted(d['generated'])} in ours "
            + (
                "but blank in the sample." if not d["sample"]
                else f"and {quoted(d['sample'])} in the sample."
            )
            for d in headers
        ],
    ))

    # Data. Match by Commitment ID only when most rows share an ID; otherwise the
    # IDs were probably changed in one file, so compare whole rows without the ID.
    use_ids = values["id_column_found"] and values["matched_ids"] >= 0.5 * min(ours, theirs)
    values["compared_by"] = "Commitment ID" if use_ids else "whole row"
    if use_ids:
        matched, same_rows = values["matched_ids"], values["identical_matched_rows"]
        extra, missing = values["ids_only_in_generated"], values["ids_only_in_sample"]
        different = matched - same_rows
        ok = extra == 0 and missing == 0 and different == 0
        mismatches = list(values["mismatches_by_column"].items())
        notes = []
        if len(mismatches) == 1:
            name, count = mismatches[0]
            notes.append(f"{name} is different in {plural(count, 'row')}.")
        elif mismatches:
            notes.append(
                f"{plural(different, 'row')} {'has' if different == 1 else 'have'} values "
                "that don't match. The columns are "
                + join_words([f"{name} ({count})" for name, count in mismatches[:5]])
                + "."
            )
        if extra:
            ids = ", ".join(map(str, values["examples_only_in_generated"][:5]))
            notes.append(
                f"{plural(extra, 'commitment')} {'is' if extra == 1 else 'are'} in ours "
                f"but not in the sample ({ids}{', ...' if extra > 5 else ''})."
            )
        if missing:
            ids = ", ".join(map(str, values["examples_only_in_sample"][:5]))
            notes.append(
                f"{plural(missing, 'commitment')} from the sample "
                f"{'is' if missing == 1 else 'are'} missing in ours "
                f"({ids}{', ...' if missing > 5 else ''})."
            )
        if values["duplicate_ids"]:
            notes.append(
                f"{plural(values['duplicate_ids'], 'Commitment ID')} appeared more than once, "
                "so those rows were skipped."
            )
        problems = []
        if different:
            verb = "differs" if different == 1 else "differ"
            problems.append(f"{plural(different, 'row')} {verb}")
        if extra:
            problems.append(f"{plural(extra, 'extra row')}")
        if missing:
            problems.append(f"{plural(missing, 'missing row')}")
        checks.append(check(
            "Data", ok, same_rows, matched,
            "Match" if ok else ", ".join(problems),
            notes,
        ))
    else:
        same_rows = values["rows_identical_ignoring_id"]
        ok = same_rows == ours == theirs
        if values["id_column_found"]:
            shared = values["matched_ids"]
            verb = "shows" if shared == 1 else "show"
            how_many = (
                "None of the Commitment IDs show up" if shared == 0
                else f"Only {plural(shared, 'Commitment ID')} {verb} up"
            )
            why = (
                f"{how_many} in both files, so the IDs don't line up. "
                "Rows were compared without the ID column instead."
            )
        else:
            why = "There's no Commitment ID column, so whole rows were compared instead."
        notes = [why]
        left_out = values["columns_left_out"]
        summary = "Match" if ok else f"{same_rows} of {theirs} rows match"
        if not ok and left_out:
            relaxed = values["rows_identical_without_left_out"]
            shares = join_words(
                [f"{name} ({values['column_overlap'][name]:.0%})" for name in left_out]
            )
            notes.append(
                f"{plural(same_rows, 'row')} {is_are(same_rows)} exactly the same. "
                f"The {'column' if len(left_out) == 1 else 'columns'} {shares} "
                f"{'has' if len(left_out) == 1 else 'have'} almost no values in common "
                "between the two files (the % is how many values match), which makes "
                "rows look different."
            )
            only_ours, only_sample = ours - relaxed, theirs - relaxed
            notes.append(
                f"Leaving {'that column' if len(left_out) == 1 else 'those columns'} out, "
                f"{plural(relaxed, 'row')} {is_are(relaxed)} the same in both files, "
                f"{only_ours} {is_are(only_ours)} only in ours, "
                f"and {only_sample} {is_are(only_sample)} only in the sample."
            )
            summary += f" ({relaxed} without {join_words(left_out)})"
        elif not ok:
            only_ours, only_sample = ours - same_rows, theirs - same_rows
            notes.append(
                f"{plural(same_rows, 'row')} {is_are(same_rows)} the same in both files, "
                f"{only_ours} {is_are(only_ours)} only in ours, "
                f"and {only_sample} {is_are(only_sample)} only in the sample."
            )
            for owner, key in (("ours", "states_only_in_generated"),
                               ("the sample", "states_only_in_sample")):
                if values[key]:
                    notes.append(
                        f"Rows only in {owner}, by lifecycle state: "
                        + join_words([f"{state} ({count})" for state, count in values[key].items()])
                        + "."
                    )
        checks.append(check("Data", ok, same_rows, theirs, summary, notes))

    # Frozen rows
    ok = (
        gen_layout["freezes_through_header"]
        and sample_layout["freezes_through_header"]
        and gen_layout["frozen_rows"] == sample_layout["frozen_rows"]
    )
    frozen = gen_layout["frozen_rows"]
    checks.append(check(
        "Frozen rows", ok, gen_layout["freeze_panes"], sample_layout["freeze_panes"],
        f"Match (top {plural(frozen, 'row')})" if ok else "Different",
        [] if ok else [
            f"Ours {frozen_phrase(gen_layout)}, but the sample {frozen_phrase(sample_layout)}.",
            "" if gen_layout["freezes_through_header"]
            else "Our headers don't stay visible when you scroll down.",
        ],
    ))

    # Filters
    ours_ok, sample_ok = gen_layout["filter_covers_data"], sample_layout["filter_covers_data"]
    checks.append(check(
        "Filters", ours_ok and sample_ok,
        gen_layout["auto_filter"], sample_layout["auto_filter"],
        "Match" if ours_ok and sample_ok else "Different",
        [
            "" if ours_ok else
            f"Our filter covers {gen_layout['auto_filter'] or 'nothing'}, "
            f"but it should cover {gen_layout['expected_filter']}.",
            "" if sample_ok else
            f"The sample's filter covers {sample_layout['auto_filter'] or 'nothing'}, "
            f"which doesn't include all of its data ({sample_layout['expected_filter']}).",
        ],
    ))

    # Red and purple rows
    color_by_id = values.get("color_by_matched_id", {}) if use_ids else {}
    for color in ("red", "purple"):
        ours, theirs = gen_colors[f"{color}_rows"], sample_colors[f"{color}_rows"]
        disagreements = sum(
            count for label, count in color_by_id.items()
            if (color in label.split(" -> ")[0]) != (color in label.split(" -> ")[1])
        )
        ok = ours == theirs and disagreements == 0
        notes = []
        if ours != theirs:
            if ours == 0:
                notes.append(
                    f"The sample has {plural(theirs, color + ' row')}, but ours has none."
                )
            else:
                notes.append(
                    f"Ours has {count_phrase(ours, color + ' row')} "
                    f"and the sample has {theirs}."
                )
        elif disagreements:
            notes.append(
                f"The counts are the same, but {plural(disagreements, 'row')} "
                f"{'is' if disagreements == 1 else 'are'} {color} in one file and not the other."
            )
        if color == "red" and not ok:
            for owner, colors in (("the sample's", sample_colors), ("our", gen_colors)):
                if colors["red_rows"]:
                    notes.append(past_due_sentence(
                        owner, colors["red_and_overdue"], colors["red_rows"], day
                    ))
        checks.append(check(
            f"{color.capitalize()} rows", ok, ours, theirs,
            f"Match ({ours})" if ok else f"Different ({ours} vs {theirs})",
            notes,
        ))

    return {
        "verdict": "Matches the sample"
        if all(c["status"] == "match" for c in checks)
        else "Needs review",
        "checks": checks,
        "header_differences": headers,
        "values": values,
        "layout": {"generated": gen_layout, "sample": sample_layout},
        "colors": {"generated": gen_colors, "sample": sample_colors},
        "files": {
            "generated": {"name": generated.path.name, "sha256": file_hash(generated.path)},
            "sample": {"name": sample.path.name, "sha256": file_hash(sample.path)},
        },
    }


# ---------------------------------------------------------------------------
# Generating our reports on the sample's report date
# ---------------------------------------------------------------------------

def report_date_from_filename(name: str) -> pd.Timestamp | None:
    """Read the date in names like '...-01Sep26.xlsx' (day, month, 2-digit year)."""
    match = re.search(r"(\d{2})([A-Za-z]{3})(\d{2})(?!\d)", name)
    if not match:
        return None
    try:
        return pd.Timestamp(datetime.strptime("".join(match.groups()), "%d%b%y"))
    except ValueError:
        return None


def generate_reports(
    raw_path: Path, report_date: pd.Timestamp, output_dir: Path
) -> tuple[dict[str, Path], list[str]]:
    """Build the Overdue and Keytruda workbooks the same way src/app.py does.

    The only change from the app is that report_date replaces today's date.
    Returns the file paths and any warnings the filters raised.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    report_date = pd.Timestamp(report_date).normalize()
    raw_df = pd.read_excel(raw_path, sheet_name="Export", header=1)

    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")

        cleaned = populate_working_due_date(raw_df)
        cleaned = filter_grt_spmt_report(cleaned)
        cleaned = filter_three_year_lookback(cleaned, today=report_date)
        overdue_df = filter_overdue_and_six_months(cleaned, today=report_date)

        filenames = get_report_filenames(report_date.date())
        overdue_path = output_dir / filenames["overdue_and_six_months"]
        with pd.ExcelWriter(overdue_path, engine="openpyxl") as writer:
            overdue_df.to_excel(writer, index=False, sheet_name="Ongoing-Upcoming")
            ws = writer.sheets["Ongoing-Upcoming"]
            apply_sheet_layout(ws, header_row=1)
            highlight_overdue_rows(ws, overdue_df, header_row=1, today=report_date)

        keytruda_df = filter_keytruda_report(raw_df, report_date)
        keytruda_path = build_keytruda_workbook(keytruda_df, output_dir, report_date)

    messages = [str(w.message) for w in caught if issubclass(w.category, UserWarning)]
    return {"overdue": overdue_path, "keytruda": keytruda_path}, messages


def file_hash(path: Path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def code_commit() -> str | None:
    try:
        return subprocess.run(
            ["git", "rev-parse", "--short", "HEAD"], capture_output=True, text=True, check=True
        ).stdout.strip()
    except (OSError, subprocess.CalledProcessError):
        return None


# ---------------------------------------------------------------------------
# Writing results
# ---------------------------------------------------------------------------

# How each check reads inside a sentence ("The row count and filters match...").
CHECK_PHRASES = {
    "Row count": "row count",
    "Column names": "column names",
    "Data": "data",
    "Frozen rows": "frozen rows",
    "Filters": "filters",
    "Red rows": "red rows",
    "Purple rows": "purple rows",
}


def format_cell(value) -> str:
    if isinstance(value, bool):
        return "Yes" if value else "No"
    text = "" if value is None else str(value)
    return text.replace("|", "\\|").replace("\n", " ")


def format_counts(counts: dict) -> str:
    return ", ".join(
        f"{'blank' if key in ('None', '') else key} ({count})" for key, count in counts.items()
    )


def matches_sentence(checks: list[dict]) -> str:
    names = [CHECK_PHRASES.get(c["check"], c["check"].lower())
             for c in checks if c["status"] == "match"]
    if not names:
        return "None of the checks match the sample."
    if len(names) == len(checks):
        return "Everything matches the sample."
    verb = "matches" if len(names) == 1 and names[0] in ("row count", "data") else "match"
    every = "all " if len(names) >= 3 else ""
    return f"The {join_words(names)} {every}{verb} the sample."


def build_markdown(results: dict) -> str:
    """Write the results up the way a person would in a QA note."""
    reports = results["reports"]
    day = results["report_date"]
    raw = results["raw_file"]["name"] if results["raw_file"] else None
    lines = [
        "# Baseline validation: Keytruda and Overdue reports",
        "",
        "Story 3.1 (C4MCRAT-19)",
        "",
        f"**Report date:** {day}",
        "",
        f"**Code version:** {results['code_commit'] or 'unknown'}",
        "",
    ]
    if raw:
        lines += [
            f"The samples are dated {day}, so we rebuilt our reports from the raw file "
            f"({raw}) as of that same date. That way both sides use the same date range.",
            "",
        ]
    lines += [
        "*This file includes Merck data, so please keep it within the team.*",
        "",
        "## Summary",
        "",
        "| Check | " + " | ".join(REPORT_LABELS[k] for k in reports) + " |",
        "|---|" + "---|" * len(reports),
    ]

    check_names = [c["check"] for c in next(iter(reports.values()))["checks"]]
    for index, name in enumerate(check_names):
        cells = [format_cell(r["checks"][index]["summary"]) for r in reports.values()]
        lines.append(f"| {name} | " + " | ".join(cells) + " |")
    lines.append(
        "| **Result** | " + " | ".join(f"**{r['verdict']}**" for r in reports.values()) + " |"
    )

    for key, report in reports.items():
        values = report["values"]
        gen_layout, sample_layout = report["layout"]["generated"], report["layout"]["sample"]
        gen_colors, sample_colors = report["colors"]["generated"], report["colors"]["sample"]
        lines += [
            "",
            f"## {REPORT_LABELS[key]}",
            "",
            f"- Our file: {report['files']['generated']['name']} "
            f"(sheet \"{gen_layout['sheet']}\")",
            f"- Sample: {report['files']['sample']['name']} "
            f"(sheet \"{sample_layout['sheet']}\")",
        ]
        extra_tabs = [s for s in sample_layout["all_sheets"] if s != sample_layout["sheet"]]
        if extra_tabs:
            lines.append(
                f"- The sample also has {'a' if len(extra_tabs) == 1 else ''} "
                f"{join_words(extra_tabs)} "
                f"{'tab' if len(extra_tabs) == 1 else 'tabs'} that ours doesn't have."
                .replace("  ", " ")
            )

        lines += ["", matches_sentence(report["checks"])]
        differences = [item for item in report["checks"] if item["note"]]
        if differences:
            lines += ["", "What's different:", ""]
            lines += [f"- **{item['check']}:** {item['note']}" for item in differences]

        if values.get("compared_by") == "Commitment ID" and values.get("mismatch_examples"):
            lines += [
                "",
                f"### Values that don't match (first {MAX_EXAMPLES})",
                "",
                "| Commitment ID | Column | Ours | Sample |",
                "|---|---|---|---|",
            ]
            for example in values["mismatch_examples"]:
                lines.append(
                    f"| {format_cell(example['id'])} | {format_cell(example['column'])} | "
                    f"{format_cell(example['generated']) or '(blank)'} | "
                    f"{format_cell(example['sample']) or '(blank)'} |"
                )

        lines += ["", "### Formatting details", "", "| | Ours | Sample |", "|---|---|---|"]
        layout_rows = [
            ("Header row", "header_row"),
            ("Freeze panes", "freeze_panes"),
            ("Filter range", "auto_filter"),
            ("Bold headers", "headers_bold"),
            ("Date format", "working_due_date_format"),
            ("Conditional formatting rules", "conditional_format_rules"),
        ]
        for label, name in layout_rows:
            lines.append(
                f"| {label} | {format_cell(gen_layout[name]) or 'none'} | "
                f"{format_cell(sample_layout[name]) or 'none'} |"
            )
        color_rows = [
            ("Red rows", "red_rows"),
            ("Purple rows", "purple_rows"),
            ("Rows in other colors", "other_colored_rows"),
            ("Fully colored rows", "colored_rows_whole_row"),
            ("Partly colored rows", "colored_rows_some_cells"),
            (f"Past due as of {day}", "overdue_rows"),
            ("Red but not past due", "red_not_overdue"),
            ("Past due but not red", "overdue_not_red"),
            ("Rows with a fill color", "rows_with_fill_color"),
        ]
        for label, name in color_rows:
            lines.append(f"| {label} | {gen_colors[name]} | {sample_colors[name]} |")

        purple = sample_colors["purple_rows"]
        if purple:
            lines += [
                "",
                "### Purple rows in the sample",
                "",
                "We don't use purple yet, so here's what the sample's purple rows have in "
                "common. This might help us figure out the rule.",
                "",
            ]
            for column, counts in sample_colors["purple_row_profile"].items():
                lines.append(f"- {column}: {format_counts(counts)}")
            lines += [
                f"- Past due as of {day}: {sample_colors['purple_past_due']} of {purple}",
                f"- Due in 2098 or 2099: {sample_colors['purple_placeholder_year']} of {purple}",
            ]

    if results["warnings"]:
        lines += ["", "## Warnings from the report code", ""]
        lines += [f"- {message}" for message in results["warnings"]]

    lines += [
        "",
        "## Notes",
        "",
        "A difference here isn't always a bug. The raw file and the samples may have been "
        "pulled on different days, so some commitments could have changed in between. "
        "Rows were matched by Commitment ID, and different shades of red were all counted "
        "as red. It's still worth opening both files side by side in Excel for a final look.",
    ]
    return "\n".join(lines) + "\n"


def run_validation(
    raw: Path | None,
    samples: dict[str, Path],
    output_dir: Path = DEFAULT_OUTPUT_DIR,
    report_date: pd.Timestamp | None = None,
    generated: dict[str, Path] | None = None,
) -> dict:
    """Generate (or take) our reports, compare each with its sample, save results."""
    generated = dict(generated or {})
    if not samples:
        raise ValueError("Give at least one sample workbook to compare against.")

    if report_date is None:
        dates = {report_date_from_filename(Path(p).name) for p in samples.values()}
        dates.discard(None)
        if len(dates) != 1:
            raise ValueError(
                "Could not read one report date from the sample file names. "
                "Pass --report-date YYYY-MM-DD."
            )
        report_date = dates.pop()
    report_date = pd.Timestamp(report_date).normalize()

    messages = []
    missing = [key for key in samples if key not in generated]
    if missing:
        if raw is None:
            raise ValueError("Give --raw so the reports can be generated.")
        built, messages = generate_reports(Path(raw), report_date, Path(output_dir))
        for key in missing:
            generated[key] = built[key]

    results = {
        "report_date": f"{report_date:%d-%b-%Y}",
        "code_commit": code_commit(),
        "raw_file": {"name": Path(raw).name, "sha256": file_hash(raw)} if raw else None,
        "warnings": messages,
        "reports": {
            key: compare_report(read_report(generated[key]), read_report(sample), report_date)
            for key, sample in samples.items()
        },
    }

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    (output_dir / "validation_results.json").write_text(
        json.dumps(results, indent=2, default=str), encoding="utf-8"
    )
    (output_dir / "validation_report.md").write_text(build_markdown(results), encoding="utf-8")
    return results


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--raw", type=Path, help="Raw VReg export (the file the app takes).")
    parser.add_argument("--keytruda-baseline", type=Path, help="Sponsor's Keytruda sample.")
    parser.add_argument("--overdue-baseline", type=Path, help="Sponsor's Overdue sample.")
    parser.add_argument("--keytruda-generated", type=Path,
                        help="Optional: check this Keytruda file instead of generating one.")
    parser.add_argument("--overdue-generated", type=Path,
                        help="Optional: check this Overdue file instead of generating one.")
    parser.add_argument("--report-date", type=pd.Timestamp,
                        help="YYYY-MM-DD. Default: the date in the sample file names.")
    parser.add_argument("--out", type=Path, default=DEFAULT_OUTPUT_DIR,
                        help=f"Results folder (default: {DEFAULT_OUTPUT_DIR}).")
    args = parser.parse_args(argv)

    samples = {
        key: path
        for key, path in (("keytruda", args.keytruda_baseline), ("overdue", args.overdue_baseline))
        if path is not None
    }
    generated = {
        key: path
        for key, path in (("keytruda", args.keytruda_generated),
                          ("overdue", args.overdue_generated))
        if path is not None
    }
    if not samples:
        parser.error("Give --keytruda-baseline and/or --overdue-baseline.")
    for path in [args.raw, *samples.values(), *generated.values()]:
        if path is not None and not path.is_file():
            parser.error(f"File not found: {path}")

    try:
        results = run_validation(args.raw, samples, args.out, args.report_date, generated)
    except ValueError as error:
        parser.error(str(error))

    print(f"Date used: {results['report_date']}")
    for key, report in results["reports"].items():
        print(f"\n{REPORT_LABELS[key]}: {report['verdict']}")
        for item in report["checks"]:
            print(f"  {item['check']}: {item['summary']}")
    print(f"\nFull report: {(args.out / 'validation_report.md').resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
