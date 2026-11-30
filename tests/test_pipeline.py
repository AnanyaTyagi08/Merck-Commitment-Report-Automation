"""Regression tests for report transformation pipelines."""

import pandas as pd
from pandas.testing import assert_frame_equal

from src.pipeline import prepare_keytruda_report, prepare_vq_reports


def sample_records() -> pd.DataFrame:
    """Build records covering report-specific inclusion rules."""
    return pd.DataFrame(
        {
            "Commitment ID": [
                "old",
                "overdue",
                "fallback",
                "future",
                "completed",
                "submitted_us",
                "submitted_france",
                "placeholder",
                "other_product",
            ],
            "Commitment Lifecycle State": [
                "Ongoing",
                "Ongoing",
                "Ongoing",
                "Ongoing",
                "Completed",
                "Submitted",
                "Submitted",
                "Ongoing",
                "Ongoing",
            ],
            "Completed State Qualifier": [
                None,
                None,
                None,
                None,
                "Fulfilled",
                "Submitted",
                "Submitted",
                None,
                None,
            ],
            "Country Name": [
                "Canada",
                "France",
                "Canada",
                "Canada",
                "Canada",
                "United States of America",
                "France",
                "Canada",
                "Canada",
            ],
            "Primary Product Family": [
                "pembrolizumab",
                "pembrolizumab",
                "pembrolizumab",
                "pembrolizumab",
                "pembrolizumab",
                "pembrolizumab",
                "pembrolizumab",
                "pembrolizumab",
                "other",
            ],
            "Working Due Date": pd.to_datetime(
                [
                    "2020-01-01",
                    "2026-08-01",
                    None,
                    "2027-12-01",
                    "2026-10-01",
                    "2026-11-01",
                    "2026-11-01",
                    "2099-01-01",
                    "2026-12-01",
                ]
            ),
            "Commitment Due Date": pd.to_datetime(
                [
                    "2020-01-01",
                    "2099-01-01",
                    "2027-01-15",
                    "2027-12-01",
                    "2026-10-01",
                    "2026-11-01",
                    "2026-11-01",
                    "2099-01-01",
                    "2026-12-01",
                ]
            ),
        }
    )


def test_vq_pipeline_applies_shared_and_report_specific_rules():
    """Report 2 inherits Report 1 cleaning and adds ongoing/date filters."""
    raw = sample_records()
    original = raw.copy(deep=True)

    report_1, report_2 = prepare_vq_reports(
        raw,
        report_date=pd.Timestamp("2026-09-01"),
    )

    assert report_1["Commitment ID"].tolist() == [
        "overdue",
        "submitted_us",
        "other_product",
        "fallback",
        "future",
        "placeholder",
    ]
    assert report_2["Commitment ID"].tolist() == [
        "overdue",
        "other_product",
        "fallback",
    ]

    fallback_date = report_2.loc[
        report_2["Commitment ID"].eq("fallback"),
        "Working Due Date",
    ].iloc[0]
    assert fallback_date == pd.Timestamp("2027-01-15")

    # An existing Working Due Date takes priority over Commitment Due Date.
    overdue_date = report_2.loc[
        report_2["Commitment ID"].eq("overdue"),
        "Working Due Date",
    ].iloc[0]
    assert overdue_date == pd.Timestamp("2026-08-01")
    assert_frame_equal(raw, original)


def test_keytruda_pipeline_keeps_its_independent_date_rules():
    """Keytruda retains old overdue and placeholder dates from its raw input."""
    raw = sample_records()
    original = raw.copy(deep=True)

    report = prepare_keytruda_report(
        raw,
        report_date=pd.Timestamp("2026-09-01"),
    )

    assert report["Commitment ID"].tolist() == [
        "old",
        "overdue",
        "submitted_us",
        "fallback",
        "placeholder",
    ]
    assert_frame_equal(raw, original)


def test_report_date_controls_the_overdue_window():
    """An explicit report date determines the six-month upper boundary."""
    raw = sample_records()

    _, september_report = prepare_vq_reports(
        raw,
        report_date=pd.Timestamp("2026-09-01"),
    )
    _, june_report = prepare_vq_reports(
        raw,
        report_date=pd.Timestamp("2026-06-01"),
    )

    assert "fallback" in september_report["Commitment ID"].tolist()
    assert "fallback" not in june_report["Commitment ID"].tolist()
