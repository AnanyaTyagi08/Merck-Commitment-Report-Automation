"""Coordinate report transformations independently of the user interface."""

import pandas as pd

from src.transforms import (
    filter_grt_spmt_report,
    filter_keytruda_report,
    filter_overdue_and_six_months,
    filter_three_year_lookback,
    populate_working_due_date,
)


def prepare_grt_spmt_report(
    raw_df: pd.DataFrame,
    report_date: pd.Timestamp,
) -> pd.DataFrame:
    """Prepare Report 1 from the unfiltered VQ export."""
    cleaned_df = populate_working_due_date(raw_df)
    cleaned_df = filter_grt_spmt_report(cleaned_df)
    return filter_three_year_lookback(cleaned_df, today=report_date)


def prepare_overdue_report(
    grt_spmt_df: pd.DataFrame,
    report_date: pd.Timestamp,
) -> pd.DataFrame:
    """Prepare Report 2 from the already prepared GRT/SPMT report."""
    return filter_overdue_and_six_months(
        grt_spmt_df,
        today=report_date,
    )


def prepare_vq_reports(
    raw_df: pd.DataFrame,
    report_date: pd.Timestamp | None = None,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Prepare Reports 1 and 2 from their shared VQ source."""
    if report_date is None:
        report_date = pd.Timestamp.today()
    report_date = pd.Timestamp(report_date)

    grt_spmt_df = prepare_grt_spmt_report(raw_df, report_date)
    overdue_df = prepare_overdue_report(grt_spmt_df, report_date)

    return grt_spmt_df, overdue_df


def prepare_keytruda_report(
    raw_df: pd.DataFrame,
    report_date: pd.Timestamp | None = None,
) -> pd.DataFrame:
    """Prepare Report 3 from the separate Keytruda raw export."""
    if report_date is None:
        report_date = pd.Timestamp.today()

    return filter_keytruda_report(
        raw_df,
        pd.Timestamp(report_date),
    )
