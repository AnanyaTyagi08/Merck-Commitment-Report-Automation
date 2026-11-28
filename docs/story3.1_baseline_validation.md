# Story 3.1: Output validation against baseline files

Jira: C4MCRAT-19. Code: `src/baseline_validation.py`. Tests: `tests/test_baseline_validation.py`.

## What it does

The script compares our **Keytruda** and **Overdue & next 6 months** reports with the sponsor's sample spreadsheets in one run.

1. It reads the report date from the sample file names (`01Sep26` means 01-Sep-2026).
2. It rebuilds both reports from the raw export **on that date**, using the same functions as `src/app.py`. This puts both sides in the same date window. Earlier checks compared a November report with the September samples, which is why they found 0 matching rows.
3. It checks the acceptance criteria:

| Check | How it's done |
|---|---|
| Row counts | Data rows below the header, skipping blank rows |
| Column headers | Compared column by column (A, B, C...) |
| Data values | Rows matched by Commitment ID, then every column compared. Dates, extra spaces, and `5.0` vs `5` count as equal. |
| Frozen top rows | Rows through the header are frozen |
| Auto-filters | Filter covers the header row, every column, and every data row |
| Red / purple font | Each row's font color is read, including theme and indexed colors, then grouped by hue. Red rows are also checked against "overdue on the report date". |

It also lists what the sample's purple rows have in common, because purple isn't built in our reports yet and the rule still needs to be confirmed.

## How to run it

From the repo folder, with the venv active:

```powershell
python -m src.baseline_validation --raw "C:\path\Sample raw data Commitments Report-Keytruda-Ongoing-01Sep26.xlsx" --keytruda-baseline "C:\path\Sample Commitments Report-Keytruda-Ongoing-01Sep26 (1).xlsx" --overdue-baseline "C:\path\Sample Commitments Overdue and due in the next 6 months-01Sep26.xlsx"
```

Optional:
- `--report-date 2026-09-01` sets the date if the file names don't contain one.
- `--keytruda-generated` / `--overdue-generated` check a file downloaded from the app instead of rebuilding it.
- `--out` sets the results folder.

Results are saved in `resources/story3.1_validation/`:
- `validation_report.md`: the readable summary
- `validation_results.json`: every number, with file hashes and the code commit
- the two reports we generated, so you can open them in Excel next to the samples

`resources/` is git-ignored. The results contain Merck data, so **don't commit them**. Share them only with the team and sponsor.

## Reading the results

- Each check says **Match** or **Different**. A report that isn't a full match is marked **Needs review**.
- A difference is something to review, not automatically a bug. The raw export and the samples may have been pulled on different days (Task 19 noted the raw file is from 2026-10-02).
- Finish with a visual check in Excel: open both files side by side.
