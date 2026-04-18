"""
Marketplace Analytics Automation System
Entry point — used directly and as the target for GeneratePivot.exe

Usage:
    python main.py <path_to_excel_file>

The system uses `pivot_template.xlsx` from the project root (same folder as
`main.py`) and writes `output_report.xlsx` back to the project root.
"""

import os
import sys

import pandas as pd

from core.loader.excel_loader import load_raw_sheets
from core.cleaner.data_cleaner import clean
from core.standardizer.column_standardizer import standardize
from core.kpi.kpi_calculator import calculate_kpis
from pivot_engine.week_generator import add_week_columns
from pivot_engine.excel_template_zepto_writer import write_zepto_into_pivot_template


def main(file_path: str) -> None:
    project_root = os.path.dirname(os.path.abspath(__file__))
    template_path = os.path.join(project_root, "pivot_template.xlsx")
    output_report_path = os.path.join(project_root, "output_report.xlsx")

    print(f"\n{'='*60}")
    print(f"  Marketplace Analytics Automation System")
    print(f"  Input  : {file_path}")
    print(f"  Template: {template_path}")
    print(f"  Output : {output_report_path}")
    print(f"{'='*60}\n")

    # Step 1 — Load raw sheets (header=None, dtype=str)
    raw_sheets = load_raw_sheets(file_path)

    enriched_sheets = {}
    for sheet_name, raw_df in raw_sheets.items():

        # Step 2 — Clean: detect header row, normalize columns, drop empties
        clean_df = clean(raw_df, sheet_name=sheet_name)

        # Step 3 — Standardize: map to Universal Schema, derive cols, cast types
        std_df = standardize(clean_df, sheet_name=sheet_name)

        # Step 4 — KPIs: append ctr, cpc, cpm, atcr, cvr, proas, aov
        kpi_df = calculate_kpis(std_df, sheet_name=sheet_name)

        # Step 5 — Weeks: append 'week' and 'week_range' if span > 30 days
        final_df = add_week_columns(kpi_df, sheet_name=sheet_name)
        enriched_sheets[sheet_name] = final_df

        week_cols = [c for c in ("week", "week_range") if c in final_df.columns]
        print(
            f"  [main] '{sheet_name}' enriched: "
            f"{len(final_df)} rows × {len(final_df.columns)} cols | "
            f"week columns: {week_cols or 'skipped (≤ 30 days)'}\n"
        )

    # Step 6 — Build the Zepto pivot source dataset (rows) from processed frames.
    zepto_frames: list[pd.DataFrame] = []
    for df in enriched_sheets.values():
        if df.empty or "channel" not in df.columns:
            continue
        # The standardized data sets a constant channel value per row.
        if (df["channel"] == "Zepto").any():
            zepto_frames.append(df[df["channel"] == "Zepto"].copy())

    if not zepto_frames:
        raise ValueError(
            "[Main] No Zepto data found in the input workbook. "
            "Cannot update DATA_ZEPTO_TABLE in the pivot template."
        )

    zepto_df = pd.concat(zepto_frames, ignore_index=True, sort=False)

    # Step 7 — Overwrite DATA_ZEPTO_TABLE rows inside pivot_template.xlsx
    #          and save as NEW: output_report.xlsx
    write_zepto_into_pivot_template(
        template_path=template_path,
        output_report_path=output_report_path,
        zepto_df=zepto_df,
    )

    print(f"\n{'='*60}")
    print("  DONE — Zepto pivot data updated in output_report.xlsx")
    print(f"  Open '{os.path.basename(output_report_path)}' in Excel.")
    print("  Pivot tables should auto-refresh on open (if template options are enabled).")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python main.py <path_to_excel_file>")
        sys.exit(1)

    _file = sys.argv[1]
    main(_file)
