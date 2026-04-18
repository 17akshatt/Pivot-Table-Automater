"""
Pivot Template Builder
----------------------
RUN THIS SCRIPT ONCE to generate pivot_template.xlsx.

This script creates an Excel workbook with:
  - One DATA_<CHANNEL> stub sheet per channel (with correct headers + 2 dummy rows)
  - One PIVOT_<CHANNEL> sheet per channel containing a REAL Excel Pivot Table
    pointing at the corresponding DATA sheet Excel Table.

After this script runs:
  1. Open pivot_template.xlsx in Excel.
  2. Right-click any Pivot Table → PivotTable Options → Data tab.
  3. Tick "Refresh data when opening the file".
  4. Save and close.

From then on, every time the automation runs and the analyst opens the
output file, Excel will auto-refresh the pivot tables from the updated
DATA sheets.

Usage:
    python pivot_template_builder.py

Output:
    pivot_template.xlsx  (created in the same directory as this script)
"""

from __future__ import annotations

import os

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

# Pivot table XML builder — uses openpyxl's pivot classes.
from openpyxl.pivot.table import (
    PivotTableDefinition,
    Location,
    DataField,
    PivotField,
)
from openpyxl.pivot.cache import (
    PivotCache,
    CacheSource,
    WorksheetSource,
    CacheFields,
    CacheField,
)


# ---------------------------------------------------------------------------
# Schema: all columns that will appear in DATA sheets
# ---------------------------------------------------------------------------

ALL_COLUMNS: list[str] = [
    "date", "channel", "ad_type", "campaign_name", "keyword",
    "impressions", "clicks", "atc", "orders", "sales", "spend",
    "ctr", "cpc", "cpm", "atcr", "cvr", "proas", "aov",
    "week", "week_range",
]

# Human-readable header labels (same as excel_pivot_writer._display_header)
_LABELS: dict[str, str] = {
    "campaign_name": "Campaign Name",
    "ad_type":       "Ad Type",
    "week_range":    "Week Range",
    "ctr":           "CTR (%)",
    "cpc":           "CPC",
    "cpm":           "CPM",
    "atcr":          "ATCR (%)",
    "cvr":           "CVR (%)",
    "proas":         "PROAS",
    "aov":           "AOV",
}

def _label(col: str) -> str:
    return _LABELS.get(col.lower(), col.replace("_", " ").title())


# Numeric VALUE columns for the pivot (raw + KPI).
_VALUE_COLUMNS: list[str] = [
    "impressions", "clicks", "atc", "orders", "sales", "spend",
    "ctr", "cpc", "cpm", "atcr", "cvr", "proas", "aov",
]

# Aggregation function per value column (SUM for raws, AVERAGE for KPIs).
_RAW_METRICS = {"impressions", "clicks", "atc", "orders", "sales", "spend"}

def _aggfunc(col: str) -> str:
    return "sum" if col in _RAW_METRICS else "average"


# Channel config: channel → (DATA sheet, table name, PIVOT sheet)
_CHANNELS: list[tuple[str, str, str, str]] = [
    ("Zepto",   "DATA_ZEPTO",   "DATA_ZEPTO_TABLE",   "PIVOT_ZEPTO"),
    ("Blinkit", "DATA_BLINKIT", "tbl_blinkit", "PIVOT_BLINKIT_CAMPAIGN"),
    ("Swiggy",  "DATA_SWIGGY",  "tbl_swiggy",  "PIVOT_SWIGGY"),
]

# Styling constants (mirrors excel_pivot_writer)
_HEADER_FONT = Font(bold=True, color="FFFFFF")
_HEADER_FILL = PatternFill(fill_type="solid", fgColor="2E75B6")
_HEADER_ALIGN = Alignment(horizontal="center", vertical="center")
_TABLE_STYLE = TableStyleInfo(
    name="TableStyleMedium9",
    showRowStripes=True,
)


# ---------------------------------------------------------------------------
# Main builder
# ---------------------------------------------------------------------------

def build_template(output_path: str) -> None:
    wb = Workbook()
    wb.remove(wb.active)  # remove the default blank sheet

    for channel_name, data_sheet, table_name, pivot_sheet in _CHANNELS:
        # 1. Create DATA stub sheet with headers + 2 dummy rows.
        data_ws = wb.create_sheet(title=data_sheet)
        _write_stub_data_sheet(data_ws, table_name)

        # 2. Create PIVOT sheet with a real PivotTableDefinition.
        pivot_ws = wb.create_sheet(title=pivot_sheet)
        _write_pivot_sheet(wb, data_ws, pivot_ws, table_name, data_sheet)

    # Also create a Blinkit keyword pivot sheet.
    blinkit_data_ws = wb[_CHANNELS[1][0].replace("Blinkit", "DATA_BLINKIT")
                         ] if "DATA_BLINKIT" in wb.sheetnames else None
    if blinkit_data_ws is None:
        blinkit_data_ws = wb["DATA_BLINKIT"]

    keyword_pivot_ws = wb.create_sheet(title="PIVOT_BLINKIT_KEYWORD")
    _write_pivot_sheet(
        wb, blinkit_data_ws, keyword_pivot_ws,
        "tbl_blinkit", "DATA_BLINKIT",
        row_fields=["campaign_name", "keyword"],
    )

    wb.save(output_path)
    print(f"\n[TemplateBuilder] pivot_template.xlsx saved: {output_path}")
    print(
        "\nNEXT STEPS:\n"
        "  1. Open pivot_template.xlsx in Excel.\n"
        "  2. Right-click any Pivot Table → PivotTable Options → Data tab.\n"
        "  3. Tick 'Refresh data when opening the file'.\n"
        "  4. Save and close.\n"
        "  The template is now ready. Analysts will use their working .xlsx file.\n"
    )


# ---------------------------------------------------------------------------
# Stub DATA sheet
# ---------------------------------------------------------------------------

def _write_stub_data_sheet(ws: Worksheet, table_name: str) -> None:
    """
    Write column headers + 2 dummy data rows, then register as Excel Table.
    The stub rows are required so Excel can resolve the pivot table source
    range at file-open time; the automation will overwrite them with real data.
    """
    headers = [_label(c) for c in ALL_COLUMNS]
    num_cols = len(headers)

    # Header row
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font      = _HEADER_FONT
        cell.fill      = _HEADER_FILL
        cell.alignment = _HEADER_ALIGN
        ws.column_dimensions[get_column_letter(col_idx)].width = max(len(header) + 4, 12)

    # 2 stub data rows so the table range is non-trivial.
    stub_row = ["2025-01-01", "Zepto", "SP", "Sample Campaign", "",
                0, 0, 0, 0, 0, 0,
                0, 0, 0, 0, 0, 0, 0,
                "Week 1", "Jan 01 - Jan 07"]
    for r in range(2, 4):
        for col_idx, val in enumerate(stub_row, start=1):
            ws.cell(row=r, column=col_idx, value=val)

    # Register Excel Table.
    last_col = get_column_letter(num_cols)
    tbl = Table(displayName=table_name, ref=f"A1:{last_col}3")
    tbl.tableStyleInfo = _TABLE_STYLE
    ws.add_table(tbl)
    ws.freeze_panes = "A2"


# ---------------------------------------------------------------------------
# Pivot sheet builder
# ---------------------------------------------------------------------------

def _write_pivot_sheet(
    wb: Workbook,
    data_ws: Worksheet,
    pivot_ws: Worksheet,
    table_name: str,
    data_sheet_name: str,
    row_fields: list[str] | None = None,
) -> None:
    """
    Create a PivotTableDefinition on pivot_ws sourced from data_ws.

    row_fields: list of column names to use as Row labels.
                Defaults to ['campaign_name'].
    """
    if row_fields is None:
        row_fields = ["campaign_name"]

    all_field_labels = [_label(c) for c in ALL_COLUMNS]

    # Build PivotCache pointing at the DATA sheet table.
    cache_source = CacheSource(
        type="worksheet",
        worksheetSource=WorksheetSource(
            name=table_name,
            sheet=data_sheet_name,
        ),
    )

    cache_fields_list = CacheFields(
        cacheField=[
            CacheField(name=_label(col), numFmtId=0)
            for col in ALL_COLUMNS
        ]
    )

    pivot_cache = PivotCache(
        cacheId=1,
        cacheDefinition=None,  # resolved at save time by openpyxl
    )
    pivot_cache.cacheSource = cache_source
    pivot_cache.cacheFields = cache_fields_list
    wb.pivot_caches = getattr(wb, "pivot_caches", [])
    wb.pivot_caches.append(pivot_cache)

    # Determine row field indices in the ALL_COLUMNS list.
    row_field_indices = [ALL_COLUMNS.index(f) for f in row_fields if f in ALL_COLUMNS]

    # Value field indices: all _VALUE_COLUMNS.
    value_field_indices = [ALL_COLUMNS.index(c) for c in _VALUE_COLUMNS if c in ALL_COLUMNS]

    # Build PivotFields list (one per column; mark row fields and value fields).
    pivot_fields = []
    for col in ALL_COLUMNS:
        col_idx = ALL_COLUMNS.index(col)
        if col in row_fields:
            pf = PivotField(axis="axisRow", showAll=False)
        elif col in _VALUE_COLUMNS:
            pf = PivotField(dataField=True, showAll=False)
        else:
            pf = PivotField(showAll=False)
        pivot_fields.append(pf)

    # DataFields (value fields shown in pivot).
    data_fields = [
        DataField(
            name=_label(col),
            fld=ALL_COLUMNS.index(col),
            subtotal=_aggfunc(col),
            numFmtId=_numfmt_id(col),
        )
        for col in _VALUE_COLUMNS
        if col in ALL_COLUMNS
    ]

    # Location: pivot table placed starting at A3 on the pivot sheet.
    location = Location(
        ref="A3",
        firstHeaderRow=1,
        firstDataRow=2,
        firstDataCol=1,
    )

    pivot_table = PivotTableDefinition(
        name=f"PivotTable_{pivot_ws.title}",
        cacheId=1,
        dataOnRows=False,
        location=location,
        pivotFields=pivot_fields,
        rowFields=[r for r in row_field_indices],
        dataFields=data_fields,
        rowHeaderCaption="",
        colHeaderCaption="Values",
        showDrill=True,
        useAutoFormatting=True,
        indent=0,
        compact=False,
        compactData=False,
        outline=False,
        outlineData=False,
    )

    pivot_ws.add_pivot(pivot_table)
    pivot_ws.freeze_panes = "A4"

    # Label the pivot sheet.
    pivot_ws["A1"] = f"{pivot_ws.title.replace('PIVOT_', '')} — Pivot Table"
    pivot_ws["A1"].font = Font(bold=True, size=12)
    pivot_ws["A2"] = "Refresh: Data tab → Refresh All"
    pivot_ws["A2"].font = Font(italic=True, color="888888")


def _numfmt_id(col: str) -> int:
    """Return an Excel built-in numFmtId for each column type."""
    if col in {"ctr", "cvr", "atcr"}:
        return 10   # 0.00%  (we adjust display in data sheet)
    if col in {"spend", "sales", "cpc", "cpm", "aov"}:
        return 4    # #,##0.00
    if col in {"impressions", "clicks", "orders", "atc"}:
        return 3    # #,##0
    return 0        # General


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    script_dir   = os.path.dirname(os.path.abspath(__file__))
    output_path  = os.path.join(script_dir, "pivot_template.xlsx")
    build_template(output_path)
