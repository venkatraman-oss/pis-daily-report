import json
import os
from datetime import datetime, timezone
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

COLUMNS = [
    "Submitted At (UTC)",
    "Date",
    "In Time",
    "Out Time",
    "PIS Type",
    "Component Type",
    "PIS MAC ID",
    "PIS Location name",
    "Issues Types",
    "Action Taken",
    "PIS Complain Status",
    "PIS Call Status",
    "Fault Component S/N",
    "Spare used if any",
    "Spare S/N number",
    "Team",
]

EXCEL_PATH = Path("data/pis_daily_report.xlsx")


def create_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "PIS Daily Report"

    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    ws.append(COLUMNS)
    for col_idx, title in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = max(len(title) + 6, 18)

    ws.freeze_panes = "A2"
    return wb


def main() -> None:
    raw_payload = os.environ.get("ENTRY_PAYLOAD", "").strip()
    if not raw_payload:
        raise ValueError("ENTRY_PAYLOAD environment variable is empty.")

    entry = json.loads(raw_payload)
    EXCEL_PATH.parent.mkdir(parents=True, exist_ok=True)

    if EXCEL_PATH.exists():
        wb = load_workbook(EXCEL_PATH)
        ws = wb.active
    else:
        wb = create_workbook()
        ws = wb.active

    timestamp = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    row = [timestamp] + [str(entry.get(col, "")).strip() for col in COLUMNS[1:]]
    ws.append(row)

    wb.save(EXCEL_PATH)
    print(f"Appended entry to {EXCEL_PATH} (total rows: {ws.max_row})")


if __name__ == "__main__":
    main()
