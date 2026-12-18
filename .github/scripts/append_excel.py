import json
import os
import re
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
    "Remarks",
]

DATA_DIR = Path("data")


def get_excel_path(entry: dict) -> Path:
    raw_date = str(entry.get("Date", "")).strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", raw_date):
        date_str = raw_date
    else:
        date_str = datetime.now(timezone.utc).strftime("%Y-%m-%d")
    return DATA_DIR / f"pis_daily_report_{date_str}.xlsx"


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
    excel_path = get_excel_path(entry)
    excel_path.parent.mkdir(parents=True, exist_ok=True)

    if excel_path.exists():
        wb = load_workbook(excel_path)
        ws = wb.active
    else:
        wb = create_workbook()
        ws = wb.active

    timestamp = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    row = [timestamp] + [str(entry.get(col, "")).strip() for col in COLUMNS[1:]]
    ws.append(row)

    wb.save(excel_path)
    print(f"Appended entry to {excel_path} (total rows: {ws.max_row})")


if __name__ == "__main__":
    main()
