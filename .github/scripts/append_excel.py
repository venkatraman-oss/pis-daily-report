import json
import os
import re
from collections import defaultdict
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
SUMMARY_PATH = DATA_DIR / "pis_summary_report.xlsx"

HEADER_FILL = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TOTAL_FILL = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
TOTAL_FONT = Font(bold=True)


def get_excel_path(entry: dict) -> Path:
    raw_date = str(entry.get("Date", "")).strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", raw_date):
        date_str = raw_date
    else:
        date_str = datetime.now(timezone.utc).strftime("%Y-%m-%d")
    return DATA_DIR / f"pis_daily_report_{date_str}.xlsx"


def style_sheet(ws, headers: list[str], numeric_cols: set[int] | None = None, total_row: bool = False) -> None:
    ws.freeze_panes = "A2"
    for col_idx, title in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for col_idx in range(1, len(headers) + 1):
        max_len = max(
            (len(str(ws.cell(row=r, column=col_idx).value or "")) for r in range(1, ws.max_row + 1)),
            default=10,
        )
        col_letter = ws.cell(row=1, column=col_idx).column_letter
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 48)

    if numeric_cols:
        for r in range(2, ws.max_row + 1):
            for c in numeric_cols:
                ws.cell(row=r, column=c).alignment = Alignment(horizontal="center")

    if total_row and ws.max_row >= 2:
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=ws.max_row, column=c)
            cell.fill = TOTAL_FILL
            cell.font = TOTAL_FONT


def create_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "PIS Daily Report"
    ws.append(COLUMNS)
    style_sheet(ws, COLUMNS)
    return wb


def load_all_entries() -> list[dict]:
    entries: list[dict] = []
    for path in sorted(DATA_DIR.glob("pis_daily_report_*.xlsx")):
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        headers = [str(h or "").strip() for h in rows[0]]
        for r in rows[1:]:
            if not any(r):
                continue
            item = {headers[i]: ("" if i >= len(r) or r[i] is None else str(r[i]).strip()) for i in range(len(headers))}
            entries.append(item)
    return entries


def contains_token(value: str, token: str) -> bool:
    tokens = [t.strip().lower() for t in value.split(",") if t.strip()]
    return token.lower() in tokens


def build_summary_workbook(entries: list[dict]) -> None:
    wb = Workbook()

    # 1. Person Performance
    ws_person = wb.active
    ws_person.title = "Person Performance"
    person_headers = [
        "Team Member",
        "Total Entries",
        "Completed",
        "Inprogress",
        "Pending",
        "Hold",
        "Call Open",
        "Call Closed",
        "Completion Rate (%)",
    ]
    ws_person.append(person_headers)

    person_stats: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))
    for e in entries:
        team = e.get("Team") or "Unassigned"
        c_status = e.get("PIS Complain Status", "")
        call_status = e.get("PIS Call Status", "")
        s = person_stats[team]
        s["total"] += 1
        if contains_token(c_status, "Completed"):
            s["completed"] += 1
        if contains_token(c_status, "Inprogress"):
            s["inprogress"] += 1
        if contains_token(c_status, "Pending"):
            s["pending"] += 1
        if contains_token(c_status, "Hold"):
            s["hold"] += 1
        if contains_token(call_status, "Open"):
            s["open"] += 1
        if contains_token(call_status, "Close"):
            s["close"] += 1

    totals = defaultdict(int)
    for person in sorted(person_stats.keys()):
        s = person_stats[person]
        rate = round((s["completed"] / s["total"]) * 100, 1) if s["total"] else 0.0
        ws_person.append([
            person,
            s["total"],
            s["completed"],
            s["inprogress"],
            s["pending"],
            s["hold"],
            s["open"],
            s["close"],
            rate,
        ])
        for k in ("total", "completed", "inprogress", "pending", "hold", "open", "close"):
            totals[k] += s[k]

    total_rate = round((totals["completed"] / totals["total"]) * 100, 1) if totals["total"] else 0.0
    ws_person.append([
        "TOTAL",
        totals["total"],
        totals["completed"],
        totals["inprogress"],
        totals["pending"],
        totals["hold"],
        totals["open"],
        totals["close"],
        total_rate,
    ])
    style_sheet(ws_person, person_headers, numeric_cols={2, 3, 4, 5, 6, 7, 8, 9}, total_row=True)

    # 2. PIS Stability Progress
    ws_pis = wb.create_sheet("PIS Stability Progress")
    pis_headers = [
        "PIS MAC ID",
        "PIS Location name",
        "PIS Type",
        "Total Incidents",
        "Completed",
        "Open Calls",
        "Last Issue Type",
        "Last Action Taken",
        "Last Complain Status",
        "Last Call Status",
        "Last Reported Date",
    ]
    ws_pis.append(pis_headers)

    pis_stats: dict[str, dict] = {}
    for e in entries:
        mac = e.get("PIS MAC ID") or "Unknown"
        rec = pis_stats.setdefault(mac, {
            "location": "",
            "pis_type": "",
            "total": 0,
            "completed": 0,
            "open": 0,
            "last_issue": "",
            "last_action": "",
            "last_cstatus": "",
            "last_call": "",
            "last_date": "",
        })
        rec["total"] += 1
        if contains_token(e.get("PIS Complain Status", ""), "Completed"):
            rec["completed"] += 1
        if contains_token(e.get("PIS Call Status", ""), "Open"):
            rec["open"] += 1
        rec["location"] = e.get("PIS Location name") or rec["location"]
        rec["pis_type"] = e.get("PIS Type") or rec["pis_type"]
        rec["last_issue"] = e.get("Issues Types") or rec["last_issue"]
        rec["last_action"] = e.get("Action Taken") or rec["last_action"]
        rec["last_cstatus"] = e.get("PIS Complain Status") or rec["last_cstatus"]
        rec["last_call"] = e.get("PIS Call Status") or rec["last_call"]
        rec["last_date"] = e.get("Date") or rec["last_date"]

    for mac, rec in sorted(pis_stats.items(), key=lambda kv: (-kv[1]["total"], kv[0])):
        ws_pis.append([
            mac,
            rec["location"],
            rec["pis_type"],
            rec["total"],
            rec["completed"],
            rec["open"],
            rec["last_issue"],
            rec["last_action"],
            rec["last_cstatus"],
            rec["last_call"],
            rec["last_date"],
        ])
    style_sheet(ws_pis, pis_headers, numeric_cols={4, 5, 6, 11})

    # 3. Daily Summary (Status)
    ws_daily_status = wb.create_sheet("Daily Summary (Status)")
    ds_headers = ["Date", "Total Entries", "Completed", "Inprogress", "Pending", "Hold", "Call Open", "Call Closed"]
    ws_daily_status.append(ds_headers)

    daily_status: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))
    for e in entries:
        d = e.get("Date") or "Unknown"
        s = daily_status[d]
        s["total"] += 1
        c_status = e.get("PIS Complain Status", "")
        call_status = e.get("PIS Call Status", "")
        if contains_token(c_status, "Completed"):
            s["completed"] += 1
        if contains_token(c_status, "Inprogress"):
            s["inprogress"] += 1
        if contains_token(c_status, "Pending"):
            s["pending"] += 1
        if contains_token(c_status, "Hold"):
            s["hold"] += 1
        if contains_token(call_status, "Open"):
            s["open"] += 1
        if contains_token(call_status, "Close"):
            s["close"] += 1

    for d in sorted(daily_status.keys(), reverse=True):
        s = daily_status[d]
        ws_daily_status.append([d, s["total"], s["completed"], s["inprogress"], s["pending"], s["hold"], s["open"], s["close"]])
    style_sheet(ws_daily_status, ds_headers, numeric_cols={2, 3, 4, 5, 6, 7, 8})

    # 4. Daily Summary (PIS Type)
    ws_daily_type = wb.create_sheet("Daily Summary (PIS Type)")
    dt_headers = ["Date", "Type A 10 Line", "Type B 4 Line", "Type C 2 Line", "Unspecified", "Total"]
    ws_daily_type.append(dt_headers)

    daily_type: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))
    for e in entries:
        d = e.get("Date") or "Unknown"
        pt = e.get("PIS Type") or "Unspecified"
        if pt not in ("Type A 10 Line", "Type B 4 Line", "Type C 2 Line"):
            pt = "Unspecified"
        daily_type[d][pt] += 1
        daily_type[d]["Total"] += 1

    for d in sorted(daily_type.keys(), reverse=True):
        s = daily_type[d]
        ws_daily_type.append([
            d,
            s["Type A 10 Line"],
            s["Type B 4 Line"],
            s["Type C 2 Line"],
            s["Unspecified"],
            s["Total"],
        ])
    style_sheet(ws_daily_type, dt_headers, numeric_cols={2, 3, 4, 5, 6})

    wb.save(SUMMARY_PATH)
    print(f"Updated multi-sheet summary workbook: {SUMMARY_PATH}")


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

    all_entries = load_all_entries()
    build_summary_workbook(all_entries)


if __name__ == "__main__":
    main()
