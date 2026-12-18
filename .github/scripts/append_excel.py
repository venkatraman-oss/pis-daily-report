import json
import os
import re
from collections import defaultdict
from datetime import datetime, timezone
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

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

ISSUE_TYPES = [
    "EB issues LT point no power",
    "Area Power shutdown",
    "Exe file failure",
    "Full Led Blinking",
    "LAN Cable issues",
    "MTC scrolling struck",
    "Network issues",
    "RCCB breaker tripped",
    "GCC related work",
    "UPS fault",
    "Route Verification",
]

DATA_DIR = Path("data")
SUMMARY_PATH = DATA_DIR / "pis_summary_report.xlsx"

THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)

TITLE_FILL = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
TITLE_FONT = Font(color="38BDF8", bold=True, size=13)
HEADER_FILL = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=10)
ZEBRA_EVEN = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
ZEBRA_ODD = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
TOTAL_FONT = Font(color="1E3A8A", bold=True, size=10)

STATUS_STYLES = {
    "completed": (PatternFill("DCFCE7", "DCFCE7", "solid"), Font(color="166534", bold=True)),
    "close": (PatternFill("DCFCE7", "DCFCE7", "solid"), Font(color="166534", bold=True)),
    "inprogress": (PatternFill("DBEAFE", "DBEAFE", "solid"), Font(color="1E40AF", bold=True)),
    "pending": (PatternFill("FEF3C7", "FEF3C7", "solid"), Font(color="92400E", bold=True)),
    "hold": (PatternFill("FEE2E2", "FEE2E2", "solid"), Font(color="991B1B", bold=True)),
    "open": (PatternFill("FEE2E2", "FEE2E2", "solid"), Font(color="991B1B", bold=True)),
}

KPI_PALETTE = [
    ("1D4ED8", "EFF6FF"),
    ("047857", "ECFDF5"),
    ("B45309", "FFFBEB"),
    ("B91C1C", "FEF2F2"),
    ("6D28D9", "F5F3FF"),
]


def get_excel_path(entry: dict) -> Path:
    raw_date = str(entry.get("Date", "")).strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", raw_date):
        date_str = raw_date
    else:
        date_str = datetime.now(timezone.utc).strftime("%Y-%m-%d")
    return DATA_DIR / f"pis_daily_report_{date_str}.xlsx"


def add_title_and_kpis(ws, title: str, kpis: list[tuple[str, str | int | float]], span_cols: int) -> int:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(span_cols, 6))
    t_cell = ws.cell(row=1, column=1, value=title)
    t_cell.fill = TITLE_FILL
    t_cell.font = TITLE_FONT
    t_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    col = 1
    for idx, (label, val) in enumerate(kpis):
        fg, bg = KPI_PALETTE[idx % len(KPI_PALETTE)]
        lbl_cell = ws.cell(row=3, column=col, value=label)
        lbl_cell.fill = PatternFill(start_color=fg, end_color=fg, fill_type="solid")
        lbl_cell.font = Font(color="FFFFFF", bold=True, size=9)
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center")
        lbl_cell.border = THIN_BORDER

        val_cell = ws.cell(row=4, column=col, value=val)
        val_cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
        val_cell.font = Font(color=fg, bold=True, size=14)
        val_cell.alignment = Alignment(horizontal="center", vertical="center")
        val_cell.border = THIN_BORDER
        col += 1

    ws.row_dimensions[3].height = 20
    ws.row_dimensions[4].height = 28
    return 6  # Table starts at row 6


def style_table(
    ws,
    header_row: int,
    headers: list[str],
    numeric_cols: set[int] | None = None,
    status_cols: set[int] | None = None,
    total_row: bool = False,
    heat_cols: set[int] | None = None,
) -> None:
    ws.freeze_panes = f"A{header_row + 1}"
    ws.row_dimensions[header_row].height = 24
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=header_row, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    for r in range(header_row + 1, ws.max_row + 1):
        is_total = total_row and r == ws.max_row
        row_fill = TOTAL_FILL if is_total else (ZEBRA_EVEN if r % 2 == 0 else ZEBRA_ODD)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = THIN_BORDER
            cell.fill = row_fill
            if is_total:
                cell.font = TOTAL_FONT
            if numeric_cols and c in numeric_cols:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            if status_cols and c in status_cols and not is_total:
                key = str(cell.value or "").strip().lower()
                if key in STATUS_STYLES:
                    cell.fill, cell.font = STATUS_STYLES[key]
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            if heat_cols and c in heat_cols and not is_total:
                try:
                    if int(cell.value or 0) > 0:
                        cell.fill = PatternFill("FED7AA", "FED7AA", "solid")
                        cell.font = Font(color="9A3412", bold=True)
                except (TypeError, ValueError):
                    pass

    for col_idx in range(1, len(headers) + 1):
        max_len = max(
            (len(str(ws.cell(row=r, column=col_idx).value or "")) for r in range(header_row, ws.max_row + 1)),
            default=10,
        )
        col_letter = ws.cell(row=header_row, column=col_idx).column_letter
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 44)


def create_daily_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "PIS Daily Report"
    ws.append(COLUMNS)
    style_table(ws, 1, COLUMNS, status_cols={11, 12})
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


def add_bar_chart(ws, title: str, min_col: int, max_col: int, min_row: int, max_row: int, cat_col: int, anchor: str) -> None:
    if max_row <= min_row:
        return
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = title
    chart.y_axis.title = "Count"
    data = Reference(ws, min_col=min_col, min_row=min_row, max_col=max_col, max_row=max_row)
    cats = Reference(ws, min_col=cat_col, min_row=min_row + 1, max_row=max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.width = 18
    chart.height = 10
    ws.add_chart(chart, anchor)


def build_summary_workbook(entries: list[dict]) -> None:
    wb = Workbook()

    total_entries = len(entries)
    total_completed = sum(1 for e in entries if contains_token(e.get("PIS Complain Status", ""), "Completed"))
    total_open = sum(1 for e in entries if contains_token(e.get("PIS Call Status", ""), "Open"))
    overall_rate = round((total_completed / total_entries) * 100, 1) if total_entries else 0.0

    # 1. Person Performance (KPIs + Table + Chart)
    ws_person = wb.active
    ws_person.title = "Person Performance"
    ws_person.sheet_properties.tabColor = "2563EB"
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
    start_row = add_title_and_kpis(
        ws_person,
        "PIS DAILY REPORT — PERSON-WISE PROGRESS & KPIs",
        [
            ("TOTAL REPORTS", total_entries),
            ("COMPLETED", total_completed),
            ("OPEN CALLS", total_open),
            ("COMPLETION %", f"{overall_rate}%"),
        ],
        len(person_headers),
    )
    ws_person.append([])
    for c_idx, h in enumerate(person_headers, start=1):
        ws_person.cell(row=start_row, column=c_idx, value=h)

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
    cur_row = start_row + 1
    for person in sorted(person_stats.keys()):
        s = person_stats[person]
        rate = round((s["completed"] / s["total"]) * 100, 1) if s["total"] else 0.0
        vals = [person, s["total"], s["completed"], s["inprogress"], s["pending"], s["hold"], s["open"], s["close"], rate]
        for c_idx, v in enumerate(vals, start=1):
            ws_person.cell(row=cur_row, column=c_idx, value=v)
        cur_row += 1
        for k in ("total", "completed", "inprogress", "pending", "hold", "open", "close"):
            totals[k] += s[k]

    total_vals = ["TOTAL", totals["total"], totals["completed"], totals["inprogress"], totals["pending"], totals["hold"], totals["open"], totals["close"], overall_rate]
    for c_idx, v in enumerate(total_vals, start=1):
        ws_person.cell(row=cur_row, column=c_idx, value=v)

    style_table(ws_person, start_row, person_headers, numeric_cols={2, 3, 4, 5, 6, 7, 8, 9}, total_row=True)
    add_bar_chart(ws_person, "Person-wise Progress (Total vs Completed)", 2, 3, start_row, cur_row - 1, 1, f"A{cur_row + 2}")

    # 2. PIS Stability Progress (PIS vs Issue Type Matrix + KPIs + Chart)
    ws_pis = wb.create_sheet("PIS Stability Progress")
    ws_pis.sheet_properties.tabColor = "059669"
    pis_headers = [
        "PIS MAC ID",
        "PIS Location name",
        "PIS Type",
        "Total Incidents",
        *ISSUE_TYPES,
        "Other Issue",
        "Last Status",
        "Last Date",
    ]
    pis_stats: dict[str, dict] = {}
    for e in entries:
        mac = e.get("PIS MAC ID") or "Unknown"
        rec = pis_stats.setdefault(mac, {
            "location": "",
            "pis_type": "",
            "total": 0,
            "issues": defaultdict(int),
            "last_status": "",
            "last_date": "",
        })
        rec["total"] += 1
        issue = e.get("Issues Types", "").strip()
        if issue in ISSUE_TYPES:
            rec["issues"][issue] += 1
        elif issue:
            rec["issues"]["Other Issue"] += 1
        rec["location"] = e.get("PIS Location name") or rec["location"]
        rec["pis_type"] = e.get("PIS Type") or rec["pis_type"]
        rec["last_status"] = e.get("PIS Complain Status") or rec["last_status"]
        rec["last_date"] = e.get("Date") or rec["last_date"]

    repeat_units = sum(1 for r in pis_stats.values() if r["total"] > 1)
    pis_start = add_title_and_kpis(
        ws_pis,
        "PIS STABILITY PROGRESS — PIS UNIT vs ISSUE TYPE",
        [
            ("UNIQUE PIS UNITS", len(pis_stats)),
            ("TOTAL INCIDENTS", total_entries),
            ("REPEAT FAULTS (>1)", repeat_units),
            ("OPEN CALLS", total_open),
        ],
        len(pis_headers),
    )
    for c_idx, h in enumerate(pis_headers, start=1):
        ws_pis.cell(row=pis_start, column=c_idx, value=h)

    cur_row = pis_start + 1
    for mac, rec in sorted(pis_stats.items(), key=lambda kv: (-kv[1]["total"], kv[0])):
        row_vals = [
            mac,
            rec["location"],
            rec["pis_type"],
            rec["total"],
            *[rec["issues"][it] for it in ISSUE_TYPES],
            rec["issues"]["Other Issue"],
            rec["last_status"],
            rec["last_date"],
        ]
        for c_idx, v in enumerate(row_vals, start=1):
            ws_pis.cell(row=cur_row, column=c_idx, value=v)
        cur_row += 1

    issue_col_indices = set(range(5, 5 + len(ISSUE_TYPES) + 1))
    style_table(
        ws_pis,
        pis_start,
        pis_headers,
        numeric_cols={4, *issue_col_indices, len(pis_headers)},
        status_cols={len(pis_headers) - 1},
        heat_cols=issue_col_indices,
    )
    add_bar_chart(ws_pis, "Top PIS Units by Total Incidents", 4, 4, pis_start, min(cur_row - 1, pis_start + 15), 1, f"A{cur_row + 2}")

    # 3. Daily Summary (Status)
    ws_daily_status = wb.create_sheet("Daily Summary (Status)")
    ws_daily_status.sheet_properties.tabColor = "D97706"
    ds_headers = ["Date", "Total Entries", "Completed", "Inprogress", "Pending", "Hold", "Call Open", "Call Closed"]
    ds_start = add_title_and_kpis(
        ws_daily_status,
        "DAILY SUMMARY — BY COMPLAINT & CALL STATUS",
        [("TOTAL DAYS", len({e.get('Date') for e in entries if e.get('Date')})), ("TOTAL ENTRIES", total_entries), ("COMPLETED", total_completed)],
        len(ds_headers),
    )
    for c_idx, h in enumerate(ds_headers, start=1):
        ws_daily_status.cell(row=ds_start, column=c_idx, value=h)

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

    cur_row = ds_start + 1
    for d in sorted(daily_status.keys(), reverse=True):
        s = daily_status[d]
        for c_idx, v in enumerate([d, s["total"], s["completed"], s["inprogress"], s["pending"], s["hold"], s["open"], s["close"]], start=1):
            ws_daily_status.cell(row=cur_row, column=c_idx, value=v)
        cur_row += 1
    style_table(ws_daily_status, ds_start, ds_headers, numeric_cols={2, 3, 4, 5, 6, 7, 8})
    add_bar_chart(ws_daily_status, "Daily Complaint Status Summary", 3, 6, ds_start, cur_row - 1, 1, f"A{cur_row + 2}")

    # 4. Daily Summary (PIS Type)
    ws_daily_type = wb.create_sheet("Daily Summary (PIS Type)")
    ws_daily_type.sheet_properties.tabColor = "7C3AED"
    dt_headers = ["Date", "Type A 10 Line", "Type B 4 Line", "Type C 2 Line", "Unspecified", "Total"]
    dt_start = add_title_and_kpis(
        ws_daily_type,
        "DAILY SUMMARY — BY PIS TYPE",
        [("TOTAL DAYS", len({e.get('Date') for e in entries if e.get('Date')})), ("TOTAL ENTRIES", total_entries)],
        len(dt_headers),
    )
    for c_idx, h in enumerate(dt_headers, start=1):
        ws_daily_type.cell(row=dt_start, column=c_idx, value=h)

    daily_type: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))
    for e in entries:
        d = e.get("Date") or "Unknown"
        pt = e.get("PIS Type") or "Unspecified"
        if pt not in ("Type A 10 Line", "Type B 4 Line", "Type C 2 Line"):
            pt = "Unspecified"
        daily_type[d][pt] += 1
        daily_type[d]["Total"] += 1

    cur_row = dt_start + 1
    for d in sorted(daily_type.keys(), reverse=True):
        s = daily_type[d]
        for c_idx, v in enumerate([d, s["Type A 10 Line"], s["Type B 4 Line"], s["Type C 2 Line"], s["Unspecified"], s["Total"]], start=1):
            ws_daily_type.cell(row=cur_row, column=c_idx, value=v)
        cur_row += 1
    style_table(ws_daily_type, dt_start, dt_headers, numeric_cols={2, 3, 4, 5, 6})
    add_bar_chart(ws_daily_type, "Daily Breakdown by PIS Type", 2, 4, dt_start, cur_row - 1, 1, f"A{cur_row + 2}")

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
        wb = create_daily_workbook()
        ws = wb.active

    timestamp = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    row = [timestamp] + [str(entry.get(col, "")).strip() for col in COLUMNS[1:]]
    ws.append(row)
    style_table(ws, 1, COLUMNS, status_cols={11, 12})

    wb.save(excel_path)
    print(f"Appended entry to {excel_path} (total rows: {ws.max_row})")

    all_entries = load_all_entries()
    build_summary_workbook(all_entries)


if __name__ == "__main__":
    main()
