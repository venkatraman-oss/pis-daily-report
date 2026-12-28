import json
import os
import re
from collections import defaultdict
from datetime import datetime, timedelta, timezone
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

COLUMNS = [
    "Submitted At (IST)",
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
    "Engineer Names",
    "Remarks",
    "Work Type",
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
    "P10 card",
    "FRC cable",
    "PM",
]

DATA_DIR = Path("data")
MASTER_EXCEL_PATH = DATA_DIR / "pis_daily_report.xlsx"
SUMMARY_PATH = DATA_DIR / "pis_summary_report.xlsx"

THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)
TOTAL_BORDER = Border(
    top=Side(style="medium", color="1E3A5F"),
    bottom=Side(style="double", color="1E3A5F"),
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
)

# Reference-matched palette
NAVY_TITLE_FILL = PatternFill(start_color="162B4D", end_color="162B4D", fill_type="solid")
NAVY_SUB_FILL = PatternFill(start_color="234070", end_color="234070", fill_type="solid")
NAVY_HDR_FILL = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
TEAL_HDR_FILL = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
CREAM_FILL = PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid")
WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")

TITLE_FONT = Font(color="FFFFFF", bold=True, size=13)
SUB_FONT = Font(color="E2E8F0", italic=True, size=9.5)
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
BLUE_VAL_FONT = Font(color="1D4ED8", size=10)
BOLD_FONT = Font(color="0F172A", bold=True, size=10)
POS_FONT = Font(color="15803D", bold=True, size=10)
NEG_FONT = Font(color="B91C1C", bold=True, size=10)

STATUS_STYLES = {
    "completed": (PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid"), Font(color="166534", bold=True)),
    "close": (PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid"), Font(color="166534", bold=True)),
    "inprogress": (PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid"), Font(color="1E40AF", bold=True)),
    "pending": (PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid"), Font(color="92400E", bold=True)),
    "hold": (PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid"), Font(color="991B1B", bold=True)),
    "open": (PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid"), Font(color="991B1B", bold=True)),
}


IST = timezone(timedelta(hours=5, minutes=30))


def get_excel_path(entry: dict) -> Path:
    return MASTER_EXCEL_PATH


def add_banner(ws, title: str, subtitle: str, span_cols: int) -> int:
    end_col = max(span_cols, 6)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_col)

    t = ws.cell(row=1, column=1, value=title)
    t.fill = NAVY_TITLE_FILL
    t.font = TITLE_FONT
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    s = ws.cell(row=2, column=1, value=subtitle)
    s.fill = NAVY_SUB_FILL
    s.font = SUB_FONT
    s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 8
    return 4  # Header row


def style_ref_table(
    ws,
    header_row: int,
    headers: list[str],
    teal_cols: set[int] | None = None,
    cream_cols: set[int] | None = None,
    center_cols: set[int] | None = None,
    bold_cols: set[int] | None = None,
    trend_cols: set[int] | None = None,
    status_cols: set[int] | None = None,
    heat_cols: set[int] | None = None,
    has_total_row: bool = False,
) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = f"A{header_row + 1}"
    ws.row_dimensions[header_row].height = 24

    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=header_row, column=c_idx)
        cell.fill = TEAL_HDR_FILL if (teal_cols and c_idx in teal_cols) else NAVY_HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center" if (center_cols and c_idx in center_cols) else "left", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    for r in range(header_row + 1, ws.max_row + 1):
        ws.row_dimensions[r].height = 20
        is_total = has_total_row and r == ws.max_row
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = TOTAL_BORDER if is_total else THIN_BORDER
            if is_total:
                cell.fill = TOTAL_FILL
                cell.font = BOLD_FONT
            elif cream_cols and c in cream_cols:
                cell.fill = CREAM_FILL
                cell.font = BLUE_VAL_FONT
            else:
                cell.fill = WHITE_FILL
                if bold_cols and c in bold_cols:
                    cell.font = BOLD_FONT

            if center_cols and c in center_cols:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

            if trend_cols and c in trend_cols:
                val_str = str(cell.value or "")
                if val_str.startswith("+"):
                    cell.font = POS_FONT
                elif val_str.startswith("-"):
                    cell.font = NEG_FONT

            if status_cols and c in status_cols and not is_total:
                key = str(cell.value or "").strip().lower()
                if key in STATUS_STYLES:
                    cell.fill, cell.font = STATUS_STYLES[key]
                    cell.alignment = Alignment(horizontal="center", vertical="center")

            if heat_cols and c in heat_cols and not is_total:
                try:
                    if int(cell.value or 0) > 0:
                        cell.fill = CREAM_FILL
                        cell.font = BLUE_VAL_FONT
                except (TypeError, ValueError):
                    pass

    for c_idx in range(1, len(headers) + 1):
        max_len = max(
            (len(str(ws.cell(row=r, column=c_idx).value or "")) for r in range(header_row, ws.max_row + 1)),
            default=10,
        )
        col_letter = ws.cell(row=header_row, column=c_idx).column_letter
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 13), 42)


def add_teal_line_chart(ws, title: str, y_title: str, min_col: int, max_col: int, min_row: int, max_row: int, anchor: str) -> None:
    if max_col < min_col:
        return
    chart = LineChart()
    chart.title = title
    chart.y_axis.title = y_title
    chart.legend = None
    data = Reference(ws, min_col=min_col, min_row=min_row, max_col=max_col, max_row=max_row)
    cats = Reference(ws, min_col=min_col, min_row=min_row, max_col=max_col, max_row=min_row)
    chart.add_data(data, from_rows=True, titles_from_data=False)
    chart.set_categories(cats)
    if chart.series:
        chart.series[0].graphicalProperties.line.solidFill = "0F766E"
        chart.series[0].graphicalProperties.line.width = 28000
    chart.width = 18
    chart.height = 9
    ws.add_chart(chart, anchor)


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
    chart.height = 9
    ws.add_chart(chart, anchor)


def create_daily_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "PIS Daily Report"
    ws.append(COLUMNS)
    style_ref_table(ws, 1, COLUMNS, status_cols={11, 12})
    return wb


def read_entries_from_workbook(path: Path) -> list[dict]:
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    headers = [str(h or "").strip() for h in rows[0]]
    items: list[dict] = []
    for r in rows[1:]:
        if not any(r):
            continue
        item = {headers[i]: ("" if i >= len(r) or r[i] is None else str(r[i]).strip()) for i in range(len(headers))}
        if "Engineer Names" not in item and "Team" in item:
            item["Engineer Names"] = item["Team"]
        items.append(item)
    return items


def load_all_entries() -> list[dict]:
    if MASTER_EXCEL_PATH.exists():
        return read_entries_from_workbook(MASTER_EXCEL_PATH)
    entries: list[dict] = []
    for path in sorted(DATA_DIR.glob("pis_daily_report_*.xlsx")):
        entries.extend(read_entries_from_workbook(path))
    return entries


def contains_token(value: str, token: str) -> bool:
    tokens = [t.strip().lower() for t in value.split(",") if t.strip()]
    return token.lower() in tokens


def build_summary_workbook(entries: list[dict]) -> None:
    wb = Workbook()

    # 1. Performance Trend & Growth Tracker (Reference Format)
    ws_trend = wb.active
    ws_trend.title = "Performance Trend"
    ws_trend.sheet_properties.tabColor = "0F766E"

    all_dates = sorted({e.get("Date", "") for e in entries if e.get("Date")})
    recent_dates = all_dates[-6:] if len(all_dates) > 6 else all_dates
    if not recent_dates:
        recent_dates = [datetime.now(IST).strftime("%Y-%m-%d")]

    hist_dates = recent_dates[:-1]
    curr_date = recent_dates[-1]
    trend_headers = [
        "Engineer Name",
        *hist_dates,
        f"Current ({curr_date})",
        "Overall Avg %",
        "Trend vs Prev",
    ]
    h_row = add_banner(
        ws_trend,
        "PERFORMANCE TREND & KPI GROWTH TRACKER",
        "Track day-over-day completion % across the team. Historical dates in cream; Current (Live) & Trend in teal.",
        len(trend_headers),
    )
    for c_idx, h in enumerate(trend_headers, start=1):
        ws_trend.cell(row=h_row, column=c_idx, value=h)

    teams = sorted({e.get("Engineer Names") or e.get("Team") or "Unassigned" for e in entries})
    per_team_date: dict[str, dict[str, list[bool]]] = defaultdict(lambda: defaultdict(list))
    for e in entries:
        t = e.get("Engineer Names") or e.get("Team") or "Unassigned"
        d = e.get("Date") or curr_date
        per_team_date[t][d].append(contains_token(e.get("PIS Complain Status", ""), "Completed"))

    cur_row = h_row + 1
    for team in teams:
        scores: list[float | None] = []
        for d in recent_dates:
            vals = per_team_date[team].get(d, [])
            scores.append(round((sum(vals) / len(vals)) * 100, 1) if vals else None)

        non_null = [s for s in scores if s is not None]
        avg_score = round(sum(non_null) / len(non_null), 1) if non_null else 0.0
        if len(non_null) >= 2:
            diff = round(non_null[-1] - non_null[-2], 1)
            trend_str = f"+{diff}" if diff >= 0 else f"{diff}"
        else:
            trend_str = "+0.0"

        row_vals = [team, *[s if s is not None else "-" for s in scores], avg_score, trend_str]
        for c_idx, v in enumerate(row_vals, start=1):
            ws_trend.cell(row=cur_row, column=c_idx, value=v)
        cur_row += 1

    # TEAM AVG row
    avg_row_vals: list[str | float] = ["TEAM AVG"]
    date_avgs: list[float] = []
    for d in recent_dates:
        day_vals = [contains_token(e.get("PIS Complain Status", ""), "Completed") for e in entries if (e.get("Date") or curr_date) == d]
        avg_d = round((sum(day_vals) / len(day_vals)) * 100, 1) if day_vals else 0.0
        date_avgs.append(avg_d)
        avg_row_vals.append(avg_d)
    overall_avg = round(sum(date_avgs) / len(date_avgs), 1) if date_avgs else 0.0
    if len(date_avgs) >= 2:
        d_diff = round(date_avgs[-1] - date_avgs[-2], 1)
        t_diff = f"+{d_diff}" if d_diff >= 0 else f"{d_diff}"
    else:
        t_diff = "+0.0"
    avg_row_vals.extend([overall_avg, t_diff])
    for c_idx, v in enumerate(avg_row_vals, start=1):
        ws_trend.cell(row=cur_row, column=c_idx, value=v)

    hist_col_set = set(range(2, 2 + len(hist_dates)))
    curr_col = 2 + len(hist_dates)
    teal_set = {curr_col, curr_col + 1, curr_col + 2}
    center_set = set(range(2, len(trend_headers) + 1))
    style_ref_table(
        ws_trend,
        h_row,
        trend_headers,
        teal_cols=teal_set,
        cream_cols=hist_col_set,
        center_cols=center_set,
        bold_cols={1, curr_col, curr_col + 1},
        trend_cols={curr_col + 2},
        has_total_row=True,
    )
    # Line chart of TEAM AVG progression across dates
    chart_row = cur_row + 2
    if len(recent_dates) >= 1:
        chart = LineChart()
        chart.title = "Team Average KPI Score Progression"
        chart.y_axis.title = "Avg Score (%)"
        chart.legend = None
        data_ref = Reference(ws_trend, min_col=2, min_row=cur_row, max_col=curr_col, max_row=cur_row)
        cats_ref = Reference(ws_trend, min_col=2, min_row=h_row, max_col=curr_col, max_row=h_row)
        chart.add_data(data_ref, from_rows=True, titles_from_data=False)
        chart.set_categories(cats_ref)
        if chart.series:
            chart.series[0].graphicalProperties.line.solidFill = "0F766E"
            chart.series[0].graphicalProperties.line.width = 28000
        chart.width = 18
        chart.height = 9
        ws_trend.add_chart(chart, f"A{chart_row}")

    # 2. Person Performance (Counts + KPI %)
    ws_person = wb.create_sheet("Person Performance")
    ws_person.sheet_properties.tabColor = "1E3A5F"
    person_headers = [
        "Engineer Name",
        "Total Entries",
        "Completed",
        "Inprogress",
        "Pending",
        "Hold",
        "Call Open",
        "Call Closed",
        "KPI Score (%)",
    ]
    p_row = add_banner(
        ws_person,
        "PERSON-WISE PERFORMANCE SUMMARY",
        "Individual engineer workload, complaint resolution counts, and live KPI completion rate.",
        len(person_headers),
    )
    for c_idx, h in enumerate(person_headers, start=1):
        ws_person.cell(row=p_row, column=c_idx, value=h)

    person_stats: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))
    for e in entries:
        team = e.get("Engineer Names") or e.get("Team") or "Unassigned"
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
    cur_row = p_row + 1
    for person in sorted(person_stats.keys()):
        s = person_stats[person]
        rate = round((s["completed"] / s["total"]) * 100, 1) if s["total"] else 0.0
        for c_idx, v in enumerate([person, s["total"], s["completed"], s["inprogress"], s["pending"], s["hold"], s["open"], s["close"], rate], start=1):
            ws_person.cell(row=cur_row, column=c_idx, value=v)
        cur_row += 1
        for k in ("total", "completed", "inprogress", "pending", "hold", "open", "close"):
            totals[k] += s[k]

    total_rate = round((totals["completed"] / totals["total"]) * 100, 1) if totals["total"] else 0.0
    for c_idx, v in enumerate(["TEAM TOTAL", totals["total"], totals["completed"], totals["inprogress"], totals["pending"], totals["hold"], totals["open"], totals["close"], total_rate], start=1):
        ws_person.cell(row=cur_row, column=c_idx, value=v)

    style_ref_table(
        ws_person,
        p_row,
        person_headers,
        teal_cols={7, 8, 9},
        cream_cols={2, 3, 4, 5, 6},
        center_cols={2, 3, 4, 5, 6, 7, 8, 9},
        bold_cols={1, 9},
        has_total_row=True,
    )
    add_bar_chart(ws_person, "Engineer Workload (Total vs Completed)", 2, 3, p_row, cur_row - 1, 1, f"A{cur_row + 2}")

    # 3. PIS Stability Progress (PIS Unit vs Issue Type)
    ws_pis = wb.create_sheet("PIS Stability Progress")
    ws_pis.sheet_properties.tabColor = "234070"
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
    pis_row = add_banner(
        ws_pis,
        "PIS STABILITY PROGRESS — PIS UNIT vs ISSUE TYPE",
        "Cross-tabulation of every PIS MAC ID against reported issue types to highlight repeat-fault hardware.",
        len(pis_headers),
    )
    for c_idx, h in enumerate(pis_headers, start=1):
        ws_pis.cell(row=pis_row, column=c_idx, value=h)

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

    cur_row = pis_row + 1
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

    issue_cols = set(range(5, 5 + len(ISSUE_TYPES) + 1))
    style_ref_table(
        ws_pis,
        pis_row,
        pis_headers,
        teal_cols={4, len(pis_headers) - 1, len(pis_headers)},
        center_cols={4, *issue_cols, len(pis_headers) - 1, len(pis_headers)},
        bold_cols={1, 4},
        status_cols={len(pis_headers) - 1},
        heat_cols=issue_cols,
    )
    add_bar_chart(ws_pis, "Top PIS Units by Total Incidents", 4, 4, pis_row, min(cur_row - 1, pis_row + 15), 1, f"A{cur_row + 2}")

    # 4. Daily Summary (Status)
    ws_ds = wb.create_sheet("Daily Summary (Status)")
    ws_ds.sheet_properties.tabColor = "1D4ED8"
    ds_headers = ["Date", "Total Entries", "Completed", "Inprogress", "Pending", "Hold", "Call Open", "Call Closed"]
    ds_row = add_banner(
        ws_ds,
        "DAILY SUMMARY — BY COMPLAINT & CALL STATUS",
        "Date-wise breakdown of complaint resolution and call status.",
        len(ds_headers),
    )
    for c_idx, h in enumerate(ds_headers, start=1):
        ws_ds.cell(row=ds_row, column=c_idx, value=h)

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

    cur_row = ds_row + 1
    for d in sorted(daily_status.keys(), reverse=True):
        s = daily_status[d]
        for c_idx, v in enumerate([d, s["total"], s["completed"], s["inprogress"], s["pending"], s["hold"], s["open"], s["close"]], start=1):
            ws_ds.cell(row=cur_row, column=c_idx, value=v)
        cur_row += 1
    style_ref_table(
        ws_ds,
        ds_row,
        ds_headers,
        teal_cols={7, 8},
        cream_cols={2, 3, 4, 5, 6},
        center_cols={2, 3, 4, 5, 6, 7, 8},
        bold_cols={1, 2},
    )
    add_bar_chart(ws_ds, "Daily Complaint Status Summary", 3, 6, ds_row, cur_row - 1, 1, f"A{cur_row + 2}")

    # 5. Daily Summary (PIS Type)
    ws_dt = wb.create_sheet("Daily Summary (PIS Type)")
    ws_dt.sheet_properties.tabColor = "6D28D9"
    dt_headers = ["Date", "Type A 10 Line", "Type B 4 Line", "Type C 2 Line", "Unspecified", "Total"]
    dt_row = add_banner(
        ws_dt,
        "DAILY SUMMARY — BY PIS TYPE",
        "Date-wise breakdown of incidents across Type A, Type B, and Type C PIS units.",
        len(dt_headers),
    )
    for c_idx, h in enumerate(dt_headers, start=1):
        ws_dt.cell(row=dt_row, column=c_idx, value=h)

    daily_type: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))
    for e in entries:
        d = e.get("Date") or "Unknown"
        pt = e.get("PIS Type") or "Unspecified"
        if pt not in ("Type A 10 Line", "Type B 4 Line", "Type C 2 Line"):
            pt = "Unspecified"
        daily_type[d][pt] += 1
        daily_type[d]["Total"] += 1

    cur_row = dt_row + 1
    for d in sorted(daily_type.keys(), reverse=True):
        s = daily_type[d]
        for c_idx, v in enumerate([d, s["Type A 10 Line"], s["Type B 4 Line"], s["Type C 2 Line"], s["Unspecified"], s["Total"]], start=1):
            ws_dt.cell(row=cur_row, column=c_idx, value=v)
        cur_row += 1
    style_ref_table(
        ws_dt,
        dt_row,
        dt_headers,
        teal_cols={6},
        cream_cols={2, 3, 4, 5},
        center_cols={2, 3, 4, 5, 6},
        bold_cols={1, 6},
    )
    add_bar_chart(ws_dt, "Daily Breakdown by PIS Type", 2, 4, dt_row, cur_row - 1, 1, f"A{cur_row + 2}")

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
        # One-time migration: carry over all existing date-wise reports into the single sheet
        for old_path in sorted(DATA_DIR.glob("pis_daily_report_*.xlsx")):
            for old_entry in read_entries_from_workbook(old_path):
                old_row = [str(old_entry.get(col, "")).strip() for col in COLUMNS]
                ws.append(old_row)
            print(f"Migrated historical rows from {old_path}")

    now_ist = datetime.now(IST)
    hour_12 = now_ist.hour % 12 or 12
    ampm = "am" if now_ist.hour < 12 else "pm"
    timestamp = f"{hour_12}:{now_ist.strftime('%M:%S')} {ampm}, {now_ist.strftime('%A, %d %B %Y')} (IST)"
    row = [timestamp] + [str(entry.get(col, "")).strip() for col in COLUMNS[1:]]
    for col_idx, col_name in enumerate(COLUMNS, start=1):
        ws.cell(row=1, column=col_idx, value=col_name)
    ws.append(row)
    style_ref_table(ws, 1, COLUMNS, status_cols={11, 12})

    wb.save(excel_path)
    print(f"Appended entry to {excel_path} (total rows: {ws.max_row})")

    all_entries = load_all_entries()
    build_summary_workbook(all_entries)


if __name__ == "__main__":
    main()
