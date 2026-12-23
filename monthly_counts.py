"""Extract daily and monthly general counts (IPS, ATM, POS, QR) from compiled
monthly workbooks such as ``September_Successful_Financial_and_Decline_Transaction_Report_30.xlsx``.

Each daily worksheet contains a bottom summary table headed by
``Successful Financial`` in column A with rows for:
- ``IPS P2P`` (IPS)
- ``Cash Withdrawal`` (ATM)
- ``POS Purchase`` (POS)
- ``IPS QR`` (QR)

This module reads one or more compiled monthly workbooks, extracts the daily
Successful, Declined, and Total counts (plus values) for each channel, builds
per-day and per-month summaries, and exports a clean, formula-driven Excel
workbook.
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass
from datetime import date, datetime
from typing import Any

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

__all__ = [
    "CHANNELS",
    "DailyChannelCounts",
    "MonthlyCountsReport",
    "build_monthly_counts_excel",
    "extract_monthly_counts",
    "report_filename",
]

CHANNELS: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("IPS", ("ips p2p", "ips")),
    ("ATM", ("cash withdrawal", "atm cash withdrawal", "atm")),
    ("POS", ("pos purchase", "pos")),
    ("QR", ("ips qr", "qr")),
)

_DATE_DMY_RE = re.compile(r"(\d{1,2})[./-](\d{1,2})[./-](\d{4})")
_SIMPLE_ADD_RE = re.compile(r"^=\s*\+?\s*([A-Z]{1,3}\d+|\d+(?:\.\d+)?)\s*(?:\+\s*([A-Z]{1,3}\d+|\d+(?:\.\d+)?)\s*)*$")


@dataclass
class ChannelMetrics:
    successful: int = 0
    declined: int = 0
    total: int = 0
    successful_value: float = 0.0
    declined_value: float = 0.0


@dataclass
class DailyChannelCounts:
    day: date | None
    day_label: str
    month_label: str
    source: str
    sheet_name: str
    channels: dict[str, ChannelMetrics]


@dataclass
class MonthlyCountsReport:
    days: list[DailyChannelCounts]
    warnings: list[str]

    @property
    def months(self) -> list[str]:
        seen: list[str] = []
        for d in self.days:
            if d.month_label and d.month_label not in seen:
                seen.append(d.month_label)
        return seen


def _to_float(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "")
    if not text or text == "-":
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _to_int(value: Any) -> int:
    num = _to_float(value)
    return int(round(num)) if num is not None else 0


def _parse_sheet_date(sheet_name: str, ws) -> tuple[date | None, str]:
    """Parse DD.MM.YYYY from sheet name or the ``Date ...`` row."""
    for candidate in (sheet_name,):
        m = _DATE_DMY_RE.search(str(candidate))
        if m:
            d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
            try:
                dt = date(y, mo, d)
                return dt, dt.strftime("%d.%m.%Y")
            except ValueError:
                pass
    for r in range(1, ws.max_row + 1):
        val = ws.cell(r, 1).value
        if isinstance(val, str) and "date" in val.lower():
            m = _DATE_DMY_RE.search(val)
            if m:
                d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
                try:
                    dt = date(y, mo, d)
                    return dt, dt.strftime("%d.%m.%Y")
                except ValueError:
                    pass
    return None, sheet_name


def _read_cell_num(ws_val, ws_frm, row: int, col: int) -> float:
    """Read a numeric cell, falling back to simple addition formulas if uncached."""
    cached = _to_float(ws_val.cell(row, col).value)
    if cached is not None:
        return cached
    raw = ws_frm.cell(row, col).value if ws_frm is not None else None
    if isinstance(raw, str) and raw.startswith("="):
        expr = raw[1:].strip().lstrip("+")
        if re.fullmatch(r"[\d.\s+A-Z]+", expr):
            total = 0.0
            for part in expr.split("+"):
                part = part.strip()
                if not part:
                    continue
                m = re.fullmatch(r"([A-Z]{1,3})(\d+)", part)
                if m:
                    c_idx = openpyxl.utils.column_index_from_string(m.group(1))
                    r_idx = int(m.group(2))
                    total += _to_float(ws_val.cell(r_idx, c_idx).value) or 0.0
                else:
                    total += _to_float(part) or 0.0
            return total
    return _to_float(raw) or 0.0


def _match_channel(label: str) -> str | None:
    norm = re.sub(r"\s+", " ", label.strip().lower())
    for ch_name, aliases in CHANNELS:
        if norm in aliases:
            return ch_name
    return None


def _find_summary_header(ws) -> int | None:
    for r in range(1, ws.max_row + 1):
        val = ws.cell(r, 1).value
        if isinstance(val, str) and "successful financial" in val.strip().lower():
            return r
    return None


def _map_summary_columns(ws, hdr_row: int) -> dict[str, int]:
    """Identify Performance, Declined, Total, and Value column indices from header row."""
    cols: dict[str, int] = {}
    for c in range(2, min(ws.max_column + 1, 15)):
        val = ws.cell(hdr_row, c).value
        if not isinstance(val, str):
            continue
        low = val.strip().lower()
        if "performance" in low and "succ_count" not in cols:
            cols["succ_count"] = c
        elif low == "declined" and "dec_count" not in cols:
            cols["dec_count"] = c
        elif ("succ" in low and "declined" in low) or "succ financial" in low:
            cols["total_count"] = c
        elif "total value" in low:
            if "dec_count" not in cols and "succ_value" not in cols:
                cols["succ_value"] = c
            elif "dec_count" in cols and "dec_value" not in cols:
                cols["dec_value"] = c

    # Standard positional defaults if any header was slightly renamed
    cols.setdefault("succ_count", 3)
    cols.setdefault("succ_value", 4)
    cols.setdefault("dec_count", 6)
    cols.setdefault("dec_value", 7)
    cols.setdefault("total_count", 8)
    return cols


def extract_monthly_counts(payloads: list[tuple[str, bytes]]) -> MonthlyCountsReport:
    """Extract daily and monthly IPS, ATM, POS, and QR counts from uploaded workbooks."""
    if not payloads:
        raise ValueError("Please upload at least one monthly compiled workbook (.xlsx).")

    days: list[DailyChannelCounts] = []
    warnings: list[str] = []

    for filename, data in payloads:
        try:
            wb_val = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=False)
            wb_frm = openpyxl.load_workbook(io.BytesIO(data), data_only=False, read_only=False)
        except Exception as exc:  # noqa: BLE001
            warnings.append(f"Could not open '{filename}': {exc}")
            continue

        try:
            found_any_in_file = False
            for sheet_name in wb_val.sheetnames:
                ws_val = wb_val[sheet_name]
                ws_frm = wb_frm[sheet_name]
                hdr_row = _find_summary_header(ws_val)
                if hdr_row is None:
                    continue

                found_any_in_file = True
                col_map = _map_summary_columns(ws_val, hdr_row)
                dt, day_label = _parse_sheet_date(sheet_name, ws_val)
                month_label = dt.strftime("%B %Y") if dt is not None else "Unknown Month"

                ch_data: dict[str, ChannelMetrics] = {
                    ch: ChannelMetrics() for ch, _ in CHANNELS
                }

                for r in range(hdr_row + 1, min(ws_val.max_row + 1, hdr_row + 15)):
                    raw_label = ws_val.cell(r, 1).value
                    if not isinstance(raw_label, str) or not raw_label.strip():
                        continue
                    ch = _match_channel(raw_label)
                    if ch is None:
                        continue

                    succ_c = _to_int(_read_cell_num(ws_val, ws_frm, r, col_map["succ_count"]))
                    dec_c = _to_int(_read_cell_num(ws_val, ws_frm, r, col_map["dec_count"]))
                    tot_c = _to_int(_read_cell_num(ws_val, ws_frm, r, col_map["total_count"]))
                    if tot_c == 0 and (succ_c > 0 or dec_c > 0):
                        tot_c = succ_c + dec_c
                    succ_v = _read_cell_num(ws_val, ws_frm, r, col_map["succ_value"])
                    dec_v = _read_cell_num(ws_val, ws_frm, r, col_map["dec_value"])

                    ch_data[ch] = ChannelMetrics(
                        successful=succ_c,
                        declined=dec_c,
                        total=tot_c,
                        successful_value=succ_v,
                        declined_value=dec_v,
                    )

                days.append(
                    DailyChannelCounts(
                        day=dt,
                        day_label=day_label,
                        month_label=month_label,
                        source=filename,
                        sheet_name=sheet_name,
                        channels=ch_data,
                    )
                )

            if not found_any_in_file:
                warnings.append(
                    f"No 'Successful Financial' summary table found in '{filename}'."
                )
        finally:
            wb_val.close()
            wb_frm.close()

    if not days:
        detail = " ".join(warnings) if warnings else "No daily summary sheets found."
        raise ValueError(f"Could not extract any daily counts. {detail}")

    days.sort(key=lambda d: (d.day or date.max, d.sheet_name))
    return MonthlyCountsReport(days=days, warnings=warnings)


def build_daily_counts_dataframe(report: MonthlyCountsReport) -> pd.DataFrame:
    """Return a flat DataFrame of daily counts for UI preview."""
    rows: list[dict[str, Any]] = []
    for d in report.days:
        row: dict[str, Any] = {
            "Date": d.day_label,
            "Month": d.month_label,
        }
        grand_succ = 0
        grand_dec = 0
        grand_tot = 0
        for ch, _ in CHANNELS:
            m = d.channels[ch]
            row[f"{ch} Successful"] = m.successful
            row[f"{ch} Declined"] = m.declined
            row[f"{ch} Total"] = m.total
            grand_succ += m.successful
            grand_dec += m.declined
            grand_tot += m.total
        row["All 4 Channels Total"] = grand_tot
        rows.append(row)
    return pd.DataFrame(rows)


def build_monthly_summary_dataframe(report: MonthlyCountsReport) -> pd.DataFrame:
    """Return aggregated monthly counts per channel and month."""
    by_month: dict[str, dict[str, ChannelMetrics]] = {}
    for d in report.days:
        bucket = by_month.setdefault(
            d.month_label, {ch: ChannelMetrics() for ch, _ in CHANNELS}
        )
        for ch, _ in CHANNELS:
            src = d.channels[ch]
            dst = bucket[ch]
            dst.successful += src.successful
            dst.declined += src.declined
            dst.total += src.total
            dst.successful_value += src.successful_value
            dst.declined_value += src.declined_value

    rows: list[dict[str, Any]] = []
    for month_label, ch_map in by_month.items():
        m_succ = 0
        m_dec = 0
        m_tot = 0
        m_sval = 0.0
        m_dval = 0.0
        for ch, _ in CHANNELS:
            m = ch_map[ch]
            rate = (m.successful / m.total) if m.total else 0.0
            rows.append({
                "Month": month_label,
                "Channel": ch,
                "Successful Count": m.successful,
                "Declined Count": m.declined,
                "Total Count": m.total,
                "Success Rate %": f"{rate * 100:.2f}%",
                "Successful Value": round(m.successful_value, 2),
                "Declined Value": round(m.declined_value, 2),
            })
            m_succ += m.successful
            m_dec += m.declined
            m_tot += m.total
            m_sval += m.successful_value
            m_dval += m.declined_value
        tot_rate = (m_succ / m_tot) if m_tot else 0.0
        rows.append({
            "Month": month_label,
            "Channel": "Total (IPS+ATM+POS+QR)",
            "Successful Count": m_succ,
            "Declined Count": m_dec,
            "Total Count": m_tot,
            "Success Rate %": f"{tot_rate * 100:.2f}%",
            "Successful Value": round(m_sval, 2),
            "Declined Value": round(m_dval, 2),
        })
    return pd.DataFrame(rows)


def build_monthly_counts_excel(report: MonthlyCountsReport) -> bytes:
    """Build a styled Excel workbook with ``Monthly Summary``, ``Daily Counts``, and ``Daily Values``."""
    wb = openpyxl.Workbook()

    thin = Side(style="thin", color="BFBFBF")
    med = Side(style="medium", color="1F4E78")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    total_border = Border(left=thin, right=thin, top=med, bottom=med)

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    title_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    grp_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    sub_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    total_fill = PatternFill(start_color="E9EDF4", end_color="E9EDF4", fill_type="solid")
    zebra_fill = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")

    grp_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    sub_font = Font(name="Calibri", size=10, bold=True, color="1F4E78")
    data_font = Font(name="Calibri", size=10, color="000000")
    bold_font = Font(name="Calibri", size=10, bold=True, color="000000")

    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")
    right = Alignment(horizontal="right", vertical="center")

    # ── Sheet 1: Daily Counts ────────────────────────────────────────────────
    ws_daily = wb.active
    ws_daily.title = "Daily Counts"
    ws_daily.views.sheetView[0].showGridLines = True

    total_cols = 2 + len(CHANNELS) * 3 + 1  # Date, Month, 4*3 channel cols, All 4 Total
    ws_daily.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    t_cell = ws_daily.cell(1, 1, "Daily & Monthly General Transaction Counts (IPS, ATM, POS, QR)")
    t_cell.font = title_font
    t_cell.fill = title_fill
    t_cell.alignment = center
    ws_daily.row_dimensions[1].height = 28

    # Group headers (row 3) & sub-headers (row 4)
    ws_daily.merge_cells("A3:A4")
    ws_daily.cell(3, 1, "Date")
    ws_daily.merge_cells("B3:B4")
    ws_daily.cell(3, 2, "Month")

    col_cursor = 3
    ch_col_starts: dict[str, int] = {}
    for ch, _ in CHANNELS:
        ch_col_starts[ch] = col_cursor
        ws_daily.merge_cells(start_row=3, start_column=col_cursor, end_row=3, end_column=col_cursor + 2)
        ws_daily.cell(3, col_cursor, ch)
        ws_daily.cell(4, col_cursor, "Successful")
        ws_daily.cell(4, col_cursor + 1, "Declined")
        ws_daily.cell(4, col_cursor + 2, "Total")
        col_cursor += 3

    grand_col = col_cursor
    ws_daily.merge_cells(start_row=3, start_column=grand_col, end_row=4, end_column=grand_col)
    ws_daily.cell(3, grand_col, "All 4 Channels Total")

    for r in (3, 4):
        ws_daily.row_dimensions[r].height = 22
        for c in range(1, total_cols + 1):
            cell = ws_daily.cell(r, c)
            cell.border = border
            cell.alignment = center
            if r == 3:
                cell.fill = grp_fill
                cell.font = grp_font
            else:
                cell.fill = sub_fill
                cell.font = sub_font
    # Make merged A3:A4, B3:B4, and grand_col keep group style
    for c in (1, 2, grand_col):
        ws_daily.cell(3, c).fill = grp_fill
        ws_daily.cell(3, c).font = grp_font

    start_data_row = 5
    for idx, d in enumerate(report.days):
        r = start_data_row + idx
        ws_daily.row_dimensions[r].height = 19
        c_date = ws_daily.cell(r, 1, d.day_label)
        c_date.alignment = center
        c_date.font = data_font
        c_date.border = border

        c_mon = ws_daily.cell(r, 2, d.month_label)
        c_mon.alignment = center
        c_mon.font = data_font
        c_mon.border = border

        tot_refs: list[str] = []
        for ch, _ in CHANNELS:
            m = d.channels[ch]
            c0 = ch_col_starts[ch]
            c_s = ws_daily.cell(r, c0, m.successful)
            c_d = ws_daily.cell(r, c0 + 1, m.declined)
            s_let = get_column_letter(c0)
            d_let = get_column_letter(c0 + 1)
            t_let = get_column_letter(c0 + 2)
            c_t = ws_daily.cell(r, c0 + 2, f"={s_let}{r}+{d_let}{r}")
            tot_refs.append(f"{t_let}{r}")
            for cell in (c_s, c_d, c_t):
                cell.number_format = "#,##0"
                cell.alignment = right
                cell.font = bold_font if cell is c_t else data_font
                cell.border = border

        c_g = ws_daily.cell(r, grand_col, f"={'+'.join(tot_refs)}")
        c_g.number_format = "#,##0"
        c_g.alignment = right
        c_g.font = bold_font
        c_g.border = border

        if idx % 2 == 1:
            for c in range(1, total_cols + 1):
                ws_daily.cell(r, c).fill = zebra_fill

    end_data_row = start_data_row + len(report.days) - 1
    tot_row = end_data_row + 1
    ws_daily.row_dimensions[tot_row].height = 22
    ws_daily.merge_cells(start_row=tot_row, start_column=1, end_row=tot_row, end_column=2)
    ws_daily.cell(tot_row, 1, "Monthly Total").alignment = left
    ws_daily.cell(tot_row, 1).font = bold_font
    ws_daily.cell(tot_row, 1).fill = total_fill
    ws_daily.cell(tot_row, 1).border = total_border
    ws_daily.cell(tot_row, 2).fill = total_fill
    ws_daily.cell(tot_row, 2).border = total_border

    for c in range(3, total_cols + 1):
        col_let = get_column_letter(c)
        cell = ws_daily.cell(tot_row, c, f"=SUM({col_let}{start_data_row}:{col_let}{end_data_row})")
        cell.number_format = "#,##0"
        cell.alignment = right
        cell.font = bold_font
        cell.fill = total_fill
        cell.border = total_border

    ws_daily.freeze_panes = "C5"

    # ── Sheet 2: Monthly Summary ─────────────────────────────────────────────
    ws_mon = wb.create_sheet("Monthly Summary")
    ws_mon.views.sheetView[0].showGridLines = True

    mon_headers = [
        "Month", "Channel", "Successful Count", "Declined Count",
        "Total Count", "Success Rate %", "Successful Value", "Declined Value",
    ]
    ws_mon.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mon_headers))
    mt = ws_mon.cell(1, 1, "Monthly General Counts Summary (IPS, ATM, POS, QR)")
    mt.font = title_font
    mt.fill = title_fill
    mt.alignment = center
    ws_mon.row_dimensions[1].height = 28

    ws_mon.row_dimensions[3].height = 22
    for c_idx, h in enumerate(mon_headers, start=1):
        cell = ws_mon.cell(3, c_idx, h)
        cell.font = grp_font
        cell.fill = grp_fill
        cell.alignment = center
        cell.border = border

    # Group daily row ranges by month so formulas reference 'Daily Counts' directly
    month_row_ranges: dict[str, list[int]] = {}
    for idx, d in enumerate(report.days):
        month_row_ranges.setdefault(d.month_label, []).append(start_data_row + idx)

    # Also compute monthly values for Value columns
    month_values: dict[str, dict[str, tuple[float, float]]] = {}
    for d in report.days:
        mv = month_values.setdefault(d.month_label, {ch: (0.0, 0.0) for ch, _ in CHANNELS})
        for ch, _ in CHANNELS:
            sv, dv = mv[ch]
            mv[ch] = (sv + d.channels[ch].successful_value, dv + d.channels[ch].declined_value)

    m_row = 4
    for month_label, r_indices in month_row_ranges.items():
        r_min, r_max = min(r_indices), max(r_indices)
        is_contiguous = (r_indices == list(range(r_min, r_max + 1)))
        ch_start_row = m_row
        for ch, _ in CHANNELS:
            c0 = ch_col_starts[ch]
            s_let = get_column_letter(c0)
            d_let = get_column_letter(c0 + 1)
            if is_contiguous:
                s_formula = f"=SUM('Daily Counts'!{s_let}{r_min}:{s_let}{r_max})"
                d_formula = f"=SUM('Daily Counts'!{d_let}{r_min}:{d_let}{r_max})"
            else:
                s_formula = f"=SUMIF('Daily Counts'!$B${start_data_row}:$B${end_data_row},A{m_row},'Daily Counts'!${s_let}${start_data_row}:${s_let}${end_data_row})"
                d_formula = f"=SUMIF('Daily Counts'!$B${start_data_row}:$B${end_data_row},A{m_row},'Daily Counts'!${d_let}${start_data_row}:${d_let}${end_data_row})"

            s_val, d_val = month_values[month_label][ch]

            ws_mon.row_dimensions[m_row].height = 20
            ws_mon.cell(m_row, 1, month_label).alignment = center
            ws_mon.cell(m_row, 2, ch).alignment = center
            ws_mon.cell(m_row, 3, s_formula).number_format = "#,##0"
            ws_mon.cell(m_row, 4, d_formula).number_format = "#,##0"
            ws_mon.cell(m_row, 5, f"=C{m_row}+D{m_row}").number_format = "#,##0"
            ws_mon.cell(m_row, 6, f"=IF(E{m_row}=0,0,C{m_row}/E{m_row})").number_format = "0.00%"
            ws_mon.cell(m_row, 7, round(s_val, 2)).number_format = "#,##0.00"
            ws_mon.cell(m_row, 8, round(d_val, 2)).number_format = "#,##0.00"

            for c in range(1, 9):
                cell = ws_mon.cell(m_row, c)
                cell.font = bold_font if c in (2, 5) else data_font
                cell.border = border
                if c >= 3:
                    cell.alignment = right
            m_row += 1

        ch_end_row = m_row - 1
        ws_mon.row_dimensions[m_row].height = 22
        ws_mon.cell(m_row, 1, month_label).alignment = center
        ws_mon.cell(m_row, 2, "Total").alignment = center
        ws_mon.cell(m_row, 3, f"=SUM(C{ch_start_row}:C{ch_end_row})").number_format = "#,##0"
        ws_mon.cell(m_row, 4, f"=SUM(D{ch_start_row}:D{ch_end_row})").number_format = "#,##0"
        ws_mon.cell(m_row, 5, f"=C{m_row}+D{m_row}").number_format = "#,##0"
        ws_mon.cell(m_row, 6, f"=IF(E{m_row}=0,0,C{m_row}/E{m_row})").number_format = "0.00%"
        ws_mon.cell(m_row, 7, f"=SUM(G{ch_start_row}:G{ch_end_row})").number_format = "#,##0.00"
        ws_mon.cell(m_row, 8, f"=SUM(H{ch_start_row}:H{ch_end_row})").number_format = "#,##0.00"
        for c in range(1, 9):
            cell = ws_mon.cell(m_row, c)
            cell.font = bold_font
            cell.fill = total_fill
            cell.border = total_border
            if c >= 3:
                cell.alignment = right
        m_row += 1

    # Auto-fit column widths on both sheets
    for ws in (ws_daily, ws_mon):
        for col_idx in range(1, ws.max_column + 1):
            max_len = 0
            for r_idx in range(3, ws.max_row + 1):
                val = ws.cell(r_idx, col_idx).value
                if val is None or (isinstance(val, str) and val.startswith("=")):
                    continue
                max_len = max(max_len, len(str(val)))
            ws.column_dimensions[get_column_letter(col_idx)].width = max(max_len + 5, 13)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def report_filename(report: MonthlyCountsReport) -> str:
    """Build a descriptive download filename from the extracted dates."""
    dated = [d.day for d in report.days if d.day is not None]
    if not dated:
        return "Daily_Monthly_General_Counts.xlsx"
    first, last = min(dated), max(dated)
    if first.year == last.year and first.month == last.month:
        return f"General_Counts_{first:%B_%Y}_{first:%d}_to_{last:%d}.xlsx"
    return f"General_Counts_{first:%Y-%m-%d}_to_{last:%Y-%m-%d}.xlsx"
