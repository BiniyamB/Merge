"""Tests for monthly_counts.py (daily & monthly IPS, ATM, POS, QR counts)."""

from __future__ import annotations

import io
from pathlib import Path

import openpyxl
import pytest

import monthly_counts as mc

ROOT = Path(__file__).resolve().parents[1]


def _make_compiled_wb(days: list[tuple[str, dict[str, tuple[int, float, int, float]]]]) -> bytes:
    """Build a synthetic compiled monthly workbook matching the reference layout."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet_name, metrics in days:
        ws = wb.create_sheet(sheet_name)
        ws["A10"] = f"Date {sheet_name}"
        ws["A11"] = "Successful Financial"
        ws["B11"] = "Monthly Plan/30"
        ws["C11"] = "Performance"
        ws["D11"] = "Total Value"
        ws["E11"] = "Achievement percentage%"
        ws["F11"] = "Declined"
        ws["G11"] = "Total Value"
        ws["H11"] = "Succ financial+ declined Tran"
        ws["I11"] = "Declined %"

        rows = [
            ("Cash Withdrawal", metrics["ATM"]),
            ("Balance Inquiry & Mini Statement", (100, 0.0, 10, 0.0)),
            ("POS Purchase", metrics["POS"]),
            ("IPS P2P", metrics["IPS"]),
            ("NPG-card and NPG-online", (0, 0.0, 0, 0.0)),
            ("IPS QR", metrics["QR"]),
        ]
        for offset, (label, (sc, sv, dc, dv)) in enumerate(rows, start=1):
            r = 11 + offset
            ws.cell(r, 1, label)
            ws.cell(r, 3, sc)
            ws.cell(r, 4, sv)
            ws.cell(r, 6, dc)
            ws.cell(r, 7, dv)
            ws.cell(r, 8, sc + dc)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_extract_and_summarize_synthetic_workbook():
    data = _make_compiled_wb([
        (
            "01.09.2026",
            {
                "IPS": (1000, 50000.0, 10, 500.0),
                "ATM": (400, 20000.0, 20, 1000.0),
                "POS": (150, 7500.0, 5, 250.0),
                "QR": (80, 4000.0, 2, 100.0),
            },
        ),
        (
            "02.09.2026",
            {
                "IPS": (2000, 90000.0, 30, 1500.0),
                "ATM": (600, 30000.0, 30, 1500.0),
                "POS": (250, 12500.0, 15, 750.0),
                "QR": (120, 6000.0, 8, 400.0),
            },
        ),
    ])

    report = mc.extract_monthly_counts([("Sept.xlsx", data)])
    assert len(report.days) == 2
    assert report.months == ["September 2026"]
    assert report.warnings == []

    daily_df = mc.build_daily_counts_dataframe(report)
    assert list(daily_df["Date"]) == ["01.09.2026", "02.09.2026"]
    assert int(daily_df.loc[0, "IPS Total"]) == 1010
    assert int(daily_df.loc[1, "ATM Successful"]) == 600

    mon_df = mc.build_monthly_summary_dataframe(report)
    ips_row = mon_df[mon_df["Channel"] == "IPS"].iloc[0]
    assert int(ips_row["Successful Count"]) == 3000
    assert int(ips_row["Declined Count"]) == 40
    assert int(ips_row["Total Count"]) == 3040

    tot_row = mon_df[mon_df["Channel"] == "Total (IPS+ATM+POS+QR)"].iloc[0]
    assert int(tot_row["Successful Count"]) == 4600
    assert int(tot_row["Declined Count"]) == 120
    assert int(tot_row["Total Count"]) == 4720

    assert mc.report_filename(report) == "General_Counts_September_2026_01_to_02.xlsx"

    excel_bytes = mc.build_monthly_counts_excel(report)
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=False)
    assert wb.sheetnames == ["Daily Counts", "Monthly Summary"]

    ws_daily = wb["Daily Counts"]
    assert ws_daily["A5"].value == "01.09.2026"
    assert ws_daily["A7"].value == "Monthly Total"
    assert str(ws_daily["C7"].value).startswith("=SUM(")

    ws_mon = wb["Monthly Summary"]
    assert ws_mon["B4"].value == "IPS"
    assert "Daily Counts" in str(ws_mon["C4"].value)
    assert str(ws_mon["C8"].value).startswith("=SUM(")


def test_extract_rejects_workbook_without_summary_table():
    wb = openpyxl.Workbook()
    wb.active["A1"] = "Random Sheet"
    buf = io.BytesIO()
    wb.save(buf)

    with pytest.raises(ValueError, match="Could not extract"):
        mc.extract_monthly_counts([("empty.xlsx", buf.getvalue())])


def test_extract_real_september_30_workbook_if_present():
    sample = ROOT / "September_Successful_Financial_and_Decline_Transaction_Report_30.xlsx"
    if not sample.exists():
        pytest.skip("September_Successful_Financial_and_Decline_Transaction_Report_30.xlsx not present")

    report = mc.extract_monthly_counts([(sample.name, sample.read_bytes())])
    assert len(report.days) == 30
    assert report.months == ["September 2026"]
    assert report.days[0].channels["IPS"].successful == 958445
    assert report.days[0].channels["ATM"].successful == 317179
    assert report.days[0].channels["POS"].successful == 10906
    assert report.days[0].channels["QR"].successful == 24196
