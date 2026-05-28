from pathlib import Path
from unittest.mock import MagicMock, patch
from datetime import date, datetime, timezone, timedelta


# ddd_reader è il nostro modulo nativo — nessun mock di sys.modules necessario
from ddd_reader import ActivityKind, Activity, _Identification


def _make_mock_reader(driver_name: str, activities: list):
    reader = MagicMock()
    reader.identification.driver_card_holder_name = driver_name
    reader.activities = activities
    return reader


def test_parse_ddd_file_returns_seconds_not_strings(tmp_path):
    """Time fields must be int seconds, not HH:MM strings."""
    from zoneinfo import ZoneInfo
    from main import parse_ddd_file

    tz = ZoneInfo("Europe/Rome")
    start = datetime(2024, 1, 10, 8, 0, 0, tzinfo=timezone.utc)
    end   = datetime(2024, 1, 10, 9, 30, 0, tzinfo=timezone.utc)   # 5400 sec driving

    activity = Activity(start_time=start, end_time=end, kind=ActivityKind.DRIVING)

    dummy = tmp_path / "test.ddd"
    dummy.write_bytes(b"")

    with patch("main.Reader.from_file", return_value=_make_mock_reader("ROSSI MARIO", [activity])):
        rows = parse_ddd_file(dummy, tz)

    assert len(rows) == 1
    assert isinstance(rows[0]["drive_sec"], int)
    assert rows[0]["drive_sec"] == 5400
    assert isinstance(rows[0]["work_sec"], int)
    assert isinstance(rows[0]["avail_sec"], int)
    assert "Daily Drive" not in rows[0]


def _to_float(v):
    """Normalizza valore cella Excel: timedelta (openpyxl 3.1+) o float → frazione di giorno."""
    return v.total_seconds() / 86400 if isinstance(v, timedelta) else float(v)


def test_write_excel_creates_file_with_dati_sheet(tmp_path):
    import pandas as pd
    from main import write_excel

    df = pd.DataFrame([
        {"Driver": "Rossi Mario", "Date": date(2024, 1, 10),
         "drive_sec": 5400, "work_sec": 1800, "avail_sec": 0, "total_sec": 7200,
         "note": "", "Source File": "a.ddd"},
        {"Driver": "Rossi Mario", "Date": date(2024, 1, 11),
         "drive_sec": 3600, "work_sec": 900, "avail_sec": 600, "total_sec": 4500,
         "note": "", "Source File": "a.ddd"},
    ])
    out = tmp_path / "out.xlsx"
    write_excel(df, out)

    assert out.exists()

    from openpyxl import load_workbook
    wb = load_workbook(out)
    assert "Dati" in wb.sheetnames

    ws = wb["Dati"]
    assert ws.cell(1, 1).value == "Driver"
    assert ws.cell(1, 3).value == "Daily Drive"
    assert abs(_to_float(ws.cell(2, 3).value) - 5400 / 86400) < 1e-9
    assert ws.cell(4, 1).value == "Rossi Mario — Totale"
    assert abs(_to_float(ws.cell(4, 3).value) - (5400 + 3600) / 86400) < 1e-9


def test_write_excel_creates_riepilogo_sheet(tmp_path):
    import pandas as pd
    from main import write_excel

    df = pd.DataFrame([
        {"Driver": "Bianchi Luigi", "Date": date(2024, 1, 5),
         "drive_sec": 7200, "work_sec": 1800, "avail_sec": 0, "total_sec": 9000,
         "note": "", "Source File": "b.ddd"},
        {"Driver": "Bianchi Luigi", "Date": date(2024, 2, 3),
         "drive_sec": 3600, "work_sec": 900, "avail_sec": 600, "total_sec": 4500,
         "note": "", "Source File": "b.ddd"},
    ])
    out = tmp_path / "out2.xlsx"
    write_excel(df, out)

    from openpyxl import load_workbook
    wb = load_workbook(out)
    assert "Riepilogo" in wb.sheetnames

    ws = wb["Riepilogo"]
    assert ws.cell(1, 1).value == "Driver"
    assert ws.cell(1, 2).value == "Month"
    assert ws.max_row == 4
    assert abs(_to_float(ws.cell(2, 3).value) - 7200 / 86400) < 1e-9
    assert ws.cell(4, 1).value == "TOTALE GENERALE"


def test_main_produces_xlsx_not_csv(tmp_path):
    import main

    activity = Activity(
        start_time=datetime(2024, 3, 1, 7, 0, tzinfo=timezone.utc),
        end_time=datetime(2024, 3, 1, 9, 0, tzinfo=timezone.utc),
        kind=ActivityKind.DRIVING,
    )
    mock_reader = _make_mock_reader("VERDI CARLO", [activity])

    ddd_file = tmp_path / "test.ddd"
    ddd_file.write_bytes(b"")
    out_file = tmp_path / "output.xlsx"

    with patch("main.Reader.from_file", return_value=mock_reader):
        with patch("sys.argv", ["main.py", str(tmp_path), str(out_file)]):
            main.main()

    assert out_file.exists()
    assert not (tmp_path / "output.csv").exists()

    from openpyxl import load_workbook
    wb = load_workbook(out_file)
    assert "Dati" in wb.sheetnames
    assert "Riepilogo" in wb.sheetnames
    assert "Analisi Settimanale" in wb.sheetnames


def test_weekly_analysis_eu_limits(tmp_path):
    """EU Reg. 561/2006: >56h/week flagged, biweekly >90h flagged."""
    import pandas as pd
    from main import compute_weekly_analysis

    # Settimana 1 (2024-W01 Mon 2024-01-01..Sun 2024-01-07): 58h guida → viola 56h
    # Settimana 2 (2024-W02 Mon 2024-01-08..Sun 2024-01-14): 35h guida → OK 56h, ma bisett = 93h → viola 90h
    week1_days = [date(2024, 1, d) for d in range(1, 6)]   # 5 giorni lavorativi
    week2_days = [date(2024, 1, d) for d in range(8, 13)]

    rows = []
    for d in week1_days:
        rows.append({"Driver": "Test Driver", "Date": d,
                     "drive_sec": int(58*3600/5), "work_sec": 1800,
                     "avail_sec": 0, "total_sec": int(58*3600/5)+1800,
                     "note": "", "Source File": "x.ddd"})
    for d in week2_days:
        rows.append({"Driver": "Test Driver", "Date": d,
                     "drive_sec": int(35*3600/5), "work_sec": 900,
                     "avail_sec": 0, "total_sec": int(35*3600/5)+900,
                     "note": "", "Source File": "x.ddd"})

    df = pd.DataFrame(rows)
    weekly = compute_weekly_analysis(df)

    assert len(weekly) == 2
    w1 = weekly.iloc[0]
    w2 = weekly.iloc[1]

    # Settimana 1: 58h > 56h → not ok
    assert not w1["ok_56h"]
    assert abs(w1["drive_sec"] - 58*3600) < 10

    # Settimana 2: 35h ≤ 56h → ok
    assert w2["ok_56h"]

    # Bisettimanale settimana 2: 58+35 = 93h > 90h → not ok
    assert not w2["ok_90h"]
    assert abs(w2["bisett_drive_sec"] - 93*3600) < 10
