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


def test_utilization_analysis(tmp_path):
    """Verifica calcolo utilizzo: classi, profilo giornaliero, riepilogo conducente."""
    import pandas as pd
    from main import compute_utilization, write_excel
    from datetime import date

    # Driver A: 5 giorni/sett, 8h guida/gg → util = 8h/9h = 88.9% → OTTIMALE
    # Driver B: 5 giorni/sett, 4h guida/gg → util = 4h/9h = 44.4% → SOTTO-UTILIZZATO
    rows = []
    for d in [date(2024, 1, d) for d in range(1, 6)]:  # lun-ven
        rows.append({"Driver": "Driver A", "Date": d,
                     "drive_sec": 8*3600, "work_sec": 1800, "avail_sec": 1800,
                     "total_sec": 8*3600+1800, "note": "", "Source File": "a.ddd"})
        rows.append({"Driver": "Driver B", "Date": d,
                     "drive_sec": 4*3600, "work_sec": 900, "avail_sec": 7200,
                     "total_sec": 4*3600+900, "note": "", "Source File": "b.ddd"})

    df = pd.DataFrame(rows)
    result = compute_utilization(df)

    weekly = result["weekly"]
    summ   = result["summary"]
    dow    = result["dow"]

    # Sezione A: una settimana per driver
    a_row = weekly[weekly["Driver"] == "Driver A"].iloc[0]
    b_row = weekly[weekly["Driver"] == "Driver B"].iloc[0]
    expected_a = (8*3600 + 1800) / (9*3600) * 100   # produttive per giorno / 9h
    assert abs(a_row["util_pct"] - expected_a) < 0.1
    assert a_row["util_pct"] > b_row["util_pct"]

    # Sezione B: 5 giorni (lun-ven) per driver
    assert len(dow[dow["Driver"] == "Driver A"]) == 5

    # Sezione C: riepilogo
    sa = summ[summ["Driver"] == "Driver A"].iloc[0]
    sb = summ[summ["Driver"] == "Driver B"].iloc[0]
    assert sa["avg_util_pct"] > 80
    assert sb["avg_util_pct"] < 60
    assert sb["tot_avail_sec"] > sa["tot_avail_sec"]  # B ha più attesa

    # Excel genera foglio Analisi Utilizzo
    out = tmp_path / "util_test.xlsx"
    write_excel(df, out)
    from openpyxl import load_workbook
    wb = load_workbook(out)
    assert "Analisi Utilizzo" in wb.sheetnames


def test_presence_ranking(tmp_path):
    """Classifica presenze: driver più attivo rank 1, vs_media corretto."""
    import pandas as pd
    from main import compute_presence, write_excel
    from datetime import date

    # Settimana lun-ven (5 gg Lun-Sab)
    week = [date(2024, 1, d) for d in range(1, 6)]

    rows = []
    # Driver A: lavora tutti e 5 i giorni → tasso 100%
    for d in week:
        rows.append({"Driver": "Driver A", "Date": d,
                     "drive_sec": 3600, "work_sec": 0, "avail_sec": 0,
                     "total_sec": 3600, "note": "", "Source File": "a.ddd"})
    # Driver B: lavora Lun/Mer/Ven su periodo Lun-Ven → tasso 3/5 = 60%
    for d in [week[0], week[2], week[4]]:
        rows.append({"Driver": "Driver B", "Date": d,
                     "drive_sec": 3600, "work_sec": 0, "avail_sec": 0,
                     "total_sec": 3600, "note": "", "Source File": "b.ddd"})

    df = pd.DataFrame(rows)
    result = compute_presence(df)
    per_driver = result["per_driver"]

    # A deve essere rank 1
    assert per_driver.iloc[0]["Driver"] == "Driver A"
    assert per_driver.iloc[0]["rank"] == 1
    assert per_driver.iloc[0]["tasso_pct"] == 100.0

    # B rank 2, tasso 60%
    assert per_driver.iloc[1]["Driver"] == "Driver B"
    assert per_driver.iloc[1]["tasso_pct"] == 60.0

    # vs_media: media = 80%, A = +20, B = -20
    assert abs(per_driver.iloc[0]["vs_media_pp"] - 20.0) < 0.1
    assert abs(per_driver.iloc[1]["vs_media_pp"] - (-20.0)) < 0.1

    # monthly: A ha 5 gg, B ha 3 gg nel mese
    monthly = result["monthly"]
    assert int(monthly[monthly["Driver"] == "Driver A"].iloc[0]["gg_attivi"]) == 5
    assert int(monthly[monthly["Driver"] == "Driver B"].iloc[0]["gg_attivi"]) == 3

    # Excel genera foglio Presenze
    out = tmp_path / "pres_test.xlsx"
    write_excel(df, out)
    from openpyxl import load_workbook
    wb = load_workbook(out)
    assert "Presenze" in wb.sheetnames


def test_no_phantom_sunday_from_midnight_split(tmp_path):
    """Attività che finisce esattamente a mezzanotte non deve creare entry per il giorno dopo."""
    from zoneinfo import ZoneInfo
    from main import parse_ddd_file

    tz = ZoneInfo("Europe/Rome")
    # Sabato 22:00 UTC = 23:00 CET → fine a 00:00 CET domenica (= 23:00 UTC sabato)
    # end esattamente a mezzanotte locale → nessuna entry domenica
    start = datetime(2024, 1, 6, 21, 0, 0, tzinfo=timezone.utc)   # sab 22:00 CET
    end   = datetime(2024, 1, 6, 23, 0, 0, tzinfo=timezone.utc)   # dom 00:00 CET

    activity = Activity(start_time=start, end_time=end, kind=ActivityKind.DRIVING)

    dummy = tmp_path / "test.ddd"
    dummy.write_bytes(b"")

    with patch("main.Reader.from_file", return_value=_make_mock_reader("ROSSI MARIO", [activity])):
        rows = parse_ddd_file(dummy, tz)

    dates = {r["Date"] for r in rows}
    from datetime import date
    assert date(2024, 1, 7) not in dates, "domenica fantasma creata da split a mezzanotte"
    assert date(2024, 1, 6) in dates    # sabato presente
