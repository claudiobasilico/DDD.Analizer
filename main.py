#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Estrae le ore giornaliere dai file .ddd di una cartella
e genera un file Excel (.xlsx) ordinato per conducente e data.

Dipendenze:
    pip install pandas openpyxl
    Python >= 3.9 (zoneinfo incluso nella stdlib)
    ddd_reader.py — parser binario nativo incluso nel progetto
"""

from pathlib import Path
import sys
import configparser
from datetime import date, datetime, timedelta
from collections import defaultdict
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

_CONFIG_FILE = Path(__file__).parent / "config.ini"


def load_config() -> dict:
    cfg = configparser.ConfigParser()
    result = {"input_paths": [], "output_path": None, "tz": "Europe/Rome"}
    if not _CONFIG_FILE.exists():
        return result
    cfg.read(_CONFIG_FILE, encoding="utf-8")
    if cfg.has_option("paths", "input"):
        result["input_paths"] = [
            Path(p.strip())
            for p in cfg.get("paths", "input").splitlines()
            if p.strip()
        ]
    if cfg.has_option("paths", "output"):
        v = cfg.get("paths", "output").strip()
        if v:
            result["output_path"] = Path(v)
    if cfg.has_option("settings", "tz"):
        result["tz"] = cfg.get("settings", "tz").strip()
    return result

import pandas as pd
from ddd_reader import Reader, ActivityKind
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

# EU Reg. 561/2006 limits (seconds)
_EU_DAILY_NORMAL   = 9 * 3600    # 9h — limite giornaliero ordinario
_EU_DAILY_EXTENDED = 10 * 3600   # 10h — limite giornaliero esteso (max 2x/settimana)
_EU_WEEKLY         = 56 * 3600   # 56h — limite settimanale
_EU_BIWEEKLY       = 90 * 3600   # 90h — limite bisettimanale


def _add_seconds(stats: dict, kind: ActivityKind, seconds: int) -> None:
    if kind == ActivityKind.DRIVING:
        stats["drive_sec"] += seconds
    elif kind == ActivityKind.WORKING:
        stats["work_sec"] += seconds
    elif kind == ActivityKind.AVAILABILITY:
        stats["avail_sec"] += seconds


def parse_ddd_file(path: Path, tz: ZoneInfo) -> list[dict]:
    reader = Reader.from_file(path)

    driver_name = (reader.identification.driver_card_holder_name or "Unknown").strip().title()

    # Accumula secondi (non minuti) per evitare perdita di precisione sub-minuto
    daily_stats: dict = defaultdict(lambda: {"drive_sec": 0, "work_sec": 0, "avail_sec": 0})

    for act in reader.activities:
        # REST non contribuisce ad alcun bucket e non deve creare entry nel
        # defaultdict (anche se _add_seconds lo ignora, il semplice accesso
        # daily_stats[key] creerebbe una riga fantasma con tutti zeri).
        if act.kind.value == 0:   # ActivityKind.REST == 0
            continue

        # Converte in ora locale: il giorno di riferimento è quello locale del conducente,
        # non UTC (un'attività 23:00–01:00 CET deve dividersi su due giorni locali).
        start = act.start_time.astimezone(tz)
        end = act.end_time.astimezone(tz)
        current = start

        while current.date() < end.date():
            next_midnight = datetime.combine(
                current.date() + timedelta(days=1), datetime.min.time(), tzinfo=tz
            )
            slice_end = min(next_midnight, end)
            secs = int((slice_end - current).total_seconds())
            if secs > 0:
                _add_seconds(daily_stats[current.date()], act.kind, secs)
            current = slice_end

        # Guard: se end cade esattamente a mezzanotte, remaining = 0 → non creare
        # un'entry per il giorno successivo con 0 secondi (es. domenica fantasma).
        remaining = int((end - current).total_seconds())
        if remaining > 0:
            _add_seconds(daily_stats[current.date()], act.kind, remaining)

    rows = []
    for d, v in daily_stats.items():
        drive = v["drive_sec"]
        # Scarta righe fantasma: nessuna attività produttiva registrata
        if drive == 0 and v["work_sec"] == 0 and v["avail_sec"] == 0:
            continue
        if drive > 86400:
            print(f"ATTENZIONE: guida >24h in {driver_name} {d} ({drive/3600:.1f}h) — dati corrotti ignorati", file=sys.stderr)
            continue
        if drive > _EU_DAILY_EXTENDED:
            note = f">10h ({drive//3600}:{(drive%3600)//60:02d})"
        elif drive > _EU_DAILY_NORMAL:
            note = f">9h ({drive//3600}:{(drive%3600)//60:02d})"
        else:
            note = ""
        rows.append({
            "Driver": driver_name,
            "Date": d,
            "drive_sec": drive,
            "work_sec": v["work_sec"],
            "avail_sec": v["avail_sec"],
            "total_sec": drive + v["work_sec"],
            "note": note,
            "Source File": path.name,
        })
    return rows


_HEADER_FILL  = PatternFill("solid", fgColor="1F4E79")
_HEADER_FONT  = Font(bold=True, color="FFFFFF")
_ALT_FILL     = PatternFill("solid", fgColor="DCE6F1")
_TOTAL_FILL   = PatternFill("solid", fgColor="BDD7EE")
_TOTAL_FONT   = Font(bold=True)
_WARN_FILL    = PatternFill("solid", fgColor="FFEB9C")   # giallo — >9h guida
_VIOL_FILL    = PatternFill("solid", fgColor="FFC7CE")   # rosso  — >10h guida
_WARN_FONT    = Font(bold=False, color="9C5700")
_VIOL_FONT    = Font(bold=True,  color="9C0006")
_TIME_FORMAT  = "[h]:mm"

# Internal column name → Excel display header
_COL_MAP = [
    ("Driver",      "Driver"),
    ("Date",        "Date"),
    ("drive_sec",   "Daily Drive"),
    ("work_sec",    "Work"),
    ("avail_sec",   "Availability"),
    ("total_sec",   "Total work time"),
    ("note",        "Note"),
    ("Source File", "Source File"),
]
_TIME_INTERNAL = {"drive_sec", "work_sec", "avail_sec", "total_sec"}


def _xl_time(seconds: int) -> float:
    return seconds / 86400.0


def _autofit(ws) -> None:
    for col_cells in ws.columns:
        max_len = max(
            (len(str(c.value)) for c in col_cells if c.value is not None),
            default=8,
        )
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max_len + 2, 40)


def _write_data_sheet(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.active
    ws.title = "Dati"

    # Validate required columns
    required = {col for col, _ in _COL_MAP}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"DataFrame missing required columns: {missing}")

    headers = [display for _, display in _COL_MAP]
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c_idx, value=h)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
    ws.freeze_panes = "A2"

    row_idx = 2
    alt = False
    for driver, group in df.groupby("Driver", sort=True):
        group_sorted = group.sort_values("Date")
        driver_totals = {col: 0 for col in _TIME_INTERNAL}

        for _, data_row in group_sorted.iterrows():
            drive = int(data_row["drive_sec"])
            if drive > _EU_DAILY_EXTENDED:
                row_fill = _VIOL_FILL
                row_font = _VIOL_FONT
            elif drive > _EU_DAILY_NORMAL:
                row_fill = _WARN_FILL
                row_font = _WARN_FONT
            else:
                row_fill = _ALT_FILL if alt else None
                row_font = None
            for c_idx, (internal, _) in enumerate(_COL_MAP, 1):
                val = data_row[internal]
                if internal in _TIME_INTERNAL:
                    val = _xl_time(int(val))
                cell = ws.cell(row=row_idx, column=c_idx, value=val)
                if internal in _TIME_INTERNAL:
                    cell.number_format = _TIME_FORMAT
                if row_fill:
                    cell.fill = row_fill
                if row_font:
                    cell.font = row_font
                if internal == "Date":
                    cell.number_format = "YYYY-MM-DD"
            for col in _TIME_INTERNAL:
                driver_totals[col] += int(data_row[col])
            alt = not alt
            row_idx += 1

        # Totals row for this driver
        for c_idx, (internal, _) in enumerate(_COL_MAP, 1):
            if internal == "Driver":
                val = f"{driver} — Totale"
            elif internal in _TIME_INTERNAL:
                val = _xl_time(driver_totals[internal])
            else:
                val = None
            cell = ws.cell(row=row_idx, column=c_idx, value=val)
            cell.fill = _TOTAL_FILL
            cell.font = _TOTAL_FONT
            if internal in _TIME_INTERNAL and val is not None:
                cell.number_format = _TIME_FORMAT
        row_idx += 1

    _autofit(ws)
    # Ensure time columns are wide enough for [h]:mm rendered values
    for c_idx, (internal, _) in enumerate(_COL_MAP, 1):
        if internal in _TIME_INTERNAL:
            col_letter = get_column_letter(c_idx)
            ws.column_dimensions[col_letter].width = max(
                ws.column_dimensions[col_letter].width, 10
            )


def _write_summary_sheet(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Riepilogo")

    sum_cols = [
        ("Driver",     "Driver"),
        ("Month",      "Month"),
        ("drive_sec",  "Daily Drive"),
        ("work_sec",   "Work"),
        ("avail_sec",  "Availability"),
        ("total_sec",  "Total work time"),
    ]

    df2 = df.copy()
    df2["Month"] = pd.to_datetime(df2["Date"]).dt.to_period("M").astype(str)

    summary = (
        df2.groupby(["Driver", "Month"], sort=True)[list(_TIME_INTERNAL)]
        .sum()
        .reset_index()
    )

    for c_idx, (_, display) in enumerate(sum_cols, 1):
        cell = ws.cell(row=1, column=c_idx, value=display)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
    ws.freeze_panes = "A2"

    grand_totals = {col: 0 for col in _TIME_INTERNAL}
    alt = False
    for row_idx, (_, data_row) in enumerate(summary.iterrows(), 2):
        fill = _ALT_FILL if alt else None
        for c_idx, (internal, _) in enumerate(sum_cols, 1):
            val = data_row[internal]
            if internal in _TIME_INTERNAL:
                grand_totals[internal] += int(val)
                val = _xl_time(int(val))
            cell = ws.cell(row=row_idx, column=c_idx, value=val)
            if internal in _TIME_INTERNAL:
                cell.number_format = _TIME_FORMAT
            if fill:
                cell.fill = fill
        alt = not alt

    # Grand totals row
    total_row_idx = len(summary) + 2
    for c_idx, (internal, _) in enumerate(sum_cols, 1):
        if internal == "Driver":
            val = "TOTALE GENERALE"
        elif internal == "Month":
            val = None
        else:
            val = _xl_time(grand_totals[internal])
        cell = ws.cell(row=total_row_idx, column=c_idx, value=val)
        cell.fill = _TOTAL_FILL
        cell.font = _TOTAL_FONT
        if internal in _TIME_INTERNAL and val is not None:
            cell.number_format = _TIME_FORMAT

    _autofit(ws)


def compute_weekly_analysis(df: pd.DataFrame) -> pd.DataFrame:
    """
    Metriche settimanali per analista EU Reg. 561/2006.
    Settimana = lunedì-domenica (EU Art. 4(m)).
    """
    df2 = df.copy()
    df2["_date"] = pd.to_datetime(df2["Date"])
    # Periodi settimanali Mon-Sun
    df2["week"] = df2["_date"].dt.to_period("W-SUN")

    agg = (
        df2.groupby(["Driver", "week"], sort=True)
        .agg(
            drive_sec      = ("drive_sec",  "sum"),
            work_sec       = ("work_sec",   "sum"),
            avail_sec      = ("avail_sec",  "sum"),
            total_sec      = ("total_sec",  "sum"),
            giorni         = ("Date",       "count"),
            giorni_gt_9h   = ("drive_sec",  lambda x: int((x > _EU_DAILY_NORMAL).sum())),
            giorni_gt_10h  = ("drive_sec",  lambda x: int((x > _EU_DAILY_EXTENDED).sum())),
            max_daily_drive= ("drive_sec",  "max"),
            date_min       = ("_date",      "min"),
            date_max       = ("_date",      "max"),
        )
        .reset_index()
    )

    agg["ok_56h"] = agg["drive_sec"] <= _EU_WEEKLY

    # Rolling biweekly sum per driver
    rows = []
    for driver, grp in agg.groupby("Driver"):
        grp = grp.sort_values("week").copy()
        grp["bisett_drive_sec"] = grp["drive_sec"].rolling(2, min_periods=2).sum()
        grp["ok_90h"] = grp["bisett_drive_sec"].apply(
            lambda v: True if pd.isna(v) else v <= _EU_BIWEEKLY
        )
        rows.append(grp)

    result = pd.concat(rows, ignore_index=True) if rows else agg
    result["week_label"] = result.apply(
        lambda r: f"{r['date_min'].strftime('%d/%m')}–{r['date_max'].strftime('%d/%m/%Y')}", axis=1
    )
    return result


_WEEKLY_COL_MAP = [
    ("Driver",           "Driver"),
    ("week_label",       "Settimana"),
    ("giorni",           "Gg lavorati"),
    ("drive_sec",        "Guida sett."),
    ("work_sec",         "Lavoro sett."),
    ("max_daily_drive",  "Max giorn."),
    ("avg_daily_drive",  "Media giorn."),
    ("giorni_gt_9h",     "Gg >9h"),
    ("giorni_gt_10h",    "Gg >10h"),
    ("ok_56h",           "OK 56h?"),
    ("bisett_drive_sec", "Guida 2-sett."),
    ("ok_90h",           "OK 90h?"),
]
_WEEKLY_TIME_COLS = {"drive_sec", "work_sec", "max_daily_drive", "avg_daily_drive", "bisett_drive_sec"}
_OK_FILL   = PatternFill("solid", fgColor="C6EFCE")
_OK_FONT   = Font(bold=True, color="375623")
_NOK_FILL  = PatternFill("solid", fgColor="FFC7CE")
_NOK_FONT  = Font(bold=True, color="9C0006")


def _write_weekly_analysis_sheet(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Analisi Settimanale")

    weekly = compute_weekly_analysis(df)
    weekly["avg_daily_drive"] = weekly.apply(
        lambda r: r["drive_sec"] / r["giorni"] if r["giorni"] > 0 else 0, axis=1
    )

    # Header
    for c_idx, (_, display) in enumerate(_WEEKLY_COL_MAP, 1):
        cell = ws.cell(row=1, column=c_idx, value=display)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
    ws.freeze_panes = "A2"

    alt = False
    for row_idx, (_, row) in enumerate(weekly.iterrows(), 2):
        drive_w = int(row["drive_sec"]) if not pd.isna(row["drive_sec"]) else 0
        ok56    = bool(row["ok_56h"])
        bisett  = row.get("bisett_drive_sec")
        ok90    = bool(row["ok_90h"])

        for c_idx, (internal, _) in enumerate(_WEEKLY_COL_MAP, 1):
            val = row.get(internal)

            if internal in _WEEKLY_TIME_COLS:
                val = _xl_time(int(val)) if not pd.isna(val) else None
            elif internal in ("giorni", "giorni_gt_9h", "giorni_gt_10h"):
                val = int(val) if not pd.isna(val) else None
            elif internal == "ok_56h":
                val = "OK" if ok56 else f"SUPERA ({drive_w//3600}:{(drive_w%3600)//60:02d}h)"
            elif internal == "ok_90h":
                if pd.isna(row.get("bisett_drive_sec")):
                    val = "—"
                else:
                    val = "OK" if ok90 else f"SUPERA"

            cell = ws.cell(row=row_idx, column=c_idx, value=val)

            if internal in _WEEKLY_TIME_COLS and val is not None:
                cell.number_format = _TIME_FORMAT

            if internal == "ok_56h":
                cell.fill = _OK_FILL if ok56 else _NOK_FILL
                cell.font = _OK_FONT if ok56 else _NOK_FONT
            elif internal == "ok_90h" and not pd.isna(row.get("bisett_drive_sec")):
                cell.fill = _OK_FILL if ok90 else _NOK_FILL
                cell.font = _OK_FONT if ok90 else _NOK_FONT
            elif not (internal in ("ok_56h", "ok_90h")):
                base_fill = _ALT_FILL if alt else None
                if internal == "giorni_gt_10h" and not pd.isna(val) and int(row["giorni_gt_10h"]) > 2:
                    cell.fill = _VIOL_FILL
                    cell.font = _VIOL_FONT
                elif internal == "giorni_gt_9h" and not pd.isna(val) and int(row["giorni_gt_9h"]) > 0:
                    cell.fill = _WARN_FILL
                    cell.font = _WARN_FONT
                elif base_fill:
                    cell.fill = base_fill
        alt = not alt

    _autofit(ws)
    for c_idx, (internal, _) in enumerate(_WEEKLY_COL_MAP, 1):
        if internal in _WEEKLY_TIME_COLS:
            col_letter = get_column_letter(c_idx)
            ws.column_dimensions[col_letter].width = max(
                ws.column_dimensions[col_letter].width, 10
            )


_GIORNI_ITA = ["Lunedì", "Martedì", "Mercoledì", "Giovedì", "Venerdì", "Sabato", "Domenica"]

_UTIL_SOTTO   = PatternFill("solid", fgColor="DDEBF7")   # azzurro  — sotto-utilizzato
_UTIL_MODER   = PatternFill("solid", fgColor="FFEB9C")   # giallo   — moderato
_UTIL_OTT     = PatternFill("solid", fgColor="C6EFCE")   # verde    — ottimale
_UTIL_ALTA    = PatternFill("solid", fgColor="FFC7CE")   # rosso    — alta intensità
_SEC_FILL     = PatternFill("solid", fgColor="2E4057")   # intestazione sezione
_SEC_FONT     = Font(bold=True, color="FFFFFF", size=11)


def _util_class(util_pct: float) -> tuple[str, PatternFill]:
    """Classifica il tasso di utilizzo giornaliero."""
    if util_pct >= 95:
        return "ALTA INTENSITÀ", _UTIL_ALTA
    if util_pct >= 75:
        return "OTTIMALE", _UTIL_OTT
    if util_pct >= 50:
        return "MODERATO", _UTIL_MODER
    return "SOTTO-UTILIZZATO", _UTIL_SOTTO


def compute_utilization(df: pd.DataFrame) -> dict:
    """
    Calcola tre insiemi di metriche di utilizzo:
      - weekly:   per (Driver, settimana)
      - dowprofile: per (Driver, giorno_settimana)  — media su tutto il periodo
      - summary:  per Driver                        — indicatori aggregati
    """
    df2 = df.copy()
    df2["_date"]    = pd.to_datetime(df2["Date"])
    df2["week"]     = df2["_date"].dt.to_period("W-SUN")
    df2["dow"]      = df2["_date"].dt.dayofweek          # 0=Mon … 6=Sun
    df2["produttive_sec"] = df2["drive_sec"] + df2["work_sec"]

    # ── Sezione A: per settimana ──────────────────────────────────────────────
    weekly = (
        df2.groupby(["Driver", "week"], sort=True)
        .agg(
            giorni        = ("Date",           "count"),
            drive_sec     = ("drive_sec",      "sum"),
            work_sec      = ("work_sec",       "sum"),
            avail_sec     = ("avail_sec",      "sum"),
            produttive_sec= ("produttive_sec", "sum"),
            date_min      = ("_date",          "min"),
            date_max      = ("_date",          "max"),
        )
        .reset_index()
    )
    weekly["util_pct"]     = weekly.apply(
        lambda r: r["produttive_sec"] / (r["giorni"] * _EU_DAILY_NORMAL) * 100
        if r["giorni"] > 0 else 0, axis=1
    )
    weekly["headroom_h"]   = (_EU_WEEKLY - weekly["drive_sec"]).clip(lower=0) / 3600
    weekly["week_label"]   = weekly.apply(
        lambda r: f"{r['date_min'].strftime('%d/%m')}–{r['date_max'].strftime('%d/%m/%Y')}", axis=1
    )

    # ── Sezione B: profilo per giorno della settimana ─────────────────────────
    dow = (
        df2.groupby(["Driver", "dow"], sort=True)
        .agg(
            n_giorni      = ("Date",           "count"),
            drive_sec     = ("drive_sec",      "mean"),
            work_sec      = ("work_sec",       "mean"),
            avail_sec     = ("avail_sec",      "mean"),
            produttive_sec= ("produttive_sec", "mean"),
        )
        .reset_index()
    )
    dow["util_pct"] = dow["produttive_sec"] / _EU_DAILY_NORMAL * 100
    dow["giorno"]   = dow["dow"].map(lambda d: _GIORNI_ITA[d])

    # ── Sezione C: riepilogo conducente ───────────────────────────────────────
    # std dev guida giornaliera
    std_drive = df2.groupby("Driver")["drive_sec"].std().rename("std_drive_sec")
    n_weeks   = weekly.groupby("Driver")["week"].count().rename("n_settimane")
    avg_days  = weekly.groupby("Driver")["giorni"].mean().rename("avg_giorni_sett")

    summary_agg = (
        df2.groupby("Driver")
        .agg(
            avg_drive_sec = ("drive_sec",      "mean"),
            avg_prod_sec  = ("produttive_sec", "mean"),
            tot_avail_sec = ("avail_sec",      "sum"),
            max_drive_sec = ("drive_sec",      "max"),
            n_giorni_tot  = ("Date",           "count"),
        )
        .join(std_drive).join(n_weeks).join(avg_days)
        .reset_index()
    )
    summary_agg["avg_util_pct"] = summary_agg["avg_prod_sec"] / _EU_DAILY_NORMAL * 100
    summary_agg["cv_pct"]       = (
        summary_agg["std_drive_sec"] / summary_agg["avg_drive_sec"].replace(0, float("nan")) * 100
    )

    return {"weekly": weekly, "dow": dow, "summary": summary_agg}


def _section_header(ws, row: int, text: str, n_cols: int) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
    cell = ws.cell(row=row, column=1, value=text)
    cell.fill = _SEC_FILL
    cell.font = _SEC_FONT


def _write_utilization_sheet(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Analisi Utilizzo")
    data = compute_utilization(df)

    # ── Sezione A ─────────────────────────────────────────────────────────────
    A_COLS = [
        ("Driver",          "Driver"),
        ("week_label",      "Settimana"),
        ("giorni",          "Gg lavorati"),
        ("drive_sec",       "Guida"),
        ("work_sec",        "Lavoro"),
        ("avail_sec",       "Disponibilità"),
        ("produttive_sec",  "Produttive"),
        ("util_pct",        "Utilizzo %"),
        ("headroom_h",      "Margine EU (h)"),
        ("classe",          "Classe"),
    ]
    A_TIME = {"drive_sec", "work_sec", "avail_sec", "produttive_sec"}
    N_COLS = len(A_COLS)

    cur = 1
    _section_header(ws, cur, "A — UTILIZZO SETTIMANALE  (produttive / giorni×9h)", N_COLS)
    cur += 1
    for c_idx, (_, display) in enumerate(A_COLS, 1):
        cell = ws.cell(row=cur, column=c_idx, value=display)
        cell.fill = _HEADER_FILL; cell.font = _HEADER_FONT
    cur += 1

    alt = False
    for _, row in data["weekly"].iterrows():
        util   = float(row["util_pct"])
        classe, class_fill = _util_class(util)
        base   = _ALT_FILL if alt else None
        for c_idx, (internal, _) in enumerate(A_COLS, 1):
            if internal == "classe":
                val = classe
            elif internal in A_TIME:
                val = _xl_time(int(row[internal]))
            elif internal == "util_pct":
                val = round(util, 1)
            elif internal == "headroom_h":
                val = round(float(row["headroom_h"]), 1)
            elif internal == "giorni":
                val = int(row["giorni"])
            else:
                val = row.get(internal)
            cell = ws.cell(row=cur, column=c_idx, value=val)
            if internal in A_TIME:
                cell.number_format = _TIME_FORMAT
            if internal == "classe":
                cell.fill = class_fill; cell.font = _TOTAL_FONT
            elif internal == "util_pct":
                cell.fill = class_fill
            elif base:
                cell.fill = base
        alt = not alt
        cur += 1

    cur += 1  # riga vuota

    # ── Sezione B ─────────────────────────────────────────────────────────────
    B_COLS = [
        ("Driver",          "Driver"),
        ("giorno",          "Giorno"),
        ("n_giorni",        "N° occorrenze"),
        ("drive_sec",       "Media Guida"),
        ("work_sec",        "Media Lavoro"),
        ("avail_sec",       "Media Disponibilità"),
        ("produttive_sec",  "Media Produttive"),
        ("util_pct",        "Utilizzo % medio"),
    ]
    B_TIME = {"drive_sec", "work_sec", "avail_sec", "produttive_sec"}

    _section_header(ws, cur, "B — PROFILO PER GIORNO DELLA SETTIMANA  (medie sull'intero periodo)", N_COLS)
    cur += 1
    for c_idx, (_, display) in enumerate(B_COLS, 1):
        cell = ws.cell(row=cur, column=c_idx, value=display)
        cell.fill = _HEADER_FILL; cell.font = _HEADER_FONT
    cur += 1

    prev_driver = None
    alt = False
    for _, row in data["dow"].sort_values(["Driver", "dow"]).iterrows():
        driver = row["Driver"]
        if driver != prev_driver:
            alt = False
            prev_driver = driver
        util   = float(row["util_pct"])
        _, class_fill = _util_class(util)
        base   = _ALT_FILL if alt else None
        for c_idx, (internal, _) in enumerate(B_COLS, 1):
            if internal in B_TIME:
                val = _xl_time(int(row[internal]))
            elif internal == "util_pct":
                val = round(util, 1)
            elif internal == "n_giorni":
                val = int(row["n_giorni"])
            else:
                val = row.get(internal)
            cell = ws.cell(row=cur, column=c_idx, value=val)
            if internal in B_TIME:
                cell.number_format = _TIME_FORMAT
            if internal == "util_pct":
                cell.fill = class_fill
            elif base:
                cell.fill = base
        alt = not alt
        cur += 1

    cur += 1

    # ── Sezione C ─────────────────────────────────────────────────────────────
    C_COLS = [
        ("Driver",          "Driver"),
        ("n_settimane",     "Settimane"),
        ("n_giorni_tot",    "Gg totali"),
        ("avg_giorni_sett", "Gg/sett medi"),
        ("avg_drive_sec",   "Media guida/gg"),
        ("max_drive_sec",   "Max guida/gg"),
        ("avg_util_pct",    "Utilizzo % medio"),
        ("cv_pct",          "Variabilità %"),
        ("tot_avail_sec",   "Disponibilità totale"),
        ("profilo",         "Profilo"),
    ]
    C_TIME = {"avg_drive_sec", "max_drive_sec", "tot_avail_sec"}

    _section_header(ws, cur, "C — RIEPILOGO CONDUCENTE", N_COLS)
    cur += 1
    for c_idx, (_, display) in enumerate(C_COLS, 1):
        cell = ws.cell(row=cur, column=c_idx, value=display)
        cell.fill = _HEADER_FILL; cell.font = _HEADER_FONT
    cur += 1

    for _, row in data["summary"].sort_values("Driver").iterrows():
        util    = float(row["avg_util_pct"])
        cv      = float(row["cv_pct"]) if not pd.isna(row["cv_pct"]) else 0
        classe, class_fill = _util_class(util)
        avail_h = row["tot_avail_sec"] / 3600
        profilo_parts = [classe]
        if cv > 40:
            profilo_parts.append("scheduling irregolare")
        if avail_h > 10:
            profilo_parts.append(f"{avail_h:.0f}h attesa recuperabili")
        profilo = " · ".join(profilo_parts)

        for c_idx, (internal, _) in enumerate(C_COLS, 1):
            if internal in C_TIME:
                val = _xl_time(int(row[internal]))
            elif internal == "avg_util_pct":
                val = round(util, 1)
            elif internal == "cv_pct":
                val = round(cv, 1)
            elif internal == "avg_giorni_sett":
                val = round(float(row["avg_giorni_sett"]), 1)
            elif internal in ("n_settimane", "n_giorni_tot"):
                val = int(row[internal])
            elif internal == "profilo":
                val = profilo
            else:
                val = row.get(internal)
            cell = ws.cell(row=cur, column=c_idx, value=val)
            if internal in C_TIME:
                cell.number_format = _TIME_FORMAT
            if internal in ("avg_util_pct", "profilo"):
                cell.fill = class_fill
                if internal == "profilo":
                    cell.font = _TOTAL_FONT
        cur += 1

    _autofit(ws)
    # Larghezza minima colonne tempo
    for c_idx, (internal, _) in enumerate(A_COLS, 1):
        if internal in A_TIME:
            col_letter = get_column_letter(c_idx)
            ws.column_dimensions[col_letter].width = max(
                ws.column_dimensions[col_letter].width, 10
            )


# CCNL Autotrasporto Merci e Logistica — settimana corta (5 giorni)
_WORK_DOW_MAX   = 5    # dayofweek < 5 → Lun(0)…Ven(4) incluso
_FERIE_ANNUALI  = 22   # giorni lav./anno (settimana corta, art. 81 CCNL)
_ROL_ANNUALI    = 3    # permessi ROL/anno (ex festività abolite)


def _easter_monday(year: int) -> date:
    """Pasqua + 1 giorno via algoritmo anonimo gregoriano."""
    a = year % 19
    b, c = divmod(year, 100)
    d, e = divmod(b, 4)
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = divmod(c, 4)
    ll = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * ll) // 451
    month = (h + ll - 7 * m + 114) // 31
    day = (h + ll - 7 * m + 114) % 31 + 1
    return date(year, month, day) + timedelta(days=1)


def _festività_comuni(start: date, end: date) -> int:
    """Festività comuni IT+CH che cadono Lun-Ven in [start, end].

    Incluse: 1 gen, Pasquetta, 1 mag, 25 dic, 26 dic.
    Escluse per neutralità IT/CH: 6 gen, 25 apr, 2 giu, 1 ago,
    15 ago, 8 dic (nazionali o cantonali, non comuni a entrambi).
    """
    total = 0
    for year in range(start.year, end.year + 1):
        for h in (
            date(year, 1, 1),
            _easter_monday(year),
            date(year, 5, 1),
            date(year, 12, 25),
            date(year, 12, 26),
        ):
            if start <= h <= end and h.weekday() < _WORK_DOW_MAX:
                total += 1
    return total


_RANK1_FILL = PatternFill("solid", fgColor="FFD700")   # oro
_RANK2_FILL = PatternFill("solid", fgColor="C0C0C0")   # argento
_RANK3_FILL = PatternFill("solid", fgColor="CD7F32")   # bronzo
_RANK_FONT  = Font(bold=True, color="000000")


def _rank_fill(rank: int) -> PatternFill | None:
    if rank == 1: return _RANK1_FILL
    if rank == 2: return _RANK2_FILL
    if rank == 3: return _RANK3_FILL
    return None


def _ls_in_months(months_iter) -> int:
    """Conta giorni Lun-Ven nell'unione dei mesi dati."""
    total = 0
    for m in months_iter:
        mp = pd.Period(m, "M") if isinstance(m, str) else m
        all_d = pd.date_range(mp.to_timestamp(), mp.to_timestamp("D", "e"), freq="D")
        total += sum(1 for d in all_d if d.dayofweek < _WORK_DOW_MAX)
    return total


def compute_presence(df: pd.DataFrame) -> dict:
    """
    Calcola presenze per conducente:
      - per_driver: classifica per tasso presenza, con distinzione tra
        tasso_periodo (sull'intero arco first→last) e tasso_mesi_attivi
        (solo sui mesi in cui il conducente ha almeno un record — più
        affidabile quando il dataset copre solo scarichi parziali)
      - monthly: breakdown mensile per conducente
    """
    df2 = df.copy()
    df2["_date"] = pd.to_datetime(df2["Date"])
    df2["month"] = df2["_date"].dt.to_period("M")
    df2["dow"]   = df2["_date"].dt.dayofweek   # 0=Mon … 6=Sun

    per_driver_rows = []
    for driver, grp in df2.groupby("Driver"):
        first = grp["_date"].min()
        last  = grp["_date"].max()
        all_days   = pd.date_range(first, last, freq="D")
        gg_lun_ven = sum(1 for d in all_days if d.dayofweek < _WORK_DOW_MAX)

        attivi_lun_ven  = int((grp["dow"] < _WORK_DOW_MAX).sum())
        sab_grp         = grp[grp["dow"] == 5]
        attivi_sab_guida = int((sab_grp["drive_sec"] > 0).sum())
        attivi_sab_altro = int(((sab_grp["drive_sec"] == 0) & (sab_grp["work_sec"] > 0)).sum())
        attivi_domenica = int((grp["dow"] == 6).sum())
        inattivi        = gg_lun_ven - attivi_lun_ven

        tasso_periodo = attivi_lun_ven / gg_lun_ven * 100 if gg_lun_ven > 0 else 0.0

        # Mesi nel periodo e mesi con almeno un record
        all_months  = pd.period_range(first.to_period("M"), last.to_period("M"), freq="M")
        mesi_attivi = grp["month"].unique()
        n_mesi_tot  = len(all_months)
        n_mesi_dati = len(mesi_attivi)
        gap_flag    = n_mesi_tot - n_mesi_dati

        # Tasso nei soli mesi con dati (mitiga lacune da scarico parziale)
        ls_mesi_att = _ls_in_months(mesi_attivi)
        tasso_mesi  = attivi_lun_ven / ls_mesi_att * 100 if ls_mesi_att > 0 else 0.0

        # ── Correzione ferie + festività + ROL ───────────────────────────────
        ferie_stimate = round(n_mesi_tot / 12 * _FERIE_ANNUALI)
        rol_stimati   = round(n_mesi_tot / 12 * _ROL_ANNUALI)
        fest_periodo  = _festività_comuni(first.date(), last.date())
        gg_disponibili = max(gg_lun_ven - ferie_stimate - fest_periodo - rol_stimati, 1)
        tasso_corretto = round(
            min(attivi_lun_ven / gg_disponibili * 100, 200.0), 1
        )

        per_driver_rows.append({
            "Driver":          driver,
            "first_date":      first.date(),
            "last_date":       last.date(),
            "gg_periodo":      len(all_days),
            "gg_lun_ven":      gg_lun_ven,
            "gg_attivi":       attivi_lun_ven,
            "gg_inattivi":     inattivi,
            "gg_sab_guida":    attivi_sab_guida,
            "gg_sab_altro":    attivi_sab_altro,
            "gg_domenica_lav": attivi_domenica,
            "tasso_pct":       round(tasso_periodo, 1),
            "ferie_stimate":   ferie_stimate,
            "fest_periodo":    fest_periodo,
            "rol_stimati":     rol_stimati,
            "gg_disponibili":  gg_disponibili,
            "tasso_corretto":  tasso_corretto,
            "tasso_mesi_att":  round(tasso_mesi, 1),
            "n_mesi_tot":      n_mesi_tot,
            "n_mesi_dati":     n_mesi_dati,
            "gap_mesi":        gap_flag,
        })

    per_driver = (
        pd.DataFrame(per_driver_rows)
        .sort_values("tasso_pct", ascending=False)
        .reset_index(drop=True)
    )
    per_driver["rank"] = per_driver.index + 1

    mean_tasso = per_driver["tasso_pct"].mean()
    per_driver["vs_media_pp"] = (per_driver["tasso_pct"] - mean_tasso).round(1)

    # ── Dettaglio mensile ─────────────────────────────────────────────────────
    monthly_rows = []
    for (driver, month), grp in df2.groupby(["Driver", "month"]):
        p_start = month.to_timestamp()
        p_end   = month.to_timestamp("D", "e")
        all_m   = pd.date_range(p_start, p_end, freq="D")
        ls_mese = sum(1 for d in all_m if d.dayofweek < _WORK_DOW_MAX)
        gg_att       = int((grp["dow"] < _WORK_DOW_MAX).sum())
        sab_m        = grp[grp["dow"] == 5]
        gg_sab_g     = int((sab_m["drive_sec"] > 0).sum())
        gg_sab_a     = int(((sab_m["drive_sec"] == 0) & (sab_m["work_sec"] > 0)).sum())
        gg_dom       = int((grp["dow"] == 6).sum())
        fest_m       = _festività_comuni(p_start.date(), p_end.date())
        tasso_m      = gg_att / ls_mese * 100 if ls_mese > 0 else 0.0
        monthly_rows.append({
            "Driver":           driver,
            "Mese":             str(month),
            "gg_lun_ven_mese":  ls_mese,
            "gg_attivi":        gg_att,
            "gg_inattivi":      ls_mese - gg_att,
            "gg_sab_guida":     gg_sab_g,
            "gg_sab_altro":     gg_sab_a,
            "gg_domenica_lav":  gg_dom,
            "fest_mese":        fest_m,
            "tasso_pct":        round(tasso_m, 1),
        })

    monthly = pd.DataFrame(monthly_rows).sort_values(["Driver", "Mese"])
    return {"per_driver": per_driver, "monthly": monthly}


def _write_presence_sheet(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Presenze")
    data = compute_presence(df)
    n_drivers = len(data["per_driver"])

    # ── Note interpretative ───────────────────────────────────────────────────
    NOTE_LINES = [
        "LEGENDA FOGLIO PRESENZE",
        "",
        "Gg Lun-Ven      = giorni lun-ven nel periodo (denominatore tasso presenza)",
        "Gg lavorati     = giorni lun-ven in cui il tachigrafo ha registrato attività",
        "Gg assenti      = Gg Lun-Ven − Gg lavorati (include ferie, malattia, ecc.)",
        "Sab con guida   = sabati con driving > 0 (l'autista ha guidato di sabato)",
        "Sab altro lav.  = sabati con 'altro lavoro' (carico/scarico) senza guida",
        "Dom lavorate    = domeniche con attività (guida o lavoro) — normalmente 0",
        "",
        "Tasso presenza % = Gg lavorati / Gg Lun-Ven × 100",
        "Tasso corretto % = Gg lavorati / Gg disponibili × 100",
        "  dove Gg disponibili = Gg Lun-Ven − ferie stimate − festività comuni − ROL stimati",
        "",
        "Ferie stimate   = 22 gg/anno × (mesi periodo / 12)  [CCNL autotrasporto, sett. corta]",
        "Festività       = 1 gen, Pasquetta, 1 mag, 25 dic, 26 dic cadenti Lun-Ven",
        "                  (comuni IT e CH; escluse festività nazionali esclusive)",
        "ROL stimati     = 3 gg/anno × (mesi periodo / 12)  [ex festività abolite]",
        "",
        "Mesi gap        = mesi nel periodo senza nessun record (scarico parziale carta)",
        "Tasso mesi att. = tasso calcolato solo sui mesi con almeno un record",
        "                  (più affidabile in presenza di gap)  ",
    ]
    NOTE_FILL = PatternFill("solid", fgColor="EBF3FB")
    NOTE_FONT_TITLE = Font(bold=True, color="1F4E79", size=11)
    NOTE_FONT = Font(color="444444", size=9)

    cur = 1
    for i, line in enumerate(NOTE_LINES):
        cell = ws.cell(row=cur, column=1, value=line)
        cell.fill = NOTE_FILL
        cell.font = NOTE_FONT_TITLE if i == 0 else NOTE_FONT
        cur += 1
    cur += 1  # riga vuota dopo le note

    # ── Sezione A: Classifica ─────────────────────────────────────────────────
    A_COLS = [
        ("rank",           "Rank"),
        ("Driver",         "Driver"),
        ("first_date",     "Dal"),
        ("last_date",      "Al"),
        ("gg_periodo",     "Gg periodo"),
        ("gg_lun_ven",     "Gg Lun-Ven"),
        ("gg_attivi",      "Gg lavorati"),
        ("gg_inattivi",    "Gg assenti"),
        ("gg_sab_guida",   "Sab con guida"),
        ("gg_sab_altro",   "Sab altro lav."),
        ("gg_domenica_lav","Dom lavorate"),
        ("tasso_pct",      "Tasso presenza %"),
        ("vs_media_pp",    "vs Media (pp)"),
        ("ferie_stimate",  "Ferie stimate"),
        ("fest_periodo",   "Festività"),
        ("rol_stimati",    "ROL stimati"),
        ("gg_disponibili", "Gg disponibili"),
        ("tasso_corretto", "Tasso corretto %"),
        ("tasso_mesi_att", "Tasso mesi att. %"),
        ("n_mesi_tot",     "Mesi tot"),
        ("n_mesi_dati",    "Mesi c/dati"),
        ("gap_mesi",       "Mesi gap"),
    ]
    N_COLS = len(A_COLS)
    _col_idx = {internal: i for i, (internal, _) in enumerate(A_COLS, 1)}

    _INT_FIELDS = {
        "gg_periodo", "gg_lun_ven", "gg_attivi", "gg_inattivi",
        "gg_sab_guida", "gg_sab_altro", "gg_domenica_lav", "rank",
        "ferie_stimate", "fest_periodo", "rol_stimati", "gg_disponibili",
        "n_mesi_tot", "n_mesi_dati", "gap_mesi",
    }
    _FLOAT_FIELDS = {"tasso_pct", "vs_media_pp", "tasso_corretto", "tasso_mesi_att"}

    _section_header(ws, cur,
        "A — CLASSIFICA PRESENZE  (giorni attivi Lun-Ven / giorni Lun-Ven nel periodo; "
        "tasso corretto = su giorni disponibili al netto ferie+festività+ROL)", N_COLS)
    cur += 1
    for c_idx, (_, display) in enumerate(A_COLS, 1):
        cell = ws.cell(row=cur, column=c_idx, value=display)
        cell.fill = _HEADER_FILL; cell.font = _HEADER_FONT
    cur += 1

    for _, row in data["per_driver"].iterrows():
        rank     = int(row["rank"])
        tasso    = float(row["tasso_pct"])
        vs_media = float(row["vs_media_pp"])
        tc       = float(row["tasso_corretto"])
        rfill    = _rank_fill(rank)

        for c_idx, (internal, _) in enumerate(A_COLS, 1):
            val = row.get(internal)
            if internal in _INT_FIELDS:
                val = int(val) if val is not None else None
            elif internal in _FLOAT_FIELDS:
                val = float(val)
            elif internal in ("first_date", "last_date"):
                val = str(val)

            cell = ws.cell(row=cur, column=c_idx, value=val)

            if rfill:
                cell.fill = rfill; cell.font = _RANK_FONT
            elif internal == "tasso_pct":
                if tasso >= 80:    cell.fill = _OK_FILL
                elif tasso >= 60:  cell.fill = _WARN_FILL
                else:              cell.fill = _NOK_FILL
            elif internal == "vs_media_pp":
                if vs_media > 0:   cell.fill = _OK_FILL
                elif vs_media < -10: cell.fill = _NOK_FILL
            elif internal == "tasso_corretto":
                if tc >= 90:       cell.fill = _OK_FILL
                elif tc >= 70:     cell.fill = _WARN_FILL
                else:              cell.fill = _NOK_FILL
            elif internal == "tasso_mesi_att":
                tma = float(val) if val is not None else 0.0
                if tma >= 80:      cell.fill = _OK_FILL
                elif tma >= 60:    cell.fill = _WARN_FILL
                else:              cell.fill = _NOK_FILL
            elif internal == "gap_mesi" and val and int(val) > 0:
                cell.fill = _WARN_FILL

        cur += 1

    # riga media colleghi
    mean_tasso_val = data["per_driver"]["tasso_pct"].mean()
    mean_gg_val    = data["per_driver"]["gg_attivi"].mean()
    mean_tc_val    = data["per_driver"]["tasso_corretto"].mean()
    for c in range(1, N_COLS + 1):
        ws.cell(row=cur, column=c).fill = _TOTAL_FILL
    ws.cell(row=cur, column=1, value="—")
    ws.cell(row=cur, column=2, value="MEDIA COLLEGHI").font = _TOTAL_FONT
    ws.cell(row=cur, column=_col_idx["gg_attivi"],      value=round(mean_gg_val, 1))
    ws.cell(row=cur, column=_col_idx["tasso_pct"],      value=round(mean_tasso_val, 1))
    ws.cell(row=cur, column=_col_idx["tasso_corretto"], value=round(mean_tc_val, 1))
    cur += 2

    # ── Sezione B: Dettaglio mensile ──────────────────────────────────────────
    B_COLS = [
        ("Driver",          "Driver"),
        ("Mese",            "Mese"),
        ("gg_lun_ven_mese", "Gg Lun-Ven"),
        ("gg_attivi",       "Gg lavorati"),
        ("gg_inattivi",     "Gg assenti"),
        ("gg_sab_guida",    "Sab con guida"),
        ("gg_sab_altro",    "Sab altro lav."),
        ("gg_domenica_lav", "Dom lavorate"),
        ("fest_mese",       "Festività"),
        ("tasso_pct",       "Tasso %"),
    ]

    _section_header(ws, cur, "B — DETTAGLIO MENSILE", N_COLS)
    cur += 1
    for c_idx, (_, display) in enumerate(B_COLS, 1):
        cell = ws.cell(row=cur, column=c_idx, value=display)
        cell.fill = _HEADER_FILL; cell.font = _HEADER_FONT
    cur += 1

    alt = False
    prev_driver = None
    for _, row in data["monthly"].iterrows():
        driver = row["Driver"]
        if driver != prev_driver:
            alt = False
            prev_driver = driver
        tasso = float(row["tasso_pct"])
        base  = _ALT_FILL if alt else None
        for c_idx, (internal, _) in enumerate(B_COLS, 1):
            val = row.get(internal)
            if internal in ("gg_lun_ven_mese", "gg_attivi", "gg_inattivi",
                            "gg_sab_guida", "gg_sab_altro", "gg_domenica_lav", "fest_mese"):
                val = int(val)
            elif internal == "tasso_pct":
                val = float(val)
            cell = ws.cell(row=cur, column=c_idx, value=val)
            if internal == "tasso_pct":
                if tasso >= 80:   cell.fill = _OK_FILL
                elif tasso >= 60: cell.fill = _WARN_FILL
                else:             cell.fill = _NOK_FILL
            elif base:
                cell.fill = base
        alt = not alt
        cur += 1

    _autofit(ws)


def write_excel(df: pd.DataFrame, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    _write_data_sheet(wb, df)
    _write_summary_sheet(wb, df)
    _write_weekly_analysis_sheet(wb, df)
    _write_utilization_sheet(wb, df)
    _write_presence_sheet(wb, df)
    wb.save(path)


def main():
    import argparse
    config = load_config()

    parser = argparse.ArgumentParser(
        description="Estrai ore tachigrafo da file .ddd",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=f"Config: {_CONFIG_FILE}",
    )
    parser.add_argument("folder", nargs="?", type=Path,
                        help="Cartella con file .ddd (sovrascrive config.ini)")
    parser.add_argument("output", nargs="?", type=Path,
                        help="File Excel di output (sovrascrive config.ini)")
    parser.add_argument("--tz", default=None,
                        help="Fuso orario locale (default: Europe/Rome o config.ini)")
    args = parser.parse_args()

    # Risolve fuso orario: CLI > config > default
    tz_name = args.tz or config["tz"]
    try:
        tz = ZoneInfo(tz_name)
    except ZoneInfoNotFoundError:
        sys.exit(f"Fuso orario non valido: {tz_name}")

    # Risolve cartelle di input: CLI > config
    if args.folder:
        folders = [args.folder]
    elif config["input_paths"]:
        folders = config["input_paths"]
    else:
        parser.error(
            "Specificare una cartella oppure configurare [paths] input in config.ini"
        )

    # Risolve path di output: CLI > config > default
    out_path = args.output or config["output_path"] or Path("orari_driver.xlsx")

    all_records: list[dict] = []
    for folder in folders:
        if not folder.exists():
            print(f"ATTENZIONE: cartella non trovata: {folder}", file=sys.stderr)
            continue
        for file in sorted(folder.glob("*.ddd")):
            try:
                all_records.extend(parse_ddd_file(file, tz))
            except Exception as exc:
                print(f"ERRORE {file.name}: {exc}", file=sys.stderr)

    if not all_records:
        sys.exit("Nessun file .ddd valido trovato.")

    df = pd.DataFrame(all_records)

    n_before = len(df)
    dupes = df.duplicated(subset=["Driver", "Date"], keep=False)
    if dupes.any():
        # Conflitti reali: stesso (Driver, Date) ma drive/work/avail diversi
        conflict_mask = dupes & df.groupby(["Driver", "Date"])[
            ["drive_sec", "work_sec", "avail_sec"]
        ].transform("nunique").gt(1).any(axis=1)
        n_conflicts = int(df[conflict_mask][["Driver", "Date"]].drop_duplicates().shape[0])

        print("ATTENZIONE: dati sovrapposti (stesso conducente/data, file diversi):", file=sys.stderr)
        overlap = df[dupes][["Driver", "Date", "Source File"]].sort_values(["Driver", "Date"])
        print(overlap.to_string(index=False), file=sys.stderr)
        # Deduplicazione: per stesso conducente/data, mantieni il record più completo
        df.sort_values("total_sec", ascending=False, inplace=True)
        df.drop_duplicates(subset=["Driver", "Date"], keep="first", inplace=True)
        n_removed = n_before - len(df)
        print(
            f"  → sovrapposizioni: {n_removed} righe rimosse su {n_before} "
            f"({n_removed * 100 / n_before:.0f}%); {len(df)} righe mantenute; "
            f"{n_conflicts} giornate con valori discordanti.",
            file=sys.stderr,
        )

    df.sort_values(["Driver", "Date"], inplace=True)
    write_excel(df, out_path)
    print(f"Creato '{out_path}' con {len(df)} righe.")


if __name__ == "__main__":
    main()
