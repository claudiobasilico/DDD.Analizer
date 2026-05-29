#!/usr/bin/env python3
"""Flask web interface for DDD Analyzer."""

import io
import struct
import sys
import uuid
import warnings
from datetime import date, datetime, timezone
from pathlib import Path
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

from flask import Flask, jsonify, render_template, request, send_file

import pandas as pd

from ddd_reader import _parse_tlv, _decode_name
from main import load_config, parse_ddd_file, write_excel

app = Flask(__name__)
app.secret_key = "ddd-analyzer-local"

# In-memory store for generated files available for download
_downloads: dict[str, Path] = {}


def _fast_scan_file(path: Path) -> tuple[str, date | None, date | None]:
    """Read driver name and date range from a DDD file without parsing activities.

    Reads only record timestamps (4 bytes per daily record header) instead of
    decoding all ActivityChangeInfo words — ~10x faster than full parse.
    """
    data = path.read_bytes()
    blocks = _parse_tlv(data)

    name = (_decode_name(blocks.get(0x0520, b"")) or "Unknown").strip().title()

    d_min: date | None = None
    d_max: date | None = None

    act_data = blocks.get(0x0504, b"")
    if len(act_data) >= 4:
        ptr_oldest = struct.unpack_from(">H", act_data, 0)[0]
        buf = act_data[4:]
        buf_size = len(buf)
        starts = [ptr_oldest % buf_size] if ptr_oldest > 0 else [0]
        if ptr_oldest > 0 and struct.unpack_from(">H", act_data, 2)[0] < ptr_oldest:
            starts.append(0)  # ciclato: aggiungi inizio buffer

        for start in starts:
            pos = start
            for _ in range(500):
                if pos + 8 > buf_size:
                    break
                rec_len = struct.unpack_from(">H", buf, pos + 2)[0]
                if rec_len < 12 or rec_len > 2000:
                    break
                ts = struct.unpack_from(">I", buf, pos + 4)[0]
                if 946684800 <= ts <= 2208988800:
                    d = datetime.fromtimestamp(ts, tz=timezone.utc).date()
                    if d_min is None or d < d_min:
                        d_min = d
                    if d_max is None or d > d_max:
                        d_max = d
                pos += rec_len

    return name, d_min, d_max


def _scan_ddd_folder(folder: Path) -> dict:
    drivers: set[str] = set()
    date_min: date | None = None
    date_max: date | None = None
    file_count = 0

    for f in sorted(folder.glob("*.ddd")):
        try:
            name, d_min, d_max = _fast_scan_file(f)
            drivers.add(name)
            if d_min and (date_min is None or d_min < date_min):
                date_min = d_min
            if d_max and (date_max is None or d_max > date_max):
                date_max = d_max
            file_count += 1
        except Exception:
            pass

    return {
        "file_count": file_count,
        "drivers": sorted(drivers),
        "date_min": date_min.isoformat() if date_min else None,
        "date_max": date_max.isoformat() if date_max else None,
    }


@app.get("/")
def index():
    cfg = load_config()
    default_folder = str(cfg["input_paths"][0]) if cfg["input_paths"] else ""
    default_output  = str(cfg["output_path"]) if cfg["output_path"] else ""
    default_tz      = cfg.get("tz", "Europe/Rome")
    today = date.today().isoformat()
    return render_template(
        "index.html",
        default_folder=default_folder,
        default_output=default_output,
        default_tz=default_tz,
        default_date_from="",
        default_date_to=today,
    )


@app.post("/api/scan")
def api_scan():
    body = request.get_json(silent=True) or {}
    folder_str = (body.get("folder") or "").strip()
    if not folder_str:
        return jsonify({"error": "Cartella non specificata."}), 400

    folder = Path(folder_str)
    if not folder.exists():
        return jsonify({"error": f"Cartella non trovata: {folder_str}"}), 404
    if not folder.is_dir():
        return jsonify({"error": f"Il percorso non e' una cartella: {folder_str}"}), 400

    result = _scan_ddd_folder(folder)
    if result["file_count"] == 0:
        return jsonify({"error": "Nessun file .ddd trovato nella cartella."}), 404

    return jsonify(result)


@app.post("/api/run")
def api_run():
    body = request.get_json(silent=True) or {}

    folder_str  = (body.get("folder") or "").strip()
    date_from_s = (body.get("date_from") or "").strip()
    date_to_s   = (body.get("date_to") or "").strip()
    driver_name = (body.get("driver") or "").strip()
    tz_name     = (body.get("tz") or "Europe/Rome").strip()
    output_str  = (body.get("output") or "").strip()

    if not folder_str:
        return jsonify({"error": "Cartella non specificata."}), 400
    if not date_from_s or not date_to_s:
        return jsonify({"error": "Specificare il periodo di analisi."}), 400

    try:
        date_from = date.fromisoformat(date_from_s)
        date_to   = date.fromisoformat(date_to_s)
    except ValueError:
        return jsonify({"error": "Formato data non valido (atteso YYYY-MM-DD)."}), 400

    if date_from > date_to:
        return jsonify({"error": "Data inizio successiva alla data fine."}), 400

    try:
        tz = ZoneInfo(tz_name)
    except ZoneInfoNotFoundError:
        return jsonify({"error": f"Fuso orario non valido: {tz_name}"}), 400

    folder = Path(folder_str)
    if not folder.is_dir():
        return jsonify({"error": f"Cartella non trovata: {folder_str}"}), 404

    # Parse all DDD files, collect warnings
    all_records: list[dict] = []
    parse_warnings: list[str] = []

    stderr_capture = io.StringIO()
    _orig_stderr = sys.stderr
    sys.stderr = stderr_capture

    for f in sorted(folder.glob("*.ddd")):
        try:
            all_records.extend(parse_ddd_file(f, tz))
        except Exception as exc:
            parse_warnings.append(f"{f.name}: {exc}")

    sys.stderr = _orig_stderr
    captured = stderr_capture.getvalue()
    if captured:
        parse_warnings.extend(
            line for line in captured.splitlines() if line.strip()
        )

    if not all_records:
        return jsonify({"error": "Nessun record trovato nei file .ddd."}), 404

    df = pd.DataFrame(all_records)

    # Filter by date range
    df = df[(df["Date"] >= date_from) & (df["Date"] <= date_to)]
    if df.empty:
        return jsonify({"error": f"Nessun dato nel periodo {date_from_s} – {date_to_s}."}), 404

    # Filter by driver
    if driver_name:
        df = df[df["Driver"] == driver_name]
        if df.empty:
            return jsonify({"error": f"Nessun dato per il conducente '{driver_name}' nel periodo selezionato."}), 404

    # Deduplicate overlapping files.
    # Una carta DDD contiene un buffer rolling di ~28 giorni: download successivi
    # condividono ~27 giorni di dati identici. Sovrapposizioni alte sono normali.
    n_before = len(df)
    # Conflitti reali: stesso (Driver, Date) ma valori diversi → segnale di
    # parsing incoerente o di giornata parziale catturata al momento del download.
    conflict_mask = df.duplicated(subset=["Driver", "Date"], keep=False) & \
        df.groupby(["Driver", "Date"])[["drive_sec", "work_sec", "avail_sec"]] \
          .transform("nunique").gt(1).any(axis=1)
    n_conflicts = int(df[conflict_mask][["Driver", "Date"]].drop_duplicates().shape[0])

    df = df.sort_values("total_sec", ascending=False)
    df = df.drop_duplicates(subset=["Driver", "Date"], keep="first")
    n_removed = n_before - len(df)
    if n_removed > 0:
        msg = (f"Sovrapposizioni DDD: {n_removed} righe rimosse su {n_before} "
               f"({n_removed * 100 / n_before:.0f}% — normale: buffer carta ~28gg/scarico).")
        if n_conflicts > 0:
            msg += (f" Di queste, {n_conflicts} giornate con valori discordanti "
                    f"tra file diversi (mantenuto il record con piu' attivita').")
        parse_warnings.append(msg)

    df = df.sort_values(["Driver", "Date"])

    # Determine output path
    if output_str:
        out_path = Path(output_str)
        token = None
    else:
        token = str(uuid.uuid4())
        suffix = f"_{driver_name.replace(' ', '_')}" if driver_name else ""
        out_path = Path("/tmp") / f"ddd_report_{token}{suffix}.xlsx"
        _downloads[token] = out_path

    try:
        write_excel(df, out_path)
    except Exception as exc:
        return jsonify({"error": f"Errore generazione Excel: {exc}"}), 500

    result = {
        "rows":     len(df),
        "drivers":  int(df["Driver"].nunique()),
        "warnings": parse_warnings,
    }
    if token:
        result["download_url"] = f"/download/{token}"
    else:
        result["saved_to"] = str(out_path)

    return jsonify(result)


@app.get("/download/<token>")
def download(token: str):
    path = _downloads.get(token)
    if not path or not path.exists():
        return "File non trovato o scaduto.", 404
    return send_file(path, as_attachment=True, download_name=path.name)


if __name__ == "__main__":
    app.run(host="0.0.0.0", debug=True, port=5006)
