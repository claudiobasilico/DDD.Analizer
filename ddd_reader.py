"""
Parser Python nativo per file DDD di tachigrafo digitale (driver card download).

Implementa il sottoinsieme del formato binario EU Reg. 3821/85 / 2016/799
necessario per estrarre identificazione conducente e record attività giornaliere.

Struttura TLV del file:
    TAG (2 byte big-endian) | CRYPT_FLAG (1 byte) | LENGTH (2 byte big-endian) | VALUE

Tag rilevanti:
    0x0520 - EF_Identification  (nome conducente)
    0x0504 - EF_Driver_Activity_Data  (record attività)

ActivityChangeInfo (2 byte big-endian per ogni punto di cambio):
    bit 15    : slot (0=conducente, 1=co-conducente)
    bit 14    : crew status
    bit 13    : card inserted
    bit 12-11 : activity (0=rest, 1=availability, 2=work, 3=driving)
    bit 10-0  : time_min (minuti dalla mezzanotte, 0-1439)
"""

import struct
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from enum import IntEnum
from pathlib import Path


class ActivityKind(IntEnum):
    REST         = 0
    AVAILABILITY = 1
    WORKING      = 2
    DRIVING      = 3


@dataclass
class Activity:
    start_time: datetime   # UTC-aware
    end_time:   datetime   # UTC-aware
    kind:       ActivityKind


class _Identification:
    __slots__ = ("driver_card_holder_name",)

    def __init__(self, name: str):
        self.driver_card_holder_name = name


class Reader:
    """Legge un file .ddd di download carta conducente."""

    def __init__(self, identification: _Identification, activities: list[Activity]):
        self._identification = identification
        self._activities = activities

    @classmethod
    def from_file(cls, path: "Path | str") -> "Reader":
        data = Path(path).read_bytes()
        blocks = _parse_tlv(data)
        name = _decode_name(blocks.get(0x0520, b""))
        activities = _decode_activities(blocks.get(0x0504, b""))
        return cls(_Identification(name), activities)

    @property
    def identification(self) -> _Identification:
        return self._identification

    @property
    def activities(self) -> list[Activity]:
        return self._activities


# ---------------------------------------------------------------------------
# Parsing TLV
# ---------------------------------------------------------------------------

def _parse_tlv(data: bytes) -> dict[int, bytes]:
    """Percorre lo stream TLV e restituisce {tag: value_bytes} per i tag rilevanti."""
    WANTED = {0x0504, 0x0520}
    out: dict[int, bytes] = {}
    pos = 0
    n = len(data)
    while pos + 5 <= n:
        tag    = struct.unpack_from(">H", data, pos)[0]
        length = struct.unpack_from(">H", data, pos + 3)[0]   # salta crypt_flag (pos+2)
        pos += 5
        if pos + length > n:
            break
        if tag in WANTED and tag not in out:   # prima occorrenza = dati, seconda = MAC/firma
            out[tag] = data[pos : pos + length]
        pos += length
    return out


# ---------------------------------------------------------------------------
# Decodifica nome conducente (tag 0x0520)
# ---------------------------------------------------------------------------

def _strip_name(raw: bytes) -> str:
    """Decodifica campo Name (36 byte): 1 byte codePage + 35 byte testo ISO 8859-1."""
    if len(raw) < 2:
        return ""
    return raw[1:36].rstrip(b"\xff\x00 ").decode("iso-8859-1", errors="replace").strip()


def _decode_name(data: bytes) -> str:
    """
    Layout EF_Identification (0x0520):
      offset 0-64  : CardIdentification (65 byte)
      offset 65-100: surname  (36 byte Name)
      offset 101-136: firstnames (36 byte Name)
    """
    if len(data) < 137:
        return ""
    surname    = _strip_name(data[65:101])
    firstnames = _strip_name(data[101:137])
    full = f"{surname} {firstnames}".strip()
    return full.title() if full else ""


# ---------------------------------------------------------------------------
# Decodifica attività (tag 0x0504)
# ---------------------------------------------------------------------------

def _decode_activities(data: bytes) -> list[Activity]:
    """
    Layout EF_Driver_Activity_Data (0x0504):
      byte 0-1: activityPointerOldest  (offset del record più antico)
      byte 2-3: activityPointerNewest  (offset del record più recente)
      byte 4+ : buffer circolare di CardActivityDailyRecord

    Nota: lo spec EU elenca i due puntatori in ordine OLDEST, NEWEST
    (verificato empiricamente: bytes[0:2]=0 punta all'inizio del buffer
    dove risiede sempre il record più vecchio in buffer non ciclati).

    Buffer non ciclato (ptr_oldest == 0):
      record da 0 in avanti, stop al primo rec_len invalido.

    Buffer ciclato (ptr_oldest > 0, ptr_newest < ptr_oldest):
      leggi [ptr_oldest … buf_size) poi [0 … ptr_oldest) —
      la zona [ptr_newest_end … ptr_oldest) è garbage e viene ignorata
      perché _read_records_linear si ferma al primo rec_len invalido.

    Buffer parzialmente usato non ciclato (ptr_oldest > 0, ptr_newest > ptr_oldest):
      leggi [ptr_oldest … buf_size), stop naturale al primo rec_len invalido.
    """
    if len(data) < 4:
        return []

    ptr_oldest = struct.unpack_from(">H", data, 0)[0]
    ptr_newest = struct.unpack_from(">H", data, 2)[0]
    buf        = data[4:]
    buf_size   = len(buf)
    if buf_size == 0:
        return []

    activities: list[Activity] = []

    if ptr_oldest == 0:
        # Buffer non ciclato: i record vanno da 0 in avanti
        _read_records_linear(buf, 0, buf_size, activities)
    elif ptr_newest >= ptr_oldest:
        # Buffer con offset iniziale ma non ciclato
        _read_records_linear(buf, ptr_oldest % buf_size, buf_size, activities)
    else:
        # Buffer ciclato (ptr_newest < ptr_oldest):
        # Vecchi record al fondo, nuovi record dall'inizio fino a ptr_oldest
        _read_records_linear(buf, ptr_oldest % buf_size, buf_size, activities)
        _read_records_linear(buf, 0, ptr_oldest, activities)

    return activities


def _read_records_linear(buf: bytes, start: int, stop: int,
                         out: list[Activity]) -> None:
    """Legge record CardActivityDailyRecord da start a stop (lineare, no wrap)."""
    pos = start
    for _ in range(500):
        if pos + 4 > stop or pos + 4 > len(buf):
            break
        rec_len = struct.unpack_from(">H", buf, pos + 2)[0]
        if rec_len < 12 or rec_len > 2000:
            break
        end = pos + rec_len
        if end > stop or end > len(buf):   # non sforare nella zona garbage del buffer
            break
        ts = struct.unpack_from(">I", buf, pos + 4)[0]
        if 946684800 <= ts <= 2208988800:   # 2000-2040 sanity check
            _parse_daily_record(buf[pos:end], out)
        pos = end


def _parse_daily_record(rec: bytes, out: list[Activity]) -> None:
    """
    Layout CardActivityDailyRecord:
      byte 0-1: activityPreviousRecordLength
      byte 2-3: activityRecordLength
      byte 4-7: activityRecordDate (TimeReal = unix timestamp uint32 big-endian)
      byte 8-9: activityDailyPresenceCounter (BCD)
      byte 10-11: activityDayDistance
      byte 12+ : ActivityChangeInfo entries (2 byte ciascuno)
    """
    if len(rec) < 12:
        return

    timestamp = struct.unpack_from(">I", rec, 4)[0]
    if timestamp == 0 or timestamp >= 0xFFFF_FFFF:
        return
    try:
        base = datetime.fromtimestamp(timestamp, tz=timezone.utc).replace(
            hour=0, minute=0, second=0, microsecond=0
        )
    except (OSError, OverflowError, ValueError):
        return

    # Raccoglie punti di cambio attività per il conducente (non co-conducente)
    points: list[tuple[int, ActivityKind]] = []
    for i in range((len(rec) - 12) // 2):
        word = struct.unpack_from(">H", rec, 12 + i * 2)[0]
        if word in (0x0000, 0xFFFF):
            continue
        time_min    = word & 0x07FF
        activity    = ActivityKind((word >> 11) & 0x03)
        is_codriver = (word >> 13) & 0x01
        if is_codriver or time_min > 1439:
            continue
        points.append((time_min, activity))

    # Converte i punti di cambio in intervalli Activity
    for j, (start_min, kind) in enumerate(points):
        end_min = points[j + 1][0] if j + 1 < len(points) else 1440
        if end_min <= start_min:
            continue
        out.append(Activity(
            start_time=base + timedelta(minutes=start_min),
            end_time=base + timedelta(minutes=end_min),
            kind=kind,
        ))
