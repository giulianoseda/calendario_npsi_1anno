#!/usr/bin/env python3
"""
Scarica l'Excel delle lezioni da OneDrive e lo trasforma in un calendario .ics
a cui l'iPhone (o Google Calendar) puo' iscriversi.

Struttura attesa del foglio (quella del file della Scuola di Specializzazione):
  - una cella di intestazione con la data, es. "giovedì 3 dicembre 2026"
  - nella colonna subito a SINISTRA, sotto l'intestazione, gli orari (8:30, 9:30, ...)
  - nella colonna dell'intestazione, accanto a ogni orario, la materia/docente
Ogni riga oraria dura 1 ora; righe consecutive con lo stesso testo vengono unite
in un unico evento (es. 8:30-12:30).

Uso:
  python genera_calendario.py                      # scarica da ONEDRIVE_URL
  python genera_calendario.py --file lezioni.xlsx  # usa un file locale
"""
import argparse
import base64
import datetime as dt
import hashlib
import io
import os
import re
import sys
import unicodedata
import urllib.request
from zoneinfo import ZoneInfo

import openpyxl

# Link di condivisione del file (puo' essere sovrascritto dalla variabile d'ambiente ONEDRIVE_URL)
DEFAULT_URL = "https://1drv.ms/x/c/7a5956600392306e/IQB96pV4HIiQTITQ4fezQo-AAcC3mQRrbq48Py4N7aMhi9w?e=pBLHHU"

CAL_NAME = "Lezioni Specializzazione NP"
TZ = ZoneInfo("Europe/Rome")
SLOT_MINUTES = 60          # durata di ogni riga oraria
MAX_ROWS_PER_DAY = 16      # quante righe sotto l'intestazione esaminare al massimo
OUTPUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "docs", "lezioni.ics")

MESI = {
    "gennaio": 1, "febbraio": 2, "marzo": 3, "aprile": 4, "maggio": 5, "giugno": 6,
    "luglio": 7, "agosto": 8, "settembre": 9, "ottobre": 10, "novembre": 11, "dicembre": 12,
}
DATE_RE = re.compile(r"(\d{1,2})\s+([a-z]+)\s+(\d{4})")
UA = {"User-Agent": "Mozilla/5.0 (calendario-lezioni)"}


# ---------------------------------------------------------------- download
def _get(url):
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read()


def download_xlsx(share_url):
    """Prova piu' modi di scaricare un file condiviso da OneDrive personale."""
    m = re.search(r"/c/([0-9a-fA-F]+)/([A-Za-z0-9_-]+)", share_url)
    cid, share = (m.group(1), m.group(2)) if m else (None, None)
    b64 = lambda u: "u!" + base64.urlsafe_b64encode(u.encode()).decode().rstrip("=")
    sep = "&" if "?" in share_url else "?"

    candidates = []
    if cid:
        candidates += [
            f"https://my.microsoftpersonalcontent.com/personal/{cid}/_layouts/15/download.aspx?share={share}",
            f"https://onedrive.live.com/personal/{cid}/_layouts/15/download.aspx?share={share}",
            f"https://onedrive.live.com/download?cid={cid.upper()}&share={share}",
        ]
    candidates += [
        f"https://api.onedrive.com/v1.0/shares/{b64(share_url)}/root/content",
        f"https://api.onedrive.com/v1.0/shares/{b64(share_url.split('?')[0])}/root/content",
        share_url + sep + "download=1",
    ]

    errors = []
    for url in candidates:
        try:
            req = urllib.request.Request(url, headers=UA)
            with urllib.request.urlopen(req, timeout=60) as r:
                data, ctype, final = r.read(), r.headers.get("Content-Type"), r.geturl()
            if data[:2] == b"PK":  # un .xlsx e' un file zip
                print(f"Scaricato da: {url}")
                return data
            errors.append(f"{url}\n      -> non e' un Excel ({ctype}, {len(data)} byte, finale: {final[:120]})")
        except Exception as e:  # noqa: BLE001
            errors.append(f"{url}\n      -> {e}")
    raise SystemExit("Impossibile scaricare l'Excel da OneDrive:\n  " + "\n  ".join(errors))


# ---------------------------------------------------------------- parsing
def norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().lower()


def as_date(v):
    """Restituisce una data se la cella e' un'intestazione di giorno, altrimenti None."""
    if isinstance(v, dt.datetime):
        return v.date() if (v.hour, v.minute) == (0, 0) and v.year > 1900 else None
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str):
        m = DATE_RE.search(norm(v))
        if m and m.group(2) in MESI:
            try:
                return dt.date(int(m.group(3)), MESI[m.group(2)], int(m.group(1)))
            except ValueError:
                return None
    return None


def as_time(v):
    if isinstance(v, dt.datetime):
        return v.time() if v.year <= 1900 or v.date() == dt.date(1899, 12, 30) else None
    if isinstance(v, dt.time):
        return v
    if isinstance(v, (int, float)) and 0 < v < 1:          # frazione di giorno
        mins = round(v * 24 * 60)
        return dt.time(mins // 60, mins % 60)
    if isinstance(v, str):
        m = re.fullmatch(r"\s*(\d{1,2})[:.](\d{2})(?::\d{2})?\s*", v)
        if m and int(m.group(1)) < 24:
            return dt.time(int(m.group(1)), int(m.group(2)))
    return None


def clean_text(v):
    if v is None:
        return ""
    if isinstance(v, (dt.date, dt.time)):
        return ""
    return re.sub(r"\s+", " ", str(v)).strip()


def parse_workbook(data):
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    slots = []  # (data, ora_inizio, testo)
    for ws in wb.worksheets:
        grid = {(c.row, c.column): c.value for row in ws.iter_rows() for c in row if c.value is not None}
        headers = [(r, c, d) for (r, c), v in grid.items() if c > 1 and (d := as_date(v))]
        header_pos = {(r, c) for r, c, _ in headers}
        for r, c, day in headers:
            for rr in range(r + 1, r + 1 + MAX_ROWS_PER_DAY):
                if (rr, c) in header_pos:      # inizia un altro giorno nella stessa colonna
                    break
                t = as_time(grid.get((rr, c - 1)))
                text = clean_text(grid.get((rr, c)))
                if t and text:
                    slots.append((day, t, text))
    return slots


def merge_slots(slots):
    """Unisce ore consecutive con lo stesso testo in un solo evento."""
    events = []
    for day, t, text in sorted(set(slots)):
        start = dt.datetime.combine(day, t, TZ)
        end = start + dt.timedelta(minutes=SLOT_MINUTES)
        last = events[-1] if events else None
        if last and last["text"] == text and last["end"] == start:
            last["end"] = end
        else:
            events.append({"text": text, "start": start, "end": end})
    return events


# ---------------------------------------------------------------- ics
def esc(s):
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def fold(line):
    out, b = [], line.encode()
    while len(b) > 74:
        cut = 74
        while (b[cut] & 0xC0) == 0x80:   # non spezzare caratteri UTF-8
            cut -= 1
        out.append(b[:cut].decode())
        b = b" " + b[cut:]
    out.append(b.decode())
    return "\r\n".join(out)


def utc(d):
    return d.astimezone(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")


def build_ics(events):
    lines = [
        "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//calendario-lezioni//IT", "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH", f"X-WR-CALNAME:{esc(CAL_NAME)}", "X-WR-TIMEZONE:Europe/Rome",
        "REFRESH-INTERVAL;VALUE=DURATION:PT1H", "X-PUBLISHED-TTL:PT1H",
    ]
    for e in events:
        uid = hashlib.sha1(f"{e['start'].isoformat()}|{e['text']}".encode()).hexdigest()[:20]
        # titolo: "Anatomia del SNC_Geloso" -> "Anatomia del SNC – Geloso"
        title = re.sub(r"\s*_\s*", " – ", e["text"])
        lines += [
            "BEGIN:VEVENT",
            f"UID:{uid}@calendario-lezioni",
            f"DTSTAMP:{utc(e['start'])}",
            f"DTSTART:{utc(e['start'])}",
            f"DTEND:{utc(e['end'])}",
            f"SUMMARY:{esc(title)}",
            "END:VEVENT",
        ]
    lines.append("END:VCALENDAR")
    return "\r\n".join(fold(l) for l in lines) + "\r\n"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--file", help="usa un file .xlsx locale invece di scaricarlo")
    ap.add_argument("--out", default=OUTPUT)
    args = ap.parse_args()

    if args.file:
        with open(args.file, "rb") as f:
            data = f.read()
    else:
        data = download_xlsx(os.environ.get("ONEDRIVE_URL") or DEFAULT_URL)

    events = merge_slots(parse_workbook(data))
    if not events:
        sys.exit("Nessuna lezione trovata: la struttura del foglio e' cambiata?")
    os.makedirs(os.path.dirname(args.out), exist_ok=True)
    with open(args.out, "w", encoding="utf-8", newline="") as f:
        f.write(build_ics(events))
    print(f"{len(events)} eventi scritti in {args.out}")
    for e in events:
        print(f"  {e['start']:%a %d/%m/%Y %H:%M}-{e['end']:%H:%M}  {e['text']}")


if __name__ == "__main__":
    main()
