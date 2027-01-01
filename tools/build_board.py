#!/usr/bin/env python3
"""Build the PUBLIC redacted air.feilogistics.app board from the FEI air ledger.

Usage:
  python3 tools/build_board.py LEDGER.xlsx --private-config /path/outside/repo.json
  python3 tools/build_board.py LEDGER.xlsx --private-config /path/outside/repo.json --out /tmp/board

Writes index.html (and copies CSS/brand assets when --out is not the repo root).
The denylist and person rewrite list must stay outside this public repo.
"""
from __future__ import annotations

import argparse
import datetime
import html
import json
import os
import re
import shutil
import sys
from zoneinfo import ZoneInfo

import openpyxl

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BKK = ZoneInfo("Asia/Bangkok")

KEEP_PAREN = re.compile(r"\d|°|temp", re.I)
FLIGHT_OK = re.compile(r"^[A-Za-z0-9 /()+\-–:.,]*$")
IN_FLIGHT_OK = re.compile(r"^[A-Za-z0-9 /()+\-–:.,]*$")
MAWB_OK = re.compile(r"^\d{3}-\d{4} ?\d{4}$")
SOFT = re.compile(r"pending|tentative|tbc|tba|รอ|ยังไม่", re.I)
PRICE = re.compile(
    r"\b(usd|thb|eur|baht|฿|\$)\s*[\d.,]+|[\d.,]+\s*(usd|thb|baht)\b|/\s*kg\b|\brate\s*[\d.,]+",
    re.I,
)
IPV4 = re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b")
YELLOW = "FFF2CC"

NAMES: list[str] = []
NAME_REWRITE: list[tuple[re.Pattern[str], str]] = []

# prefix -> (code, airline name, Track MAWB target, official site or '').
# Thai Cargo handles TG/VZ/SQ/VV/W5/CA at BKK; BFS other BKK airlines;
# FD / AGS at DMK is never linked; unknown -> track-trace.
TC_URL = "https://chorus.thaicargo.com/skychain/app?service=page/nwp:Trackshipmt"
BFS_URL = "https://www.bangkokflightservices.com/home/cargo-track-trace/"
TT_URL = "https://www.track-trace.com/aircargo"
AIRLINE = {
    "217": ("TG", "Thai Airways", TC_URL, "https://www.thaicargo.com/"),
    "618": ("SQ", "Singapore Airlines", TC_URL, "https://www.siacargo.com/"),
    "863": ("VZ", "Thai Vietjet", TC_URL, "https://www.thaivietjetair.com/"),
    "885": ("VV", "VV (airline code)", TC_URL, ""),
    "537": ("W5", "Mahan Air", TC_URL, "https://www.mahan.aero/"),
    "999": ("CA", "Air China", TC_URL, "https://www.airchinacargo.com/"),
    "978": ("VJ", "Vietjet Air", BFS_URL, "https://www.vietjetair.com/"),
    "157": ("QR", "Qatar Airways Cargo", BFS_URL, "https://www.qrcargo.com/s/track-your-shipment"),
    "176": ("EK", "Emirates SkyCargo", BFS_URL, "https://www.skycargo.com/"),
    "160": ("CX", "Cathay Pacific", BFS_URL, "https://www.cathaycargo.com/en-us/track-and-trace.html"),
    "607": ("EY", "Etihad Cargo", BFS_URL, "https://www.etihadcargo.com/"),
    "784": ("CZ", "China Southern", BFS_URL, "https://www.csair.com/"),
    "900": ("FD", "Thai AirAsia", TT_URL, "https://www.airasia.com/"),
    "006": ("DL", "Delta Air Lines", TC_URL, "https://www.deltacargo.com/"),
    "888": ("QG", "Citilink", TT_URL, "https://www.citilink.co.id/"),
}

CS = [
    ("term", "Terminal / cut-off", "Terminal / cut-off"),
    ("tsin", "TS inbound / nights / storage", "TS inbound / nights"),
    ("spec", "Special cargo", "Special"),
    ("upd", "Last updated (BKK)", "Updated"),
]
DEP_SHEET = "Departed (last 7 days)"
IN_SHEET = "Inbound"
ASSET_FILES = ("styles.css", "board.css")
ASSET_DIRS = ("brand",)


def load_private_config(path: str) -> None:
    global NAMES, NAME_REWRITE
    abs_path = os.path.abspath(path)
    repo = os.path.abspath(REPO_ROOT)
    if abs_path == repo or abs_path.startswith(repo + os.sep):
        sys.exit("private-config must live outside this public repo")
    with open(abs_path, encoding="utf-8") as fh:
        cfg = json.load(fh)
    names = cfg.get("names") or []
    if not isinstance(names, list) or not all(isinstance(n, str) for n in names):
        sys.exit("private-config.names must be a list of strings")
    NAMES = [n.strip().lower() for n in names if n and n.strip()]
    rewrites = []
    for item in cfg.get("name_rewrite") or []:
        if isinstance(item, (list, tuple)) and len(item) == 2:
            pat, repl, ignore = item[0], item[1], True
        elif isinstance(item, dict):
            pat = item.get("pattern")
            repl = item.get("replacement")
            ignore = bool(item.get("ignore_case", True))
        else:
            sys.exit("private-config.name_rewrite entries must be objects or [pattern, replacement]")
        if not isinstance(pat, str) or not isinstance(repl, str):
            sys.exit("private-config.name_rewrite pattern and replacement must be strings")
        flags = re.I if ignore else 0
        rewrites.append((re.compile(pat, flags), repl))
    NAME_REWRITE = rewrites


def iso_week_title(title):
    m = re.match(
        r"^Week\s+\d+\s*:\s*(\d{1,2})(?:\s+([A-Za-z]{3}))?\s*[–-]\s*\d{1,2}\s+([A-Za-z]{3})\s+(\d{4})$",
        title.strip(),
        re.I,
    )
    if not m:
        return title
    d1, mon1, mon2, yr = int(m.group(1)), m.group(2) or m.group(3), m.group(3), int(m.group(4))
    try:
        dt = datetime.datetime.strptime(f"{d1} {mon1} {yr}", "%d %b %Y").date()
        iso_wk = dt.isocalendar()[1]
        return re.sub(r"^Week\s+\d+", f"Week {iso_wk}", title.strip(), flags=re.I)
    except Exception:
        return title


def rewrite_names(s):
    for pat, repl in NAME_REWRITE:
        s = pat.sub(repl, s)
    return s


def esc(x):
    return html.escape(str(x))


def fmt_date(v):
    if isinstance(v, datetime.datetime):
        return v.strftime("%a %d-%b")
    return "" if v is None else str(v)


def fmt_when(v):
    if isinstance(v, datetime.datetime):
        if v.hour or v.minute:
            return v.strftime("%a %d-%b %H:%M")
        return v.strftime("%a %d-%b")
    if isinstance(v, datetime.date):
        return v.strftime("%a %d-%b")
    return "" if v is None else str(v).strip()


def commodity(v):
    s = str(v or "")
    s = re.sub(
        r"\s*\(([^)]*)\)",
        lambda m: m.group(0) if KEEP_PAREN.search(m.group(1)) and not re.search(r"[A-Z]{3}\d", m.group(1)) else "",
        s,
    )
    s = re.sub(r"\s*[–-]\s*replacement items", "", s)
    return s.strip(" –-")


def flight(v):
    s = str(v or "").strip()
    s = re.split(r"\s+[—–]\s+|;|\s·\s|\s\(per\s", s)[0].strip()
    if not s or not FLIGHT_OK.match(s) or any(n in s.lower() for n in NAMES) or not re.search(r"[A-Z0-9]{2}", s):
        return "PENDING"
    return s


def inbound_flight(v):
    s = str(v or "").strip()
    s = re.split(r"\s+[—–]\s+|;|\s·\s|\s\(per\s", s)[0].strip()
    if not s or not IN_FLIGHT_OK.match(s) or any(n in s.lower() for n in NAMES) or not re.search(r"[A-Z0-9]{2}", s):
        return "PENDING"
    return s


def mawb_std(mawb):
    m = str(mawb or "").strip()
    if not MAWB_OK.match(m):
        return ""
    d = re.sub(r"\D", "", m)
    return f"{d[:3]}-{d[3:]}"


def airline_cell(mawb):
    n = mawb_std(mawb)
    if not n:
        return '<span class="uk">?</span>'
    code, name, _, _ = AIRLINE.get(n[:3], ("", "Airline not mapped", TT_URL, ""))
    sub = f"{code} · prefix {n[:3]}" if code else f"prefix {n[:3]}"
    return f'<div class="carrier-cell"><span class="carrier-name">{esc(name)}</span><span class="carrier-code">{esc(sub)}</span></div>'


def track_cell(mawb, official=True):
    n = mawb_std(mawb)
    if not n:
        return '<span class="uk">—</span>'
    code, name, url, off = AIRLINE.get(n[:3], ("", "", TT_URL, ""))
    sec = (
        f'<a class="track-secondary" href="{off}" target="_blank" rel="noopener noreferrer">Official site ↗</a>'
        if official and off
        else ""
    )
    return (
        f'<div class="track-actions"><a class="btn-track" href="{url}" target="_blank" rel="noopener noreferrer" '
        f'data-copy="{n}" title="Copies {n} — paste it on the tracking page">Track MAWB ↗</a>{sec}</div>'
    )


def inbound_track_cell(mawb, terminal):
    term = str(terminal or "").upper()
    prefix = (mawb_std(mawb) or "")[:3]
    if "AGS" in term or "DMK" in term or prefix == "900":
        return '<span class="uk">No public tracking link</span>'
    return track_cell(mawb, official=False)


def mawb_cell(mawb, om=None):
    n = mawb_std(mawb) or str(mawb or "").strip() or "PENDING"
    shown = re.sub(r"\s+", " ", str(mawb or "").strip()) if mawb_std(mawb) else n
    cls = "mono" if mawb_std(mawb) else "mono uk"
    copy = f' data-copy="{n}" title="Tap to copy"' if mawb_std(mawb) else ""
    out = f'<span class="{cls}"{copy}>{esc(shown)}</span>'
    if om is not None:
        out += om
    return out


def _y(c):
    return c.fill is not None and c.fill.fill_type and (c.fill.fgColor.rgb or "").upper().endswith(YELLOW)


def booking_gaps(r, co_i=10):
    """'to confirm' = the BOOKING is incomplete. Only booking fields count:
    Load (C), ETD (D), Flight (I), MAWB (J), Co-loader (located by header; L since the
    Origin MAWB column K was added 2026-10-30). Yellow on ETA, commodity, pcs/kg, sell price
    or Origin MAWB is an internal data note and must not flag the job."""
    g = []
    if not isinstance(r[2].value, datetime.datetime) or _y(r[2]):
        g.append("load date")
    d = str(r[3].value or "")
    if not re.search(r"\d\d-\w{3}-\d{4}", d) or SOFT.search(d):
        g.append("ETD")
    elif not re.search(r"\d\d:\d\d", d):
        g.append("ETD time")
    elif _y(r[3]):
        g.append("check departure")
    i = str(r[8].value or "")
    if not i.strip() or SOFT.search(i) or _y(r[8]):
        g.append("flight CFM")
    if not MAWB_OK.match(str(r[9].value or "").strip()):
        g.append("MAWB")
    if not str(r[co_i].value or "").strip() or _y(r[co_i]):
        g.append("co-loader")
    if "flight CFM" in g and "ETD time" in g:
        g.remove("ETD time")
    if "flight CFM" in g and "MAWB" in g:
        g[g.index("flight CFM")] = "no CFM/MAWB"
        g.remove("MAWB")
    if "ETD" in g and "no CFM/MAWB" in g:
        g.remove("ETD")
    if "co-loader" in g and "no CFM/MAWB" in g:
        g[g.index("no CFM/MAWB")] = "not booked"
        g.remove("co-loader")
    return g


def cs_text(v):
    """Public-safe CS text: drop clauses that carry a name/e-mail/price; never show partial names."""
    s = rewrite_names(str(v or "").strip())
    if not s:
        return ""
    keep = []
    for part in re.split(r";\s*", s):
        low = part.lower()
        if "@" in part or PRICE.search(part) or any(re.search(r"\b" + re.escape(n) + r"\b", low) for n in NAMES):
            continue
        keep.append(part)
    return "; ".join(keep)


def public_text(v):
    return cs_text(v)


def num(v):
    if v is None:
        return ""
    return f"{v:,.0f}" if isinstance(v, (int, float)) else str(v)


def atd_text(v):
    s = str(v or "").strip()
    if not s:
        return "?", True
    unver = bool(re.search(r"unverified|planned", s, re.I))
    s = re.sub(r"\s*[—–-]?\s*ATD unverified", "", s, flags=re.I)
    s = re.sub(r"[^A-Za-z0-9 :()\-–,;]", "", s).strip()
    return s, unver


def header_map(ws):
    return {str(c.value or "").strip(): i for i, c in enumerate(ws[1])}


def cell_val(row, hdr, name):
    i = hdr.get(name)
    if i is None or i >= len(row):
        return None
    return row[i].value


def cell_obj(row, hdr, name):
    i = hdr.get(name)
    if i is None or i >= len(row):
        return None
    return row[i]


def departed_section(wb):
    if DEP_SHEET not in wb.sheetnames:
        return "", 0
    ws = wb[DEP_SHEET]
    hdr = header_map(ws)
    need = ["Type", "Destination", "Flight", "ATD (actual)", "MAWB", "Pkgs", "GW (kg)"]
    if any(h not in hdr for h in need):
        return "", 0
    rows = []
    for r in ws.iter_rows(min_row=2):
        g = lambda h: r[hdr[h]].value if h in hdr and hdr[h] < len(r) else None
        if not g("MAWB") and not g("Destination"):
            continue
        typ = str(g("Type") or "")
        atd, unver = atd_text(g("ATD (actual)"))
        if _y(r[hdr["ATD (actual)"]]):
            unver = True
        omv = g("Origin MAWB") if "Origin MAWB" in hdr else None
        om = str(omv).strip() if omv not in (None, "") else ("?" if typ == "TS" else "-")
        mawb = str(g("MAWB") or "").strip()
        if not MAWB_OK.match(mawb):
            mawb = "?"
        if om not in ("?", "-") and not MAWB_OK.match(om):
            om = "?"
        om_html = f'<span class="mono-sub om">Origin {esc(om)}</span>' if (om not in ("-",)) else ""
        chip = (
            '<span class="status-chip status-chip--warn">Departed · ATD unverified</span>'
            if unver
            else '<span class="status-chip status-chip--done">Departed</span>'
        )
        rows.append(
            f"""<tr class="dep-row{' is-pending' if unver else ''}">
<td data-label="Lane"><span class="lane-code">BKK → {esc(g('Destination') or '')}</span> <span class="t t-{esc(typ).lower()}">{esc(typ)}</span></td>
<td data-label="Pcs / Weight"><span class="mono">{esc(num(g('Pkgs')))} pcs / {esc(num(g('GW (kg)')))} kg</span></td>
<td data-label="ATD">{esc(atd)}</td>
<td data-label="Flight"><span class="mono">{esc(flight(g('Flight')))}</span></td>
<td data-label="MAWB">{mawb_cell(mawb, om_html)}</td>
<td data-label="Airline">{airline_cell(mawb)}</td>
<td data-label="Status">{chip}</td>
<td data-label="Track">{track_cell(mawb)}</td></tr>"""
        )
    if not rows:
        return "", 0
    head = "".join(
        f'<th scope="col">{h}</th>'
        for h in ["Lane", "Pcs / Weight", "ATD", "Flight", "MAWB", "Airline", "Status", "Track"]
    )
    return (
        f'<details class="dep-details"><summary>Departed (last 7 days) — {len(rows)} shipments</summary>'
        f'<div class="ledger-card"><table class="ledger-table"><thead><tr>{head}</tr></thead><tbody>{"".join(rows)}</tbody></table></div></details>'
    ), len(rows)


def parse_ata_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    s = str(v or "").strip()
    if not s or SOFT.search(s):
        return None
    for fmt in (
        "%Y-%m-%d %H:%M",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d",
        "%d-%b-%Y %H:%M",
        "%d-%b-%Y",
        "%d %b %Y %H:%M",
        "%d %b %Y",
        "%a %d-%b-%Y",
        "%a %d-%b",
    ):
        try:
            dt = datetime.datetime.strptime(s, fmt)
            if fmt == "%a %d-%b":
                dt = dt.replace(year=datetime.datetime.now(BKK).year)
            return dt.date()
        except ValueError:
            continue
    m = re.search(r"(\d{4}-\d{2}-\d{2})", s)
    if m:
        try:
            return datetime.date.fromisoformat(m.group(1))
        except ValueError:
            return None
    return None


def val_html(v, q="?"):
    v = str(v or "").strip()
    if not v:
        return f'<span class="uk">{q}</span>'
    if SOFT.search(v):
        return f'<span class="uk">{esc(v)}</span>'
    return esc(v)


def inbound_jobs(wb):
    if IN_SHEET not in wb.sheetnames:
        return [], []
    ws = wb[IN_SHEET]
    hdr = header_map(ws)
    today = datetime.datetime.now(BKK).date()
    active, arrived = [], []
    public_cols = [
        "Origin",
        "ETD origin",
        "Flight (inbound)",
        "ETA BKK",
        "ATA BKK (actual)",
        "Commodity",
        "Pkgs",
        "GW (kg)",
        "MAWB",
        "Terminal",
        "Customs / D/O status",
        "Missing documents",
        "Free storage until",
        "Onward / delivery",
        "Special cargo",
        "Status",
        "Last updated (BKK)",
    ]
    for r in ws.iter_rows(min_row=2):
        origin = cell_val(r, hdr, "Origin")
        mawb = cell_val(r, hdr, "MAWB")
        if origin in (None, "") and mawb in (None, ""):
            continue
        yellow = False
        for col in public_cols:
            c = cell_obj(r, hdr, col)
            if c is not None and _y(c):
                yellow = True
        eta = fmt_when(cell_val(r, hdr, "ETA BKK"))
        ata_raw = cell_val(r, hdr, "ATA BKK (actual)")
        ata = fmt_when(ata_raw)
        status = public_text(cell_val(r, hdr, "Status"))
        job = dict(
            typ=str(cell_val(r, hdr, "Type") or "IM"),
            origin=public_text(origin),
            etd=fmt_when(cell_val(r, hdr, "ETD origin")),
            fl=inbound_flight(cell_val(r, hdr, "Flight (inbound)")),
            eta=eta,
            ata=ata,
            com=commodity(public_text(cell_val(r, hdr, "Commodity"))),
            pk=num(cell_val(r, hdr, "Pkgs")),
            gw=num(cell_val(r, hdr, "GW (kg)")),
            mawb=str(mawb or "").strip(),
            term=public_text(cell_val(r, hdr, "Terminal")),
            customs=public_text(cell_val(r, hdr, "Customs / D/O status")),
            docs=public_text(cell_val(r, hdr, "Missing documents")),
            storage=fmt_when(cell_val(r, hdr, "Free storage until")),
            onward=public_text(cell_val(r, hdr, "Onward / delivery")),
            spec=public_text(cell_val(r, hdr, "Special cargo")),
            status=status,
            upd=re.sub(r"\s*\(.*$", "", public_text(cell_val(r, hdr, "Last updated (BKK)"))).strip(),
            y=yellow,
        )
        if SOFT.search(job["eta"] or "") or not job["eta"] or job["fl"] == "PENDING" or not mawb_std(job["mawb"]):
            job["y"] = True
        ata_d = parse_ata_date(ata_raw)
        if ata_d and (today - ata_d).days <= 7 and (today - ata_d).days >= 0:
            arrived.append(job)
        elif ata_d and (today - ata_d).days > 7:
            arrived.append(job)
        else:
            active.append(job)
    return active, arrived


def inbound_row(x, arrived=False):
    notes = ""
    if x["spec"]:
        notes += f'<span class="note">{esc(x["spec"])}</span>'
    if x["upd"]:
        notes += f'<span class="mono-sub">Updated {esc(x["upd"])}</span>'
    status = x["status"] or ("Arrived" if arrived else "Inbound")
    chip_cls = "status-chip status-chip--done" if arrived else "status-chip"
    if x["y"] or SOFT.search(status):
        chip_cls = "status-chip status-chip--warn"
    term = x["term"]
    term_html = val_html(term)
    return f"""<tr class="job-row{' is-pending' if x['y'] else ''}">
<td data-label="Origin"><span class="lane-code">{esc(x['origin'] or '?')} → BKK</span> <span class="t t-im">{esc(x['typ'])}</span><span class="mono-sub plain">{esc(x['com'])}</span></td>
<td data-label="Pcs / Weight"><span class="mono">{esc(x['pk'])} pcs / {esc(x['gw'])} kg</span></td>
<td data-label="ETD origin">{val_html(x['etd'])}</td>
<td data-label="Flight"><span class="mono">{esc(x['fl'])}</span></td>
<td data-label="ETA BKK">{val_html(x['eta'], 'PENDING')}</td>
<td data-label="ATA BKK">{val_html(x['ata'])}</td>
<td data-label="Terminal">{term_html}</td>
<td data-label="MAWB">{mawb_cell(x['mawb'])}</td>
<td data-label="Customs / docs">{val_html(x['customs'])}<span class="mono-sub">Docs: {val_html(x['docs'], '—')}</span></td>
<td data-label="Storage / onward">{val_html(x['storage'])}<span class="mono-sub">{val_html(x['onward'])}</span></td>
<td data-label="Notes">{notes or '<span class="uk">—</span>'}</td>
<td data-label="Status"><span class="{chip_cls}">{esc(status)}</span></td>
<td data-label="Track">{inbound_track_cell(x['mawb'], x['term'])}</td></tr>"""


IN_HEAD = [
    "Origin",
    "Pcs / Weight",
    "ETD origin",
    "Flight",
    "ETA BKK",
    "ATA BKK",
    "Terminal",
    "MAWB",
    "Customs / docs",
    "Storage / onward",
    "Notes",
    "Status",
    "Track",
]


def inbound_table(jobs, arrived=False):
    head = "".join(f'<th scope="col">{h}</th>' for h in IN_HEAD)
    body = "".join(inbound_row(x, arrived=arrived) for x in jobs)
    return (
        f'<div class="ledger-card"><table class="ledger-table board-table inbound-table">'
        f"<thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></div>"
    )


def inbound_panel(wb):
    active, arrived = inbound_jobs(wb)
    n = len(active) + len(arrived)
    if n == 0:
        html_out = (
            '<div class="empty-state" id="inbound-empty">'
            "<p><b>No inbound air jobs</b></p>"
            "<p>No import air jobs into Bangkok are listed on the ledger right now.</p>"
            "</div>"
        )
        return html_out, 0, 0
    parts = [
        f'<p class="board-sum"><b>{len(active)}</b> inbound · <b>{len(arrived)}</b> arrived (last 7 days) · <b>{sum(1 for x in active if x["y"])}</b> to confirm (highlighted) · <span class="uk">?</span> / PENDING = not known yet</p>',
        '<p class="scroll-hint inbound-scroll-hint">↔ Scroll the table sideways to see Status and Track (Origin stays fixed).</p>',
    ]
    if active:
        parts.append(inbound_table(active))
    else:
        parts.append('<p class="board-sum">No inbound jobs still in transit. Recently arrived jobs are listed below.</p>')
    if arrived:
        parts.append(
            f'<details class="dep-details" open><summary>Arrived (last 7 days) — {len(arrived)} shipments</summary>'
            f"{inbound_table(arrived, arrived=True)}</details>"
        )
    parts.append(
        '<p class="ledger-footnote">Track MAWB opens the airline/terminal tracking page in a new tab and copies the MAWB number — paste it into the page (tap a MAWB to copy it). Thai Cargo covers TG / VZ / SQ / VV / W5 / CA at BKK; other BKK airlines open BFS. AGS / DMK jobs have no public tracking link. HAWB and shipper agent stay off this public board.</p>'
    )
    return "\n".join(parts), n, sum(1 for x in active + arrived if x["y"])


def export_table(wb):
    ws = wb["Air shipments"]
    hdr = header_map(ws)
    csi = [(k, hdr[h], lab) for k, h, lab in CS if h in hdr]
    co_i = hdr.get("Co-loader", 10)
    om_i = hdr.get("Origin MAWB")
    sections = []
    for r in ws.iter_rows(min_row=2):
        a = r[0].value
        if all(c.value is None for c in r[:11]):
            continue
        if a and all(c.value is None for c in r[1:11]):
            title = iso_week_title(re.sub(r"\s*\(.*", "", str(a)).strip())
            sections.append((title, []))
            continue
        if not sections:
            sections.append(("Shipments", []))
        gaps = booking_gaps(r, co_i)
        omv = r[om_i].value if om_i is not None and om_i < len(r) else None
        om = (str(omv).strip() if omv not in (None, "") else "", om_i is not None and om_i < len(r) and bool(_y(r[om_i])))
        yellow = bool(gaps)
        sections[-1][1].append(
            dict(
                type=a or "",
                eta=fmt_date(r[1].value),
                load=fmt_date(r[2].value),
                etd=fmt_date(r[3].value),
                dest=r[4].value or "",
                com=commodity(r[5].value),
                pk=num(r[6].value),
                gw=num(r[7].value),
                fl=flight(r[8].value),
                mawb=r[9].value or "",
                om=om,
                co=r[co_i].value or "",
                y=yellow,
                gaps=gaps,
                cs={k: (cs_text(r[i].value) if i < len(r) else "", i < len(r) and bool(_y(r[i]))) for k, i, _ in csi},
            )
        )
    n = sum(len(s_[1]) for s_ in sections)
    ny = sum(x["y"] for s_ in sections for x in s_[1])

    def cs_get(x, k):
        v, y = x["cs"].get(k, ("", False))
        return v, y

    def pend(v):
        v = str(v or "")
        return (not v) or bool(SOFT.search(v)) or v.strip() in ("?", "-")

    def status_chip(x):
        if x["gaps"]:
            return f'<span class="status-chip status-chip--warn">To confirm</span><span class="mono-sub">{esc(", ".join(x["gaps"]))}</span>'
        if x["type"] == "TS":
            if pend(x["eta"]) or x["eta"] == "-":
                return '<span class="status-chip status-chip--warn">Awaiting pre-alert</span>'
            return '<span class="status-chip">Booked · inbound</span>'
        return '<span class="status-chip">Booked</span>'

    def val(v, q="?"):
        v = str(v or "").strip()
        return f'<span class="uk">{q}</span>' if not v else (f'<span class="uk">{esc(v)}</span>' if SOFT.search(v) else esc(v))

    def om_html(x):
        v, y = x["om"]
        if om_i is None:
            return ""
        t = v or ("?" if x["type"] == "TS" else "-")
        if t == "-":
            return ""
        cls = "mono-sub om uk" if (y or not v) else "mono-sub om"
        return f'<span class="{cls}">Origin {esc(t)}</span>'

    trs = []
    for title, items in sections:
        trs.append(f'<tr class="sec"><td colspan="11"><span class="sec-t">{esc(title)}</span></td></tr>')
        for x in items:
            term, ty = cs_get(x, "term")
            spec, sy = cs_get(x, "spec")
            tsin, tyy = cs_get(x, "tsin")
            upd, _ = cs_get(x, "upd")
            upd = re.sub(r"\s*\(.*$", "", upd).strip()
            term_html = f'<span class="uk">{esc(term) if term else "?"}</span>' if (ty or not term) else esc(term)
            notes = ""
            if spec:
                notes += f'<span class="note{" uk" if sy else ""}">{esc(spec)}</span>'
            if x["type"] == "TS" and tsin:
                notes += f'<span class="mono-sub{" uk" if tyy else ""}">{esc(tsin)}</span>'
            if upd:
                notes += f'<span class="mono-sub">Updated {esc(upd)}</span>'
            eta_cell = (
                '<span class="mono-sub">n/a (export)</span>' if x["type"] == "EX" and (x["eta"] in ("-", "")) else val(x["eta"])
            )
            co = (
                f'<span class="mono-sub">Co-loader {esc(x["co"])}</span>'
                if x["co"]
                else '<span class="mono-sub uk">Co-loader ?</span>'
            )
            trs.append(
                f"""<tr class="job-row{' is-pending' if x['y'] else ''}">
<td data-label="Lane"><span class="lane-code">BKK → {esc(x['dest'])}</span> <span class="t t-{esc(x['type']).lower()}">{esc(x['type'])}</span><span class="mono-sub plain">{esc(x['com'])}</span></td>
<td data-label="Pcs / Weight"><span class="mono">{esc(x['pk'])} pcs / {esc(x['gw'])} kg</span></td>
<td data-label="Load">{val(x['load'])}</td>
<td data-label="Flight / ETD">{val(re.sub(r'\s*\(.*\)\s*$', '', str(x['etd'])))}<span class="mono-sub">{esc(x['fl'])}</span></td>
<td data-label="Cut-off">{term_html}</td>
<td data-label="ETA BKK">{eta_cell}</td>
<td data-label="MAWB">{mawb_cell(x['mawb'], om_html(x))}</td>
<td data-label="Airline">{airline_cell(x['mawb'])}{co}</td>
<td data-label="Notes">{notes or '<span class="uk">—</span>'}</td>
<td data-label="Status">{status_chip(x)}</td>
<td data-label="Track">{track_cell(x['mawb'])}</td></tr>"""
            )
    head = "".join(
        f'<th scope="col">{h}</th>'
        for h in ["Lane", "Pcs / Weight", "Load", "Flight / ETD", "Cut-off", "ETA BKK", "MAWB", "Airline", "Notes", "Status", "Track"]
    )
    table = (
        f'<div class="ledger-card"><table class="ledger-table board-table"><thead><tr>{head}</tr></thead>'
        f"<tbody>{''.join(trs)}</tbody></table></div>"
    )
    return table, n, ny


def copy_assets(outdir):
    outdir = os.path.abspath(outdir)
    src_root = os.path.abspath(REPO_ROOT)
    if outdir == src_root:
        return
    os.makedirs(outdir, exist_ok=True)
    for name in ASSET_FILES:
        src = os.path.join(src_root, name)
        if os.path.isfile(src):
            shutil.copy2(src, os.path.join(outdir, name))
    for name in ASSET_DIRS:
        src = os.path.join(src_root, name)
        dst = os.path.join(outdir, name)
        if os.path.isdir(src):
            if os.path.abspath(dst) == os.path.abspath(src):
                continue
            if os.path.isdir(dst):
                shutil.rmtree(dst)
            shutil.copytree(src, dst)


def assert_public(page: str) -> None:
    if "@" in page:
        sys.exit("refusing to write public board: email-like text survived redaction")
    if PRICE.search(page):
        sys.exit("refusing to write public board: price-like text survived redaction")
    if IPV4.search(page):
        sys.exit("refusing to write public board: IP address survived redaction")
    low = page.lower()
    for n in NAMES:
        if n and re.search(r"\b" + re.escape(n) + r"\b", low):
            sys.exit("refusing to write public board: a denylisted name survived redaction")
    if re.search(r"selling rate", page, re.I):
        sys.exit("refusing to write public board: selling rate label survived")


def build(src, outdir):
    wb = openpyxl.load_workbook(src)
    dep_html, ndep = departed_section(wb)
    export_html, n, ny = export_table(wb)
    in_html, nin, nyin = inbound_panel(wb)
    now = datetime.datetime.now(BKK).strftime("%d %b %Y %H:%M")
    page = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Air shipments — air.feilogistics.app</title>
<meta name="robots" content="noindex, nofollow">
<link rel="icon" type="image/png" sizes="32x32" href="brand/icons/favicon-32.png">
<link rel="apple-touch-icon" sizes="180x180" href="brand/icons/apple-touch-180.png">
<link rel="stylesheet" href="brand/fonts/fonts.css"><link rel="stylesheet" href="styles.css"><link rel="stylesheet" href="board.css">
</head><body>
<a class="skip-link" href="#ledger">Skip to air shipments</a>
<header class="topbar"><div class="container container--wide topbar-inner"><div class="topbar-brand">
<img class="topbar-logo" src="brand/logos/fei-logo-dark.svg" alt="FEI Logistics" width="120" height="60">
<span class="topbar-divider" aria-hidden="true"></span><span class="topbar-product">air.feilogistics.app</span></div></div></header>
<main class="main"><section id="ledger" class="page-section" aria-labelledby="air-title"><div class="container container--wide">
<div class="page-header"><div><h1 id="air-title" class="page-title">Air shipments</h1><p class="page-title-th" lang="th">งานขนส่งทางอากาศ</p></div>
<span class="page-host-pill">updated {now} BKK</span></div>
<div class="board-tabs" role="tablist" aria-label="Air shipment direction">
<button type="button" class="board-tab is-active" role="tab" id="tab-export" aria-controls="panel-export" aria-selected="true">Export / Transit ({n})</button>
<button type="button" class="board-tab" role="tab" id="tab-inbound" aria-controls="panel-inbound" aria-selected="false">Inbound ({nin})</button>
</div>
<div class="board-panel" id="panel-export" role="tabpanel" aria-labelledby="tab-export">
<p class="board-sum"><b>{n}</b> shipments · <b>{ny}</b> to confirm (highlighted) · <span class="uk">?</span> / PENDING = not known yet</p>
<p class="scroll-hint">↔ Scroll the table sideways to see Status and Track (Lane stays fixed).</p>
{export_html}
{dep_html}
<p class="ledger-footnote">Track MAWB opens the airline/terminal tracking page in a new tab and copies the MAWB number — paste it into the page (tap a MAWB to copy it). Thai Cargo covers TG / VZ / SQ / VV / W5 / CA at BKK; other airlines open BFS or track-trace.com.</p>
</div>
<div class="board-panel" id="panel-inbound" role="tabpanel" aria-labelledby="tab-inbound" hidden>
{in_html}
</div>
</div></section></main>
<footer class="footer"><div class="container container--wide footer-inner"><div class="footer-company"><p class="footer-name">Freight Express International Co., Ltd.</p>
<p class="footer-note">Air shipments status board — read-only view of the FEI air ledger.</p></div><p class="footer-domain">air.feilogistics.app</p></div></footer>
<script>
document.addEventListener('click',function(e){{var t=e.target.closest('[data-copy]');if(!t)return;var v=t.getAttribute('data-copy');
try{{navigator.clipboard.writeText(v);}}catch(x){{}}if(t.classList.contains('mono')){{var o=t.textContent;t.textContent='Copied';setTimeout(function(){{t.textContent=o}},900);}}}});
(function(){{
  var tabs=[].slice.call(document.querySelectorAll('.board-tab'));
  function show(id){{
    tabs.forEach(function(tab){{
      var on=tab.getAttribute('aria-controls')===id;
      tab.classList.toggle('is-active', on);
      tab.setAttribute('aria-selected', on?'true':'false');
      var panel=document.getElementById(tab.getAttribute('aria-controls'));
      if(panel) panel.hidden=!on;
    }});
  }}
  tabs.forEach(function(tab){{tab.addEventListener('click',function(){{
    var id=tab.getAttribute('aria-controls');
    show(id);
    history.replaceState(null,'', id==='panel-inbound'?'#inbound':'#export');
  }});}});
  function fromHash(){{show(location.hash==='#inbound'?'panel-inbound':'panel-export');}}
  window.addEventListener('hashchange', fromHash);
  fromHash();
}})();
</script>
</body></html>"""
    os.makedirs(outdir, exist_ok=True)
    copy_assets(outdir)
    page = re.sub(r'(<td data-label="[^"]*">)(.*?)(</td>)', r'\1<div class="cv">\2</div>\3', page, flags=re.S)
    page = rewrite_names(page)
    assert_public(page)
    out = os.path.join(outdir, "index.html")
    with open(out, "w", encoding="utf-8") as fh:
        fh.write(page)
    print(f"{out}: {n} rows, {ny} to confirm, {ndep} departed, {nin} inbound ({nyin} inbound to confirm)")
    return out


def main(argv=None):
    p = argparse.ArgumentParser(description="Build the public air shipments board")
    p.add_argument("ledger", help="Path to the air ledger .xlsx")
    p.add_argument("--private-config", required=True, help="JSON denylist/rewrite file outside this repo")
    p.add_argument("--out", default=REPO_ROOT, help="Output directory (default: repo root, served by GitHub Pages)")
    args = p.parse_args(argv)
    load_private_config(args.private_config)
    build(args.ledger, args.out)


if __name__ == "__main__":
    main()
