"""Download the TXP fleet workbook from SharePoint and write sites.json
(MSU/MST number -> client + city) for the shift report app.

The SharePoint share link is read from the SHEET_URL environment variable
(stored as a GitHub Actions secret, never committed).
"""
import io
import json
import os
import re
import sys
from datetime import datetime, timezone

import openpyxl
import requests

OUT = os.path.join(os.path.dirname(__file__), "..", "sites.json")
# Sheet rule: bare number = MSU, "Tower <n>" = MST.
ID_RE = re.compile(r"^\s*(MSU|MST|TOWER)?\s*[-_#.]?\s*0*(\d+)([A-Z]?)\s*$", re.I)


def unit_key(m) -> str:
    kind = "MST" if (m.group(1) or "").upper() in ("MST", "TOWER") else "MSU"
    return f"{kind}-{m.group(2)}{m.group(3).upper()}"


def download(url: str) -> bytes:
    sep = "&" if "?" in url else "?"
    r = requests.get(url + sep + "download=1", timeout=120, allow_redirects=True,
                     headers={"User-Agent": "Mozilla/5.0 (YTE sheet sync)"})
    r.raise_for_status()
    if not r.content.startswith(b"PK"):
        raise RuntimeError("Response is not an .xlsx file (link may need sign-in or has expired).")
    return r.content


def cell_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v)).strip()


def sheet_rows(ws):
    # Expand merged cells so every row gets its client value.
    merged = {}
    for rng in ws.merged_cells.ranges:
        tl = ws.cell(rng.min_row, rng.min_col).value
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                merged[(r, c)] = tl
    rows = []
    for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        rows.append([cell_text(merged.get((r_idx, c_idx), v)) for c_idx, v in enumerate(row, start=1)])
    return rows


COORD_RE = re.compile(r"(-?\d{1,3}\.\d+)\s*,\s*(-?\d{1,3}\.\d+)")


def clean_address(raw):
    """DISPATCH LOCATION is free text. Keep BOTH the street address and the
    GPS coordinates, e.g. '32812 W Gale Ave (36.181177, -120.388967)'."""
    t = re.sub(r"\s+", " ", raw or "").strip()
    if not t:
        return ""
    cm = COORD_RE.search(t)
    coords = f"{cm.group(1)}, {cm.group(2)}" if cm else ""
    street = ""
    m = re.search(r"nearest (?:physical )?address\s*:?\s*(.+?)\)?\s*$", t, re.I)
    if m:
        street = m.group(1).strip()
    else:
        m = re.search(r"client provided address\s*:?\s*(.+?)\s*(?:\||$)", t, re.I)
        if m:
            street = m.group(1).strip()
        elif not cm:
            street = re.sub(r"^MST\s+ph\w*\s+location\s*:?\s*", "", t, flags=re.I)
    if street and coords:
        return f"{street} ({coords})"
    return street or coords


def build_map(rows):
    for h_idx, row in enumerate(rows[:15]):
        low = [c.lower() for c in row]
        id_col = next((i for i, h in enumerate(low) if re.search(r"msu|mst|unit|trailer", h) and not ID_RE.match(h)), None)
        comp_col = next((i for i, h in enumerate(low) if re.search(r"client|company|customer", h)), None)
        if id_col is None or comp_col is None:
            continue
        city_col = next((i for i, h in enumerate(low) if re.search(r"\bcity\b", h)), None)
        addr_col = next((i for i, h in enumerate(low) if re.search(r"dispatch|address", h)), None)
        out = {}
        for row in rows[h_idx + 1:]:
            if id_col >= len(row):
                continue
            m = ID_RE.match(row[id_col])
            client = row[comp_col] if comp_col < len(row) else ""
            if not m or not client:
                continue
            city = row[city_col] if city_col is not None and city_col < len(row) else ""
            addr = clean_address(row[addr_col]) if addr_col is not None and addr_col < len(row) else ""
            out[unit_key(m)] = {"company": client, "site": city, "address": addr}
        if out:
            return out
    return {}


def main():
    url = os.environ.get("SHEET_URL", "").strip()
    if not url:
        sys.exit("SHEET_URL secret is not set.")
    wb = openpyxl.load_workbook(io.BytesIO(download(url)), data_only=True)

    # Prefer the "Deployment Guide" sheet, then any sheet with MSU/MST + CLIENT headers.
    names = sorted(wb.sheetnames, key=lambda n: 0 if "deployment" in n.lower() else 1)
    unit_map, used = {}, ""
    for name in names:
        unit_map = build_map(sheet_rows(wb[name]))
        if unit_map:
            used = name
            break
    if not unit_map:
        sys.exit("Could not find MSU/MST + CLIENT columns in the workbook.")

    old = {}
    if os.path.exists(OUT):
        with open(OUT, encoding="utf-8") as f:
            old = json.load(f).get("map", {})
    if old == unit_map:
        print(f"No change ({len(unit_map)} units).")
        return

    data = {
        "updated": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "sheet": used,
        "count": len(unit_map),
        "map": dict(sorted(unit_map.items(), key=lambda kv: (kv[0][:3], int(re.sub(r"\D", "", kv[0]) or 0), kv[0]))),
    }
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    print(f"Wrote {len(unit_map)} units from sheet '{used}'.")


if __name__ == "__main__":
    main()
