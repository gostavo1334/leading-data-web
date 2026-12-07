#!/usr/bin/env python3
"""
Builds data-bundle.js from all CSV and Excel (.xlsx) files inside ./data/
so index.html loads all branch user records instantly with zero Google Sheets delay.

Usage:
    python build-data.py
"""

import csv
import datetime
import json
import os
import re
import xml.etree.ElementTree as ET
import zipfile

ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(ROOT_DIR, "data")
OUTPUT_JS = os.path.join(ROOT_DIR, "data-bundle.js")

XLSX_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def col_ref_to_index(ref: str) -> int:
    """Convert Excel cell reference like 'C5' to 0-based column index (2)."""
    letters = "".join(ch for ch in ref if ch.isalpha()).upper()
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(0, idx - 1)


def read_xlsx_rows(path: str) -> list[list[str]]:
    """Read the first worksheet of an .xlsx file into a 2D list of strings."""
    with zipfile.ZipFile(path, "r") as zf:
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            sst_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sst_root.findall("m:si", XLSX_NS):
                text = "".join(t.text or "" for t in si.findall(".//m:t", XLSX_NS))
                shared_strings.append(text)

        sheet_name = "xl/worksheets/sheet1.xml"
        if sheet_name not in zf.namelist():
            sheets = sorted(n for n in zf.namelist() if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
            if not sheets:
                return []
            sheet_name = sheets[0]

        sheet_root = ET.fromstring(zf.read(sheet_name))
        rows: list[list[str]] = []
        for row_el in sheet_root.findall(".//m:sheetData/m:row", XLSX_NS):
            cells: dict[int, str] = {}
            max_col = -1
            for c_el in row_el.findall("m:c", XLSX_NS):
                ref = c_el.attrib.get("r", "")
                col_idx = col_ref_to_index(ref) if ref else (max_col + 1)
                if col_idx > max_col:
                    max_col = col_idx

                cell_type = c_el.attrib.get("t", "")
                val = ""
                if cell_type == "s":
                    v_el = c_el.find("m:v", XLSX_NS)
                    if v_el is not None and v_el.text is not None:
                        s_idx = int(v_el.text)
                        val = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
                elif cell_type == "inlineStr":
                    val = "".join(t.text or "" for t in c_el.findall(".//m:t", XLSX_NS))
                else:
                    v_el = c_el.find("m:v", XLSX_NS)
                    if v_el is not None and v_el.text is not None:
                        val = v_el.text
                cells[col_idx] = val.strip()

            if max_col >= 0:
                row_vals = [cells.get(i, "") for i in range(max_col + 1)]
                rows.append(row_vals)
        return rows


def read_csv_rows(path: str) -> list[list[str]]:
    with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as fh:
        return list(csv.reader(fh))


def extract_iso_date(file_name: str, subfolder: str, file_path: str) -> str:
    m_iso = re.search(r"(\d{4})-(\d{2})-(\d{2})", file_name or "")
    if m_iso:
        return f"{m_iso.group(1)}-{m_iso.group(2)}-{m_iso.group(3)}"

    m_dmy = re.search(r"\b(\d{1,2})[-_/\s](\d{2})[-_/\s](\d{2,4})\b", subfolder or "")
    if m_dmy:
        dd = m_dmy.group(1).zfill(2)
        mm = m_dmy.group(2).zfill(2)
        yyyy = f"20{m_dmy.group(3)}" if len(m_dmy.group(3)) == 2 else m_dmy.group(3)
        return f"{yyyy}-{mm}-{dd}"

    ts = os.path.getmtime(file_path)
    return datetime.datetime.fromtimestamp(ts).strftime("%Y-%m-%d")


def is_target_customer_form(rows: list[list[str]]) -> int | None:
    """Detect custom Target Customer Excel forms and return the header row index."""
    for idx, row in enumerate(rows[:10]):
        joined = " ".join(c.lower() for c in row)
        if "customer's name" in joined or "customer phonenumber" in joined:
            return idx
    return None


def main() -> None:
    if not os.path.isdir(DATA_DIR):
        raise SystemExit(f"Data directory not found: {DATA_DIR}")

    headers = ["Branch", "Folder", "Date"]
    header_index = {h: i for i, h in enumerate(headers)}
    data_rows: list[list[str]] = []

    def ensure_col(col_name: str) -> int:
        if col_name not in header_index:
            header_index[col_name] = len(headers)
            headers.append(col_name)
        return header_index[col_name]

    branches = sorted(
        d for d in os.listdir(DATA_DIR)
        if os.path.isdir(os.path.join(DATA_DIR, d))
    )

    files_processed = 0
    files_skipped_dup = 0

    for branch in branches:
        branch_path = os.path.join(DATA_DIR, branch)
        for dirpath, dirnames, filenames in os.walk(branch_path):
            dirnames.sort()
            filenames.sort()
            rel_sub = os.path.relpath(dirpath, branch_path).replace("\\", "/")
            if rel_sub == ".":
                rel_sub = "-"

            # Track CSV basenames in this folder so identical companion .xlsx files aren't double-counted
            csv_basenames = {
                os.path.splitext(f)[0].lower()
                for f in filenames
                if f.lower().endswith(".csv") and not f.startswith("~$")
            }

            for fname in filenames:
                if fname.startswith("~$"):
                    continue
                lower = fname.lower()
                if not (lower.endswith(".csv") or lower.endswith(".xlsx")):
                    continue

                if lower.endswith(".xlsx") and os.path.splitext(fname)[0].lower() in csv_basenames:
                    files_skipped_dup += 1
                    continue

                fpath = os.path.join(dirpath, fname)
                iso_date = extract_iso_date(fname, rel_sub, fpath)

                try:
                    raw_rows = read_csv_rows(fpath) if lower.endswith(".csv") else read_xlsx_rows(fpath)
                except Exception as exc:
                    print(f"[WARN] Failed reading {fpath}: {exc}")
                    continue

                if len(raw_rows) < 2:
                    continue

                files_processed += 1

                # Special handling for multi-header Target Customer Excel form
                form_header_idx = is_target_customer_form(raw_rows)
                if form_header_idx is not None:
                    hdr = [re.sub(r"\s+", " ", c).strip().lower() for c in raw_rows[form_header_idx]]
                    col_nick = ensure_col("Nickname")
                    col_user = ensure_col("Username")
                    col_loc = ensure_col("Location")
                    col_bio = ensure_col("Bio")
                    col_file = ensure_col("File")

                    def get_cell(r: list[str], needle: str) -> str:
                        for i, h in enumerate(hdr):
                            if needle in h and i < len(r):
                                return r[i].strip()
                        return ""

                    for r in raw_rows[form_header_idx + 1:]:
                        name = get_cell(r, "customer's name")
                        addr = get_cell(r, "address")
                        phone = get_cell(r, "phone")
                        ctype = get_cell(r, "type")
                        staff = get_cell(r, "full name")
                        if not name and not phone:
                            continue  # skip blank numbered template rows

                        bio_parts = []
                        if phone:
                            bio_parts.append(f"Phone: {phone}")
                        if ctype:
                            bio_parts.append(f"Type: {ctype}")
                        if staff:
                            bio_parts.append(f"Staff: {staff}")

                        out = [""] * len(headers)
                        out[0] = branch
                        out[1] = rel_sub
                        out[2] = iso_date
                        out[col_nick] = name
                        out[col_user] = "-"
                        out[col_loc] = addr
                        out[col_bio] = " | ".join(bio_parts)
                        out[col_file] = fname
                        data_rows.append(out)
                    continue

                # Standard tabular CSV / Excel file
                src_headers = [h.strip() for h in raw_rows[0]]
                col_indices = [ensure_col(h) if h else -1 for h in src_headers]
                col_file = ensure_col("File")

                for r in raw_rows[1:]:
                    if not any(cell.strip() for cell in r):
                        continue
                    out = [""] * len(headers)
                    out[0] = branch
                    out[1] = rel_sub
                    out[2] = iso_date
                    out[col_file] = fname
                    for j, target_idx in enumerate(col_indices):
                        if target_idx >= 0 and j < len(r):
                            out[target_idx] = r[j].strip()
                    data_rows.append(out)

    # Ensure every row matches final header length and File is the last column
    if "File" in header_index and header_index["File"] != len(headers) - 1:
        f_idx = header_index["File"]
        headers.append(headers.pop(f_idx))
        for r in data_rows:
            if len(r) < len(headers):
                r.extend([""] * (len(headers) - len(r)))
            r.append(r.pop(f_idx))
    else:
        for r in data_rows:
            if len(r) < len(headers):
                r.extend([""] * (len(headers) - len(r)))

    payload = {
        "format": "compact",
        "source": "project-data",
        "branches": branches,
        "fileCount": files_processed,
        "updatedAt": datetime.datetime.now(datetime.timezone.utc).isoformat(),
        "headers": headers,
        "data": data_rows,
    }

    json_text = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    with open(OUTPUT_JS, "w", encoding="utf-8") as fh:
        fh.write("window.PRELOADED_BRANCH_DATA = ")
        fh.write(json_text)
        fh.write(";\n")

    size_mb = os.path.getsize(OUTPUT_JS) / (1024 * 1024)
    print(f"Built {OUTPUT_JS}")
    print(f"  Branches: {len(branches)}")
    print(f"  Files processed: {files_processed} (skipped {files_skipped_dup} duplicate .xlsx with matching .csv)")
    print(f"  Total records: {len(data_rows):,}")
    print(f"  Columns ({len(headers)}): {headers}")
    print(f"  Bundle size: {size_mb:.2f} MB")


if __name__ == "__main__":
    main()
