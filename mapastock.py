import subprocess
import sys


# ---------------------------------------------------------------------------
# Bootstrap — instala dependencias faltantes antes de cualquier import externo
# ---------------------------------------------------------------------------

def _ensure_packages(packages: dict[str, str]) -> None:
    """
    Comprueba que cada paquete esté instalado e instala los que falten.

    *packages* es un dict  {pip_name: import_name},  p. ej.:
        {"openpyxl": "openpyxl", "ibm_db": "ibm_db_dbi"}
    """
    missing = []
    for pip_name, import_name in packages.items():
        try:
            __import__(import_name)
        except ImportError:
            missing.append(pip_name)

    if missing:
        print(f"[bootstrap] Instalando paquetes necesarios: {', '.join(missing)} ...")
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "--quiet", *missing]
        )
        print("[bootstrap] Instalación completada.\n")


# Dependencias base — siempre necesarias
_ensure_packages({"openpyxl": "openpyxl"})


import argparse
import getpass
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from collections import defaultdict, Counter
from math import gcd
from functools import reduce

_BASE_DIR   = os.path.dirname(os.path.abspath(__file__))
SOURCE_FILE = os.path.join(_BASE_DIR, "foto-stock.xlsx")
OUTPUT_FILE = os.path.join(_BASE_DIR, "posiciones.xlsx")
RANGE_FILE  = os.path.join(_BASE_DIR, "rangoposiciones.xlsx")

HEADERS = ["AREA", "STOCK", "AISLE", "HEIGHT", "POSITIONS", "OBSERVATIONS"]

# --- Styles ---
HEADER_FONT = Font(bold=True, size=11)
HEADER_FILL = PatternFill(fill_type="solid", fgColor="FCDD82")
THIN = Side(border_style="thin")
ALL_THIN = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEADER_ALIGN = Alignment(horizontal="center", vertical="center")

DATA_FONT = Font(bold=False, size=11)
DATA_FILL = PatternFill(fill_type="solid", fgColor="FFFFFF")
DATA_ALIGN_LEFT = Alignment(horizontal="left", wrap_text=True)
DATA_ALIGN_CENTER = Alignment(horizontal="center", wrap_text=True)


def read_positions(source_path):
    """Read first column from source file, skip header row, remove duplicates."""
    wb = openpyxl.load_workbook(source_path, read_only=True, data_only=True)
    ws = wb.active
    positions = []
    seen = set()
    first_row = True
    total_read = 0
    for row in ws.iter_rows(min_col=1, max_col=1, values_only=True):
        if first_row:
            first_row = False
            continue  # skip header "Posición"
        value = row[0]
        if value is not None:
            total_read += 1
            key = str(value).strip()
            if key not in seen:
                seen.add(key)
                positions.append(key)
    wb.close()
    duplicates_removed = total_read - len(positions)
    if duplicates_removed:
        print(f"  {duplicates_removed} duplicate(s) removed.")
    return positions


def split_position(value):
    """Split 'F-4A-058-A-001' into (area, stock, aisle, height, positions)."""
    parts = value.split("-", 4)
    # Pad with empty strings if fewer than 5 parts
    while len(parts) < 5:
        parts.append("")
    return parts[0], parts[1], parts[2], parts[3], parts[4]


def apply_header_style(cell):
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.border = ALL_THIN
    cell.alignment = HEADER_ALIGN


def apply_data_style(cell, col_index):
    cell.font = DATA_FONT
    cell.fill = DATA_FILL
    cell.border = ALL_THIN
    # Column F (OBSERVATIONS, index 6) uses center alignment
    cell.alignment = DATA_ALIGN_CENTER if col_index == 6 else DATA_ALIGN_LEFT


def build_output(positions, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Posiciones"

    # Write header row
    for col_idx, header in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        apply_header_style(cell)

    # Write data rows
    for row_idx, pos_value in enumerate(positions, start=2):
        area, stock, aisle, height, pos = split_position(pos_value)
        row_data = [area, stock, aisle, height, pos, ""]  # OBSERVATIONS left blank
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            apply_data_style(cell, col_idx)

    # Column widths matching formato.xlsx (F column explicit, others auto)
    ws.column_dimensions["F"].width = 17.6640625

    wb.save(output_path)
    print(f"Done. {len(positions)} rows written to {output_path}")


# ---------------------------------------------------------------------------
# Range summarization
# ---------------------------------------------------------------------------

def _gcd_list(numbers):
    """GCD of a list of positive integers."""
    return reduce(gcd, numbers) if numbers else 1


def numeric_ranges(str_values):
    """
    Summarize a collection of zero-padded numeric strings into compact ranges.

    The threshold for "consecutive" is the modal (most common) gap between
    adjacent sorted values.  Using the mode instead of the GCD handles mixed
    data gracefully: e.g. a column that is mostly step-2 (even positions) but
    also contains some step-1 values will still produce a single compact range
    rather than enumerating every individual value.

    Returns a string like "001-704" or "001-582, 600-704".
    """
    if not str_values:
        return ""
    pad = max(len(v) for v in str_values)
    nums = sorted(set(int(v) for v in str_values))
    if len(nums) == 1:
        return str(nums[0]).zfill(pad)

    diffs = [nums[i + 1] - nums[i] for i in range(len(nums) - 1)]
    # Modal gap: most common difference between consecutive values.
    # Values whose gap is <= modal step are considered part of the same range.
    step = Counter(diffs).most_common(1)[0][0]

    ranges = []
    start = end = nums[0]
    for n in nums[1:]:
        if n - end <= step:   # allow gaps up to the modal step
            end = n
        else:
            ranges.append((start, end))
            start = end = n
    ranges.append((start, end))

    parts = []
    for s, e in ranges:
        if s == e:
            parts.append(str(s).zfill(pad))
        else:
            parts.append(f"{str(s).zfill(pad)}-{str(e).zfill(pad)}")
    return ", ".join(parts)


def alpha_ranges(str_values):
    """
    Summarize a collection of single uppercase letters into compact ranges.

    Consecutive adjacent letters (A,B,C,D) become "A-D"; gaps produce
    separate segments: "A-D, G-I".

    Falls back to a comma-separated list if values are not single letters.
    """
    if not str_values:
        return ""
    unique = sorted(set(str_values))
    if not all(len(v) == 1 and v.isalpha() for v in unique):
        return ", ".join(unique)

    ords = [ord(v) for v in unique]
    ranges = []
    start = end = ords[0]
    for o in ords[1:]:
        if o == end + 1:
            end = o
        else:
            ranges.append((start, end))
            start = end = o
    ranges.append((start, end))

    parts = []
    for s, e in ranges:
        parts.append(chr(s) if s == e else f"{chr(s)}-{chr(e)}")
    return ", ".join(parts)


def positions_observation(str_values):
    """
    Return 'PAR', 'IMPAR', or 'PAR E IMPAR' based on the parity pattern of
    the positions in *str_values*.

    - 'PAR'        – all positions are even  (002, 004, 006 …)
    - 'IMPAR'      – all positions are odd   (001, 003, 005 …)
    - 'PAR E IMPAR'– mix of even and odd (consecutive or otherwise)
    """
    if not str_values:
        return ""
    nums = [int(v) for v in str_values]
    all_even = all(n % 2 == 0 for n in nums)
    all_odd  = all(n % 2 != 0 for n in nums)
    if all_even:
        return "PAR"
    elif all_odd:
        return "IMPAR"
    else:
        return "PAR E IMPAR"


def _contiguous_blocks(nums, step):
    """
    Split a sorted list of integers into contiguous blocks by *step*.
    Yields (start, end) pairs.
    """
    if not nums:
        return
    start = end = nums[0]
    for n in nums[1:]:
        if n == end + step:
            end = n
        else:
            yield start, end
            start = end = n
    yield start, end


def build_range_summary(posiciones_path, output_path):
    """
    Read posiciones.xlsx and create rangoposiciones.xlsx with accurate ranges.

    Algorithm (3 levels):
      1. Group by (AREA, STOCK, AISLE, HEIGHT) → collect all POSITIONS.
      2. For each (AREA, STOCK, AISLE): merge consecutive HEIGHT letters that
         share the same POSITIONS range string → HEIGHT-range.
      3. For each (AREA, STOCK, HEIGHT-range, POSITIONS-range): collect all
         AISLE values and split into contiguous AISLE blocks → one output row
         per block. This prevents mixing aisles whose real extents differ.
    """
    print(f"Reading {posiciones_path} ...")
    wb_in = openpyxl.load_workbook(posiciones_path, read_only=True, data_only=True)
    ws_in = wb_in.active

    # ---- Step 1: leaf-level grouping -----------------------------------
    # (area, stock, aisle, height) → set of position strings
    leaf = defaultdict(set)
    for row in ws_in.iter_rows(min_row=2, values_only=True):
        area, stock, aisle, height, position = row[0], row[1], row[2], row[3], row[4]
        if area is None:
            continue
        leaf[(str(area), str(stock), str(aisle), str(height))].add(str(position))
    wb_in.close()

    # ---- Step 2: merge consecutive HEIGHTs within each (area,stock,aisle)
    # when they share the same POSITIONS range string.
    # Produces: list of (area, stock, aisle, height_range_str, pos_range_str)
    # (area, stock, aisle) → {height: (pos_range_str, observation)}
    aisle_map = defaultdict(dict)
    for (area, stock, aisle, height), positions in leaf.items():
        aisle_map[(area, stock, aisle)][height] = (
            numeric_ranges(list(positions)),
            positions_observation(list(positions)),
        )

    intermediate = []   # (area, stock, aisle, height_range, pos_range, obs)
    for (area, stock, aisle), h_map in aisle_map.items():
        sorted_h = sorted(h_map.keys())
        start_h = end_h = sorted_h[0]
        cur_pr, cur_obs = h_map[sorted_h[0]]
        for h in sorted_h[1:]:
            consecutive = (
                len(end_h) == 1 and len(h) == 1
                and end_h.isalpha() and h.isalpha()
                and ord(h) == ord(end_h) + 1
            )
            nxt_pr, nxt_obs = h_map[h]
            if consecutive and nxt_pr == cur_pr:
                end_h = h
            else:
                hr = start_h if start_h == end_h else f"{start_h}-{end_h}"
                intermediate.append((area, stock, aisle, hr, cur_pr, cur_obs))
                start_h = end_h = h
                cur_pr, cur_obs = nxt_pr, nxt_obs
        hr = start_h if start_h == end_h else f"{start_h}-{end_h}"
        intermediate.append((area, stock, aisle, hr, cur_pr, cur_obs))

    # ---- Step 3: for each (area,stock,height_range,pos_range,obs) collect aisles
    # and split into contiguous blocks → one output row per block.
    group_aisles = defaultdict(list)
    for (area, stock, aisle, hr, pr, obs) in intermediate:
        group_aisles[(area, stock, hr, pr, obs)].append(aisle)

    final_rows = []
    for (area, stock, hr, pr, obs), aisles in group_aisles.items():
        nums = sorted(set(int(a) for a in aisles))
        pad  = max(len(a) for a in aisles)
        step = _gcd_list([nums[i+1] - nums[i] for i in range(len(nums)-1)]) if len(nums) > 1 else 1
        for s, e in _contiguous_blocks(nums, step):
            a_range = str(s).zfill(pad) if s == e else f"{str(s).zfill(pad)}-{str(e).zfill(pad)}"
            final_rows.append((area, stock, a_range, hr, pr, obs))

    # Sort by (area, stock, first_aisle_int, first_height_char)
    def _sort_key(row):
        a, st, ar, hr2, pr2, ob = row
        first_aisle = int(ar.split("-")[0].split(",")[0].strip())
        first_height = ord(hr2[0]) if hr2 else 0
        return (a, st, first_aisle, first_height)

    final_rows.sort(key=_sort_key)

    # ---- Write output workbook -----------------------------------------
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "Rangos"

    for col_idx, header in enumerate(["AREA", "STOCK", "AISLE", "HEIGHT", "POSITIONS", "OBSERVATIONS"], start=1):
        apply_header_style(ws_out.cell(row=1, column=col_idx, value=header))

    for row_idx, (area, stock, a_range, hr, pr, obs) in enumerate(final_rows, start=2):
        for col_idx, value in enumerate([area, stock, a_range, hr, pr, obs], start=1):
            apply_data_style(ws_out.cell(row=row_idx, column=col_idx, value=value), col_idx)

    ws_out.column_dimensions["C"].width = 20
    ws_out.column_dimensions["D"].width = 15
    ws_out.column_dimensions["E"].width = 35
    ws_out.column_dimensions["F"].width = 17

    wb_out.save(output_path)
    print(f"Done. {len(final_rows)} rows written to {output_path}")


# ---------------------------------------------------------------------------
# DB2 extraction
# ---------------------------------------------------------------------------

def extract_db2_to_excel(server, port, database, user, password, schema, output_path):
    """
    Connect to a DB2 database, query all rows from SCHEMA.POSICION and write
    the concatenated key (AREA-STOCK-PASILLO-ALTURA-POSICION) to output_path
    under the column header 'Posición'.
    """
    import ibm_db_dbi as db2driver

    dsn = (
        f"DATABASE={database};"
        f"HOSTNAME={server};"
        f"PORT={port};"
        f"PROTOCOL=TCPIP;"
        f"UID={user};"
        f"PWD={password};"
    )
    print(f"Connecting to DB2  {server}:{port}/{database} as {user} ...")
    conn = db2driver.connect(dsn, "", "")
    try:
        cur = conn.cursor()
        sql = (
            f"SELECT AREA, STOCK, PASILLO, ALTURA, POSICION "
            f"FROM {schema}.POSICION "
            f"ORDER BY AREA, STOCK, PASILLO, ALTURA, POSICION"
        )
        print(f"  Executing: {sql}")
        cur.execute(sql)

        wb = openpyxl.Workbook(write_only=True)
        ws = wb.create_sheet("Hoja1")
        ws.append(["Posición"])

        count = 0
        for row in cur:
            area, stock, pasillo, altura, posicion = (
                str(v).strip() if v is not None else "" for v in row
            )
            ws.append([f"{area}-{stock}-{pasillo}-{altura}-{posicion}"])
            count += 1

        wb.save(output_path)
        print(f"  {count} rows extracted → {output_path}")
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def _parse_jdbc_url(url):
    """
    Extract (hostname, port, database) from a JDBC DB2 URL such as:
      jdbc:db2://host:50000/DBNAME:prop=val;...
    Returns (hostname, port, database) or (url, None, None) if not a JDBC URL.
    """
    import re
    m = re.match(r"jdbc:db2://([^:/]+)(?::(\d+))?/([^:;]+)", url, re.IGNORECASE)
    if m:
        return m.group(1), m.group(2) or "50000", m.group(3)
    return url, None, None


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Generate posiciones.xlsx and rangoposiciones.xlsx from "
                    "foto-stock.xlsx (local) or a DB2 table (--schema required)."
    )
    parser.add_argument("--server",   help="DB2 hostname or full JDBC URL")
    parser.add_argument("--port",     help="DB2 port (default 50000)", default="50000")
    parser.add_argument("--database", help="DB2 database name (default: centro)", default="centro")
    parser.add_argument("--user",     help="DB2 username")
    parser.add_argument("--password", help="DB2 password (prompted if omitted)")
    parser.add_argument("--schema",   help="DB2 schema that contains the POSICION table")
    args = parser.parse_args()

    # ---- Auto-parse JDBC URL if provided in --server --------------------
    if args.server:
        parsed_host, parsed_port, parsed_db = _parse_jdbc_url(args.server)
        args.server = parsed_host
        if parsed_port:
            args.port = parsed_port
        if parsed_db and args.database == "centro":
            args.database = parsed_db

    # ---- Optional DB2 extraction ----------------------------------------
    if args.schema:
        # Asegura que ibm_db esté instalado antes de intentar conectar
        _ensure_packages({"ibm_db": "ibm_db_dbi"})

        missing = [f"--{k}" for k, v in {"server": args.server,
                                           "database": args.database,
                                           "user": args.user}.items() if not v]
        if missing:
            parser.error(f"DB2 mode requires: {', '.join(missing)}")
        password = args.password or getpass.getpass("DB2 password: ")
        extract_db2_to_excel(
            server=args.server,
            port=args.port,
            database=args.database,
            user=args.user,
            password=password,
            schema=args.schema,
            output_path=SOURCE_FILE,
        )
    else:
        print("No --schema provided, using existing", SOURCE_FILE)

    # ---- Rest of pipeline -----------------------------------------------
    print(f"\nReading data from {SOURCE_FILE} ...")
    positions = read_positions(SOURCE_FILE)
    print(f"  {len(positions)} positions found.")
    print(f"Building {OUTPUT_FILE} ...")
    build_output(positions, OUTPUT_FILE)

    print(f"\nBuilding {RANGE_FILE} ...")
    build_range_summary(OUTPUT_FILE, RANGE_FILE)
