#!/usr/bin/env python3
"""
Import historical Welcome Center data from Excel files into the SQLite database.
Re-running is safe (clears then re-inserts).
"""

import sqlite3
import pandas as pd
from datetime import date
import calendar

DB_PATH = "/Users/arsen/Library/Application Support/edu.csueastbay.wctracker/wctracker.db"
DATA_DIR = "/Users/arsen/WCdata/past_data"

# ── Metric IDs ────────────────────────────────────────────────────────────────
METRIC_VISITORS   = 1
METRIC_CALLS      = 2
METRIC_CHATS      = 3
METRIC_CASES      = 4
METRIC_IND_TOURS  = 5
METRIC_GRP_TOURS  = 6
METRIC_STUDENTS       = 7
METRIC_CHAPERONES     = 8
METRIC_HIGH_SCHOOL    = 9
METRIC_COMM_COLLEGE   = 10
METRIC_MIDDLE_SCHOOL  = 11
METRIC_ELEMENTARY     = 12
METRIC_FRESHMEN  = 13
METRIC_TRANSFER  = 14
METRIC_GRADUATE  = 15
METRIC_OTHER     = 16
METRIC_GUESTS    = 17

# ── Year mapping ──────────────────────────────────────────────────────────────
YEARS = {2022: 1, 2023: 2, 2024: 3, 2025: 4}

# ── Month name → academic month_index (1=Jul … 12=Jun) ───────────────────────
MONTH_INDEX = {
    "july": 1, "jul": 1,
    "august": 2, "aug": 2,
    "september": 3, "sept": 3, "sep": 3,
    "october": 4, "oct": 4,
    "november": 5, "nov": 5,
    "december": 6, "dec": 6,
    "january": 7, "jan": 7,
    "february": 8, "feb": 8,
    "march": 9, "mar": 9,
    "april": 10, "apr": 10,
    "may": 11,
    "june": 12, "jun": 12,
}

def acad_to_cal(month_index: int, start_year: int):
    if 1 <= month_index <= 6:
        return start_year, month_index + 6
    return start_year + 1, month_index - 6


def find_header_row(df):
    """Return the row index where 'Date', 'July'/'Jul', etc. appear."""
    for i in range(min(5, len(df))):
        row = [str(v).strip().lower() for v in df.iloc[i].tolist()]
        if "date" in row and ("july" in row or "jul" in row):
            return i
    return 0


def parse_daily_grid(path: str, sheet: str, start_year: int):
    """
    Parse day×month grid. Returns [(metric_id_placeholder, date_str, value)].
    Only dates within the academic year [Jul start_year, Jun start_year+1] are included.
    """
    df = pd.read_excel(path, sheet_name=sheet, header=None)
    hdr_row = find_header_row(df)
    header = [str(v).strip().lower() for v in df.iloc[hdr_row].tolist()]

    col_to_month_idx = {}
    for col_i, h in enumerate(header):
        if h in MONTH_INDEX:
            col_to_month_idx[col_i] = MONTH_INDEX[h]

    result = []
    for row_i in range(hdr_row + 1, len(df)):
        day_val = df.iloc[row_i, 0]
        try:
            day = int(float(str(day_val)))
        except (ValueError, TypeError):
            continue
        if not 1 <= day <= 31:
            continue
        for col_i, mi in col_to_month_idx.items():
            raw = df.iloc[row_i, col_i]
            try:
                num = float(raw)
                if num <= 0 or pd.isna(num):
                    continue
            except (ValueError, TypeError):
                continue
            cal_year, cal_month = acad_to_cal(mi, start_year)
            max_day = calendar.monthrange(cal_year, cal_month)[1]
            if day > max_day:
                continue
            try:
                d = date(cal_year, cal_month, day)
                result.append((str(d), int(num)))
            except ValueError:
                pass
    return result


def get_slot_cols(df, header_row_i):
    """Return column indices (0-based) where the header row has sequential integers 1, 2, 3..."""
    row = pd.to_numeric(df.iloc[header_row_i, 1:], errors='coerce')
    cols = []
    for ci, v in enumerate(row):
        if not pd.isna(v) and float(v) == int(float(v)) and v >= 1:
            cols.append(ci + 1)
    return cols


def parse_tours_per_slot(path: str, sheet: str, start_year: int = None):
    """
    Parse a per-tour-slot monthly sheet.
    Each block: [date_header_row][data_rows...][blank_row]
    Returns {month_index: {label: total_across_valid_slots}}
    Only includes months within [start_year Jul, start_year+1 Jun] if start_year given.
    """
    df = pd.read_excel(path, sheet_name=sheet, header=None)
    col0 = df.iloc[:, 0]
    result = {}

    for i, val in enumerate(col0):
        if not hasattr(val, 'year'):
            continue
        # Filter by academic year range
        if start_year is not None:
            acad_start = date(start_year, 7, 1)
            acad_end = date(start_year + 1, 6, 30)
            row_date = val.date() if hasattr(val, 'date') else None
            if row_date and not (acad_start <= row_date <= acad_end):
                continue

        mi = MONTH_INDEX.get(val.strftime("%b").lower())
        if mi is None:
            continue

        slot_cols = get_slot_cols(df, i)
        if not slot_cols:
            continue

        month_data = {}
        for j in range(1, 20):
            if i + j >= len(df):
                break
            label = df.iloc[i + j, 0]
            # Stop at blank row or next month header
            if pd.isna(label) or hasattr(label, 'year'):
                break
            label_str = str(label).strip()
            if label_str.lower() in ("total tours given",):
                continue
            total = pd.to_numeric(df.iloc[i + j, slot_cols], errors='coerce').sum(skipna=True)
            if not pd.isna(total) and total > 0:
                month_data[label_str] = int(total)

        if month_data:
            result[mi] = month_data
    return result


def parse_chats_cases(path: str, sheet: str):
    """Month table: row 0=header, rows 1-12=data (Month, Chat, Cases)."""
    df = pd.read_excel(path, sheet_name=sheet, header=None)
    rows = []
    for row_i in range(1, len(df)):
        month_cell = df.iloc[row_i, 0]
        if not isinstance(month_cell, str):
            continue
        key = month_cell.strip().lower()
        if key not in MONTH_INDEX:
            continue
        mi = MONTH_INDEX[key]
        try:
            chat = df.iloc[row_i, 1]
            cases = df.iloc[row_i, 2]
            chat = int(float(chat)) if not pd.isna(chat) else None
            cases = int(float(cases)) if not pd.isna(cases) else None
            if chat or cases:
                rows.append((mi, chat, cases))
        except (ValueError, TypeError):
            pass
    return rows


def parse_salesforce_2223(path: str, sheet: str):
    """
    22/23 Salesforce: 12 data rows after header, in Jul→Jun order.
    Returns [(month_index, chat, cases)].
    """
    df = pd.read_excel(path, sheet_name=sheet, header=None)
    month_order = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    rows = []
    seen = 0
    for row_i in range(1, len(df)):
        if seen >= 12:
            break
        raw_chat = df.iloc[row_i, 1]
        raw_cases = df.iloc[row_i, 2]
        try:
            chat = int(float(raw_chat))
            cases = int(float(raw_cases))
        except (ValueError, TypeError):
            continue
        if pd.isna(raw_chat) or pd.isna(raw_cases):
            continue
        mi = month_order[seen]
        rows.append((mi, chat, cases))
        seen += 1
    return rows


# ── DB helpers ─────────────────────────────────────────────────────────────────

def insert_daily(conn, metric_id, date_values):
    """date_values = [(date_str, value), ...]"""
    cur = conn.cursor()
    rows = [(metric_id, d, v) for d, v in date_values]
    cur.executemany(
        "INSERT OR REPLACE INTO daily_entries (metric_id, date, value) VALUES (?, ?, ?)",
        rows,
    )
    print(f"  daily  metric {metric_id}: {len(rows)} rows")


def insert_monthly(conn, metric_id, year_id, month_values, label=""):
    """month_values = {month_index: value}"""
    cur = conn.cursor()
    rows = [(metric_id, year_id, mi, v)
            for mi, v in month_values.items()
            if v is not None and v > 0]
    cur.executemany(
        """INSERT OR REPLACE INTO entries
           (metric_id, academic_year_id, month_index, value, updated_at)
           VALUES (?, ?, ?, ?, datetime('now'))""",
        rows,
    )
    tag = f" ({label})" if label else ""
    print(f"  monthly metric {metric_id}{tag} year {year_id}: {len(rows)} rows, total {sum(v for v in month_values.values() if v):.0f}")


# ═══════════════════════════════════════════════════════════════════════════════
# Year 2022-23
# ═══════════════════════════════════════════════════════════════════════════════
def import_2223(conn):
    print("\n── 2022-23 ──")
    start = 2022
    year_id = YEARS[start]
    path = f"{DATA_DIR}/22_23 Welcome Center Services -2.xlsx"

    # Visitors
    dv = parse_daily_grid(path, "Visitors 2223", start)
    insert_daily(conn, METRIC_VISITORS, dv)

    # Calls (only Spring 2023 columns are populated)
    dc = parse_daily_grid(path, "Incoming Call Log 23", start)
    insert_daily(conn, METRIC_CALLS, dc)

    # Chats + Cases from Salesforce sheet
    sf = parse_salesforce_2223(path, "2223 Saleforce")
    insert_monthly(conn, METRIC_CHATS, year_id, {mi: c for mi, c, _ in sf}, "chats")
    insert_monthly(conn, METRIC_CASES, year_id, {mi: c for mi, _, c in sf}, "cases")

    # IND Tours (Weekday Tours – limit to academic year)
    ind_data = parse_tours_per_slot(path, "Weekday Tours 2223", start_year=start)
    ind_totals = {}
    for mi, cats in ind_data.items():
        ppl = cats.get("# of People", 0)
        if ppl > 0:
            ind_totals[mi] = ppl
    insert_monthly(conn, METRIC_IND_TOURS, year_id, ind_totals, "ind tours")

    # GRP Tours (Nov 2022 – Jun 2023 only in this sheet)
    grp_data = parse_tours_per_slot(path, "2223 GROUP Tours ", start_year=start)
    grp_totals = {}
    for mi, cats in grp_data.items():
        ppl = cats.get("# of Students", cats.get("# of People", 0))
        if ppl > 0:
            grp_totals[mi] = ppl
    insert_monthly(conn, METRIC_GRP_TOURS, year_id, grp_totals, "grp tours")


# ═══════════════════════════════════════════════════════════════════════════════
# Year 2023-24
# ═══════════════════════════════════════════════════════════════════════════════
def import_2324(conn):
    print("\n── 2023-24 ──")
    start = 2023
    year_id = YEARS[start]
    path = f"{DATA_DIR}/23_24 Welcome Center Services-2.xlsx"

    dv = parse_daily_grid(path, "WC Visitors 2324", start)
    insert_daily(conn, METRIC_VISITORS, dv)

    dc = parse_daily_grid(path, "Call Log 23", start)
    insert_daily(conn, METRIC_CALLS, dc)

    cc = parse_chats_cases(path, "ChatsCases")
    insert_monthly(conn, METRIC_CHATS, year_id, {mi: c for mi, c, _ in cc}, "chats")
    insert_monthly(conn, METRIC_CASES, year_id, {mi: c for mi, _, c in cc}, "cases")

    ind_data = parse_tours_per_slot(path, "IND Tours 2324", start_year=start)
    ind_totals = {}
    for mi, cats in ind_data.items():
        ppl = cats.get("# of People", 0)
        if ppl > 0:
            ind_totals[mi] = ppl
    insert_monthly(conn, METRIC_IND_TOURS, year_id, ind_totals, "ind tours")

    grp_data = parse_tours_per_slot(path, " GROUP Tours 2324", start_year=start)
    grp_totals = {}
    for mi, cats in grp_data.items():
        ppl = cats.get("# of Students", cats.get("# of People", 0))
        if ppl > 0:
            grp_totals[mi] = ppl
    insert_monthly(conn, METRIC_GRP_TOURS, year_id, grp_totals, "grp tours")


# ═══════════════════════════════════════════════════════════════════════════════
# Year 2024-25
# ═══════════════════════════════════════════════════════════════════════════════
def import_2425(conn):
    print("\n── 2024-25 ──")
    start = 2024
    year_id = YEARS[start]
    path = f"{DATA_DIR}/24_25 Welcome Center Services-2.xlsx"

    dv = parse_daily_grid(path, "WC Visitors 2425", start)
    insert_daily(conn, METRIC_VISITORS, dv)

    dc = parse_daily_grid(path, "Call Log 2425", start)
    insert_daily(conn, METRIC_CALLS, dc)

    cc = parse_chats_cases(path, "ChatsCases ")
    insert_monthly(conn, METRIC_CHATS, year_id, {mi: c for mi, c, _ in cc}, "chats")
    insert_monthly(conn, METRIC_CASES, year_id, {mi: c for mi, _, c in cc}, "cases")

    # IND Tours with categories
    SKIP_LABELS = {"total tours given", "total"}
    ind_data = parse_tours_per_slot(path, "IND Tours ", start_year=start)
    ind_totals = {}
    cat_buckets = {
        "Freshmen": (METRIC_FRESHMEN, {}),
        "Transfer": (METRIC_TRANSFER, {}),
        "Gradaute": (METRIC_GRADUATE, {}),
        "Graduate": (METRIC_GRADUATE, {}),
        "Other": (METRIC_OTHER, {}),
        "Guests": (METRIC_GUESTS, {}),
    }
    for mi, cats in ind_data.items():
        total = 0
        used_metrics = set()
        for label, val in cats.items():
            for cat_key, (cat_metric, cat_dict) in cat_buckets.items():
                if label.lower().startswith(cat_key.lower()) and cat_metric not in used_metrics:
                    if val > 0:
                        cat_dict[mi] = cat_dict.get(mi, 0) + val
                    used_metrics.add(cat_metric)
                    total += val
                    break
        if total > 0:
            ind_totals[mi] = total

    insert_monthly(conn, METRIC_IND_TOURS, year_id, ind_totals, "ind total")
    for label, (cat_metric, cat_dict) in cat_buckets.items():
        if cat_dict:
            insert_monthly(conn, cat_metric, year_id, cat_dict, label)

    # GRP Tours with categories
    grp_data = parse_tours_per_slot(path, "Group Tours", start_year=start)
    grp_totals = {}
    grp_cat_buckets = {
        "# of People": (METRIC_STUDENTS, {}),
        "# of Students": (METRIC_STUDENTS, {}),
        "# of Chaperones": (METRIC_CHAPERONES, {}),
        "High School": (METRIC_HIGH_SCHOOL, {}),
        "Community College": (METRIC_COMM_COLLEGE, {}),
        "Middle School": (METRIC_MIDDLE_SCHOOL, {}),
        "Elementary": (METRIC_ELEMENTARY, {}),
    }
    for mi, cats in grp_data.items():
        used_metrics = set()
        for label, val in cats.items():
            for cat_key, (cat_metric, cat_dict) in grp_cat_buckets.items():
                if label.lower().startswith(cat_key.lower()) and cat_metric not in used_metrics:
                    if val > 0:
                        cat_dict[mi] = cat_dict.get(mi, 0) + val
                    used_metrics.add(cat_metric)
                    if cat_metric == METRIC_STUDENTS and val > 0:
                        grp_totals[mi] = val
                    break

    insert_monthly(conn, METRIC_GRP_TOURS, year_id, grp_totals, "grp total")
    for label, (cat_metric, cat_dict) in grp_cat_buckets.items():
        if cat_dict:
            insert_monthly(conn, cat_metric, year_id, cat_dict, label)


# ═══════════════════════════════════════════════════════════════════════════════
# Year 2025-26
# ═══════════════════════════════════════════════════════════════════════════════
def import_2526(conn):
    print("\n── 2025-26 ──")
    start = 2025
    year_id = YEARS[start]
    path = f"{DATA_DIR}/25_26 Welcome Center Services-3.xlsx"
    analysis_path = f"{DATA_DIR}/WC Data Analysis 25-26-4.xlsx"

    dv = parse_daily_grid(path, "WC Visitors 2526", start)
    insert_daily(conn, METRIC_VISITORS, dv)

    dc = parse_daily_grid(path, "Call Log 2526", start)
    insert_daily(conn, METRIC_CALLS, dc)

    # Chats + Cases from source file (most accurate for 25/26)
    cc = parse_chats_cases(path, "ChatsCases ")
    insert_monthly(conn, METRIC_CHATS, year_id, {mi: c for mi, c, _ in cc}, "chats")
    insert_monthly(conn, METRIC_CASES, year_id, {mi: c for mi, _, c in cc}, "cases")

    # IND/GRP tours from analysis file (source IND Tours sheet has all zeros)
    df_a = pd.read_excel(analysis_path, sheet_name="Monthly report", header=None)
    hdr = [str(v).strip().lower() for v in df_a.iloc[0].tolist()]
    month_col = {ci: MONTH_INDEX[h] for ci, h in enumerate(hdr) if h in MONTH_INDEX}

    def read_analysis_row(keyword):
        for ri in range(1, len(df_a)):
            if keyword in str(df_a.iloc[ri, 0]).lower():
                return {mi: int(float(df_a.iloc[ri, ci]))
                        for ci, mi in month_col.items()
                        if not pd.isna(df_a.iloc[ri, ci]) and float(df_a.iloc[ri, ci]) > 0}
        return {}

    ind_totals = read_analysis_row("ind tours")
    grp_totals = read_analysis_row("grp tours")
    insert_monthly(conn, METRIC_IND_TOURS, year_id, ind_totals, "ind tours")
    insert_monthly(conn, METRIC_GRP_TOURS, year_id, grp_totals, "grp tours")


# ═══════════════════════════════════════════════════════════════════════════════
# Main
# ═══════════════════════════════════════════════════════════════════════════════
def main():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")

    print("Clearing existing imported data…")
    # Preserve the 2 pre-existing daily entries (those were entered by the user)
    existing = conn.execute("SELECT id FROM daily_entries LIMIT 10").fetchall()
    print(f"  Existing daily_entries: {len(existing)} rows — keeping them")
    # Clear all monthly entries (they were all from the previous bad run)
    conn.execute("DELETE FROM entries")
    # Clear daily entries that came from the import (all except the 2 originals)
    # Actually, let's just replace them — INSERT OR REPLACE handles duplicates

    try:
        import_2223(conn)
        import_2324(conn)
        import_2425(conn)
        import_2526(conn)
        conn.commit()
        print("\n✓ Import complete.")

        cur = conn.cursor()
        cur.execute("SELECT COUNT(*) FROM daily_entries")
        print(f"  daily_entries total: {cur.fetchone()[0]}")
        cur.execute("SELECT COUNT(*) FROM entries")
        print(f"  entries total: {cur.fetchone()[0]}")

        print("\n  Annual totals by year/metric (from entries only):")
        cur.execute("""
            SELECT ay.label, m.name, SUM(e.value)
            FROM entries e
            JOIN metrics m ON m.id = e.metric_id
            JOIN academic_years ay ON ay.id = e.academic_year_id
            WHERE m.parent_metric_id IS NULL
            GROUP BY e.academic_year_id, e.metric_id
            ORDER BY ay.start_year, m.id
        """)
        for row in cur.fetchall():
            print(f"    {row[0]} | {row[1]}: {row[2]:.0f}")

    except Exception as e:
        conn.rollback()
        print(f"\n✗ Error: {e}")
        import traceback; traceback.print_exc()
        raise
    finally:
        conn.close()


if __name__ == "__main__":
    main()
