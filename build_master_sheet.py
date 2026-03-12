"""
Master Chapter Grades Builder
==============================
Handles all observed Excel header formats for Alpha Sigma Phi grade reports:

  Format A  — Title row / Last Name / First Name / Position / Fall Hours / Fall GPA / TXST GPA
              (no Banner ID → Position = Student ID)

  Format B  — Title row / headers / then "Active Members" or "New Members" section dividers
              (status inferred from section labels)

  Format C–F — Headers on row 0 or 1 with variations:
                Status | Major | Fall Hours | Fall GPA | TXST GPA | Email
                (optional College column, optional filter dropdowns)

  Format G  — Last Name / First Name / Banner ID / Email / Position / Semester Joined /
              Status / A|AL|G|I/S|N|RS|RV|T / MAJOR / SEM_HOURS / SEM_GPA / OVERALL_GPA
              (Banner ID present → Banner ID = Student ID, Position = status indicator)

Rules:
  • If Banner ID column is present → Banner ID is Student ID, Position is the status/role label.
  • If Banner ID is absent         → Position column (if present) is the Student ID.
  • Year/term are detected from: title row above headers, sheet name, then filename.
  • If term still cannot be determined, it is inferred from column names
    ("Fall GPA" → fall, "SEM_GPA" with no other clue → fall as default for these files).
  • Section divider rows ("Active Members", "New Members", "Inactive Members") are used to
    assign status to rows below them, then removed from data.
"""
# Still working on Git

import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.formatting.rule import CellIsRule

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

INPUT_FOLDER = Path("raw_files")
OUTPUT_FILE  = "Master_Chapter_Grades.xlsx"

TERM_ORDER = {"winter": 0, "spring": 1, "summer": 2, "fall": 3}

STATUS_ORDER = {"Active": 1, "New Member": 2, "Inactive": 3, "Unknown": 4}

RED_FILL   = PatternFill(fill_type="solid", start_color="FFC7CE", end_color="FFC7CE")
GREEN_FILL = PatternFill(fill_type="solid", start_color="C6EFCE", end_color="C6EFCE")
GREEN_FONT = Font(color="006100", bold=True)

# Section labels that appear as divider rows and the status they imply
SECTION_LABEL_MAP = {
    "active members":   "Active",
    "active":           "Active",
    "new members":      "New Member",
    "new member":       "New Member",
    "inactive members": "Inactive",
    "inactive":         "Inactive",
    "alumni":           "Inactive",
}

# ---------------------------------------------------------------------------
# Text helpers
# ---------------------------------------------------------------------------

def normalize_text(x) -> str:
    """Strip, collapse whitespace, return '' for NaN/None."""
    if pd.isna(x):
        return ""
    return re.sub(r"\s+", " ", str(x).strip())


def normalize_header(x) -> str:
    """Lowercase, replace separators with spaces, collapse whitespace."""
    s = normalize_text(x).lower()
    s = re.sub(r"[_\-]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


# ---------------------------------------------------------------------------
# Year / term extraction
# ---------------------------------------------------------------------------

def extract_year_term(text):
    """
    Return (year:int, term:str|None) from a string.
    Tries 'YYYY term' and 'term YYYY' patterns.
    Falls back to year-only if no term keyword is found.
    Returns (None, None) if nothing is found.
    """
    s = normalize_text(text).lower()

    m = re.search(r"(20\d{2})\W*(spring|summer|fall|winter)", s)
    if m:
        return int(m.group(1)), m.group(2)

    m = re.search(r"(spring|summer|fall|winter)\W*(20\d{2})", s)
    if m:
        return int(m.group(2)), m.group(1)

    m = re.search(r"(20\d{2})", s)
    if m:
        return int(m.group(1)), None   # year found but term unknown

    return None, None


def term_sort_key(year, term):
    return (year or 0) * 10 + TERM_ORDER.get(term or "", 9)


# ---------------------------------------------------------------------------
# Status normalization
# ---------------------------------------------------------------------------

def normalize_status(val) -> str:
    s = normalize_text(val).lower()
    if not s:
        return "Unknown"

    # Explicit short codes
    if s in {"nm", "new", "new member"}:
        return "New Member"
    if "new" in s and "member" in s:
        return "New Member"

    if s in {"a", "act", "active"}:
        return "Active"
    if "active" in s and "inactive" not in s:
        return "Active"

    if s in {"i", "inact", "inactive"}:
        return "Inactive"
    if "inactive" in s:
        return "Inactive"

    # Officer/position titles → treat as Active
    officer_titles = {
        "president", "vice president", "vp", "treasurer", "secretary",
        "chapter advisor", "officer", "exec", "executive",
    }
    if s in officer_titles:
        return "Active"

    return normalize_text(val)   # return cleaned original if not recognized


# ---------------------------------------------------------------------------
# Section-row detection
# ---------------------------------------------------------------------------

def classify_section_row(row_vals):
    """
    If this row is a section divider (e.g. 'Active Members'), return the
    implied status string.  Otherwise return None.
    row_vals should be a list of already-normalized (lowercase, stripped) strings.
    """
    nonblank = [v for v in row_vals if v]
    if len(nonblank) == 1:
        label = nonblank[0].strip()
        if label in SECTION_LABEL_MAP:
            return SECTION_LABEL_MAP[label]
        # Fuzzy match: "-- Active Members --", "=Active Members=", etc.
        for key, status in SECTION_LABEL_MAP.items():
            if key in label:
                return status
    return None


# ---------------------------------------------------------------------------
# Header-row detection
# ---------------------------------------------------------------------------

# Headers we recognise — used to score candidate header rows
_KNOWN_HEADER_TOKENS = {
    "last name", "first name",
    "fall gpa", "txst gpa", "sem gpa", "overall gpa",
    "fall hours", "sem hours",
    "banner id", "student id",
    "status", "position",
    "email", "major", "college", "semester joined",
}


def _score_header_row(row_vals_norm):
    """Score a normalised row by how many recognisable header tokens it contains."""
    score = sum(1 for v in row_vals_norm if v in _KNOWN_HEADER_TOKENS)
    # Strong bonus for the two mandatory fields
    if "last name" in row_vals_norm and "first name" in row_vals_norm:
        score += 10
    return score


def find_header_row(df_raw):
    """
    Scan the first 20 rows and return the index of the row most likely to be
    the column-header row.  Returns None if nothing convincing is found.
    """
    best_score, best_idx = 0, None
    for i in range(min(len(df_raw), 20)):
        norm_vals = [normalize_header(x) for x in df_raw.iloc[i].tolist()]
        score = _score_header_row(norm_vals)
        if score > best_score:
            best_score, best_idx = score, i
    return best_idx if best_score >= 2 else None


def find_title_text(df_raw, header_row_idx):
    """
    Look in the rows ABOVE the header row for any cell whose text contains a
    recognisable year (and optionally term).  Return the first match or ''.
    """
    for i in range(header_row_idx):
        for val in df_raw.iloc[i].tolist():
            s = normalize_text(val)
            year, _ = extract_year_term(s)
            if year is not None:
                return s
    return ""


# ---------------------------------------------------------------------------
# Column mapping
# ---------------------------------------------------------------------------

def map_columns(columns):
    """
    Map each original column name to a standardised field name.
    Returns dict: standard_key -> original_column_name.

    Handles every variant observed in the real files:
      • 'Fall GPA' / 'SEM_GPA'          → term_gpa
      • 'TXST GPA' / 'OVERALL_GPA'      → overall_gpa
      • 'Fall Hours' / 'SEM_HOURS'      → term_hours
      • 'Banner ID'                     → banner_id
      • 'Position' (dual-role column)   → position
      • 'Status'                        → status
      • The flag column 'A|AL|G|I/S|…'  → ignored
    """
    col_map = {}

    for c in columns:
        n = normalize_header(c)

        if n == "last name":
            col_map.setdefault("last_name", c)
        elif n == "first name":
            col_map.setdefault("first_name", c)
        elif n == "banner id":
            col_map["banner_id"] = c          # always use if present
        elif n in {"student id", "id"}:
            col_map.setdefault("student_id", c)
        elif n == "status":
            col_map.setdefault("status", c)
        elif n == "position":
            col_map.setdefault("position", c)
        elif n in {"fall gpa", "sem gpa"}:
            col_map.setdefault("term_gpa", c)
        elif n in {"txst gpa", "overall gpa"}:
            col_map.setdefault("overall_gpa", c)
        elif n in {"fall hours", "sem hours"}:
            col_map.setdefault("term_hours", c)
        elif n == "semester joined":
            col_map.setdefault("semester_joined", c)
        elif n == "email":
            col_map.setdefault("email", c)
        elif n == "major":
            col_map.setdefault("major", c)
        elif n == "college":
            col_map.setdefault("college", c)
        # Columns like "A|AL|G|I/S|N|RS|RV|T" are silently ignored.

    return col_map


def infer_term_from_column_names(col_map):
    """
    Guess the semester term from which GPA/hours column names were used.
    Returns 'fall', 'spring', 'summer', or None.
    """
    for key in ("term_gpa", "term_hours", "overall_gpa"):
        col_name = col_map.get(key, "")
        n = normalize_header(col_name)
        if "fall" in n:
            return "fall"
        if "spring" in n:
            return "spring"
        if "summer" in n:
            return "summer"
    return None   # 'sem' columns are ambiguous; caller decides


# ---------------------------------------------------------------------------
# Section-status inference pass
# ---------------------------------------------------------------------------

def infer_section_statuses(df_raw):
    """
    Walk every row of the raw DataFrame, detect section-divider rows, and
    return a parallel list of (inferred_status, is_section_row).
    """
    current_status = None
    result = []
    for i in range(len(df_raw)):
        row_vals = [normalize_text(x).lower() for x in df_raw.iloc[i].tolist()]
        section_status = classify_section_row(row_vals)
        if section_status is not None:
            current_status = section_status
            result.append((current_status, True))
        else:
            result.append((current_status, False))
    return result


# ---------------------------------------------------------------------------
# Core sheet reader
# ---------------------------------------------------------------------------

def read_one_sheet(file_path: Path, sheet_name: str):
    """
    Parse one Excel sheet and return a normalised DataFrame, or None if the
    sheet cannot be used.
    """
    # Read everything as strings to avoid dtype surprises
    df_raw = pd.read_excel(file_path, sheet_name=sheet_name, header=None, dtype=str)

    if df_raw.empty:
        return None

    # ── 1. Find header row ──────────────────────────────────────────────────
    header_row_idx = find_header_row(df_raw)
    if header_row_idx is None:
        return None

    # ── 2. Determine year and term ─────────────────────────────────────────
    #  Priority: title row above headers > sheet name > filename
    title_text = find_title_text(df_raw, header_row_idx)
    year, term = extract_year_term(title_text)

    if year is None:
        year, term = extract_year_term(sheet_name)
    if year is None:
        year, term = extract_year_term(file_path.name)
    if year is None:
        return None   # cannot place data without a year

    # ── 3. Section-status inference on the full raw DataFrame ──────────────
    section_info = infer_section_statuses(df_raw)   # list of (status|None, bool)

    # ── 4. Build working DataFrame from the header row onwards ─────────────
    original_headers = df_raw.iloc[header_row_idx].tolist()
    df = df_raw.iloc[header_row_idx + 1:].copy()
    df.columns = original_headers
    df = df.reset_index(drop=True)

    # Align section info with the post-header slice
    post = section_info[header_row_idx + 1:]
    inferred_statuses = [s for s, _ in post]
    is_section_flags  = [f for _, f in post]

    # Pad to match df length (edge case: section info shorter than df)
    pad = max(0, len(df) - len(inferred_statuses))
    inferred_statuses += [None] * pad
    is_section_flags  += [False] * pad

    df["__inferred_status__"] = inferred_statuses[:len(df)]
    df["__is_section__"]      = is_section_flags[:len(df)]

    # ── 5. Drop section-divider rows and fully blank rows ──────────────────
    df = df[~df["__is_section__"]].copy()
    data_cols = [c for c in df.columns if not str(c).startswith("__")]
    df = df.dropna(how="all", subset=data_cols)
    df = df.reset_index(drop=True)

    # ── 6. Map columns ─────────────────────────────────────────────────────
    col_map = map_columns(df.columns)

    if "last_name" not in col_map or "first_name" not in col_map:
        return None
    if "term_gpa" not in col_map and "overall_gpa" not in col_map:
        return None

    # ── 7. Finalise term if still unknown ──────────────────────────────────
    if term is None:
        term = infer_term_from_column_names(col_map)
    if term is None:
        # All observed ambiguous files ("SEM_GPA") are Fall rosters
        term = "fall"

    # ── 8. Student name ────────────────────────────────────────────────────
    first = df[col_map["first_name"]].apply(normalize_text)
    last  = df[col_map["last_name"]].apply(normalize_text)
    student_name = (first + " " + last).str.strip()

    # ── 9. GPA ─────────────────────────────────────────────────────────────
    #  Prefer the semester GPA (Fall GPA / SEM_GPA); fall back to cumulative
    if "term_gpa" in col_map:
        grade = pd.to_numeric(df[col_map["term_gpa"]], errors="coerce")
    else:
        grade = pd.to_numeric(df[col_map["overall_gpa"]], errors="coerce")

    # ── 10. Student ID and Status (Banner ID rule) ─────────────────────────
    has_banner = "banner_id" in col_map

    if has_banner:
        # Banner ID is the student identifier.
        # Position column (if present) now carries the status/role label.
        student_id = df[col_map["banner_id"]].apply(normalize_text)

        if "position" in col_map:
            raw_status = df[col_map["position"]].apply(normalize_status)
        elif "status" in col_map:
            raw_status = df[col_map["status"]].apply(normalize_status)
        else:
            raw_status = df["__inferred_status__"].fillna("Unknown").apply(normalize_status)

    else:
        # No Banner ID — Position (if present) is the student's ID/role number.
        if "position" in col_map:
            student_id = df[col_map["position"]].apply(normalize_text)
        elif "student_id" in col_map:
            student_id = df[col_map["student_id"]].apply(normalize_text)
        else:
            student_id = pd.Series([""] * len(df), dtype=str)

        if "status" in col_map:
            raw_status = df[col_map["status"]].apply(normalize_status)
        else:
            raw_status = df["__inferred_status__"].fillna("Unknown").apply(normalize_status)

    # ── 11. Chapter name from filename ────────────────────────────────────
    stem = file_path.stem
    stem = re.sub(r"\b(Spring|Summer|Fall|Winter)\b", "", stem, flags=re.IGNORECASE)
    stem = re.sub(r"\b20\d{2}\b", "", stem)
    stem = re.sub(r"\b(Grade\s*Report|Roster|Grades|Report)\b", "", stem, flags=re.IGNORECASE)
    stem = re.sub(r"[_\-]+", " ", stem)
    chapter_name = normalize_text(stem)

    # ── 12. Assemble output ────────────────────────────────────────────────
    out = pd.DataFrame({
        "chapter_id":   chapter_name,
        "student_id":   student_id,
        "student_name": student_name,
        "status":       raw_status,
        "grade":        grade,
        "year":         year,
        "term":         term,
    })

    # ── 13. Remove junk rows ───────────────────────────────────────────────
    _junk_names = set(SECTION_LABEL_MAP.keys()) | {
        "", "name", "student name", "last name", "first name"
    }
    out = out[out["student_name"].str.strip() != ""]
    out = out[~out["student_name"].str.lower().isin(_junk_names)]
    # Drop any row where the name matches a known header/section label pattern
    out = out[~out["student_name"].str.lower().str.match(
        r"^\s*(last|first)\s*name\s*$"
    )]
    out = out.dropna(subset=["grade"])

    if out.empty:
        return None

    # ── 14. Fallback student ID from name ─────────────────────────────────
    out["student_id"] = out["student_id"].replace("", pd.NA)
    out["student_id"] = out["student_id"].fillna(
        out["student_name"].str.lower().str.replace(r"\s+", "_", regex=True)
    )

    return out


# ---------------------------------------------------------------------------
# Read all files
# ---------------------------------------------------------------------------

def read_all_files() -> pd.DataFrame:
    files = (
        list(INPUT_FOLDER.glob("*.xlsx")) +
        list(INPUT_FOLDER.glob("*.xlsm")) +
        list(INPUT_FOLDER.glob("*.xls"))
    )
    print(f"Reading from : {INPUT_FOLDER.resolve()}")
    print(f"Files found  : {len(files)}\n")

    rows = []
    for file in files:
        print(f"File: {file.name}")
        try:
            xls = pd.ExcelFile(file)
        except Exception as exc:
            print(f"  ✗ Could not open: {exc}")
            continue

        for sheet_name in xls.sheet_names:
            try:
                temp = read_one_sheet(file, sheet_name)
                if temp is not None and not temp.empty:
                    print(
                        f"  ✓ Sheet {sheet_name!r:25s} — "
                        f"{len(temp):3d} rows  "
                        f"year={temp['year'].iloc[0]}  "
                        f"term={temp['term'].iloc[0]}"
                    )
                    rows.append(temp)
                else:
                    print(f"  – Sheet {sheet_name!r:25s} — skipped (no usable data)")
            except Exception as exc:
                print(f"  ✗ Sheet {sheet_name!r:25s} — error: {exc}")

    if not rows:
        raise ValueError("No readable data found in any file.")

    master = pd.concat(rows, ignore_index=True)

    # Final normalisation pass
    master["chapter_id"]   = master["chapter_id"].apply(normalize_text)
    master["student_id"]   = master["student_id"].apply(normalize_text)
    master["student_name"] = master["student_name"].apply(normalize_text)
    master["status"]       = master["status"].apply(normalize_status)

    # De-duplicate: if the same student appears twice in the same term, keep last
    master = master.drop_duplicates(
        subset=["chapter_id", "student_id", "year", "term"],
        keep="last"
    )

    print(f"\nTotal rows after dedup: {len(master)}")
    return master


# ---------------------------------------------------------------------------
# Derived calculations
# ---------------------------------------------------------------------------

def add_calculations(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["term_sort"] = df.apply(
        lambda r: term_sort_key(r["year"], r["term"]), axis=1
    )

    # Chapter average GPA per term
    df["chapter_avg"] = df.groupby(["chapter_id", "year", "term"])["grade"].transform("mean")
    df["diff_from_chapter_avg"] = (df["grade"] - df["chapter_avg"]).round(3)

    # Semester-over-semester GPA change (exclude summer — it's often a partial term)
    non_summer = (
        df[df["term"] != "summer"]
        .sort_values(["student_id", "term_sort"])
        .copy()
    )
    non_summer["prev_grade"] = non_summer.groupby("student_id")["grade"].shift(1)
    non_summer["change_since_last_semester"] = (
        non_summer["grade"] - non_summer["prev_grade"]
    ).round(3)

    df = df.merge(
        non_summer[["student_id", "year", "term", "change_since_last_semester"]],
        on=["student_id", "year", "term"],
        how="left"
    )

    return df


# ---------------------------------------------------------------------------
# Per-year output sheet
# ---------------------------------------------------------------------------

def build_year_sheet(df: pd.DataFrame, year: int) -> pd.DataFrame:
    y = df[df["year"] == year].copy()

    # One base row per student — take the latest-known status within the year
    base = (
        y.sort_values("term_sort")
        .drop_duplicates(subset=["chapter_id", "student_id"], keep="last")
        [["chapter_id", "student_id", "student_name", "status"]]
        .copy()
    )

    def term_slice(term_name):
        return (
            y[y["term"] == term_name]
            [["chapter_id", "student_id", "grade",
              "change_since_last_semester", "diff_from_chapter_avg"]]
            .copy()
        )

    spring = term_slice("spring").rename(columns={
        "grade": f"{year} Spring GPA",
        "change_since_last_semester": "_spring_change",
        "diff_from_chapter_avg": "_spring_diff",
    })

    fall = term_slice("fall").rename(columns={
        "grade": f"{year} Fall GPA",
        "change_since_last_semester": "_fall_change",
        "diff_from_chapter_avg": "_fall_diff",
    })

    out = base
    out = out.merge(spring, on=["chapter_id", "student_id"], how="left")
    out = out.merge(fall,   on=["chapter_id", "student_id"], how="left")

    # Prefer Fall metrics; fall back to Spring when Fall is absent
    out["Change Since Last Semester"]   = out["_fall_change"].combine_first(out["_spring_change"])
    out["Difference from Chapter Avg"]  = out["_fall_diff"].combine_first(out["_spring_diff"])
    out["Graduation"]                   = ""

    # Sort: chapter → status priority → name
    out["_status_order"] = out["status"].map(STATUS_ORDER).fillna(9)
    out = out.sort_values(["chapter_id", "_status_order", "student_name"])

    # Drop helper columns
    drop_cols = ["_spring_change", "_spring_diff", "_fall_change", "_fall_diff", "_status_order"]
    out = out.drop(columns=[c for c in drop_cols if c in out.columns])

    # Final column rename for display
    out = out.rename(columns={
        "chapter_id":   "Chapter ID",
        "student_id":   "Student ID",
        "student_name": "Student Name",
        "status":       "Status",
    })

    return out.reset_index(drop=True)


# ---------------------------------------------------------------------------
# Workbook formatting
# ---------------------------------------------------------------------------

def autosize_and_format_workbook():
    wb = load_workbook(OUTPUT_FILE)

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"

        # Auto-size columns
        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=8)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 42)

        if ws.title == "Normalized_Raw":
            continue

        # Conditional formatting on "Change Since Last Semester" (col H)
        ws.conditional_formatting.add(
            "H2:H10000",
            CellIsRule(operator="lessThan",    formula=["0"], fill=RED_FILL)
        )
        ws.conditional_formatting.add(
            "H2:H10000",
            CellIsRule(operator="greaterThan", formula=["0"], fill=GREEN_FILL)
        )

        # Highlight graduated students in the Graduation column (col I)
        for row in range(2, ws.max_row + 1):
            cell = ws[f"I{row}"]
            if cell.value and "Graduated" in str(cell.value):
                cell.fill = GREEN_FILL
                cell.font = GREEN_FONT

    wb.save(OUTPUT_FILE)


# ---------------------------------------------------------------------------
# Write output workbook
# ---------------------------------------------------------------------------

def write_workbook(df: pd.DataFrame):
    years = sorted(int(y) for y in df["year"].dropna().unique())

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        # Raw normalised data tab
        df.sort_values(["year", "term_sort", "chapter_id", "student_id"]).to_excel(
            writer, sheet_name="Normalized_Raw", index=False
        )

        # One tab per year
        for year in years:
            sheet = build_year_sheet(df, year)
            sheet.to_excel(writer, sheet_name=str(year), index=False)

    autosize_and_format_workbook()
    print(f"\nOutput written to: {OUTPUT_FILE}")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    master = read_all_files()
    master = add_calculations(master)
    write_workbook(master)


if __name__ == "__main__":
    main()