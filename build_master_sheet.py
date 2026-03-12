import re
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.formatting.rule import CellIsRule

INPUT_FOLDER = Path("raw_files")
OUTPUT_FILE = "Master_Chapter_Grades.xlsx"

TERM_ORDER = {
    "spring": 1,
    "summer": 2,
    "fall": 3,
    "winter": 0
}

STATUS_ORDER = {
    "Active": 1,
    "New Member": 2,
    "Inactive": 3,
    "Unknown": 4
}

RED_FILL = PatternFill(fill_type="solid", start_color="FFC7CE", end_color="FFC7CE")
GREEN_FILL = PatternFill(fill_type="solid", start_color="C6EFCE", end_color="C6EFCE")
GREEN_FONT = Font(color="006100", bold=True)


def normalize_text(x):
    if pd.isna(x):
        return ""
    s = str(x).strip()
    s = re.sub(r"\s+", " ", s)
    return s


def normalize_header(x):
    s = normalize_text(x).lower()
    s = s.replace("_", " ")
    s = s.replace("-", " ")
    s = re.sub(r"\s+", " ", s)
    return s


def extract_year_term(text):
    s = normalize_text(text).lower()

    m = re.search(r"(20\d{2}).*(spring|summer|fall|winter)", s)
    if m:
        return int(m.group(1)), m.group(2)

    m = re.search(r"(spring|summer|fall|winter).*(20\d{2})", s)
    if m:
        return int(m.group(2)), m.group(1)

    return None, None


def term_key(year, term):
    return year * 10 + TERM_ORDER.get(term, 9)


def normalize_status(val):
    s = normalize_text(val).lower()

    if s == "":
        return "Unknown"
    if "new" in s:
        return "New Member"
    if "active" in s:
        return "Active"
    if "inactive" in s:
        return "Inactive"

    # Sometimes status codes or role-like labels appear
    if s in {"nm", "new member"}:
        return "New Member"
    if s in {"a", "act"}:
        return "Active"
    if s in {"i", "inact"}:
        return "Inactive"

    return normalize_text(val)


def normalize_graduation(val):
    s = normalize_text(val).lower()
    return s in {"yes", "y", "true", "1", "graduated", "graduate"}


def find_header_row(df_raw):
    """
    Find the row that actually contains headers.
    Looks for combinations like:
    Last Name, First Name, Status/Position, Fall GPA/SEM_GPA/TXST GPA/OVERALL_GPA
    """
    for i in range(min(len(df_raw), 15)):
        row_vals = [normalize_header(x) for x in df_raw.iloc[i].tolist()]
        joined = " | ".join(row_vals)

        has_last = "last name" in row_vals
        has_first = "first name" in row_vals
        has_status_or_position = ("status" in row_vals) or ("position" in row_vals)
        has_gpa = any(x in row_vals for x in ["fall gpa", "sem gpa", "txst gpa", "overall gpa"])

        if has_last and has_first and has_gpa:
            return i

        if has_last and has_first and has_status_or_position:
            return i

        # fallback for compact odd headers
        if "last name" in joined and "first name" in joined:
            return i

    return None


def map_columns(columns):
    """
    Maps actual headers to standard names based on the examples you showed.
    """
    col_map = {}
    for c in columns:
        n = normalize_header(c)

        if n == "last name":
            col_map["last_name"] = c
        elif n == "first name":
            col_map["first_name"] = c
        elif n == "status":
            col_map["status"] = c
        elif n == "position":
            col_map["position"] = c
        elif n == "banner id":
            col_map["banner_id"] = c
        elif n in {"fall gpa", "sem gpa"}:
            col_map["term_gpa"] = c
        elif n in {"txst gpa", "overall gpa"}:
            col_map["overall_gpa"] = c
        elif n in {"fall hours", "sem hours"}:
            col_map["term_hours"] = c
        elif n == "semester joined":
            col_map["semester_joined"] = c
        elif n == "email":
            col_map["email"] = c
        elif n == "major":
            col_map["major"] = c
        elif n == "college":
            col_map["college"] = c

    return col_map


def clean_data_rows(df):
    """
    Remove blank rows and section label rows like 'Active Members', 'New Members'
    """
    df = df.copy()

    def is_section_row(row):
        vals = [normalize_text(x) for x in row.tolist()]
        nonblank = [v for v in vals if v != ""]
        if len(nonblank) == 1:
            only = nonblank[0].lower()
            if only in {"active members", "new members", "inactive members"}:
                return True
        return False

    df = df[~df.apply(is_section_row, axis=1)]
    df = df.dropna(how="all")
    return df


def infer_status_from_sections(df, header_row_idx):
    """
    For older files where a separate row says 'Active Members' or 'New Members',
    assign that status to rows below until the next section row.
    """
    current_status = None
    statuses = []

    for i in range(len(df)):
        row = df.iloc[i]
        vals = [normalize_text(x) for x in row.tolist()]
        nonblank = [v for v in vals if v != ""]

        if len(nonblank) == 1:
            label = nonblank[0].lower()
            if label == "active members":
                current_status = "Active"
                statuses.append("__SECTION__")
                continue
            elif label == "new members":
                current_status = "New Member"
                statuses.append("__SECTION__")
                continue
            elif label == "inactive members":
                current_status = "Inactive"
                statuses.append("__SECTION__")
                continue

        statuses.append(current_status)

    return statuses


def read_one_sheet(file_path, sheet_name):
    """
    Read one sheet, detect header row, standardize fields, and return normalized data.
    """
    df_raw = pd.read_excel(file_path, sheet_name=sheet_name, header=None)

    if df_raw.empty:
        return None

    file_year, file_term = extract_year_term(file_path.name)
    sheet_year, sheet_term = extract_year_term(sheet_name)

    year = sheet_year or file_year
    term = sheet_term or file_term

    if year is None or term is None:
        return None

    header_row = find_header_row(df_raw)
    if header_row is None:
        return None

    inferred_statuses = infer_status_from_sections(df_raw, header_row)

    headers = df_raw.iloc[header_row].tolist()
    df = df_raw.iloc[header_row + 1:].copy()
    df.columns = headers
    df = df.reset_index(drop=True)

    # align inferred statuses with post-header rows
    inferred_statuses_after_header = inferred_statuses[header_row + 1:]
    if len(inferred_statuses_after_header) < len(df):
        inferred_statuses_after_header += [None] * (len(df) - len(inferred_statuses_after_header))
    df["__inferred_status__"] = inferred_statuses_after_header[:len(df)]

    df = clean_data_rows(df)

    col_map = map_columns(df.columns)

    # Required minimum for your files
    if "last_name" not in col_map or "first_name" not in col_map:
        return None

    if "term_gpa" not in col_map and "overall_gpa" not in col_map:
        return None

    # Name
    first = df[col_map["first_name"]].apply(normalize_text)
    last = df[col_map["last_name"]].apply(normalize_text)
    student_name = (first + " " + last).str.strip()

    # Grade: prefer term GPA, else overall GPA
    if "term_gpa" in col_map:
        grade = pd.to_numeric(df[col_map["term_gpa"]], errors="coerce")
    else:
        grade = pd.to_numeric(df[col_map["overall_gpa"]], errors="coerce")

    # Student ID / status logic from your rule
    if "banner_id" in col_map:
        student_id = df[col_map["banner_id"]].apply(normalize_text)

        if "position" in col_map:
            status = df[col_map["position"]].apply(normalize_status)
        elif "status" in col_map:
            status = df[col_map["status"]].apply(normalize_status)
        else:
            status = df["__inferred_status__"].fillna("Unknown").apply(normalize_status)
    else:
        if "position" in col_map:
            student_id = df[col_map["position"]].apply(normalize_text)
        else:
            student_id = ""

        if "status" in col_map:
            status = df[col_map["status"]].apply(normalize_status)
        else:
            status = df["__inferred_status__"].fillna("Unknown").apply(normalize_status)

    # Chapter ID from file name
    chapter_name = re.sub(r"\b(Spring|Summer|Fall|Winter)\b", "", file_path.stem, flags=re.IGNORECASE)
    chapter_name = re.sub(r"\b20\d{2}\b", "", chapter_name)
    chapter_name = re.sub(r"\bGrade Report\b", "", chapter_name, flags=re.IGNORECASE)
    chapter_name = re.sub(r"\bRoster\b", "", chapter_name, flags=re.IGNORECASE)
    chapter_name = normalize_text(chapter_name)

    out = pd.DataFrame({
        "chapter_id": chapter_name,
        "student_id": student_id,
        "student_name": student_name,
        "status": status,
        "grade": grade,
        "graduated": False,
        "year": year,
        "term": term
    })

    # Drop obvious junk rows
    out = out[out["student_name"] != ""]
    out = out[~out["student_name"].str.lower().isin(["active members", "new members", "inactive members"])]
    out = out.dropna(subset=["grade"], how="all")

    # If student_id is missing, fall back to name-based ID
    out["student_id"] = out["student_id"].replace("", pd.NA)
    out["student_id"] = out["student_id"].fillna(out["student_name"].str.lower().str.replace(" ", "_", regex=False))

    return out


def read_all_files():
    rows = []

    files = list(INPUT_FOLDER.glob("*.xlsx")) + list(INPUT_FOLDER.glob("*.xlsm")) + list(INPUT_FOLDER.glob("*.xls"))
    print(f"Reading from folder: {INPUT_FOLDER.resolve()}")
    print(f"Files found: {len(files)}")

    for file in files:
        print(f"\nChecking file: {file.name}")
        try:
            xls = pd.ExcelFile(file)
        except Exception as e:
            print(f"  Could not open file: {e}")
            continue

        for sheet_name in xls.sheet_names:
            print(f"  Sheet: {sheet_name}")
            try:
                temp = read_one_sheet(file, sheet_name)
                if temp is not None and not temp.empty:
                    print(f"    Accepted rows: {len(temp)}")
                    rows.append(temp)
                else:
                    print("    Skipped")
            except Exception as e:
                print(f"    Error: {e}")

    if not rows:
        raise ValueError("No readable source data found.")

    master = pd.concat(rows, ignore_index=True)

    master["chapter_id"] = master["chapter_id"].apply(normalize_text)
    master["student_id"] = master["student_id"].apply(normalize_text)
    master["student_name"] = master["student_name"].apply(normalize_text)
    master["status"] = master["status"].apply(normalize_status)

    master = master.drop_duplicates(
        subset=["chapter_id", "student_id", "year", "term"],
        keep="last"
    )

    return master


def add_calculations(df):
    df = df.copy()
    df["term_sort"] = df.apply(lambda r: term_key(r["year"], r["term"]), axis=1)

    # Chapter average by term
    df["chapter_avg"] = df.groupby(["chapter_id", "year", "term"])["grade"].transform("mean")
    df["diff_from_chapter_avg"] = df["grade"] - df["chapter_avg"]

    # Change since last non-summer term
    non_summer = df[df["term"] != "summer"].copy()
    non_summer = non_summer.sort_values(["student_id", "term_sort"])
    non_summer["prev_grade"] = non_summer.groupby("student_id")["grade"].shift(1)
    non_summer["change_since_last_semester"] = non_summer["grade"] - non_summer["prev_grade"]

    df = df.merge(
        non_summer[["student_id", "year", "term", "change_since_last_semester"]],
        on=["student_id", "year", "term"],
        how="left"
    )

    # Graduation summary placeholder
    # Only works accurately if graduation data is later added
    df["graduation_summary"] = ""

    return df


def build_year_sheet(df, year):
    y = df[df["year"] == year].copy()

    spring = y[y["term"] == "spring"][[
        "chapter_id", "student_id", "student_name", "status", "grade"
    ]].rename(columns={"grade": f"{year} Spring Grade"})

    fall = y[y["term"] == "fall"][[
        "chapter_id", "student_id", "grade"
    ]].rename(columns={"grade": f"{year} Fall Grade"})

    base = y[[
        "chapter_id", "student_id", "student_name", "status", "graduation_summary"
    ]].drop_duplicates(subset=["chapter_id", "student_id"], keep="last")

    out = base.merge(spring, on=["chapter_id", "student_id", "student_name", "status"], how="left")
    out = out.merge(fall, on=["chapter_id", "student_id"], how="left")

    fall_metrics = y[y["term"] == "fall"][[
        "chapter_id", "student_id", "change_since_last_semester", "diff_from_chapter_avg"
    ]].rename(columns={
        "change_since_last_semester": "fall_change",
        "diff_from_chapter_avg": "fall_diff"
    })

    spring_metrics = y[y["term"] == "spring"][[
        "chapter_id", "student_id", "change_since_last_semester", "diff_from_chapter_avg"
    ]].rename(columns={
        "change_since_last_semester": "spring_change",
        "diff_from_chapter_avg": "spring_diff"
    })

    out = out.merge(fall_metrics, on=["chapter_id", "student_id"], how="left")
    out = out.merge(spring_metrics, on=["chapter_id", "student_id"], how="left")

    out["Change Since Last Semester"] = out["fall_change"].combine_first(out["spring_change"])
    out["Difference from Chapter Average"] = out["fall_diff"].combine_first(out["spring_diff"])
    out["Graduation"] = out["graduation_summary"].fillna("")

    out["status_order"] = out["status"].map(STATUS_ORDER).fillna(9)

    out = out[[
        "chapter_id",
        "student_id",
        "student_name",
        "status",
        f"{year} Spring Grade",
        f"{year} Fall Grade",
        "Change Since Last Semester",
        "Difference from Chapter Average",
        "Graduation",
        "status_order"
    ]]

    out = out.sort_values(["chapter_id", "status_order", "student_name", "student_id"]).drop(columns=["status_order"])

    out.columns = [
        "Chapter ID",
        "Student ID",
        "Student Name",
        "Status",
        f"{year} Spring Grade",
        f"{year} Fall Grade",
        "Change Since Last Semester",
        "Difference from Chapter Average",
        "Graduation"
    ]

    return out


def autosize_and_format_workbook():
    wb = load_workbook(OUTPUT_FILE)

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"

        for col in ws.columns:
            max_len = 0
            col_letter = col[0].column_letter
            for cell in col:
                val = "" if cell.value is None else str(cell.value)
                max_len = max(max_len, len(val))
            ws.column_dimensions[col_letter].width = min(max_len + 2, 35)

        if ws.title != "Normalized_Raw":
            ws.conditional_formatting.add(
                "H2:H10000",
                CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL)
            )
            ws.conditional_formatting.add(
                "H2:H10000",
                CellIsRule(operator="greaterThan", formula=["0"], fill=GREEN_FILL)
            )

            for row in range(2, ws.max_row + 1):
                cell = ws[f"I{row}"]
                if cell.value and "Graduated" in str(cell.value):
                    cell.fill = GREEN_FILL
                    cell.font = GREEN_FONT

    wb.save(OUTPUT_FILE)


def write_workbook(df):
    years = sorted(df["year"].dropna().unique())

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        df.sort_values(["year", "term_sort", "chapter_id", "student_id"]).to_excel(
            writer,
            sheet_name="Normalized_Raw",
            index=False
        )

        for year in years:
            sheet = build_year_sheet(df, year)
            sheet.to_excel(writer, sheet_name=str(year), index=False)

    autosize_and_format_workbook()


def main():
    master = read_all_files()
    master = add_calculations(master)
    write_workbook(master)
    print(f"Created: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()