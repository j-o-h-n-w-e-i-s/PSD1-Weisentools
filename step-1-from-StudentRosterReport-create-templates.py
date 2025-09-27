#!/usr/bin/env python3
"""
build_powerschool_from_roster.py

Workflow:
1) Find most-recent %USERPROFILE%/Downloads/*studentRosterReport*.xlsx, preview first rows,
   or let you choose among recent matches.
2) Move the chosen file into the CURRENT WORKING DIRECTORY as:
      - All-Students.xlsx  (normalized columns, sorted)
      - All-Students.csv   (same rows/columns)
3) From All-Students.csv, create per-course PST CSVs:
      p{N}PowerTeacherPST.csv  for every Course that starts with  N(A)
   Format of each PST CSV:
      Header:  Student Num,Student Name,Score
      Rows:    <5+ digit Id>,"<Full Name>",

Notes:
- No student_mapper usage.
- No colleague/year or “Weisenfeld” in filenames.
- Only the columns Name, Id, Course are required for the PST outputs.
"""

import os
import sys
import re
import shutil
import warnings
from pathlib import Path
from datetime import datetime
from collections import defaultdict

try:
    import pandas as pd
except ImportError:
    sys.stderr.write(
        "This script requires pandas and openpyxl.\n"
        "Install with:  pip install pandas openpyxl\n"
    )
    raise

warnings.filterwarnings(
    "ignore",
    category=UserWarning,
    message="Workbook contains no default style"
)

# ---------- Helpers ----------

def _norm(s: str) -> str:
    return str(s).strip().lower().replace(" ", "").replace("_", "").replace("-", "")

# Common header variants -> canonical
HEADER_MAP = {
    "Name":   ("name", "studentname", "fullname", "studentfullname", "student"),
    "Id":     ("id", "studentid", "studentidnumber", "studentnumber", "studentnum", "studentno", "idnumber"),
    "Course": ("course", "coursename", "class", "section", "sectionname", "coursecode", "period"),
}

REQUIRED = ["Name", "Id", "Course"]

COURSE_NUM_RE = re.compile(r'^\s*(\d+)\(A\)', re.IGNORECASE)
PST_HEADER = "Student Num,Student Name,Score"

def list_candidate_files(downloads_dir: Path):
    return sorted(
        downloads_dir.glob("*studentRosterReport*.xlsx"),
        key=lambda p: p.stat().st_mtime,
        reverse=True
    )

def print_file_list(files):
    for idx, p in enumerate(files, start=1):
        mtime = datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")
        print(f"{idx:2d}) {p.name}   [modified: {mtime}]")

def choose_index(n: int) -> int:
    while True:
        choice = input(f"Pick a file (1-{n}) or 'q' to quit: ").strip().lower()
        if choice in ("q", "quit", "exit"):
            sys.exit(0)
        if choice.isdigit():
            i = int(choice)
            if 1 <= i <= n:
                return i - 1
        print("Invalid choice.")

def show_preview(excel_path: Path, nrows: int = 20):
    print(f"\nPreview of '{excel_path.name}' (first {nrows} rows):")
    df = pd.read_excel(excel_path, sheet_name=0, nrows=nrows, dtype=str, engine="openpyxl")
    with pd.option_context('display.max_rows', nrows, 'display.max_columns', 50, 'display.width', 200):
        print(df)

def confirm(prompt: str) -> bool:
    while True:
        ans = input(f"{prompt} [y/n]: ").strip().lower()
        if ans in ("y", "yes"):
            return True
        if ans in ("n", "no"):
            return False

def map_minimum_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Return a frame with exactly Name, Id, Course (creating blanks if missing and mapping common variants)."""
    norm_to_actual = {_norm(c): c for c in df.columns}
    out = {}
    for target, alts in HEADER_MAP.items():
        actual = next((norm_to_actual[a] for a in alts if a in norm_to_actual), None)
        if actual is None:
            out[target] = pd.Series([""] * len(df), index=df.index, dtype="string")
        else:
            out[target] = df[actual].astype("string")
    return pd.DataFrame(out, index=df.index)[REQUIRED]

def sort_for_output(df: pd.DataFrame) -> pd.DataFrame:
    def k(s: pd.Series):
        s = s.fillna("").astype(str).str.strip()
        s = (s.str.normalize("NFKD").str.encode("ascii", "ignore").str.decode("ascii").str.casefold())
        return s
    # Stable sort by Name then Course for consistency
    return df.sort_values(by=["Name", "Course"], ascending=True, key=k, kind="mergesort")

def format_student_num(val: str) -> str:
    """Ensure at least 5 digits; strip non-digits if mixed; blank if nothing usable."""
    s = str(val or "").strip()
    if s.isdigit():
        return s if len(s) >= 5 else s.zfill(5)
    digits = "".join(ch for ch in s if ch.isdigit())
    if digits:
        return digits if len(digits) >= 5 else digits.zfill(5)
    return ""

def write_pst_csv(path: Path, pairs: list[tuple[str, str]]) -> None:
    """pairs: list of (Student Num, Full Name). Dedup, sort by numeric ID, write exact PST format."""
    seen = set()
    uniq = []
    for sn, nm in pairs:
        key = (sn, nm)
        if key not in seen:
            seen.add(key)
            uniq.append(key)

    def as_int(sn: str) -> int:
        return int("".join(ch for ch in sn if ch.isdigit()) or 0)

    uniq.sort(key=lambda t: as_int(t[0]))

    with open(path, "w", encoding="utf-8", newline="") as f:
        f.write(PST_HEADER + "\n")
        for sn, name in uniq:
            safe = name.replace('"', '""')
            f.write(f'{sn},"{safe}",\n')

def build_per_course_psts(all_students_csv: Path, out_dir: Path):
    if not all_students_csv.exists():
        raise FileNotFoundError(f"Missing CSV: {all_students_csv}")

    buckets: dict[str, list[tuple[str, str]]] = defaultdict(list)
    df = pd.read_csv(all_students_csv, dtype=str, encoding="utf-8-sig")

    # Validate required columns exist (after our normalization step they will)
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns in {all_students_csv.name}: {missing}")

    for _, row in df.iterrows():
        name = str(row.get("Name") or "").strip()
        sid  = format_student_num(row.get("Id"))
        course = str(row.get("Course") or "").strip()
        if not name or not sid:
            continue
        m = COURSE_NUM_RE.match(course)
        if not m:
            continue
        n = m.group(1)  # e.g., "1" from "1(A)"
        target_name = f"p{n}PowerTeacherPST.csv"
        buckets[target_name].append((sid, name))

    if not buckets:
        print("No matching courses like '1(A)', '2(A)', etc. Nothing to write.")
        return

    for filename, pairs in buckets.items():
        out_path = out_dir / filename
        write_pst_csv(out_path, pairs)
        print(f"Wrote {len(pairs)} rows -> {out_path}")

def main():
    userprofile = Path(os.path.expandvars("%USERPROFILE%")).resolve()
    downloads = userprofile / "Downloads"
    cwd = Path.cwd()

    files = list_candidate_files(downloads)
    if not files:
        print("No matching files found in Downloads for *studentRosterReport*.xlsx")
        sys.exit(1)

    print("Candidate roster files (newest first):")
    print_file_list(files)
    idx = choose_index(len(files))
    chosen = files[idx]
    show_preview(chosen)

    if not confirm("Use this file? Move into current folder and process"):
        print("Aborted.")
        sys.exit(0)

    # Move into current folder as All-Students.xlsx (with normalization + sort), also write All-Students.csv
    dest_xlsx = cwd / "All-Students.xlsx"
    tmp_xlsx = cwd / ("._incoming_" + chosen.name)

    # Move original first (preserve original sheet name), then rewrite with normalized columns
    try:
        if tmp_xlsx.exists():
            tmp_xlsx.unlink()
        shutil.move(str(chosen), str(tmp_xlsx))
        print(f"Moved to: {tmp_xlsx}")
    except Exception as e:
        sys.stderr.write(f"ERROR moving file: {e}\n")
        sys.exit(1)

    # Normalize to Name/Id/Course, sort, then write All-Students.xlsx and All-Students.csv
    try:
        xls = pd.ExcelFile(tmp_xlsx, engine="openpyxl")
        first_sheet = xls.sheet_names[0]
        df_raw = pd.read_excel(xls, sheet_name=first_sheet, dtype=str)
        df_min = map_minimum_columns(df_raw)
        df_sorted = sort_for_output(df_min)

        # Write normalized XLSX
        with pd.ExcelWriter(dest_xlsx, engine="openpyxl", mode="w") as writer:
            df_sorted.to_excel(writer, index=False, sheet_name=first_sheet)
        print(f"Wrote normalized workbook: {dest_xlsx}")

        # Write CSV sibling
        dest_csv = cwd / "All-Students.csv"
        df_sorted.to_csv(dest_csv, index=False, encoding="utf-8-sig")
        print(f"Wrote CSV: {dest_csv}")

    finally:
        # Remove the temp incoming xlsx
        try:
            if tmp_xlsx.exists():
                tmp_xlsx.unlink()
        except Exception:
            pass

    # Build per-course PST CSVs in current folder
    build_per_course_psts(cwd / "All-Students.csv", cwd)
    print("Done.")

if __name__ == "__main__":
    main()
