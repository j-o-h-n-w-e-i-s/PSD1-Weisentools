#!/usr/bin/env python3
# Step-2.py  (stand-alone; no student_mapper dependency)
# Interactive alias capture + no quiz-specific ambiguous files

import os
os.environ["PANDAS_NO_NUMEXPR"] = "1"

import re, sys, glob, unicodedata, csv
from pathlib import Path
import argparse
import difflib
import pandas as pd
from pandas.errors import EmptyDataError, ParserError

# ----------------------------- CLI -----------------------------
p = argparse.ArgumentParser(description="Join Microsoft Forms scores to PowerTeacher CSVs without student_mapper.")
p.add_argument("--roster", default="All-Students.csv", help="Roster CSV with at least Id and Name; Email if available.")
p.add_argument("--aliases", default="aliases.csv", help="Curated overrides: Email,Id,Name (auto-created/updated).")
p.add_argument("--downloads", help="Downloads folder to scan for the Forms XLSX (defaults to USERPROFILE/Downloads).")
p.add_argument("--forms-pattern", default="*Orion*Staff*.xlsx",
               help="Glob to find the Forms export XLSX (default: *Orion*Staff*.xlsx).")
p.add_argument("--threshold", type=float, default=0.88, help="Auto-match threshold (0..1).")
p.add_argument("--noninteractive", action="store_true",
               help="Skip interactive prompts; only use exact/alias/email matches.")
args = p.parse_args()

# ----------------------------- Utils -----------------------------
def strip_accents(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))

def norm_email(e: str) -> str:
    if not isinstance(e, str): return ""
    e = e.strip().lower()
    if "@" in e:
        local, dom = e.split("@", 1)
        if "+" in local:
            local = local.split("+", 1)[0]
        e = f"{local}@{dom}"
    return e

def clean_name(s: str) -> str:
    if not isinstance(s, str): return ""
    s = strip_accents(s).strip()
    s = re.sub(r"\b(Mr|Ms|Mrs|Dr|Miss|Mx)\.?,?\s+", "", s, flags=re.I)
    s = re.sub(r"[^\w\s,.-]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def name_tokens(s: str):
    s = clean_name(s)
    if "," in s:
        parts = [t.strip() for t in s.split(",", 1)]
        last = parts[0]
        first = parts[1].split()[0] if len(parts) > 1 else ""
    else:
        parts = s.split()
        first = parts[0] if parts else ""
        last = parts[-1] if len(parts) > 1 else ""
    return first.lower(), last.lower()

def guess_first_from_email_local(local: str) -> str:
    m = re.match(r"([a-z]+)", local)
    return (m.group(1) if m else "").lower()

def forms_basename(xlsx_path: Path) -> str:
    stem = xlsx_path.stem
    stem = re.sub(r"\s*\(\d+(?:-\d+)?\)\s*", " ", stem)
    return re.sub(r"\s+", " ", stem).strip()

def zfill5(x):
    s = "" if pd.isna(x) else str(x)
    m = re.search(r"(\d+)", s)
    return m.group(1).zfill(5) if m else ""

# ----------------------------- Locate Forms XLSX -----------------------------
downloads = Path(args.downloads) if args.downloads else Path(os.getenv("USERPROFILE", "")) / "Downloads"
candidates = sorted(downloads.glob(args.forms_pattern), key=os.path.getmtime, reverse=True)
if not candidates:
    candidates = sorted(downloads.glob("*.xlsx"), key=os.path.getmtime, reverse=True)

if not candidates:
    print("No Forms XLSX found. Put the file in Downloads or pass --downloads/--forms-pattern.")
    sys.exit(1)

print("Select a Forms XLSX to process:")
for i, f in enumerate(candidates[:8], 1):
    ts = pd.Timestamp.fromtimestamp(os.path.getmtime(f)).strftime("%Y-%m-%d %H:%M:%S")
    print(f"{i}. {f.name}  (modified: {ts})")
ix = input("Enter number [1]: ").strip()
ix = int(ix) if ix.isdigit() else 1
forms_path = candidates[ix-1]
base = forms_basename(forms_path)
print(f"\nProcessing: {forms_path.name}\nBase: {base}")

# ----------------------------- Load data -----------------------------
try:
    forms_df = pd.read_excel(forms_path)
except Exception as e:
    print(f"Error reading Forms XLSX: {e}")
    sys.exit(1)

# Normalize likely columns
forms_cols = {c.lower().strip(): c for c in forms_df.columns}
email_col = next((forms_cols[c] for c in forms_cols if c in ("email", "e-mail", "user email", "respondent email", "account email")), None)
name_col  = next((forms_cols[c] for c in forms_cols if c in ("name", "full name", "student name")), None)
score_col = next((forms_cols[c] for c in forms_cols if c in ("total points","score","points","overall points")), None)

if score_col is None or (email_col is None and name_col is None):
    print("Forms file must contain a Score/Total Points column and at least one of Email or Name columns.")
    sys.exit(1)

# Deduplicate to max score per EMAIL (preferred) else per NAME
if email_col:
    forms_df[email_col] = forms_df[email_col].astype(str).map(norm_email)
group_key = email_col if email_col else name_col
forms_slim = forms_df[[c for c in [email_col, name_col, score_col] if c]].copy()
forms_slim = forms_slim.sort_values([group_key, score_col], ascending=[True, False]).drop_duplicates([group_key], keep="first")

# Roster
try:
    roster = pd.read_csv(args.roster, dtype=str)
except Exception as e:
    print(f"Error reading roster {args.roster}: {e}")
    sys.exit(1)

def pick(colnames, options):
    s = {c.lower(): c for c in colnames}
    for opt in options:
        if opt in s: return s[opt]
    return None

id_col    = pick(roster.columns, ["id","student id","studentid","student num","student number"])
name_rcol = pick(roster.columns, ["name","student name","full name","last, first","last first"])
email_rcol= pick(roster.columns, ["email","student email","school email"])

if id_col is None or name_rcol is None:
    print("Roster must contain Id and Name columns (case-insensitive).")
    sys.exit(1)

roster[id_col]    = roster[id_col].map(zfill5)
roster["__r_name"]= roster[name_rcol].astype(str).map(clean_name)
roster["__r_first"], roster["__r_last"] = zip(*roster["__r_name"].map(name_tokens))
roster["__r_email"] = roster[email_rcol].astype(str).map(norm_email) if email_rcol else ""

# ----------------------------- Aliases (auto-create, upsert) -----------------------------
aliases_path = Path(args.aliases)

def load_aliases():
    if aliases_path.exists():
        try:
            df = pd.read_csv(aliases_path, dtype=str).fillna("")
            if {"Email","Id","Name"}.issubset(df.columns):
                df["Email"] = df["Email"].map(norm_email)
                df["Id"]    = df["Id"].map(zfill5)
                df["Name"]  = df["Name"].map(clean_name)
                return df
        except Exception:
            pass
    # create empty with headers
    aliases_path.parent.mkdir(parents=True, exist_ok=True)
    with open(aliases_path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Email","Id","Name"])
    return pd.DataFrame(columns=["Email","Id","Name"])

aliases = load_aliases()

def upsert_alias(email: str, sid: str, sname: str):
    """Update in-memory DF and flush to disk (dedup by Email)."""
    email = norm_email(email)
    sid = zfill5(sid)
    sname = clean_name(sname)
    # remove existing row(s) for same Email
    global aliases
    if not aliases.empty:
        aliases = aliases[aliases["Email"] != email]
    aliases = pd.concat([aliases, pd.DataFrame([{"Email": email, "Id": sid, "Name": sname}])], ignore_index=True)
    # write deduped
    aliases.sort_values(["Email"], inplace=True, kind="stable")
    aliases.to_csv(aliases_path, index=False)

# Build quick lookups
email_to_roster = {row["__r_email"]: row for _, row in roster.iterrows() if row["__r_email"]}
id_to_roster = {row[id_col]: row for _, row in roster.iterrows()}

alias_map = {row["Email"]: (row["Id"], row["Name"]) for _, row in aliases.iterrows()}

# ----------------------------- Matching helpers -----------------------------

def name_tokens_all(s: str):
    """Order-insensitive tokens for robust comparison."""
    s = clean_name(s).lower().replace(",", " ")
    return [t for t in re.findall(r"[a-z0-9']+", s)]

def token_set_ratio(a: str, b: str) -> float:
    """Order-insensitive Jaccard token similarity."""
    ta, tb = set(name_tokens_all(a)), set(name_tokens_all(b))
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / len(ta | tb)

def last_two_words(s: str) -> str:
    """For names without a comma, guess a two-word surname if present."""
    parts = clean_name(s).split()
    return " ".join(parts[-2:]).lower() if len(parts) >= 3 else (parts[-1].lower() if parts else "")

def best_name_match(target_name: str):
    """Return (row, score) from roster or (None, 0).
       Uses (a) exact first+last, (b) multi-word last support, and
       (c) token-set similarity as an order-insensitive fallback.
    """
    t_first, t_last = name_tokens(target_name)
    t_last2 = last_two_words(target_name)  # handles 'Cabrera Esparza'
    t_full = clean_name(target_name).lower()

    if not t_first and not t_last:
        return (None, 0.0)

    # Build a candidate block that tolerates multi-word last names.
    block = roster.copy()
    if t_last:
        mask_exact_last = (block["__r_last"] == t_last)
        mask_suffix_last = block["__r_last"].str.endswith(" " + t_last, na=False)
        mask_last2 = (block["__r_last"] == t_last2) if t_last2 else False
        mask_contains_last = block["__r_last"].str.contains(rf"\b{re.escape(t_last)}\b", case=False, regex=True, na=False)
        mask = mask_exact_last | mask_suffix_last | mask_last2 | mask_contains_last
        cand = block[mask]
        if not cand.empty:
            block = cand  # tighten search space, but keep a non-empty block

    # (1) High-confidence: exact first + tolerant last
    exact = block[(block["__r_first"] == t_first) &
                  ((block["__r_last"] == t_last) |
                   (block["__r_last"] == t_last2) |
                   (block["__r_last"].str.endswith(" " + t_last, na=False)) |
                   (block["__r_last"].str.contains(rf"\b{re.escape(t_last)}\b", case=False, regex=True, na=False)))]
    if len(exact) == 1:
        return (exact.iloc[0], 1.0)

    # (2) Score candidates using both sequence ratio and token-set ratio
    best_row = None
    best_score = 0.0
    for _, r in block.iterrows():
        seq = difflib.SequenceMatcher(None, t_full, r["__r_name"].lower()).ratio()
        tok = token_set_ratio(t_full, r["__r_name"].lower())
        s = max(seq, tok)  # be generous when tokens are identical but order differs
        if s > best_score:
            best_score, best_row = s, r

    return (best_row, best_score or 0.0)

def email_to_name_guess(e: str) -> str:
    local = e.split("@")[0]
    return guess_first_from_email_local(local)

def prompt_teacher_pick(form_email, form_name, points, candidates):
    """
    Ask teacher to confirm mapping.
    candidates: list of tuples (rid, rname, remail, score) sorted best->worst
    Returns (rid, rname) or (None, None) if skip.
    """
    print("\n? Need your help to match a student:")
    print(f"   Forms: {form_name or '<no name>'}  |  {form_email or '<no email>'}  |  points={points}")
    for i,(rid, rname, remail, sc) in enumerate(candidates, 1):
        tag = f"{sc:.2f}" if sc is not None else "-"
        print(f"   {i}) {rname}  [ID {rid}]  (email: {remail or '-'}  score:{tag})")
    print("   m) enter ID manually")
    print("   s) skip this one (leave unmatched)")
    while True:
        choice = input("Select 1..{} / m / s: ".format(len(candidates))).strip().lower()
        if choice == "s" or choice == "":
            return (None, None)
        if choice == "m":
            mid = input("Enter 5-digit Student ID: ").strip()
            mid = zfill5(mid)
            if mid in id_to_roster:
                return (mid, id_to_roster[mid]["__r_name"])
            print("  ! ID not found in roster. Try again.")
            continue
        if choice.isdigit():
            n = int(choice)
            if 1 <= n <= len(candidates):
                rid, rname, _, _ = candidates[n-1]
                return (rid, rname)
        print("  ! Invalid choice, try again.")

# ----------------------------- Build matches (with interactive capture) -----------------------------
records = []
unresolved_count = 0
prompted_emails = set()  # avoid prompting twice for same email in one run

for _, row in forms_slim.iterrows():
    eml = norm_email(row[email_col]) if email_col else ""
    fname = clean_name(row[name_col]) if name_col else ""
    score = row[score_col]

    # 0) alias override
    if eml and eml in alias_map:
        sid, sname = alias_map[eml]
        records.append({"Student Num": sid, "Name": sname, "Email": eml, "Total points": score, "match":"alias"})
        continue

    # 1) direct email join
    if eml and eml in email_to_roster:
        r = email_to_roster[eml]
        sid, sname = r[id_col], r["__r_name"]
        records.append({"Student Num": sid, "Name": sname, "Email": eml, "Total points": score, "match":"email"})
        continue

    # 2) high-confidence name join
    picked = False
    candidates = []
    if fname:
        r, s = best_name_match(fname)
        if r is not None and s >= args.threshold:
            sid, sname = r[id_col], r["__r_name"]
            records.append({"Student Num": sid, "Name": sname, "Email": eml, "Total points": score, "match":f"name:{s:.2f}"})
            picked = True
        elif r is not None and s > 0:
            candidates.append((r[id_col], r["__r_name"], r["__r_email"], s))

    if picked:
        continue

    # 3) derive first name from email when no/bad name
    if eml and not fname:
        guess_first = email_to_name_guess(eml)
        if guess_first:
            block = roster[roster["__r_first"] == guess_first]
            for _, r in block.iterrows():
                candidates.append((r[id_col], r["__r_name"], r["__r_email"], None))

    # 4) ask teacher if allowed
    if not args.noninteractive and eml and (eml not in prompted_emails):
        # sort candidates by score desc (None -> bottom)
        candidates = sorted(candidates, key=lambda t: (t[3] is None, -(t[3] or 0)))
        candidates = candidates[:5]  # top 5
        if candidates:
            rid, rname = prompt_teacher_pick(eml, fname, score, candidates)
            prompted_emails.add(eml)
            if rid and rname:
                # persist alias immediately and use it
                upsert_alias(eml, rid, rname)
                alias_map[eml] = (rid, rname)
                records.append({"Student Num": rid, "Name": rname, "Email": eml, "Total points": score, "match":"teacher"})
                continue
        else:
            # no candidates, still allow manual ID entry
            print(f"\n? No good candidates for: {fname or '<no name>'} | {eml or '<no email>'} | points={score}")
            if input("   Enter 'm' to type an ID, anything else to skip: ").strip().lower() == "m":
                rid = input("   Student ID (5 digits): ").strip()
                rid = zfill5(rid)
                if rid in id_to_roster:
                    rname = id_to_roster[rid]["__r_name"]
                    upsert_alias(eml, rid, rname)
                    alias_map[eml] = (rid, rname)
                    records.append({"Student Num": rid, "Name": rname, "Email": eml, "Total points": score, "match":"teacher"})
                    continue
                else:
                    print("  ! ID not found; skipping.")
            prompted_emails.add(eml)

    # 5) unresolved (for this run only; no files written)
    unresolved_count += 1

# Build mapping DF (unique max per student)
map_df = pd.DataFrame(records)
if map_df.empty:
    print("No deterministic/confirmed matches found.")
else:
    map_df["Student Num"] = map_df["Student Num"].map(zfill5)
    map_df["Total points"] = pd.to_numeric(map_df["Total points"], errors="coerce")
    map_df = map_df.sort_values(["Student Num","Total points"], ascending=[True, False]).drop_duplicates(["Student Num"], keep="first")

print(f"\nMatched (including teacher-confirmed): {len(map_df) if not map_df.empty else 0} | Unresolved (skipped): {unresolved_count}")

# ----------------------------- Weight & missing policy -----------------------------
try:
    weight_input = input("\nWeight? (multiply each score by) [1]: ").strip()
    weight = float(weight_input) if weight_input else 1.0
except ValueError:
    weight = 1.0
fill_choice = input('Missing scores? Enter "0" for zero, "blank" for blank [0]: ').strip().lower()
fill_missing_with_zero = (fill_choice != "blank")

if map_df.empty:
    print("No scores to merge into PowerTeacher files.")
    sys.exit(0)

map_df["Score"] = (map_df["Total points"] * weight).round(1)
map_df = map_df[["Student Num","Score"]].copy()

# ----------------------------- Update PowerTeacher CSVs -----------------------------
pt_files = list(Path(".").glob("*PowerTeacherPST.csv"))
if not pt_files:
    print("No *PowerTeacherPST.csv files found in current folder.")
    sys.exit(0)

for pt in pt_files:
    try:
        pt_df = pd.read_csv(pt, dtype=str)
        if "Student Num" not in pt_df.columns:
            print(f"Skipping {pt.name}: missing 'Student Num' column.")
            continue
        pt_df["Student Num"] = pt_df["Student Num"].map(zfill5)
        if "Score" not in pt_df.columns:
            pt_df["Score"] = None

        merged = pt_df.merge(map_df, on="Student Num", how="left", suffixes=("", "_new"))
        merged["Score"] = merged["Score_new"].combine_first(merged["Score"])
        merged.drop(columns=["Score_new"], inplace=True)

        if fill_missing_with_zero:
            merged["Score"] = pd.to_numeric(merged["Score"], errors="coerce").fillna(0.0)
        merged["Score"] = pd.to_numeric(merged["Score"], errors="coerce").round(1)

        out = f"{base}_{pt.stem}_QuizScores.csv"
        merged.to_csv(out, index=False, float_format="%.1f")
        print(f"✅ Wrote {out}")
    except (FileNotFoundError, EmptyDataError, ParserError) as e:
        print(f"Error processing {pt.name}: {e}")

print("\nDone.")
