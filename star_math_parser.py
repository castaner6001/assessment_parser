"""
star_math_parser.py
===================
Ported directly from STAR_Math_Current_GE_IML_Parser_FIXED_GE.ipynb.

Key facts from the notebook:
  - IML = average of the grade/level value on every skill line for that student.
  - GE comes from the summary PDF. In STAR Math, the FIRST decimal after the
    test date is GP (grade placement); GE is the SECOND decimal.
  - Name matching between reports uses normalize_name() for fuzzy comparison.

Public API:
    run_star_math(individual_pdf: str, summary_pdf: str, output_path: str) -> None
"""

import re
import os
import logging
import pdfplumber
import pandas as pd
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

logging.getLogger("pdfminer").setLevel(logging.ERROR)

# ── Constants ────────────────────────────────────────────────────────────────

MONTH_RE  = r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)"
DATE_RE   = re.compile(rf"({MONTH_RE}\s+\d{{2}},\s+\d{{4}}\s+\d{{1,2}}:\d{{2}}\s+[AP]M)")
FOCUS_CHR = "\ue28d"

SUMMARY_DATE_RE = re.compile(r"^\d{1,2}/\d{1,2}/\d{2,4}$")
SKIP_LINES = {
    "Student", "Median", "Summary", "Percentile", "GE", "Students",
    "Tested", "Not Tested", "Below 25th", "25th to 49th", "50th to 74th",
    "75th & Above", "PR Distribution Summary", "GE Distribution Summary",
}

FINAL_COLS = [
    "Student", "Test Date", "SS", "GE", "IML", "NRS Level",
    "SkillCount", "Grade", "Skill", "Focus", "Page"
]


def _nrs_level(val) -> int | str:
    """
    Convert an IML (or IRL) value to NRS Functioning Level (1–6).
    Returns "" if val is blank or unparseable.
    """
    if val == "" or val is None:
        return ""
    try:
        v = float(str(val).rstrip("+"))   # strip trailing '+' (above-grade indicator)
    except (ValueError, TypeError):
        return ""
    if v <= 1.9: return 1
    if v <= 3.9: return 2
    if v <= 5.9: return 3
    if v <= 7.9: return 4
    if v <= 8.9: return 5
    return 6


# ── Public entry point ───────────────────────────────────────────────────────

def run_star_math(individual_pdf: str, summary_pdf: str, output_path: str, opts: dict = None) -> None:
    """Main function called by the launcher GUI."""
    o = {"ss": True, "ge": True, "iml": True, "nrs_level": True, "skills": True, "focus": True}
    if opts: o.update(opts)
    math_df  = _parse_math_individual_pdf(individual_pdf)
    ge_df    = _parse_math_summary_pdf(summary_pdf)
    final_df = _merge_ge(math_df, ge_df)
    # Apply column opts
    if not o["skills"]:
        final_df = final_df[final_df["Skill"].fillna("") == ""].copy()
    drop = []
    if not o["ss"]:        drop.append("SS")
    if not o["ge"]:        drop.append("GE")
    if not o["iml"]:       drop.append("IML")
    if not o["nrs_level"]: drop.append("NRS Level")
    if not o["focus"]:     drop.append("Focus")
    if not o["skills"]:    drop += ["Grade", "SkillCount", "Page"]
    final_df = final_df.drop(columns=[c for c in drop if c in final_df.columns])
    _write_excel(final_df, output_path)


# ── Individual PDF parser ────────────────────────────────────────────────────

def _parse_math_individual_pdf(pdf_path: str) -> pd.DataFrame:
    student_order = []
    student_info  = {}
    student_skills = {}
    last_key = None
    issues   = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            lines = _clean_lines(page.extract_text() or "")
            if not lines:
                continue
            if any("No results. Adjust selections above" in ln for ln in lines[:30]):
                continue

            if _is_header_page(lines):
                name      = _extract_name(lines)
                test_date = _find_test_date(lines)
                ss        = _find_ss(lines)

                if not name:
                    name = f"UNKNOWN_PAGE_{page_num}"
                    issues.append({"Page": page_num, "Problem": "name not parsed"})
                if not test_date:
                    issues.append({"Page": page_num, "Problem": "date not found", "Name": name})
                if ss is None:
                    ss = -1
                    issues.append({"Page": page_num, "Problem": "SS not found", "Name": name})

                key      = (name, test_date, ss)
                last_key = key
                if key not in student_info:
                    student_order.append(key)
                    student_info[key]   = {"Student": name, "Test Date": test_date,
                                           "SS": ss, "Page": page_num}
                    student_skills[key] = []
            else:
                if last_key is None:
                    continue

            for ln in lines:
                sm = _skill_line_match(ln)
                if sm:
                    grade, skill, focus = sm
                    student_skills[last_key].append(
                        {"Grade": grade, "Skill": skill, "Focus": focus, "Page": page_num}
                    )

    if not student_order:
        raise ValueError(
            f"No student data found in individual PDF:\n{pdf_path}\n\n"
            "Verify this is a STAR Math Individual Student Report."
        )

    if issues:
        print(f"  Warning — {len(issues)} parse issue(s):")
        for issue in issues:
            print(f"    {issue}")

    rows = []
    for key in student_order:
        info   = student_info[key]
        skills = student_skills.get(key, [])
        # IML = average of skill grade values for this student
        iml = round(sum(s["Grade"] for s in skills) / len(skills), 2) if skills else ""
        base = {"Student": info["Student"], "Test Date": info["Test Date"],
                "SS": info["SS"], "IML": iml, "NRS Level": _nrs_level(iml),
                "SkillCount": len(skills), "Page": info["Page"]}
        if not skills:
            rows.append({**base, "Grade": "", "Skill": "", "Focus": ""})
        else:
            for s in skills:
                rows.append({**base, "Grade": s["Grade"],
                              "Skill": s["Skill"], "Focus": s["Focus"],
                              "Page": s["Page"]})

    df = pd.DataFrame(rows, columns=[
        "Student", "Test Date", "SS", "IML", "NRS Level",
        "SkillCount", "Grade", "Skill", "Focus", "Page"
    ])
    df["_date"]     = df["Test Date"].apply(_parse_individual_date)
    df["_name_key"] = df["Student"].apply(_normalize_name)
    return df


# ── Summary PDF parser (GE lookup) ───────────────────────────────────────────

def _parse_math_summary_pdf(pdf_path: str) -> pd.DataFrame:
    """
    IMPORTANT: In STAR Math summary reports the first decimal after the test
    date is GP (grade placement). GE is the SECOND decimal value. This was
    the bug fixed in the FIXED_GE notebook version.
    """
    records      = []
    skipped      = 0

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue
            for line in text.split("\n"):
                tokens = line.strip().split()
                if len(tokens) < 5:
                    continue
                date_idx = next(
                    (i for i, t in enumerate(tokens) if SUMMARY_DATE_RE.match(t)), None
                )
                if date_idx is None or date_idx == 0:
                    continue
                student_name = " ".join(tokens[:date_idx]).strip()
                if not student_name or student_name in SKIP_LINES:
                    continue

                remaining = tokens[date_idx + 1:]
                # Collect all decimal-looking values (allow >12.9)
                decimal_values = [
                    t for t in remaining if re.fullmatch(r">?\d+\.\d+", t)
                ]
                if len(decimal_values) < 2:
                    skipped += 1
                    continue

                # decimal_values[0] = GP  (ignored)
                # decimal_values[1] = GE  (what we want)
                records.append({
                    "Student":     re.sub(r"\s+", " ", student_name),
                    "_name_key":   _normalize_name(student_name),
                    "_date":       _parse_summary_date(tokens[date_idx]),
                    "GE":          decimal_values[1],
                })

    if not records:
        raise ValueError(
            f"No GE data found in summary PDF:\n{pdf_path}\n\n"
            "Verify this is a STAR Math Summary Report."
        )

    df = pd.DataFrame(records)
    df = df.drop_duplicates(subset=["_name_key", "_date"], keep="first")
    if skipped:
        print(f"  Note: skipped {skipped} line(s) without two decimal values")
    return df


# ── Merge ────────────────────────────────────────────────────────────────────

def _merge_ge(math_df: pd.DataFrame, ge_df: pd.DataFrame) -> pd.DataFrame:
    if ge_df.empty:
        final = math_df.copy()
        final["GE"] = ""
        print("  Warning: no GE records found in summary PDF.")
    else:
        final = math_df.merge(
            ge_df[["_name_key", "_date", "GE"]],
            on=["_name_key", "_date"], how="left"
        )
        matched   = final["GE"].notna().sum()
        unmatched = sorted(final.loc[final["GE"].isna(), "Student"].dropna().unique())
        print(f"  GE filled: {matched}/{len(final)} rows")
        if unmatched:
            print(f"  Warning — no GE match for: {unmatched}")

    for col in ["_date", "_name_key"]:
        if col in final.columns:
            final.drop(columns=[col], inplace=True)

    for col in FINAL_COLS:
        if col not in final.columns:
            final[col] = ""
    return final[FINAL_COLS]


# ── Excel output ─────────────────────────────────────────────────────────────

def _write_excel(df: pd.DataFrame, output_path: str) -> None:
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Current", index=False)

    wb = load_workbook(output_path)
    _style_sheet(wb["Current"], header_color="7C3AED", band_color="F5F3FF")
    wb.save(output_path)


def _style_sheet(ws, header_color: str, band_color: str):
    hdr_fill = PatternFill("solid", fgColor=header_color)
    hdr_font = Font(bold=True, color="FFFFFF", size=10, name="Arial")
    band     = PatternFill("solid", fgColor=band_color)
    for cell in ws[1]:
        cell.fill      = hdr_fill
        cell.font      = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"
    for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if i % 2 == 0:
                cell.fill = band
    for col in ws.columns:
        w = max((len(str(c.value or "")) for c in col), default=0)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(w + 4, 60)


# ── Line-level helpers (ported verbatim from notebook) ───────────────────────

def _normalize_name(name: str) -> str:
    return re.sub(r"\s+", " ", str(name).strip()).lower()


def _clean_lines(text: str) -> list:
    return [ln.strip() for ln in text.replace("\r", "\n").split("\n") if ln.strip()]


def _is_header_page(lines: list) -> bool:
    top    = " ".join(lines[:10])
    joined = " ".join(lines[:25])
    return (
        "Student" in top and "Test Date" in top
        and (
            "Scaled Score" in top
            or re.search(r"\bSS\b", top)
            or "Star Matemáticas Enterprise Tests Results" in joined
            or "Star Math Enterprise Tests Results" in joined
        )
    )


def _extract_name(lines: list) -> str:
    start = 0
    for idx, ln in enumerate(lines[:8]):
        if "Student" in ln and "Test Date" in ln:
            start = idx + 1
            break
    rel = [ln for ln in lines[start:start + 3] if ln.strip()]
    if not rel:
        return ""
    first = rel[0]
    if re.fullmatch(r"[A-Z]", first):
        name_line = rel[1] if len(rel) > 1 else ""
        m = DATE_RE.search(name_line)
        if m:
            name_part = name_line[:m.start()].strip()
            if "," in name_part:
                return re.sub(r"\s+", " ", name_part)
        return ""
    body = re.sub(r"^[A-Z]\s+", "", first).strip()
    m = DATE_RE.search(body)
    if m:
        partial   = body[:m.start()].strip()
        next_line = rel[1].strip() if len(rel) > 1 else ""
        if partial.endswith(",") and next_line:
            return re.sub(r"\s+", " ", f"{partial} {next_line}")
        if "," in partial:
            return re.sub(r"\s+", " ", partial)
    return ""


def _find_test_date(lines: list) -> str:
    m = DATE_RE.search(" ".join(lines[:15]))
    return m.group(1) if m else ""


def _find_ss(lines: list):
    joined = "\n".join(lines)
    m = re.search(r"(\d{3,4})\s*\n?\s*\(Scaled Score\)", joined)
    if m:
        return int(m.group(1))
    for i, ln in enumerate(lines):
        if ln.strip() == "SS":
            for j in range(i + 1, min(i + 5, len(lines))):
                cand = lines[j].strip()
                if re.fullmatch(r"\d{3,4}", cand):
                    return int(cand)
    m = re.search(r"\(Scaled Score\)\s*(\d{3,4})", joined)
    if m:
        return int(m.group(1))
    return None


def _skill_line_match(ln: str):
    clean = ln.replace(FOCUS_CHR, "").strip()
    m = re.match(r"^(\d{1,2})\s+(.+)$", clean)
    if not m:
        return None
    grade = int(m.group(1))
    skill = m.group(2).strip()
    if len(skill) < 3:
        return None
    if any(bad in skill for bad in [
        "Teacher", "Class/Group", "Test Date", "Scaled Score",
        "District Benchmark", "Star Matemáticas Enterprise",
        "Star Math Enterprise", "Focus skills identify",
        "Students", "Percentile", "Summary",
    ]):
        return None
    focus = "Y" if FOCUS_CHR in ln else "N"
    return grade, skill, focus


def _parse_individual_date(date_str: str):
    try:
        return datetime.strptime(str(date_str).strip(), "%b %d, %Y %I:%M %p").date()
    except Exception:
        return None


def _parse_summary_date(date_str: str):
    try:
        parts = str(date_str).strip().split("/")
        month, day, year = int(parts[0]), int(parts[1]), int(parts[2])
        if year < 100:
            year += 2000
        return datetime(year, month, day).date()
    except Exception:
        return None


# ── Debug helper ─────────────────────────────────────────────────────────────

def _debug_dump_pdf(pdf_path: str) -> None:
    """
    Print raw text from every page.

    Usage:
        python -c "from star_math_parser import _debug_dump_pdf; _debug_dump_pdf('file.pdf')"
    """
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages, 1):
            print(f"\n{'='*60}\nPAGE {i}\n{'='*60}")
            print(page.extract_text() or "(no text)")


if __name__ == "__main__":
    import sys
    if len(sys.argv) == 4:
        run_star_math(sys.argv[1], sys.argv[2], sys.argv[3])
    else:
        print("Usage: python star_math_parser.py <individual.pdf> <summary.pdf> <output.xlsx>")
