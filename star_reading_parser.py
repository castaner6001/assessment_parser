"""
star_reading_parser.py
======================
Ported directly from STAR_Current_Only_Parser.ipynb.

Parses a STAR Reading individual student PDF + summary (Lectura) PDF,
merges GE values by student + test date, and writes one Excel workbook.

Public API:
    run_star_reading(individual_pdf: str, summary_pdf: str, output_path: str) -> None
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

# Bilingual domain / cluster sets (English + Spanish)
DOMAIN_SET = {
    "Literatura", "Texto informativo", "Lenguaje", "Destrezas fundamentales",
    "Literature", "Informational Text", "Language", "Foundational Skills",
}
CLUSTER_SET = {
    "Adquisición y uso del vocabulario", "Estilo y estructuras", "Fluidez",
    "Fonética y reconocimiento de palabras", "Ideas clave y detalles",
    "Integración del conocimiento y las ideas", "Material impreso",
    "Rango de lectura y nivel de complejidad del texto",
    "Vocabulary Acquisition and Use", "Craft and Structure", "Fluency",
    "Phonics and Word Recognition", "Key Ideas and Details",
    "Integration of Knowledge and Ideas", "Print Concepts",
    "Range of Reading and Level of Text Complexity",
}

SUMMARY_DATE_RE = re.compile(r'^\d{1,2}/\d{1,2}/\d{2,4}$')
SKIP_LINES = {
    "Student", "Median", "PR Distribution Summary", "GE Distribution Summary",
    "IRL Distribution Summary", "Summary", "Percentile", "GE", "IRL", "Students",
    "Tested", "Not Tested", "Below 25th", "25th to 49th", "50th to 74th", "75th & Above",
}

OUTPUT_COLS = ["Student", "Test Date", "SS", "IRL", "NRS Level", "GE",
               "SkillCount", "Grade", "Skill", "Focus", "Page"]


def _nrs_level(val) -> int | str:
    """
    Convert an IRL (or IML) value to NRS Functioning Level (1–6).
    Returns "" if val is blank or unparseable.
    Strips trailing '+' (above-grade indicator) before comparing.
    """
    if val == "" or val is None:
        return ""
    try:
        v = float(str(val).rstrip("+"))
    except (ValueError, TypeError):
        return ""
    if v <= 1.9: return 1
    if v <= 3.9: return 2
    if v <= 5.9: return 3
    if v <= 7.9: return 4
    if v <= 8.9: return 5
    return 6


# ── Public entry point ───────────────────────────────────────────────────────

def run_star_reading(individual_pdf: str, summary_pdf: str, output_path: str, opts: dict = None) -> None:
    """Main function called by the launcher GUI."""
    o = {"ss": True, "irl": True, "nrs_level": True, "ge": True, "skills": True, "focus": True}
    if opts: o.update(opts)
    reading_df = _parse_reading_pdf(individual_pdf)
    ge_df      = _parse_summary_pdf(summary_pdf)
    final_df   = _merge_ge(reading_df, ge_df)
    # Apply column opts
    if not o["skills"]:
        final_df = final_df[final_df["Skill"].fillna("") == ""].copy()
    drop = []
    if not o["ss"]:        drop.append("SS")
    if not o["irl"]:       drop.append("IRL")
    if not o["nrs_level"]: drop.append("NRS Level")
    if not o["ge"]:        drop.append("GE")
    if not o["focus"]:     drop.append("Focus")
    if not o["skills"]:    drop += ["Grade", "SkillCount", "Page"]
    final_df = final_df.drop(columns=[c for c in drop if c in final_df.columns])
    _write_excel(final_df, output_path)


# ── Individual PDF parser ────────────────────────────────────────────────────

def _parse_reading_pdf(pdf_path: str) -> pd.DataFrame:
    student_order, student_info, student_skills = [], {}, {}
    last_key = None
    current_domain = current_cluster = ""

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
                ss, irl   = _find_ss_irl(lines)

                if not name:
                    name = f"UNKNOWN_PAGE_{page_num}"
                if ss is None:
                    ss = -1

                key      = (name, test_date, ss)
                last_key = key
                if key not in student_info:
                    student_order.append(key)
                    student_info[key]   = {"Student": name, "Test Date": test_date,
                                           "SS": ss, "IRL": irl, "Page": page_num}
                    student_skills[key] = []
                current_domain = current_cluster = ""
            else:
                if last_key is None:
                    continue

            for ln in lines:
                d = _is_domain(ln)
                if d:
                    current_domain  = d
                    current_cluster = ""
                    continue
                c = _is_cluster(ln)
                if c:
                    current_cluster = c
                    continue
                sm = _skill_line_match(ln)
                if sm:
                    grade, skill, focus = sm
                    student_skills[last_key].append({
                        "Grade": grade, "Skill": skill, "Focus": focus,
                        "Domain": current_domain, "Cluster": current_cluster,
                        "Page": page_num,
                    })

    if not student_order:
        raise ValueError(
            f"No student data found in individual PDF:\n{pdf_path}\n\n"
            "Verify this is a STAR Reading Individual Student Report."
        )

    rows = []
    for key in student_order:
        info   = student_info[key]
        skills = student_skills.get(key, [])
        base   = {"Student": info["Student"], "Test Date": info["Test Date"],
                  "SS": info["SS"], "IRL": info["IRL"],
                  "NRS Level": _nrs_level(info["IRL"]),
                  "SkillCount": len(skills), "Page": info["Page"]}
        if not skills:
            rows.append({**base, "Grade": "", "Skill": "", "Focus": ""})
        else:
            for s in skills:
                rows.append({**base, "Grade": s["Grade"],
                              "Skill": s["Skill"], "Focus": s["Focus"],
                              "Page": s["Page"]})

    df = pd.DataFrame(rows, columns=[
        "Student", "Test Date", "SS", "IRL", "NRS Level", "SkillCount", "Grade", "Skill", "Focus", "Page"
    ])
    df["_date"] = df["Test Date"].apply(_parse_reading_date)
    return df


# ── Summary PDF parser (GE lookup) ───────────────────────────────────────────

def _parse_summary_pdf(pdf_path: str) -> pd.DataFrame:
    records = []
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
                if not date_idx:
                    continue
                student_name = " ".join(tokens[:date_idx])
                if student_name in SKIP_LINES:
                    continue
                test_date_str = tokens[date_idx]
                remaining = tokens[date_idx + 1:]

                # Skip leading 'm' / 's' tokens
                i = 0
                while i < len(remaining) and re.search(r"[ms]", remaining[i]):
                    i += 1

                # GE is the second decimal-looking value in the row
                decimal_count, ge_val = 0, None
                while i < len(remaining):
                    if re.match(r"^>?\d+\.\d+$", remaining[i]):
                        decimal_count += 1
                        if decimal_count == 2:
                            ge_val = remaining[i]
                            break
                    i += 1

                if ge_val:
                    records.append({
                        "Student": student_name,
                        "_date":   _parse_summary_date(test_date_str),
                        "GE":      ge_val,
                    })

    if not records:
        raise ValueError(
            f"No GE data found in summary PDF:\n{pdf_path}\n\n"
            "Verify this is a STAR Reading Summary / Star Lectura Report."
        )

    return pd.DataFrame(records).drop_duplicates(subset=["Student", "_date"])


# ── Merge ────────────────────────────────────────────────────────────────────

def _merge_ge(reading_df: pd.DataFrame, ge_df: pd.DataFrame) -> pd.DataFrame:
    merged = reading_df.merge(
        ge_df[["Student", "_date", "GE"]], on=["Student", "_date"], how="left"
    )
    unmatched = merged.loc[merged["GE"].isna(), "Student"].unique()
    if len(unmatched):
        print(f"  Warning — no GE match for: {list(unmatched)}")

    merged.drop(columns=["_date"], inplace=True, errors="ignore")
    for col in OUTPUT_COLS:
        if col not in merged.columns:
            merged[col] = ""
    return merged[OUTPUT_COLS]


# ── Excel output ─────────────────────────────────────────────────────────────

def _write_excel(df: pd.DataFrame, output_path: str) -> None:
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Current", index=False)

    wb = load_workbook(output_path)
    _style_sheet(wb["Current"], header_color="2563EB", band_color="EFF6FF")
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

def _clean_lines(text: str) -> list:
    return [ln.strip() for ln in text.replace("\r", "\n").split("\n") if ln.strip()]


def _is_header_page(lines: list) -> bool:
    top = " ".join(lines[:10])
    joined = " ".join(lines[:25])
    return (
        "Student" in top and "Test Date" in top
        and ("SS IRL" in joined
             or "Scaled Score" in joined
             or "Star Lectura Enterprise" in joined)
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
                return name_part
        return ""
    body = re.sub(r"^[A-Z]\s+", "", first).strip()
    m = DATE_RE.search(body)
    if m:
        partial   = body[:m.start()].strip()
        next_line = rel[1].strip() if len(rel) > 1 else ""
        if partial.endswith(",") and next_line:
            return f"{partial} {next_line}"
        if "," in partial:
            return partial
    return ""


def _find_test_date(lines: list) -> str:
    m = DATE_RE.search(" ".join(lines[:15]))
    return m.group(1) if m else ""


def _find_ss_irl(lines: list):
    for i, ln in enumerate(lines):
        if "SS IRL" in ln and "Lexile" in ln:
            if i + 1 < len(lines):
                vals = lines[i + 1].strip().split()
                if len(vals) >= 2:
                    ss  = int(vals[0]) if re.fullmatch(r"\d{2,4}", vals[0]) else None
                    irl = vals[1] if re.fullmatch(r"\d+(?:\.\d+)?\+?", vals[1]) else ""
                    return ss, irl
    joined = "\n".join(lines)
    m_ss  = re.search(r"(\d{3,4})\s*\n?\s*\(Scaled Score\)", joined)
    m_irl = re.search(r"\(Instructional Reading Level\)\s*([0-9]+(?:\.[0-9]+)?\+?)", joined)
    return (int(m_ss.group(1)) if m_ss else None), (m_irl.group(1) if m_irl else "")


def _is_domain(ln: str) -> str:
    clean = re.sub(r"\s+Destreza esencial$", "", ln.replace(FOCUS_CHR, "").strip(),
                   flags=re.IGNORECASE)
    clean = re.sub(r"\s+Essential Skill$", "", clean, flags=re.IGNORECASE).strip()
    for d in DOMAIN_SET:
        if clean == d or clean.startswith(d):
            return d
    return ""


def _is_cluster(ln: str) -> str:
    clean = ln.replace(FOCUS_CHR, "").strip()
    return clean if clean in CLUSTER_SET else ""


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
        "District Benchmark", "Star Lectura", "Star Lectura Enterprise",
        "destrezas esenciales", "Focus skills identify",
    ]):
        return None
    focus = "Y" if FOCUS_CHR in ln else "N"
    return grade, skill, focus


def _parse_reading_date(date_str: str):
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
        python -c "from star_reading_parser import _debug_dump_pdf; _debug_dump_pdf('file.pdf')"
    """
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages, 1):
            print(f"\n{'='*60}\nPAGE {i}\n{'='*60}")
            print(page.extract_text() or "(no text)")


if __name__ == "__main__":
    import sys
    if len(sys.argv) == 4:
        run_star_reading(sys.argv[1], sys.argv[2], sys.argv[3])
    else:
        print("Usage: python star_reading_parser.py <individual.pdf> <summary.pdf> <output.xlsx>")
