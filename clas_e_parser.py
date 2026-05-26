"""
clas_e_parser.py
================
Parses TABE CLAS-E individual student PDF reports.

CLAS-E is an ESL assessment (Reading, Listening, Writing, Speaking).
Its PDF structure matches TABE in layout but differs in:
  - Content areas: Reading | Listening | Writing | Speaking (not Math/Language)
  - Test result columns: Skill Area | Date | Level/Form | Pts Possible |
                         Number Correct | Scale Score | SEM | NRS Level
    (no Items Attempted, no MSG, no Next Level)
  - Level/Form uses slash notation: "2/D", "3/C" (not alphanumeric only)
  - Domain score format: "Domain Name  7/9  <glyph>  78"
    (fraction score + checkmark glyph pdfplumber renders as "3" + pct correct)
  - NRS Level can have a trailing "*" meaning highest level for that CLAS-E form
  - One PDF may contain multiple test sessions for the same student
    (e.g., CLAS-E D on one date + CLAS-E C on another), each starting with
    "Individual Profile: ..."

Public API:
    run_clas_e(input_folder: str, output_path: str) -> None
"""

import re
import os
import pdfplumber
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ── Constants ────────────────────────────────────────────────────────────────

# x-coordinate separating Demonstrated Skills (left) from Areas for Next Focus (right).
# Same DRC report template as TABE, so the same split applies.
SPLIT_X = 310

TYPO_MAP = {
    "Mathematcs":        "Mathematics",
    "Foundatonal":       "Foundational",
    "Craf ":             "Craft ",
    "Acquisiton":        "Acquisition",
    "Integraton":        "Integration",
    "Operatons":         "Operations",
    "Partal Profciency": "Partial Proficiency",
    "Non-Profciency":    "Non-Proficiency",
    "Profciency":        "Proficiency",
    "Atempted":          "Attempted",
}

# CLAS-E skill areas and domains
CLAS_E_CONTENT_AREAS = {"Reading", "Listening", "Writing", "Speaking"}

READING_DOMAINS  = {"Read Words", "Reading Comprehension"}
LISTENING_DOMAINS = {"Listen for Information", "Interpersonal Skills", "Interpret Meaning"}
WRITING_DOMAINS  = {
    "Usage and Conventions",
    "Sentence Formation and Coherence",
    "Writing for Specific Purposes",
}
SPEAKING_DOMAINS = {
    "Social Interaction", "Provide Information", "Accomplish Goals",
    "Grammar", "Meaning", "Appropriateness",
}
ALL_DOMAINS = READING_DOMAINS | LISTENING_DOMAINS | WRITING_DOMAINS | SPEAKING_DOMAINS

PERF_COLORS = {
    "Proficiency":         "D5F5E3",
    "Partial Proficiency": "FEF9E7",
    "Non-Proficiency":     "FADBD8",
}

# Regex patterns
RE_PROFILE   = re.compile(r"^Individual Profile:\s*(.+?)\s*$", re.I)
RE_ID_STATE  = re.compile(r"^ID:\s*([A-Za-z0-9\-]+)\s+State:\s*(.+?)\s*$", re.I)
RE_RPT_DATE  = re.compile(r"^Report Date:\s*(\d{2}/\d{2}/\d{4})\s+District:\s*(.+?)\s*$", re.I)
RE_TEST_NAME = re.compile(r"^Test Name:\s*(.+?)\s+School:\s*(.+?)\s*$", re.I)

# CLAS-E test result row: no Items Attempted, no MSG, no Next Level
# NRS Level may end with "*" (highest level achieved for this CLAS-E form)
RE_TEST_ROW = re.compile(
    r"^(Reading|Listening|Writing|Speaking)\s+"
    r"(\d{2}/\d{2}/\d{4})\s+"   # test date
    r"(\S+)\s+"                  # level/form e.g. "2/D", "3/C"
    r"(\d+)\s+(\d+)\s+"         # pts possible, number correct
    r"(\d+)\s+(\d+)\s+(\d+\*?)\s*$",  # scale score, SEM, NRS (NRS may have *)
    re.I,
)
RE_CONTENT_ONLY = re.compile(r"^(Reading|Listening|Writing|Speaking)\s*$", re.I)
RE_PERF_HDR     = re.compile(r"^PERFORMANCE ON DOMAINS$", re.I)

# pdfplumber splits the table header: "LEVEL/" / "DOMAIN PERFORMANCE..." / "FORM"
# Match the middle line — the reliable unique identifier.
RE_DETAIL_HDR   = re.compile(
    r"^DOMAIN\s+PERFORMANCE\s+DEMONSTRATED SKILLS\s+AREAS FOR NEXT FOCUS$", re.I
)

# Level/Form + content area on skill-bullet page: "2/D Reading", "3/C Listening"
RE_LEVEL_CONT = re.compile(
    r"^(\S+)\s+(Reading|Listening|Writing|Speaking)\s*$", re.I
)

# Domain score line: "Read Words 7/9 <glyph> 78"  or  "Reading Comprehension 12/13 <glyph> 92"
# The <glyph> is the checkmark rendered as "3" by pdfplumber — we ignore it.
RE_DOMAIN_SCORE = re.compile(r"^(.+?)\s+(\d+)/(\d+)\s+\S\s+(\d+)\s*$")

# "Subtest Average 86" — skip, not a domain
RE_SUBTEST_AVG = re.compile(r"^Subtest Average\s+\d+\s*$", re.I)


# ── Public entry point ───────────────────────────────────────────────────────

def run_clas_e(input_folder: str, output_path: str) -> None:
    """Main function called by the launcher GUI."""
    pdf_files = _collect_pdfs(input_folder)
    if not pdf_files:
        raise ValueError(
            f"No PDF files found in:\n{input_folder}\n\n"
            "Make sure the folder contains TABE CLAS-E individual student report PDFs."
        )

    all_profiles, all_results, all_domains, all_bullets = [], [], [], []
    file_errors = []

    for pdf_path in pdf_files:
        try:
            p, tr, ds, sb = _process_pdf(pdf_path)
            all_profiles.extend(p)
            all_results.extend(tr)
            all_domains.extend(ds)
            all_bullets.extend(sb)
        except Exception as e:
            file_errors.append(f"{os.path.basename(pdf_path)}: {e}")

    if not all_profiles:
        detail = "\n".join(file_errors) if file_errors else "No 'Individual Profile:' headers found."
        raise ValueError(f"No student data extracted.\n\nDetails:\n{detail}")

    profiles_df      = pd.DataFrame(all_profiles).drop_duplicates()
    test_results_df  = pd.DataFrame(all_results).drop_duplicates()  if all_results  else pd.DataFrame()
    domain_scores_df = pd.DataFrame(all_domains).drop_duplicates()  if all_domains  else pd.DataFrame()
    skill_bullets_df = pd.DataFrame(all_bullets).drop_duplicates()  if all_bullets  else pd.DataFrame()

    summary_df  = _build_summary(profiles_df, test_results_df, domain_scores_df)
    progress_df = _build_progress(test_results_df)
    debug_df    = _build_debug(profiles_df, test_results_df, domain_scores_df,
                               skill_bullets_df, file_errors)

    _write_excel(output_path, summary_df, progress_df,
                 domain_scores_df, skill_bullets_df, test_results_df, debug_df)


# ── PDF collection ────────────────────────────────────────────────────────────

def _collect_pdfs(folder: str) -> list:
    if not os.path.isdir(folder):
        raise ValueError(f"Folder does not exist:\n{folder}")
    return sorted(
        os.path.join(folder, f)
        for f in os.listdir(folder)
        if f.lower().endswith(".pdf")
    )


# ── Single-PDF processor ──────────────────────────────────────────────────────

def _process_pdf(pdf_path: str) -> tuple:
    """
    One CLAS-E PDF may hold multiple test sessions for the same student
    (e.g., CLAS-E D and CLAS-E C). Each session starts with "Individual Profile:".
    """
    pages = []
    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            raw = page.extract_text() or ""
            # Split FIRST, then normalize each line individually.
            lines = [_normalize(ln) for ln in raw.splitlines() if _normalize(ln)]
            words = page.extract_words(x_tolerance=3, y_tolerance=3)
            pages.append({"page_num": page_num, "lines": lines, "words": words})

    # Group pages into per-test-session blocks.
    # DRC reports repeat "Individual Profile: ..." on every page as a running header,
    # so we group by "TEST RESULTS" which only appears on the first page of each session.
    blocks, current = [], []
    for page in pages:
        is_new = any(ln == "TEST RESULTS" for ln in page["lines"])
        if is_new and current:
            blocks.append(current)
            current = [page]
        else:
            current.append(page)
    if current:
        blocks.append(current)

    all_p, all_tr, all_ds, all_sb = [], [], [], []
    for block in blocks:
        p, tr, ds, sb = _parse_block(block)
        all_p.extend(p); all_tr.extend(tr)
        all_ds.extend(ds); all_sb.extend(sb)

    return all_p, all_tr, all_ds, all_sb


# ── Block parser ──────────────────────────────────────────────────────────────

def _parse_block(block_pages: list) -> tuple:
    block_lines = [ln for p in block_pages for ln in p["lines"]]
    profiles, test_results, domain_scores, skill_bullets = [], [], [], []

    # ── Header fields ─────────────────────────────────────────────────────
    student = student_id = state = report_date = district = test_name = school = ""
    for ln in block_lines[:40]:
        m = RE_PROFILE.match(ln)
        if m and not student:
            student = m.group(1); continue
        m = RE_ID_STATE.match(ln)
        if m and not student_id:
            student_id, state = m.group(1), m.group(2); continue
        m = RE_RPT_DATE.match(ln)
        if m and not report_date:
            report_date, district = m.group(1), m.group(2); continue
        m = RE_TEST_NAME.match(ln)
        if m and not test_name:
            test_name, school = m.group(1), m.group(2); continue

    if not student:
        return [], [], [], []

    profiles.append({
        "Student": student, "ID": student_id, "State": state,
        "Report Date": report_date, "District": district,
        "Test Name": test_name, "School": school,
    })

    # ── Test results ──────────────────────────────────────────────────────
    in_tr = False
    for ln in block_lines:
        if ln == "TEST RESULTS":
            in_tr = True; continue
        if in_tr and RE_PERF_HDR.match(ln):
            break
        if not in_tr:
            continue
        m = RE_TEST_ROW.match(ln)
        if m:
            nrs_raw = m.group(8)
            test_results.append({
                "Student":       student,
                "ID":            student_id,
                "Test Name":     test_name,
                "Skill Area":    m.group(1).capitalize(),
                "Test Date":     m.group(2),
                "Level/Form":    m.group(3),
                "Pts Possible":  int(m.group(4)),
                "Num Correct":   int(m.group(5)),
                "Scale Score":   int(m.group(6)),
                "SEM":           int(m.group(7)),
                "NRS Level":     int(nrs_raw.rstrip("*")),
                "Highest Level": "*" in nrs_raw,   # True = highest NRS for this CLAS-E form
            })
        elif RE_CONTENT_ONLY.match(ln):
            # Speaking often appears as content-only (no online test)
            test_results.append({
                "Student":       student,
                "ID":            student_id,
                "Test Name":     test_name,
                "Skill Area":    RE_CONTENT_ONLY.match(ln).group(1).capitalize(),
                **{k: "" for k in [
                    "Test Date", "Level/Form", "Pts Possible", "Num Correct",
                    "Scale Score", "SEM", "NRS Level",
                ]},
                "Highest Level": False,
            })

    # ── Domain scores ─────────────────────────────────────────────────────
    in_dom          = False
    current_content = ""
    for ln in block_lines:
        if RE_PERF_HDR.match(ln):
            in_dom = True; continue
        if in_dom and RE_DETAIL_HDR.match(ln):
            break
        if not in_dom:
            continue
        if ln in CLAS_E_CONTENT_AREAS:
            current_content = ln; continue
        if RE_SUBTEST_AVG.match(ln):
            continue
        m = RE_DOMAIN_SCORE.match(ln)
        if m:
            domain = _normalize(m.group(1))
            if domain in ALL_DOMAINS:
                num_correct  = int(m.group(2))
                pts_possible = int(m.group(3))
                pct          = int(m.group(4))   # already in the PDF text
                domain_scores.append({
                    "Student":         student,
                    "ID":              student_id,
                    "Test Name":       test_name,
                    "Skill Area":      current_content,
                    "Domain":          domain,
                    "Num Correct":     num_correct,
                    "Pts Possible":    pts_possible,
                    "Pct Correct":     pct,
                    # Performance is captured from the skill-bullet page where it is
                    # written as plain text. The glyph in this row is always "3"
                    # regardless of column — it is the checkmark character, not a code.
                })

    # ── Skill bullets — coordinate-based column split ─────────────────────
    HEADER_WORDS = {
        "LEVEL/FORM", "LEVEL/ FORM", "DOMAIN", "PERFORMANCE",
        "DEMONSTRATED SKILLS", "AREAS FOR NEXT FOCUS",
    }
    detail_started = False
    for page in block_pages:
        page_lines = page["lines"]
        page_words = page["words"]
        if not detail_started:
            if any(RE_DETAIL_HDR.match(ln) for ln in page_lines):
                detail_started = True
            else:
                continue

        left_lines  = _extract_col_lines(page_words, left_of_split=True)
        right_lines = _extract_col_lines(page_words, left_of_split=False)

        annotations = []
        for i, ln in enumerate(left_lines):
            m = RE_LEVEL_CONT.match(ln)
            if m:
                annotations.append((i, "level_content",
                                     (m.group(1), m.group(2).capitalize())))
                continue
            for perf in ["Non-Proficiency", "Partial Proficiency", "Proficiency"]:
                if perf in ln:
                    left_part = ln[:ln.index(perf)].strip()
                    dom = _normalize(left_part)
                    if dom in ALL_DOMAINS:
                        rest = ln[ln.index(perf) + len(perf):].strip()
                        annotations.append((i, "domain_perf", (dom, perf, rest)))
                        break

        current_lf = current_cont = ""
        domain_segments = []
        for k, (idx, atype, val) in enumerate(annotations):
            if atype == "level_content":
                current_lf, current_cont = val
            elif atype == "domain_perf":
                dom, perf, extra = val
                end_idx = annotations[k + 1][0] if k + 1 < len(annotations) else len(left_lines)
                domain_segments.append(
                    (current_lf, current_cont, dom, perf, idx, end_idx, extra)
                )

        right_bullet_lines = [
            ln for ln in right_lines
            if not any(hw in ln.upper() for hw in HEADER_WORDS)
            and not RE_LEVEL_CONT.match(ln)
            and not RE_DETAIL_HDR.match(ln)
        ]
        right_full    = " ".join(right_bullet_lines)
        right_bullets = [p.strip(" -") for p in right_full.split("•") if p.strip(" -")]

        n_domains = len(domain_segments)
        for seg_idx, (lf, cont, dom, perf, start_idx, end_idx, extra) in enumerate(domain_segments):
            demo_raw   = extra + " " + " ".join(left_lines[start_idx + 1:end_idx])
            demo_parts = [p.strip(" -") for p in demo_raw.split("•") if p.strip(" -")]
            for b in demo_parts:
                if len(b) > 5:
                    skill_bullets.append({
                        "Student":     student,  "ID":          student_id,
                        "Test Name":   test_name, "Level/Form":  lf,
                        "Skill Area":  cont,       "Domain":      dom,
                        "Performance": perf,
                        "Bullet Type": "Demonstrated Skills",
                        "Bullet Text": _normalize(b),
                    })
            if seg_idx == n_domains - 1:
                for b in right_bullets:
                    if len(b) > 5:
                        skill_bullets.append({
                            "Student":     student,  "ID":          student_id,
                            "Test Name":   test_name, "Level/Form":  lf,
                            "Skill Area":  cont,       "Domain":      dom,
                            "Performance": perf,
                            "Bullet Type": "Areas for Next Focus",
                            "Bullet Text": _normalize(b),
                        })

    return profiles, test_results, domain_scores, skill_bullets


# ── DataFrame builders ────────────────────────────────────────────────────────

def _build_summary(profiles_df, test_results_df, domain_scores_df) -> pd.DataFrame:
    rows = []
    for _, p in profiles_df.iterrows():
        sid      = p["ID"]
        tn       = p["Test Name"]
        row = {
            "Student":     p["Student"], "ID":       sid,
            "School":      p["School"],  "District": p["District"],
            "Report Date": p["Report Date"],
            "Test Name":   tn,
        }
        # Test scores per skill area
        if not test_results_df.empty:
            mask = (test_results_df["ID"] == sid) & (test_results_df["Test Name"] == tn)
            for _, r in test_results_df[mask].iterrows():
                sa = r["Skill Area"]
                if not r.get("Test Date"):
                    continue
                row[f"{sa} Date"]        = r["Test Date"]
                row[f"{sa} Level/Form"]  = r["Level/Form"]
                row[f"{sa} Scale Score"] = r["Scale Score"]
                row[f"{sa} NRS Level"]   = r["NRS Level"]
                row[f"{sa} Num Correct"] = r["Num Correct"]
                row[f"{sa} Pts Possible"]= r["Pts Possible"]
        # Domain pct per domain
        if not domain_scores_df.empty:
            mask = (domain_scores_df["ID"] == sid) & (domain_scores_df["Test Name"] == tn)
            for _, d in domain_scores_df[mask].iterrows():
                row[f"{d['Domain']} — Pct"] = d["Pct Correct"]
        rows.append(row)
    return pd.DataFrame(rows)


def _build_progress(test_results_df) -> pd.DataFrame:
    if test_results_df.empty or "Test Date" not in test_results_df.columns:
        return pd.DataFrame()
    df = test_results_df[test_results_df["Test Date"] != ""].copy()
    df["Test Date"] = pd.to_datetime(df["Test Date"], errors="coerce")
    return df.sort_values(["Student", "Skill Area", "Test Date"])


def _build_debug(profiles_df, test_results_df, domain_scores_df,
                 skill_bullets_df, file_errors) -> pd.DataFrame:
    rows = []
    for _, p in profiles_df.iterrows():
        sid  = p["ID"]
        tn   = p["Test Name"]
        mask_tr = (test_results_df["ID"] == sid) & (test_results_df["Test Name"] == tn) \
                  if not test_results_df.empty else None
        mask_ds = (domain_scores_df["ID"] == sid) & (domain_scores_df["Test Name"] == tn) \
                  if not domain_scores_df.empty else None
        mask_sb = (skill_bullets_df["ID"] == sid) & (skill_bullets_df["Test Name"] == tn) \
                  if not skill_bullets_df.empty else None
        tr = len(test_results_df[mask_tr]) if mask_tr is not None else 0
        ds = len(domain_scores_df[mask_ds]) if mask_ds is not None else 0
        sb = len(skill_bullets_df[mask_sb]) if mask_sb is not None else 0
        warns = []
        if tr == 0: warns.append("No test results")
        if ds == 0: warns.append("No domain scores")
        if sb == 0: warns.append("No skill bullets")
        rows.append({
            "Student": p["Student"], "ID": sid, "Test Name": tn,
            "Test Result Rows": tr, "Domain Score Rows": ds, "Skill Bullet Rows": sb,
            "Warnings": "; ".join(warns) if warns else "OK",
        })
    for err in file_errors:
        rows.append({
            "Student": "(file error)", "ID": "", "Test Name": "",
            "Test Result Rows": 0, "Domain Score Rows": 0,
            "Skill Bullet Rows": 0, "Warnings": err,
        })
    return pd.DataFrame(rows)


# ── Excel output ──────────────────────────────────────────────────────────────

def _write_excel(output_path, summary_df, progress_df, domain_scores_df,
                 skill_bullets_df, test_results_df, debug_df):
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)

    sheet_map = {
        "Summary":      summary_df,
        "Progress":     progress_df,
        "DomainScores": domain_scores_df,
        "SkillBullets": skill_bullets_df,
        "TestResults":  test_results_df,
        "Debug":        debug_df,
    }

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for name, df in sheet_map.items():
            if df is not None and not df.empty:
                df.to_excel(writer, sheet_name=name, index=False)
            else:
                pd.DataFrame({"Note": [f"No data for {name}"]}).to_excel(
                    writer, sheet_name=name, index=False)

    # Orange header to distinguish from TABE (purple)
    HEADER_FILL = PatternFill("solid", start_color="E8590C")
    HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    DATA_FONT   = Font(name="Arial", size=10)
    ALT_FILL    = PatternFill("solid", start_color="FFF3E0")
    WARN_FILL   = PatternFill("solid", start_color="FDEBD0")
    OK_FILL     = PatternFill("solid", start_color="EAFAF1")
    THIN        = Side(style="thin", color="CCCCCC")
    BORDER      = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

    def style_sheet(ws):
        for cell in ws[1]:
            cell.font      = HEADER_FONT
            cell.fill      = HEADER_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border    = BORDER
        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            fill = ALT_FILL if row_idx % 2 == 0 else PatternFill()
            for cell in row:
                cell.font      = DATA_FONT
                cell.border    = BORDER
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                if cell.value in PERF_COLORS:
                    cell.fill = PatternFill("solid", start_color=PERF_COLORS[cell.value])
                else:
                    cell.fill = fill
        for col in ws.columns:
            w = max((len(str(c.value)) if c.value else 0) for c in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(w + 4, 60)
        ws.row_dimensions[1].height = 30
        ws.freeze_panes = "A2"

    wb = load_workbook(output_path)
    for name in wb.sheetnames:
        ws = wb[name]
        style_sheet(ws)
        if name == "Debug":
            warn_col = next(
                (c.column for c in ws[1] if c.value == "Warnings"), None
            )
            if warn_col:
                for row in ws.iter_rows(min_row=2, min_col=warn_col, max_col=warn_col):
                    for cell in row:
                        if cell.value and cell.value != "OK":
                            cell.fill = WARN_FILL
                            cell.font = Font(name="Arial", size=10, bold=True, color="C0392B")
                        elif cell.value == "OK":
                            cell.fill = OK_FILL
    wb.save(output_path)


# ── Helpers ───────────────────────────────────────────────────────────────────

def _normalize(s: str) -> str:
    if not s:
        return ""
    for wrong, right in TYPO_MAP.items():
        s = s.replace(wrong, right)
    return re.sub(r"\s+", " ", s).strip()


def _group_words_into_lines(words: list, y_tolerance: int = 3) -> list:
    if not words:
        return []
    words = sorted(words, key=lambda w: (round(w["top"] / y_tolerance), w["x0"]))
    lines, current, current_y = [], [], None
    for w in words:
        y = round(w["top"] / y_tolerance)
        if current_y is None or y == current_y:
            current.append(w)
            current_y = y
        else:
            lines.append(current)
            current = [w]
            current_y = y
    if current:
        lines.append(current)
    return lines


def _words_to_text(word_list: list) -> str:
    return " ".join(w["text"] for w in word_list).strip()


def _extract_col_lines(words: list, left_of_split: bool) -> list:
    col_words   = [w for w in words if (w["x0"] < SPLIT_X) == left_of_split]
    line_groups = _group_words_into_lines(col_words)
    return [_normalize(_words_to_text(g)) for g in line_groups if _words_to_text(g).strip()]


# ── Debug helper ─────────────────────────────────────────────────────────────

def _debug_dump_pdf(pdf_path: str) -> None:
    """
    Print raw pdfplumber text from every page.

    Usage:
        python -c "from clas_e_parser import _debug_dump_pdf; _debug_dump_pdf('file.pdf')"
    """
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages, 1):
            print(f"\n{'='*60}\nPAGE {i}\n{'='*60}")
            print(page.extract_text() or "(no text)")


if __name__ == "__main__":
    import sys
    if len(sys.argv) == 3:
        run_clas_e(sys.argv[1], sys.argv[2])
    else:
        print("Usage: python clas_e_parser.py <folder_of_pdfs> <output.xlsx>")
