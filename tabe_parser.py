"""
tabe_parser.py
==============
Processes a folder of TABE 13/14 individual student report PDFs and
outputs one Excel workbook with seven sheets.

Sheet order:
  StudentLatestSummary — one row per student (latest scores)
  ReportSummary        — one row per student per test session
  Progress             — scored test rows sorted by student/content/date
  DomainScores         — domain performance enriched with TR metadata
  SkillBullets         — demonstrated skills and next-focus bullets
  TestResults          — raw scored test rows
  Debug                — structured warnings and errors

Public API:
    run_tabe(input_folder: str, output_path: str, opts: dict = None) -> None
"""

import re
import os
import pdfplumber
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ── Constants ────────────────────────────────────────────────────────────────

SPLIT_X = 310   # x-coord boundary between Demonstrated Skills / Areas for Next Focus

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
    "recommendaton":     "recommendation",
    "identfy":           "identify",
    "questons":          "questions",
    "demonstratng":      "demonstrating",
}

READING_DOMAINS = {
    "Reading Foundational Skills",
    "Key Ideas and Details",
    "Craft and Structure, Vocabulary Acquisition and Use",
    "Integration of Knowledge and Ideas",
}
MATH_DOMAINS = {
    "Numbers and Operations",
    "Algebraic Concepts",
    "Geometry",
    "Measurement, Data, and Probability",
}
ALL_DOMAINS = READING_DOMAINS | MATH_DOMAINS

DOMAIN_TO_CONTENT = {d: "Reading"     for d in READING_DOMAINS}
DOMAIN_TO_CONTENT.update({d: "Mathematics" for d in MATH_DOMAINS})

PERF_COLORS = {
    "Proficiency":         "D5F5E3",
    "Partial Proficiency": "FEF9E7",
    "Non-Proficiency":     "FADBD8",
}

# ── Regex patterns ────────────────────────────────────────────────────────────

RE_PROFILE   = re.compile(r"^Individual Profile:\s*(.+?)\s*$", re.I)
RE_ID_STATE  = re.compile(r"^ID:\s*([A-Za-z0-9\-]+)\s+State:\s*(.+?)\s*$", re.I)
RE_RPT_DATE  = re.compile(r"^Report Date:\s*(\d{2}/\d{2}/\d{4})\s+District:\s*(.+?)\s*$", re.I)
RE_TEST_NAME = re.compile(r"^Test Name:\s*(.+?)\s+School:\s*(.+?)\s*$", re.I)
RE_TEST_ROW  = re.compile(
    r"^(Reading|Mathematics|Language)\s+"
    r"(\d{2}/\d{2}/\d{4})\s+"
    r"(\S+)\s+"
    r"(\d+)\s+(\d+)\s+(\d+)\s+"         # pts possible, obtained, attempted
    r"(\d+)\s+(\d+)\s+(\d+\*?)"          # scale score, SEM, NRS (may have *)
    r"(?:\s+([YN])\s+(\S+))?\s*$",       # MSG + Next Level — optional
    re.I,
)
RE_CONTENT_ONLY = re.compile(r"^(Reading|Mathematics|Language)\s*$", re.I)
RE_PERF_HDR     = re.compile(r"^PERFORMANCE ON DOMAINS$", re.I)
RE_DETAIL_HDR   = re.compile(
    r"^DOMAIN\s+PERFORMANCE\s+DEMONSTRATED SKILLS\s+AREAS FOR NEXT FOCUS$", re.I
)
RE_LEVEL_CONT  = re.compile(r"^([0-9A-Z]+)\s+(Reading|Mathematics|Language)\s*$", re.I)
RE_DOMAIN_SCORE = re.compile(r"^(.*?)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s*$")
RE_STD_CODES    = re.compile(r"\((\d+\.[A-Z]+\.[0-9]+(?:,\s*\d+\.[A-Z]+\.[0-9]+)*)\)")


# ── Public entry point ───────────────────────────────────────────────────────

def run_tabe(input_folder: str, output_path: str, opts: dict = None) -> None:
    """
    Main function called by the launcher GUI.
    opts keys (all default True unless noted):
      scale_score, sem, nrs, points (default False), msg, next_level,
      domain_scores, demonstrated, focus
    """
    o = {
        "scale_score": True, "sem": True, "nrs": True, "points": False,
        "msg": True, "next_level": True, "domain_scores": True,
        "demonstrated": True, "focus": True,
    }
    if opts:
        o.update(opts)

    pdf_files = _collect_pdfs(input_folder)
    if not pdf_files:
        raise ValueError(
            f"No PDF files found in:\n{input_folder}\n\n"
            "Make sure the folder contains TABE individual student report PDFs."
        )

    all_profiles, all_results, all_domains, all_bullets = [], [], [], []
    all_debug   = []   # list of structured warning dicts
    file_errors = []

    for pdf_path in pdf_files:
        filename = os.path.basename(pdf_path)
        try:
            profiles, results, domains, bullets, dw = _process_pdf(pdf_path)
            all_profiles.extend(profiles)
            all_results.extend(results)
            all_domains.extend(domains)
            all_bullets.extend(bullets)
            all_debug.extend(dw)
        except Exception as e:
            file_errors.append({
                "Source File": filename, "Report Block": "", "Student": "", "ID": "",
                "Test Name": "", "Warning Type": "File Error",
                "Warning Message": str(e), "Severity": "Error",
            })

    if not all_profiles:
        detail = "\n".join(
            e["Warning Message"] for e in file_errors
        ) if file_errors else "No report blocks found."
        raise ValueError(f"No student data extracted from any PDF.\n\nDetails:\n{detail}")

    profiles_df      = pd.DataFrame(all_profiles).drop_duplicates()
    test_results_df  = pd.DataFrame(all_results).drop_duplicates()   if all_results  else pd.DataFrame()
    domain_scores_df = pd.DataFrame(all_domains).drop_duplicates()   if all_domains  else pd.DataFrame()
    skill_bullets_df = pd.DataFrame(all_bullets).drop_duplicates()   if all_bullets  else pd.DataFrame()

    # ── Enrich DomainScores with TR metadata + Performance ───────────────
    domain_scores_df = _enrich_domain_scores(
        domain_scores_df, test_results_df, skill_bullets_df, all_debug
    )

    # ── Apply column opts ────────────────────────────────────────────────
    TR_DROP = []
    if not o["scale_score"]:  TR_DROP += ["Scale Score"]
    if not o["sem"]:          TR_DROP += ["SEM"]
    if not o["nrs"]:          TR_DROP += ["NRS Level"]
    if not o["msg"]:          TR_DROP += ["MSG", "Next Recommended Level"]
    elif not o["next_level"]: TR_DROP += ["Next Recommended Level"]
    if not o["points"]:       TR_DROP += ["Points Possible", "Points Obtained", "Items Attempted"]
    if TR_DROP and not test_results_df.empty:
        test_results_df = test_results_df.drop(
            columns=[c for c in TR_DROP if c in test_results_df.columns], errors="ignore"
        )

    if not o["domain_scores"]:
        domain_scores_df = pd.DataFrame()

    if not skill_bullets_df.empty and "Bullet Type" in skill_bullets_df.columns:
        keep = []
        if o["demonstrated"]: keep.append("Demonstrated Skills")
        if o["focus"]:        keep.append("Areas for Next Focus")
        skill_bullets_df = (
            skill_bullets_df[skill_bullets_df["Bullet Type"].isin(keep)]
            if keep else pd.DataFrame()
        )

    # ── Build final sheets ───────────────────────────────────────────────
    progress_df             = _build_progress(test_results_df)
    report_summary_df       = _build_report_summary(profiles_df, test_results_df, domain_scores_df)
    student_latest_df       = _build_student_latest_summary(profiles_df, test_results_df, domain_scores_df)
    debug_df                = _build_debug(all_debug, file_errors)

    _write_excel(
        output_path,
        student_latest_df, report_summary_df, progress_df,
        domain_scores_df, skill_bullets_df, test_results_df, debug_df,
    )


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
    Process one TABE PDF. May contain multiple test-session report blocks.
    Returns (profiles, test_results, domain_scores, skill_bullets, debug_warnings).
    """
    source_file = os.path.basename(pdf_path)
    pages = []
    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            raw = page.extract_text() or ""
            lines = [_normalize(ln) for ln in raw.splitlines() if _normalize(ln)]
            words = page.extract_words(x_tolerance=3, y_tolerance=3)
            pages.append({"page_num": page_num, "lines": lines, "words": words})

    # Split on "TEST RESULTS" — the only reliable session boundary.
    # "Individual Profile:" appears as a running header on every page.
    report_blocks, current = [], []
    for page in pages:
        if any(ln == "TEST RESULTS" for ln in page["lines"]):
            if current:
                report_blocks.append(current)
            current = [page]
        else:
            current.append(page)
    if current:
        report_blocks.append(current)

    all_p, all_tr, all_ds, all_sb, all_dw = [], [], [], [], []
    for block_num, block_pages in enumerate(report_blocks, start=1):
        p, tr, ds, sb, dw = _parse_report_block(block_pages, source_file, block_num)
        all_p.extend(p);  all_tr.extend(tr)
        all_ds.extend(ds); all_sb.extend(sb)
        all_dw.extend(dw)

    return all_p, all_tr, all_ds, all_sb, all_dw


# ── Report block parser ───────────────────────────────────────────────────────

def _parse_report_block(block_pages: list, source_file: str, block_num: int) -> tuple:
    """
    Parse one test-session report block.
    Returns (profiles, test_results, domain_scores, skill_bullets, debug_warnings).
    """
    block_lines = [ln for p in block_pages for ln in p["lines"]]
    profiles, test_results, domain_scores, skill_bullets = [], [], [], []
    debug_warnings = []

    def warn(wtype, msg, severity="Warning"):
        debug_warnings.append({
            "Source File":   source_file,
            "Report Block":  block_num,
            "Student":       student,
            "ID":            student_id,
            "Test Name":     test_name,
            "Warning Type":  wtype,
            "Warning Message": msg,
            "Severity":      severity,
        })

    # ── Header ───────────────────────────────────────────────────────────
    student = student_id = state = report_date = district = test_name = school = ""
    for ln in block_lines[:40]:
        if not student:
            m = RE_PROFILE.match(ln)
            if m: student = m.group(1); continue
        if not student_id:
            m = RE_ID_STATE.match(ln)
            if m: student_id, state = m.group(1), m.group(2); continue
        if not report_date:
            m = RE_RPT_DATE.match(ln)
            if m: report_date, district = m.group(1), m.group(2); continue
        if not test_name:
            m = RE_TEST_NAME.match(ln)
            if m: test_name, school = m.group(1), m.group(2); continue

    if not student:
        return [], [], [], [], []

    profiles.append({
        "Source File": source_file,  "Report Block": block_num,
        "Student": student,           "ID":           student_id,
        "State":   state,             "Report Date":  report_date,
        "District": district,         "Test Name":    test_name,
        "School":  school,
    })

    # ── Traceability base ────────────────────────────────────────────────
    trace = {
        "Source File": source_file, "Report Block": block_num,
        "Student": student, "ID": student_id,
        "Report Date": report_date, "Test Name": test_name,
    }

    # ── Test results ─────────────────────────────────────────────────────
    in_tr = False
    scored_contents = set()
    for ln in block_lines:
        if ln == "TEST RESULTS":
            in_tr = True; continue
        if in_tr and RE_PERF_HDR.match(ln):
            break
        if not in_tr:
            continue
        m = RE_TEST_ROW.match(ln)
        if m:
            nrs_raw = m.group(9)
            content = _norm_content(m.group(1))
            scored_contents.add(content)
            test_results.append({
                **trace,
                "Content":                content,
                "Test Date":              m.group(2),
                "Level/Form":             m.group(3),
                "Points Possible":        int(m.group(4)),
                "Points Obtained":        int(m.group(5)),
                "Items Attempted":        int(m.group(6)),
                "Scale Score":            int(m.group(7)),
                "SEM":                    int(m.group(8)),
                "NRS Level":              int(nrs_raw.rstrip("*")),
                "MSG":                    m.group(10) or "",
                "Next Recommended Level": m.group(11) or "",
            })
        elif RE_CONTENT_ONLY.match(ln):
            # Content heading with no scored row — log and skip (do NOT add blank row)
            heading = _norm_content(RE_CONTENT_ONLY.match(ln).group(1))
            warn(
                "Missing Score Row",
                f"Content heading found without scored test row: {heading}",
                severity="Info",
            )

    if not test_results:
        warn("No Test Results", "No scored test result rows found in this report block.", severity="Warning")

    # ── Domain scores ─────────────────────────────────────────────────────
    in_dom = False
    current_content = ""
    for ln in block_lines:
        if RE_PERF_HDR.match(ln):
            in_dom = True; continue
        if in_dom and RE_DETAIL_HDR.match(ln):
            break
        if not in_dom:
            continue
        if ln in {"Reading", "Mathematics", "Language"}:
            current_content = ln; continue
        m = RE_DOMAIN_SCORE.match(ln)
        if m:
            domain = _norm_domain(m.group(1))
            if domain in ALL_DOMAINS:
                pts_poss = int(m.group(2))
                pts_obt  = int(m.group(3))
                pct = round(pts_obt / pts_poss * 100, 1) if pts_poss else 0
                domain_scores.append({
                    **trace,
                    "Content Area":    current_content or DOMAIN_TO_CONTENT.get(domain, ""),
                    "Domain":          domain,
                    "Points Possible": pts_poss,
                    "Points Obtained": pts_obt,
                    "Items Attempted": int(m.group(4)),
                    "Pct Correct":     pct,
                    # Test Date, Level/Form, Scale Score, NRS Level, MSG, Next Level
                    # and Performance are added later in _enrich_domain_scores()
                })

    if not domain_scores:
        warn("No Domain Scores", "No domain score rows found in this report block.", severity="Warning")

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

        # Identify domain/performance annotations in left column
        annotations = []
        for i, ln in enumerate(left_lines):
            m = RE_LEVEL_CONT.match(ln)
            if m:
                annotations.append((i, "level_content", (m.group(1), _norm_content(m.group(2)))))
                continue
            for perf in ["Non-Proficiency", "Partial Proficiency", "Proficiency"]:
                if perf in ln:
                    left_part        = ln[:ln.index(perf)].strip()
                    domain_candidate = _norm_domain(left_part)
                    if domain_candidate in ALL_DOMAINS:
                        rest = ln[ln.index(perf) + len(perf):].strip()
                        annotations.append((i, "domain_perf", (domain_candidate, perf, rest)))
                        break

        current_lf = current_cont = ""
        domain_segments = []
        for k, (idx, atype, val) in enumerate(annotations):
            if atype == "level_content":
                current_lf, current_cont = val
            elif atype == "domain_perf":
                dom, perf, extra = val
                end_idx = annotations[k + 1][0] if k + 1 < len(annotations) else len(left_lines)
                domain_segments.append((current_lf, current_cont, dom, perf, idx, end_idx, extra))

        # Right column: "Areas for Next Focus"
        # The current approach assigns all right-column bullets on a page to the last
        # domain segment. When there are multiple domains on one page, assignment is
        # ambiguous. Flag those bullets with Needs Review = "Yes".
        right_bullet_lines = [
            ln for ln in right_lines
            if not any(hw in ln.upper() for hw in HEADER_WORDS)
            and not RE_LEVEL_CONT.match(ln)
            and not RE_DETAIL_HDR.match(ln)
        ]
        right_full    = " ".join(right_bullet_lines)
        right_bullets = [p.strip(" -") for p in right_full.split("•") if p.strip(" -")]

        n_domains      = len(domain_segments)
        right_ambiguous = n_domains > 1
        if right_ambiguous and right_bullets:
            warn(
                "SkillBullets Ambiguous Assignment",
                f"Page has {n_domains} domain segments; right-column 'Areas for Next Focus' "
                f"bullets ({len(right_bullets)}) assigned to last domain — review may be needed.",
                severity="Info",
            )

        for seg_idx, (lf, cont, dom, perf, start_idx, end_idx, extra) in enumerate(domain_segments):
            demo_raw   = extra + " " + " ".join(left_lines[start_idx + 1:end_idx])
            demo_parts = [p.strip(" -") for p in demo_raw.split("•") if p.strip(" -")]
            for b in demo_parts:
                if len(b) > 5:
                    skill_bullets.append({
                        **trace,
                        "Level/Form":   lf,
                        "Content Area": cont,
                        "Domain":       dom,
                        "Performance":  perf,
                        "Bullet Type":  "Demonstrated Skills",
                        "Bullet Text":  _normalize(b),
                        "Standard Codes": _extract_std_codes(b),
                        "Needs Review": "No",
                    })
            if seg_idx == n_domains - 1:
                for b in right_bullets:
                    if len(b) > 5:
                        skill_bullets.append({
                            **trace,
                            "Level/Form":   lf,
                            "Content Area": cont,
                            "Domain":       dom,
                            "Performance":  perf,
                            "Bullet Type":  "Areas for Next Focus",
                            "Bullet Text":  _normalize(b),
                            "Standard Codes": _extract_std_codes(b),
                            "Needs Review": "Yes" if right_ambiguous else "No",
                        })

    if not skill_bullets:
        warn("No Skill Bullets", "No skill bullet rows extracted for this report block.", severity="Warning")

    return profiles, test_results, domain_scores, skill_bullets, debug_warnings


# ── DomainScores enrichment ───────────────────────────────────────────────────

def _enrich_domain_scores(domain_scores_df, test_results_df, skill_bullets_df, all_debug):
    """
    Attach TestResults metadata and Performance to each DomainScores row.
    Modifies all_debug in place to record unmatched rows.
    """
    if domain_scores_df.empty:
        return domain_scores_df

    # ── 1. Join TestResults metadata ─────────────────────────────────────
    if not test_results_df.empty:
        tr_meta = (
            test_results_df[test_results_df["Scale Score"] != ""]
            [[c for c in [
                "ID", "Test Name", "Content", "Test Date", "Level/Form",
                "Scale Score", "NRS Level", "MSG", "Next Recommended Level",
            ] if c in test_results_df.columns]]
            .drop_duplicates(subset=["ID", "Test Name", "Content"])
            .rename(columns={"Content": "Content Area"})
        )
        before = len(domain_scores_df)
        domain_scores_df = domain_scores_df.merge(
            tr_meta, on=["ID", "Test Name", "Content Area"], how="left"
        )
        unmatched = domain_scores_df[
            domain_scores_df.get("Scale Score", pd.Series(dtype=str)).isna()
        ]
        if not unmatched.empty:
            for _, row in unmatched.iterrows():
                all_debug.append({
                    "Source File":   row.get("Source File", ""),
                    "Report Block":  row.get("Report Block", ""),
                    "Student":       row.get("Student", ""),
                    "ID":            row.get("ID", ""),
                    "Test Name":     row.get("Test Name", ""),
                    "Warning Type":  "DomainScore Unmatched",
                    "Warning Message": (
                        f"Domain '{row['Domain']}' in '{row['Content Area']}' could not be "
                        f"matched to a TestResults row (ID={row['ID']}, Test Name={row['Test Name']})."
                    ),
                    "Severity": "Warning",
                })

    # ── 2. Join Performance from SkillBullets ────────────────────────────
    if not skill_bullets_df.empty and "Performance" in skill_bullets_df.columns:
        perf_map = (
            skill_bullets_df[skill_bullets_df["Performance"].fillna("") != ""]
            .groupby(["ID", "Test Name", "Content Area", "Domain"])["Performance"]
            .first()
            .reset_index()
        )
        join_keys = ["ID", "Test Name", "Content Area", "Domain"]
        if all(k in domain_scores_df.columns for k in join_keys):
            domain_scores_df = domain_scores_df.merge(perf_map, on=join_keys, how="left")

    return domain_scores_df


# ── DataFrame builders ────────────────────────────────────────────────────────

def _build_progress(test_results_df: pd.DataFrame) -> pd.DataFrame:
    """Real scored rows only, sorted by Student / Content / Test Date."""
    if test_results_df.empty:
        return pd.DataFrame()
    df = test_results_df.copy()
    # Keep only rows with actual scores
    mask = (
        df["Test Date"].fillna("").astype(str).str.strip().ne("") &
        df["Scale Score"].fillna("").astype(str).str.strip().ne("") &
        df["Content"].fillna("").astype(str).str.strip().ne("")
    )
    df = df[mask].copy()
    if df.empty:
        return pd.DataFrame()
    df["_sort_date"] = pd.to_datetime(df["Test Date"], errors="coerce")
    df = df.sort_values(["Student", "Content", "_sort_date"])
    return df.drop(columns=["_sort_date"], errors="ignore")


def _build_report_summary(profiles_df, test_results_df, domain_scores_df) -> pd.DataFrame:
    """One row per student per test session (report block)."""
    rows = []
    for _, p in profiles_df.iterrows():
        sid = p["ID"]
        tn  = p["Test Name"]
        row = {
            "Source File": p.get("Source File", ""),
            "Student":     p["Student"], "ID":        sid,
            "School":      p.get("School",""),  "District":  p.get("District",""),
            "Report Date": p.get("Report Date",""),
            "Test Name":   tn,
        }
        if not test_results_df.empty and "Test Name" in test_results_df.columns:
            mask = (test_results_df["ID"] == sid) & (test_results_df["Test Name"] == tn)
            for _, r in test_results_df[mask].iterrows():
                c = r.get("Content", "")
                if not c or not str(r.get("Test Date", "")).strip():
                    continue
                row[f"{c} Test Date"]       = r.get("Test Date", "")
                row[f"{c} NRS Level"]       = r.get("NRS Level", "")
                row[f"{c} Scale Score"]     = r.get("Scale Score", "")
                row[f"{c} Points Obtained"] = r.get("Points Obtained", "")
                row[f"{c} Points Possible"] = r.get("Points Possible", "")
                row[f"{c} MSG"]             = r.get("MSG", "")
                row[f"{c} Next Level"]      = r.get("Next Recommended Level", "")
        if not domain_scores_df.empty and "Test Name" in domain_scores_df.columns:
            mask = (domain_scores_df["ID"] == sid) & (domain_scores_df["Test Name"] == tn)
            for _, d in domain_scores_df[mask].iterrows():
                row[f"{d.get('Domain','')} — Pct Correct"] = d.get("Pct Correct", "")
        rows.append(row)
    return pd.DataFrame(rows)


def _build_student_latest_summary(profiles_df, test_results_df, domain_scores_df) -> pd.DataFrame:
    """One row per student ID showing their latest scores for each content area."""
    rows = []
    for sid in profiles_df["ID"].unique():
        # Use most recent profile record for identity fields
        prof_rows = profiles_df[profiles_df["ID"] == sid].sort_values("Report Date", ascending=False)
        prof = prof_rows.iloc[0]
        row = {
            "Student":  prof["Student"],
            "ID":       sid,
            "School":   prof.get("School", ""),
            "District": prof.get("District", ""),
        }

        if not test_results_df.empty:
            student_tr = test_results_df[test_results_df["ID"] == sid].copy()
            student_tr = student_tr[
                student_tr["Test Date"].fillna("").astype(str).str.strip().ne("") &
                student_tr["Scale Score"].fillna("").astype(str).str.strip().ne("")
            ]
            if not student_tr.empty:
                student_tr["_date"] = pd.to_datetime(student_tr["Test Date"], errors="coerce")
                for content in ["Reading", "Mathematics", "Language"]:
                    ct = student_tr[student_tr["Content"] == content]
                    if ct.empty:
                        continue
                    latest = ct.sort_values("_date", ascending=False).iloc[0]
                    pfx = f"Latest {content}"
                    row[f"{pfx} Test Date"]              = latest.get("Test Date", "")
                    row[f"{pfx} Test Name"]              = latest.get("Test Name", "")
                    row[f"{pfx} Level/Form"]             = latest.get("Level/Form", "")
                    row[f"{pfx} Scale Score"]            = latest.get("Scale Score", "")
                    row[f"{pfx} NRS Level"]              = latest.get("NRS Level", "")
                    row[f"{pfx} MSG"]                    = latest.get("MSG", "")
                    row[f"{pfx} Next Recommended Level"] = latest.get("Next Recommended Level", "")

        if not domain_scores_df.empty:
            student_ds = domain_scores_df[domain_scores_df["ID"] == sid]
            # For lowest domain: use the latest test session's domains
            if not test_results_df.empty:
                for content in ["Reading", "Mathematics"]:
                    # Find latest test name for this content
                    ct = test_results_df[
                        (test_results_df["ID"] == sid) &
                        (test_results_df["Content"] == content) &
                        test_results_df["Test Date"].fillna("").astype(str).str.strip().ne("")
                    ].copy()
                    if ct.empty:
                        continue
                    ct["_date"] = pd.to_datetime(ct["Test Date"], errors="coerce")
                    latest_tn = ct.sort_values("_date", ascending=False).iloc[0].get("Test Name", "")
                    ca_ds = student_ds[
                        (student_ds["Content Area"] == content) &
                        (student_ds["Test Name"] == latest_tn) &
                        student_ds["Pct Correct"].apply(
                            lambda v: isinstance(v, (int, float)) or (str(v).strip() not in ("", "nan"))
                        )
                    ]
                    if ca_ds.empty:
                        continue
                    ca_ds = ca_ds.copy()
                    ca_ds["_pct"] = pd.to_numeric(ca_ds["Pct Correct"], errors="coerce")
                    ca_ds = ca_ds.dropna(subset=["_pct"])
                    if ca_ds.empty:
                        continue
                    lowest = ca_ds.loc[ca_ds["_pct"].idxmin()]
                    row[f"Lowest {content} Domain"]             = lowest.get("Domain", "")
                    row[f"Lowest {content} Domain Pct Correct"] = lowest.get("Pct Correct", "")

        rows.append(row)
    return pd.DataFrame(rows)


def _build_debug(debug_warnings: list, file_errors: list) -> pd.DataFrame:
    """Structured debug sheet combining parse warnings and file-level errors."""
    rows = list(debug_warnings)  # already structured dicts
    rows.extend(file_errors)
    if not rows:
        return pd.DataFrame(columns=[
            "Source File", "Report Block", "Student", "ID", "Test Name",
            "Warning Type", "Warning Message", "Severity",
        ])
    return pd.DataFrame(rows)[[
        "Source File", "Report Block", "Student", "ID", "Test Name",
        "Warning Type", "Warning Message", "Severity",
    ]]


# ── Excel output ──────────────────────────────────────────────────────────────

def _write_excel(output_path, student_latest_df, report_summary_df, progress_df,
                 domain_scores_df, skill_bullets_df, test_results_df, debug_df):
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)

    sheet_map = [
        ("StudentLatestSummary", student_latest_df),
        ("ReportSummary",        report_summary_df),
        ("Progress",             progress_df),
        ("DomainScores",         domain_scores_df),
        ("SkillBullets",         skill_bullets_df),
        ("TestResults",          test_results_df),
        ("Debug",                debug_df),
    ]

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, df in sheet_map:
            if df is not None and not df.empty:
                df.to_excel(writer, sheet_name=sheet_name, index=False)
            else:
                pd.DataFrame({"Note": [f"No data for {sheet_name}"]}).to_excel(
                    writer, sheet_name=sheet_name, index=False
                )

    HEADER_FILL = PatternFill("solid", start_color="4A235A")
    HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    DATA_FONT   = Font(name="Arial", size=10)
    ALT_FILL    = PatternFill("solid", start_color="F3EEF7")
    WARN_FILL   = PatternFill("solid", start_color="FDEBD0")
    ERR_FILL    = PatternFill("solid", start_color="FADBD8")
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
            max_len = max((len(str(c.value)) if c.value else 0) for c in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 60)
        ws.row_dimensions[1].height = 30
        ws.freeze_panes = "A2"

    wb = load_workbook(output_path)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        style_sheet(ws)
        if sheet_name == "Debug":
            # Colour-code Severity column
            sev_col = next(
                (cell.column for cell in ws[1] if cell.value == "Severity"), None
            )
            if sev_col:
                for row in ws.iter_rows(min_row=2, min_col=sev_col, max_col=sev_col):
                    for cell in row:
                        if cell.value == "Error":
                            cell.fill = ERR_FILL
                            cell.font = Font(name="Arial", size=10, bold=True, color="C0392B")
                        elif cell.value == "Warning":
                            cell.fill = WARN_FILL
                            cell.font = Font(name="Arial", size=10, bold=True, color="784212")
                        elif cell.value == "Info":
                            cell.fill = OK_FILL
        if sheet_name == "SkillBullets":
            nr_col = next(
                (cell.column for cell in ws[1] if cell.value == "Needs Review"), None
            )
            if nr_col:
                for row in ws.iter_rows(min_row=2, min_col=nr_col, max_col=nr_col):
                    for cell in row:
                        if cell.value == "Yes":
                            cell.fill = WARN_FILL
                            cell.font = Font(name="Arial", size=10, color="784212")
    wb.save(output_path)


# ── Helpers ───────────────────────────────────────────────────────────────────

def _normalize(s: str) -> str:
    if not s:
        return ""
    for wrong, right in TYPO_MAP.items():
        s = s.replace(wrong, right)
    return re.sub(r"\s+", " ", s).strip()


def _norm_domain(s: str) -> str:
    s = _normalize(s)
    return {
        "Craft and Structure, Vocabulary Acquisition":
            "Craft and Structure, Vocabulary Acquisition and Use",
    }.get(s, s)


def _norm_content(s: str) -> str:
    s = _normalize(s)
    return "Mathematics" if s.lower() == "mathematcs" else s


def _extract_std_codes(text: str) -> str:
    """Extract Common Core standard codes like (3.NF.1) or (4.RI.1, 4.RL.1)."""
    if not text:
        return ""
    matches = RE_STD_CODES.findall(text)
    return "; ".join(matches) if matches else ""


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


# ── Debug dump helper ─────────────────────────────────────────────────────────

def _debug_dump_pdf(pdf_path: str) -> None:
    """Print raw pdfplumber text from every page for inspection."""
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages, 1):
            print(f"\n{'='*60}\nPAGE {i}\n{'='*60}")
            print(page.extract_text() or "(no text)")


if __name__ == "__main__":
    import sys
    if len(sys.argv) == 3:
        run_tabe(sys.argv[1], sys.argv[2])
    else:
        print("Usage: python tabe_parser.py <folder_of_pdfs> <output.xlsx>")
