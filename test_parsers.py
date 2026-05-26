"""
test_parsers.py
===============
Run this before building to verify all parsers import correctly
and core logic produces expected values.

Usage:
    python test_parsers.py
    python test_parsers.py --with-pdfs  (if you have real test PDFs)

Drop real test PDFs into the test_data/ folder (see instructions at bottom).
"""

import sys, os, tempfile, traceback, argparse

PASS = "✓"; FAIL = "✗"; WARN = "⚠"
results = []

def check(label, fn):
    try:
        fn()
        results.append((PASS, label))
        print(f"  {PASS}  {label}")
    except Exception as e:
        results.append((FAIL, label, str(e)))
        print(f"  {FAIL}  {label}")
        print(f"      {e}")

# ── 1. Import checks ──────────────────────────────────────────────────────────

print("\n── Imports ────────────────────────────────────────────────────────────")

check("tabe_parser imports",         lambda: __import__("tabe_parser"))
check("clas_e_parser imports",       lambda: __import__("clas_e_parser"))
check("star_math_parser imports",    lambda: __import__("star_math_parser"))
check("star_reading_parser imports", lambda: __import__("star_reading_parser"))
check("flask imports",               lambda: __import__("flask"))
check("pdfplumber imports",          lambda: __import__("pdfplumber"))
check("pandas imports",              lambda: __import__("pandas"))
check("openpyxl imports",            lambda: __import__("openpyxl"))

# ── 2. Public API signatures ──────────────────────────────────────────────────

print("\n── Public API signatures ──────────────────────────────────────────────")
import inspect

def check_api(module_name, func_name, expected_params):
    import importlib
    m = importlib.import_module(module_name)
    fn = getattr(m, func_name)
    params = list(inspect.signature(fn).parameters.keys())
    assert params == expected_params, f"Expected {expected_params}, got {params}"

check("run_tabe(input_folder, output_path, opts)",
      lambda: check_api("tabe_parser",        "run_tabe",         ["input_folder","output_path","opts"]))
check("run_clas_e(input_folder, output_path)",
      lambda: check_api("clas_e_parser",      "run_clas_e",       ["input_folder","output_path"]))
check("run_star_math(individual_pdf, summary_pdf, output_path, opts)",
      lambda: check_api("star_math_parser",   "run_star_math",    ["individual_pdf","summary_pdf","output_path","opts"]))
check("run_star_reading(individual_pdf, summary_pdf, output_path, opts)",
      lambda: check_api("star_reading_parser","run_star_reading",  ["individual_pdf","summary_pdf","output_path","opts"]))

# ── 3. Unit tests for helper functions ────────────────────────────────────────

print("\n── Unit tests: NRS level logic ────────────────────────────────────────")
from star_math_parser    import _nrs_level as math_nrs
from star_reading_parser import _nrs_level as read_nrs

NRS_CASES = [
    (0.5, 1), (1.9, 1),
    (2.0, 2), (3.9, 2),
    (4.0, 3), (5.9, 3),
    (6.0, 4), (7.9, 4),
    (8.0, 5), (8.9, 5),
    (9.0, 6), (12.5, 6),
]

def _test_nrs(fn, cases):
    for val, expected in cases:
        got = fn(val)
        assert got == expected, f"_nrs_level({val}) → {got}, expected {expected}"

check("STAR Math NRS levels correct",    lambda: _test_nrs(math_nrs, NRS_CASES))
check("STAR Reading NRS levels correct", lambda: _test_nrs(read_nrs, NRS_CASES))
check("NRS level handles blank input",   lambda: [r for r in [math_nrs(""), math_nrs(None)] if r != ""] == [] or (_ for _ in ()).throw(AssertionError()))
check("NRS level handles '+' suffix",    lambda: (_ for _ in ()).throw(AssertionError()) if math_nrs("8.0+") != 5 else None)

def assert_(expr): assert expr

print("\n── Unit tests: name/text normalization ────────────────────────────────")
from tabe_parser import _normalize as tabe_norm

check("TABE typo correction: 'Mathematcs'",
      lambda: assert_("Mathematics" in tabe_norm("Mathematcs")))
check("TABE typo correction: 'Profciency'",
      lambda: assert_("Proficiency" in tabe_norm("Profciency")))
check("TABE normalize collapses whitespace",
      lambda: assert_(tabe_norm("hello   world") == "hello world"))

from star_math_parser import _normalize_name
check("Name normalization lowercases and strips",
      lambda: assert_(_normalize_name("  SMITH, John  ") == "smith, john"))

print("\n── Unit tests: date parsing ────────────────────────────────────────────")
from star_math_parser import _parse_individual_date, _parse_summary_date

check("Individual date parse: 'Jan 15, 2024 10:30 AM'",
      lambda: assert_(_parse_individual_date("Jan 15, 2024 10:30 AM") is not None))
check("Summary date parse: '1/15/24'",
      lambda: assert_(_parse_summary_date("1/15/24") is not None))
check("Summary date parse 2-digit year: '1/15/25' → 2025",
      lambda: assert_(_parse_summary_date("1/15/25").year == 2025))
check("Bad date returns None gracefully",
      lambda: assert_(_parse_individual_date("not-a-date") is None))

print("\n── Unit tests: STAR Math skill line parsing ────────────────────────────")
from star_math_parser import _skill_line_match

check("Valid skill line: '5 Add and subtract fractions'",
      lambda: assert_(_skill_line_match("5 Add and subtract fractions") == (5, "Add and subtract fractions", "N")))
check("Skill line with no grade returns None",
      lambda: assert_(_skill_line_match("Student") is None))
check("Header line not captured as skill",
      lambda: assert_(_skill_line_match("3 Teacher John Smith") is None))
check("Short skill text rejected",
      lambda: assert_(_skill_line_match("5 AB") is None))

print("\n── Unit tests: TABE standard code extraction ───────────────────────────")
from tabe_parser import _extract_std_codes

check("Extracts single code: (3.NF.1)",
      lambda: assert_(_extract_std_codes("Some skill text (3.NF.1)") == "3.NF.1"))
check("Extracts multiple codes: (4.RI.1, 4.RL.1)",
      lambda: assert_(_extract_std_codes("Text (4.RI.1, 4.RL.1)") == "4.RI.1, 4.RL.1"))
check("Returns empty string when no codes",
      lambda: assert_(_extract_std_codes("No codes here") == ""))
check("Returns empty string for empty input",
      lambda: assert_(_extract_std_codes("") == ""))

print("\n── Unit tests: Flask app starts cleanly ────────────────────────────────")

def _test_flask():
    import app as ap
    client = ap.app.test_client()
    resp = client.get("/")
    assert resp.status_code == 200, f"GET / returned {resp.status_code}"
    assert b"Assessment" in resp.data

check("Flask app serves index.html", _test_flask)

def _test_missing_files():
    import app as ap
    client = ap.app.test_client()
    resp = client.post("/api/run/tabe", data={})
    assert resp.status_code == 400

check("TABE endpoint returns 400 with no files", _test_missing_files)

# ── 4. Real PDF tests (optional) ─────────────────────────────────────────────

parser = argparse.ArgumentParser(add_help=False)
parser.add_argument("--with-pdfs", action="store_true")
args, _ = parser.parse_known_args()

if args.with_pdfs:
    print("\n── Real PDF tests ─────────────────────────────────────────────────────")

    TEST_DIR = os.path.join(os.path.dirname(__file__), "test_data")

    def _test_tabe():
        folder = os.path.join(TEST_DIR, "tabe")
        assert os.path.isdir(folder), f"Create {folder}/ and put TABE PDFs in it"
        from tabe_parser import run_tabe
        with tempfile.TemporaryDirectory() as tmp:
            out = os.path.join(tmp, "out.xlsx")
            run_tabe(folder, out)
            assert os.path.exists(out) and os.path.getsize(out) > 5000
            from openpyxl import load_workbook
            wb = load_workbook(out)
            expected = ["StudentLatestSummary","ReportSummary","Progress",
                        "DomainScores","SkillBullets","TestResults","Debug"]
            for sheet in expected:
                assert sheet in wb.sheetnames, f"Missing sheet: {sheet}"
            ws = wb["StudentLatestSummary"]
            assert ws.max_row > 1, "StudentLatestSummary has no data rows"
            print(f"      → {ws.max_row-1} student(s) in StudentLatestSummary")

    def _test_clase():
        folder = os.path.join(TEST_DIR, "clas_e")
        assert os.path.isdir(folder), f"Create {folder}/ and put CLAS-E PDFs in it"
        from clas_e_parser import run_clas_e
        with tempfile.TemporaryDirectory() as tmp:
            out = os.path.join(tmp, "out.xlsx")
            run_clas_e(folder, out)
            assert os.path.exists(out) and os.path.getsize(out) > 5000
            from openpyxl import load_workbook
            wb = load_workbook(out)
            for sheet in ["Summary","Progress","DomainScores","SkillBullets","TestResults","Debug"]:
                assert sheet in wb.sheetnames, f"Missing sheet: {sheet}"
            ws = wb["Summary"]
            assert ws.max_row > 1, "Summary has no data rows"
            print(f"      → {ws.max_row-1} session(s) in Summary")

    def _test_star_math():
        ind  = os.path.join(TEST_DIR, "star_math_individual.pdf")
        summ = os.path.join(TEST_DIR, "star_math_summary.pdf")
        assert os.path.exists(ind),  f"Place STAR Math individual PDF at: {ind}"
        assert os.path.exists(summ), f"Place STAR Math summary PDF at: {summ}"
        from star_math_parser import run_star_math
        with tempfile.TemporaryDirectory() as tmp:
            out = os.path.join(tmp, "out.xlsx")
            run_star_math(ind, summ, out)
            assert os.path.exists(out) and os.path.getsize(out) > 2000
            from openpyxl import load_workbook
            wb = load_workbook(out)
            assert "Current" in wb.sheetnames
            ws = wb["Current"]
            assert ws.max_row > 1, "Current sheet has no data rows"
            headers = [ws.cell(1, c).value for c in range(1, ws.max_column+1)]
            for col in ["Student","Test Date","SS","GE","IML","NRS Level"]:
                assert col in headers, f"Missing column: {col}"
            print(f"      → {ws.max_row-1} skill row(s) in Current")
            # Check GE fill rate
            ge_col = headers.index("GE") + 1
            filled = sum(1 for r in range(2, ws.max_row+1) if ws.cell(r, ge_col).value)
            total  = ws.max_row - 1
            print(f"      → GE filled: {filled}/{total} rows")

    def _test_star_reading():
        ind  = os.path.join(TEST_DIR, "star_reading_individual.pdf")
        summ = os.path.join(TEST_DIR, "star_reading_summary.pdf")
        assert os.path.exists(ind),  f"Place STAR Reading individual PDF at: {ind}"
        assert os.path.exists(summ), f"Place STAR Reading summary PDF at: {summ}"
        from star_reading_parser import run_star_reading
        with tempfile.TemporaryDirectory() as tmp:
            out = os.path.join(tmp, "out.xlsx")
            run_star_reading(ind, summ, out)
            assert os.path.exists(out) and os.path.getsize(out) > 2000
            from openpyxl import load_workbook
            wb = load_workbook(out)
            assert "Current" in wb.sheetnames
            ws = wb["Current"]
            assert ws.max_row > 1
            headers = [ws.cell(1, c).value for c in range(1, ws.max_column+1)]
            for col in ["Student","Test Date","SS","IRL","NRS Level","GE"]:
                assert col in headers, f"Missing column: {col}"
            print(f"      → {ws.max_row-1} skill row(s) in Current")
            irl_col = headers.index("IRL") + 1
            irl_vals = [ws.cell(r, irl_col).value for r in range(2, ws.max_row+1)]
            irl_filled = sum(1 for v in irl_vals if v and str(v).strip())
            print(f"      → IRL filled: {irl_filled}/{ws.max_row-1} rows")

    check("TABE: parse folder → correct sheets",    _test_tabe)
    check("CLAS-E: parse folder → correct sheets",  _test_clase)
    check("STAR Math: parse + GE merge",            _test_star_math)
    check("STAR Reading: parse + GE merge",         _test_star_reading)

# ── Summary ───────────────────────────────────────────────────────────────────

passed = sum(1 for r in results if r[0] == PASS)
failed = sum(1 for r in results if r[0] == FAIL)
print(f"\n── Results: {passed} passed, {failed} failed ────────────────────────────────\n")

if failed:
    print("Failed tests:")
    for r in results:
        if r[0] == FAIL:
            print(f"  {FAIL} {r[1]}")
            if len(r) > 2: print(f"    {r[2]}")
    sys.exit(1)
else:
    print("All tests passed. Safe to build.\n")

# ── Instructions for --with-pdfs ──────────────────────────────────────────────
if not args.with_pdfs:
    print("""To test with real PDFs, create a test_data/ folder:

  test_data/
  ├── tabe/                          ← TABE individual PDFs here
  ├── clas_e/                        ← CLAS-E individual PDFs here
  ├── star_math_individual.pdf       ← STAR Math individual report
  ├── star_math_summary.pdf          ← STAR Math summary report
  ├── star_reading_individual.pdf    ← STAR Reading individual report
  └── star_reading_summary.pdf       ← STAR Reading summary report

Then run:  python test_parsers.py --with-pdfs
""")
