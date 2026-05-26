# Assessment Parser

Parses TABE 11/12, CLAS-E, STAR Math, and STAR Reading PDF reports
into formatted Excel workbooks. Runs as a local web app — open your
browser, upload PDFs, download the spreadsheet. Nothing leaves your machine.

---

## For end users (running the app)

### You received `AssessmentParserSetup.exe` (Windows installer)
1. Double-click `AssessmentParserSetup.exe`
2. Follow the installer prompts
3. Open **Assessment Parser** from the Start Menu or Desktop shortcut
4. Your browser opens at `http://localhost:5000`
5. Select your PDF files, click **Run Parser**, download the spreadsheet
6. Close the terminal window when done

> **Windows SmartScreen warning?** Click "More info" → "Run anyway".
> This appears because the installer is not code-signed, not because it is harmful.

### You received `AssessmentParser-Windows-Portable.exe`
1. Double-click the file
2. A terminal window opens briefly, then your browser opens at `http://localhost:5000`
3. Select your PDF files, click **Run Parser**, download the spreadsheet
4. Close the terminal window when done

### You received `AssessmentParser` (Mac)
1. **First time only:** right-click the file → **Open** → **Open**
   (This bypasses Gatekeeper for unsigned apps)
2. After that, double-click works normally

---

## For developers (building the executables)

### Prerequisites
- Python 3.10 or later: https://www.python.org/downloads/
- On Windows, check **"Add Python to PATH"** during install

### Build on Windows → produces `AssessmentParser.exe`
```
build_windows.bat
```

### Build on Mac → produces `AssessmentParser`
```
chmod +x build_mac.sh
./build_mac.sh
```

The output is in `dist/`. Distribute that single file — no installer, no Python needed.

---

## Automated builds via GitHub Actions

Push this repo to GitHub and the workflow in `.github/workflows/build.yml`
will build:

- `AssessmentParserSetup.exe` — recommended Windows installer
- `AssessmentParser-Windows-Portable.exe` — portable Windows app
- `AssessmentParser-Mac` — Mac executable

**To trigger a release build:**
1. Tag your commit: `git tag v1.0 && git push --tags`
2. Actions builds the Windows installer, portable Windows app, and Mac executable
3. Coworkers download from the Releases page

**To trigger a manual build (no tag needed):**
1. Go to your repo on GitHub
2. Actions → "Build Executables" → "Run workflow"
3. Download from the Artifacts section

---

## Running tests before building

```
python test_parsers.py
```

This verifies all imports, NRS logic, date parsing, and the Flask app.
To also test with real PDFs:

1. Create `test_data/` folder:
   ```
   test_data/
   ├── tabe/                          ← TABE individual PDFs
   ├── clas_e/                        ← CLAS-E individual PDFs
   ├── star_math_individual.pdf
   ├── star_math_summary.pdf
   ├── star_reading_individual.pdf
   └── star_reading_summary.pdf
   ```
2. Run: `python test_parsers.py --with-pdfs`

---

## Running in development mode (with Python installed)

```
pip install -r requirements.txt
python app.py
```

Opens at `http://localhost:5000`.

---

## Output guide

See the **Output Guide** tab inside the app for full column-by-column documentation.

Quick reference:

| Parser | Output file | Sheets |
|--------|-------------|--------|
| TABE 11/12 | `tabe_output.xlsx` | StudentLatestSummary, ReportSummary, Progress, DomainScores, SkillBullets, TestResults, Debug |
| CLAS-E | `clas_e_output.xlsx` | Summary, Progress, DomainScores, SkillBullets, TestResults, Debug |
| STAR Math | `star_math_output.xlsx` | Current |
| STAR Reading | `star_reading_output.xlsx` | Current |

---

## Troubleshooting

**Port 5000 in use** — edit `app.py`, change `PORT = 5000` to `PORT = 5001`
and rebuild.

**"No student data extracted"** — verify the PDFs are the correct report type
for the parser you selected. TABE and CLAS-E PDFs are not interchangeable.

**Blank GE column (STAR reports)** — the parser matches students by name + date
between the two PDFs. Check that names are spelled the same in both reports.

**Partial data / missing rows** — check the **Debug** sheet in the output workbook.
It lists every warning with the source PDF filename and student name.
