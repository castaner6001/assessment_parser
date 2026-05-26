# assessment_parser.spec
# Built with: pyinstaller assessment_parser.spec --clean --noconfirm
# Always build inside a clean venv (see build_mac.sh / build_windows.bat)

from PyInstaller.utils.hooks import collect_data_files, collect_submodules, collect_all

# ── Data files: only what's actually read from disk at runtime ────────────────
datas = []
datas += collect_data_files('pdfminer')    # CMap font data — essential for PDF parsing
datas += collect_data_files('openpyxl')   # built-in Excel styles XML
_pd_d, _pd_b, _pd_h = collect_all('pandas')
datas    += _pd_d
# (binaries handled below via Analysis)
datas += [('templates', 'templates')]      # our HTML UI
datas += [                                 # parser source files
    ('tabe_parser.py',         '.'),
    ('clas_e_parser.py',       '.'),
    ('star_math_parser.py',    '.'),
    ('star_reading_parser.py', '.'),
]

# ── Hidden imports: everything our code actually touches ──────────────────────
hiddenimports = [
    # pdfplumber + pdfminer (PDF parsing)
    *collect_submodules('pdfplumber'),
    *collect_submodules('pdfminer'),

    # cryptography — pdfminer uses it for encrypted PDFs
    *collect_submodules('cryptography'),

    # pandas — collect_all handles all internal deps
    *_pd_h,

    # openpyxl
    *collect_submodules('openpyxl'),

    # Flask stack
    'flask', 'flask.templating', 'flask.json', 'flask.json.provider',
    'jinja2', 'jinja2.ext', 'jinja2.loaders', 'jinja2.environment',
    'werkzeug', 'werkzeug.routing', 'werkzeug.routing.rules',
    'werkzeug.sansio.routing', 'werkzeug.serving', 'werkzeug.exceptions',
    'click', 'itsdangerous', 'waitress',

    # stdlib modules werkzeug/flask pull in at import time
    'http', 'http.server', 'http.client', 'http.cookiejar',
    'email', 'email.mime', 'email.mime.text', 'email.mime.multipart',
    'html', 'html.parser',

    # parser modules
    'tabe_parser', 'clas_e_parser', 'star_math_parser', 'star_reading_parser',
]

# ── Excludes: ONLY packages that are definitely not used ─────────────────────
# Rule: only exclude things that (a) we know aren't needed AND
#       (b) aren't transitive dependencies of pdfminer/flask/pandas.
#       When in doubt, leave it out of this list.
excludes = [
    # GUI / plotting — definitely not needed
    'matplotlib', 'matplotlib.pyplot', 'matplotlib.backends',
    'scipy', 'sklearn',
    'PIL', 'Pillow', 'cv2',
    'tkinter', '_tkinter',
    'PyQt5', 'PyQt6', 'PySide2', 'PySide6', 'wx',

    # Jupyter / IPython — not needed
    'IPython', 'jupyter', 'notebook', 'nbformat', 'nbconvert',
    'ipykernel', 'ipywidgets', 'traitlets', 'zmq',

    # Testing frameworks
    'pytest', 'unittest',

    # Pandas optional parts we don't use

    # Heavy data formats we don't use
    'numba', 'dask', 'numexpr', 'bottleneck',
    'pyarrow', 'fastparquet', 'tables', 'h5py',
    'xlrd', 'xlwt', 'odf',

    # Dev/debug tools
    'distutils', 'setuptools', 'pkg_resources',
    'docutils', 'pydoc', 'pdb', 'profile', 'cProfile',
    'curses', 'readline',
]

a = Analysis(
    ['app.py'],
    pathex=['.'],
    binaries=_pd_b,
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=excludes,
    noarchive=False,
    optimize=1,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='AssessmentParser',
    debug=False,
    strip=True,
    upx=False,
    console=True,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
