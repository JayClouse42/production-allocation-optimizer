# -*- mode: python ; coding: utf-8 -*-
#
# PyInstaller spec for the Frobozz Brain Analytics single-file .exe.
#
#   Build:   python -m PyInstaller --noconfirm --clean frobozz_brain.spec
#   (or just run build_brain_exe.bat, which installs PyInstaller first)
#
# This mirrors the original frobozz.spec but:
#   * entry point is frobozz_brain_app.py (menu option 2 -> the UNIFIED viewer),
#   * it ALSO collects networkx + community (python-louvain), the brain deps,
#   * it bundles the project TREE preserving layout so the viewer finds the
#     `brain` package at HERE/.. and the config at ../config/ exactly as on disk:
#         BASE/unified_viewer/  (scripts + html + offline data + cytoscape)
#         BASE/brain/           (the connectomics package)
#         BASE/config/          (always_available_extra.txt)
#
# The optimizer + viewer are executed via runpy as DATA files (they keep their
# original names, which aren't valid Python module names), so PyInstaller's import
# analysis can't discover THEIR third-party imports - we pull them in wholesale.

import os
from PyInstaller.utils.hooks import collect_all

HERE = os.path.abspath(os.getcwd())

# Packages the optimizer / viewer / brain package / offline stub import at runtime.
_PKGS = [
    # scientific + web stack
    "numpy", "scipy", "pandas", "openpyxl", "flask", "werkzeug", "jinja2",
    "click", "itsdangerous", "markupsafe",
    # brain analytics (NEW vs the original build)
    "networkx", "community",
    # Snowflake connector and its dependency tree
    "snowflake", "snowflake.connector",
    "pyarrow", "cryptography", "OpenSSL", "asn1crypto", "cffi",
    "jwt", "keyring", "certifi", "pytz", "charset_normalizer",
    "pkg_resources",
]

datas, binaries, hiddenimports = [], [], []
for _pkg in _PKGS:
    try:
        _d, _b, _h = collect_all(_pkg)
        datas += _d
        binaries += _b
        hiddenimports += _h
    except Exception as _e:  # a package may legitimately be absent; keep going
        print(f"[frobozz_brain.spec] collect_all({_pkg!r}) skipped: {_e}")

# ---------------------------------------------------------------------------
# tkinter for the pre-run CONTROL PANEL.  tkinter is imported ONLY inside
# frobozz_control_panel.py, which PyInstaller runs as a runpy'd sibling it never
# statically analyzes - so without this it never sees `import tkinter`, skips the
# Tcl/Tk runtime, and the panel dies at run time with "No module named 'tkinter'"
# then drops to the text fallback.  Naming _tkinter puts it in the module graph,
# which fires PyInstaller's built-in hook-_tkinter that bundles the Tcl/Tk DLLs
# and library folders.
# ---------------------------------------------------------------------------
hiddenimports += [
    "tkinter", "_tkinter", "tkinter.ttk", "tkinter.messagebox",
    "tkinter.simpledialog", "tkinter.font", "tkinter.filedialog",
    "tkinter.scrolledtext", "tkinter.commondialog",
]

# ---------------------------------------------------------------------------
# TRIM THE BUNDLE  -  drop never-imported tests / __pycache__ / type stubs so the
# "Building PKG (CArchive)" compress step isn't spending minutes on dead weight.
# Only never-imported files are dropped, so this cannot change behaviour.
# ---------------------------------------------------------------------------
_JUNK_DIRS = {"tests", "test", "testing", "__pycache__",
              "docs", "examples", "benchmarks", "_pyinstaller"}
_JUNK_EXTS = (".pyi", ".pyc", ".pyo")


def _keep(entry):
    src = str(entry[0]).replace("\\", "/")
    if {p.lower() for p in src.split("/")} & _JUNK_DIRS:
        return False
    return not src.lower().endswith(_JUNK_EXTS)


def _mb(entries):
    t = 0
    for e in entries:
        try:
            t += os.path.getsize(e[0])
        except OSError:
            pass
    return t / 1e6


_before_n, _before_mb = len(datas) + len(binaries), _mb(datas) + _mb(binaries)
datas = [d for d in datas if _keep(d)]
binaries = [b for b in binaries if _keep(b)]
_after_n, _after_mb = len(datas) + len(binaries), _mb(datas) + _mb(binaries)
print(f"[frobozz_brain.spec] bundle trimmed: {_before_n:,} files / {_before_mb:,.0f} MB "
      f"-> {_after_n:,} files / {_after_mb:,.0f} MB "
      f"(dropped {_before_mb - _after_mb:,.0f} MB of tests/pycache/stubs)")

# ---------------------------------------------------------------------------
# Bundle the project TREE, preserving the on-disk layout so the viewer's relative
# paths (import brain from HERE/.., config from ../config) resolve unchanged.
# (Generated outputs - optimizer_graph.json, optimizer_state.pkl - are NOT
# bundled; the .exe writes those to ~/Frobozz Brain Analytics at run time.)
# ---------------------------------------------------------------------------
_TREE = [
    ("unified_viewer", ["brain_graphapi.py", "Frobozz OP 1.py",
                        "frobozz_control_panel.py", "graph_viewer.html",
                        "offline_jde_stub.py", "offline_data.xlsx",
                        "cytoscape.min.js"]),
    ("brain", ["__init__.py", "schema.py", "loader.py", "communities.py",
               "higher_order.py", "spectral.py", "persistence.py", "lesion.py",
               "influence.py", "estimate.py"]),
    ("config", ["always_available_extra.txt"]),
    # Anonymized portfolio dataset - baked in so menu option 2 opens straight to it
    # (brain_graphapi.find_data_file() prefers <bundle>/data_demo/optimizer_graph.json).
    ("data_demo", ["optimizer_graph.json"]),
]
for _dest, _files in _TREE:
    for _f in _files:
        _src = os.path.join(HERE, _dest, _f)
        if os.path.exists(_src):
            datas.append((_src, _dest))
        else:
            print(f"[frobozz_brain.spec] WARNING: '{_dest}/{_f}' not found - skipping")

block_cipher = None

a = Analysis(
    ["frobozz_brain_app.py"],
    pathex=[HERE],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # tkinter is REQUIRED by the pre-run control panel - do NOT exclude it.
    excludes=["matplotlib", "PyQt5", "PySide2", "PySide6",
              "IPython", "notebook", "pytest"],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name="FrobozzBrainAnalytics",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,                 # UPX often trips AV/SmartScreen; keep it off
    runtime_tmpdir=None,
    console=True,              # planners see the menu + credential prompt + progress
    disable_windowed_traceback=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
