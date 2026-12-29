#!/usr/bin/env python3
"""
frobozz_brain_app.py  -  single entry point for the Frobozz Brain Analytics .exe.

A stand-alone TWIN of the original Frobozz Magic OP launcher, with two differences:

  * menu option 2 opens the UNIFIED viewer (brain_graphapi.py) at
    http://localhost:8791  -  the full original viewer PLUS the connectomics
    brain toggles (community modules / spectral / lesion).  It runs on 8791, not
    8765, so it can run at the same time as the original and never collide.
  * results are written to an ISOLATED output folder (~/Frobozz Brain Analytics),
    so running this .exe can never overwrite the original's optimizer_graph.json.

ONE .exe, three jobs, chosen by how it is launched:

  * (double-click / no args)  -> interactive menu: Optimize or Unified viewer
  * optimize | run | op       -> run the full optimization (LIVE)
  * viewer | serve            -> start the unified viewer at http://localhost:8791
  * offline | --offline       -> run the optimization on fabricated OFFLINE data
  * --scenario ...            -> a what-if recompute, used INTERNALLY by the
                                 viewer's what-if button (you never type this).

The real logic lives in the bundled scripts under ./unified_viewer/:
    Frobozz OP 1.py        the optimizer (unchanged copy)
    brain_graphapi.py      the unified viewer server (original GraphAPI + brain)
They are run with runpy so their behaviour is identical to plain Python; this
launcher only routes to the right one and pins the output folder + sys.path.
"""
import os
import sys
import runpy

# Windows-console safety (user 2026-09-17: "the command window keeps crashing").  A Windows console
# uses a legacy OEM codepage (cp437/cp850) that cannot encode em-dashes / arrows / lambda / other
# Unicode we print at startup - and an un-encodable character makes print() raise UnicodeEncodeError,
# which (unhandled) closes the whole window before anything is readable.  Re-encode stdout/stderr as
# UTF-8 with errors='replace' so a stray glyph is shown as '?', never a crash.  Guarded: if the stream
# can't be reconfigured (windowed mode / None), just carry on.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass


def _bundle_hint():
    """NEVER CALLED. Exists only so PyInstaller's static analyzer sees these
    imports and bundles the packages. The real scripts import them at runtime
    via runpy, which the analyzer can't follow.  networkx + community are the
    NEW brain-analytics deps the original build did not need."""
    import numpy            # noqa: F401
    import scipy            # noqa: F401
    import scipy.optimize   # noqa: F401
    import pandas           # noqa: F401
    import openpyxl         # noqa: F401
    import flask            # noqa: F401
    import networkx         # noqa: F401
    import community        # noqa: F401  (python-louvain)
    import snowflake.connector  # noqa: F401


def _base_dir():
    """Folder holding the bundled tree (unified_viewer/, brain/, config/): the
    PyInstaller temp-unpack dir when frozen, else this file's own folder."""
    return getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))


def _exe_dir():
    """Stable, writable folder: next to the .exe when frozen, else this folder."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


BASE = _base_dir()
VIEWER_DIR = os.path.join(BASE, "unified_viewer")
OP_SCRIPT = os.path.join(VIEWER_DIR, "Frobozz OP 1.py")
API_SCRIPT = os.path.join(VIEWER_DIR, "brain_graphapi.py")


def _output_dir():
    """Where results are written: an ISOLATED local folder, never the original's
    ~/Frobozz Magic OP and never next to the .exe (which may sit on SharePoint).
    Override with the FROBOZZ_OUTPUT_DIR environment variable."""
    env = os.environ.get("FROBOZZ_OUTPUT_DIR", "").strip()
    if env:
        return env
    return os.path.join(os.path.expanduser("~"), "Frobozz Brain Analytics")


# Publish the output folder so BOTH the optimizer and the viewer agree on it,
# and make sure it exists.
os.environ["FROBOZZ_OUTPUT_DIR"] = _output_dir()
try:
    os.makedirs(os.environ["FROBOZZ_OUTPUT_DIR"], exist_ok=True)
except Exception:
    pass

# Let the bundled scripts import their loose siblings (offline_jde_stub,
# frobozz_control_panel) from unified_viewer/, and the `brain` package from BASE.
for _p in (VIEWER_DIR, BASE, _exe_dir()):
    if _p and _p not in sys.path:
        sys.path.insert(0, _p)


def _run(script):
    if not os.path.exists(script):
        print(f"ERROR: bundled script not found: {script}")
        raise SystemExit(2)
    runpy.run_path(script, run_name="__main__")


def _console_prerun():
    """Text-mode pre-run questions (DIVISION + objective MODE) asked right in the
    console.  Used whenever the graphical panel can't open, so the planner is ALWAYS
    asked - never silently stuck on stock defaults.  Returns a config path,
    'DEFAULTS', or None (cancelled)."""
    try:
        from frobozz_control_panel import (write_run_config, DIVISIONS, MODES,
                                           WEIGHT_INFO)
    except Exception as _e:
        print(f"  (control panel module not found: {_e}; using stock defaults)")
        return 'DEFAULTS'

    import re

    def _pick(title, options, default_idx=0):
        print(f"\n  {title}")
        for i, (_code, label) in enumerate(options):
            print(f"    {i}) {label}{'   <- default' if i == default_idx else ''}")
        try:
            raw = input(f"  Choose 0-{len(options) - 1} [Enter = {default_idx}]: ")
        except (EOFError, KeyboardInterrupt):
            return None
        m = re.search(r'\d+', raw or '')
        if m is None:
            return options[default_idx][0]
        n = int(m.group())
        if 0 <= n < len(options):
            return options[n][0]
        print(f"    {n} is out of range - using the default.")
        return options[default_idx][0]

    print("\n  ----- Pre-run setup (text mode) -----")
    div = _pick("DIVISION to run  (the standalone division runs alone):", DIVISIONS, 0)
    if div is None:
        return None
    mode = _pick("OBJECTIVE MODE:", MODES, 0)
    if mode is None:
        return None
    try:
        path = write_run_config(div, {k: 50 for k, *_ in WEIGHT_INFO}, 0, mode)
    except Exception as _e:
        print(f"  (could not write run config: {_e}; using stock defaults)")
        return 'DEFAULTS'
    print(f"  -> division='{dict(DIVISIONS).get(div, div) or 'All'}', "
          f"mode='{dict(MODES).get(mode, mode) or 'Fill rate'}'\n")
    return path


def _show_prerun_panel():
    """Pre-run control panel.  Tries the GRAPHICAL panel first; falls back to TEXT
    questions if it can't open.  Returns a config path, 'DEFAULTS', or None."""
    print("  Opening pre-run control panel (division / mode / weights)...")
    try:
        from frobozz_control_panel import run_control_panel
        return run_control_panel()
    except Exception as _e:
        print(f"\n  *** Graphical control panel could not open "
              f"({_e.__class__.__name__}: {_e}).")
        print("  *** Falling back to text questions so you can still choose:")
        return _console_prerun()


def run_optimizer(offline=False, show_panel=True):
    # offline=True forces the fabricated test data (sets OFFLINE=1 for this run
    # only, then restores).  show_panel=True pops the pre-run control panel; its
    # config is TRANSIENT (applied via FROBOZZ_RUN_CONFIG, then cleared).
    _prev = os.environ.get("OFFLINE")
    if offline:
        os.environ["OFFLINE"] = "1"
    _cfg = None
    if show_panel:
        _res = _show_prerun_panel()
        if _res is None:
            print("  Run cancelled - back to the menu.")
            if offline and _prev is None:
                os.environ.pop("OFFLINE", None)
            return
        if _res != 'DEFAULTS':
            _cfg = _res
            os.environ["FROBOZZ_RUN_CONFIG"] = _cfg
    try:
        _run(OP_SCRIPT)
    finally:
        if _cfg:
            os.environ.pop("FROBOZZ_RUN_CONFIG", None)
            try:
                os.remove(_cfg)
            except Exception:
                pass
        if offline:
            if _prev is None:
                os.environ.pop("OFFLINE", None)
            else:
                os.environ["OFFLINE"] = _prev


def run_viewer(open_browser=True, data_dir=None):
    # data_dir=None  -> the viewer's default: the baked-in ANONYMIZED data_demo.
    # data_dir=<folder> -> serve THAT folder's optimizer_graph.json instead (passed as
    # argv[1], which overrides data_demo in find_data_file) - lets you view the OFFLINE
    # test output without touching, or being overwritten by, the anonymized set.
    if open_browser:
        try:
            import threading
            import webbrowser
            threading.Timer(
                2.5, lambda: webbrowser.open("http://localhost:8791/")
            ).start()
        except Exception:
            pass
    _saved_argv = sys.argv
    try:
        sys.argv = [API_SCRIPT] + ([data_dir] if data_dir else [])
        _run(API_SCRIPT)
    finally:
        sys.argv = _saved_argv


def _menu():
    while True:
        print()
        print("==================================================")
        print("        Frobozz Brain Analytics")
        print("==================================================")
        print("  1) Run optimization   (LIVE Snowflake - work data)")
        print("  2) Open the viewer - ANONYMIZED demo dataset   (http://localhost:8791)")
        print("  3) Run optimization on OFFLINE test data   (small dummy set, no Snowflake)")
        print("  4) Open the viewer - OFFLINE test output   (http://localhost:8791)")
        print("  q) Quit")
        try:
            choice = input("\n  Choose 1, 2, 3, 4, or q:").strip().lower()
        except (EOFError, KeyboardInterrupt):
            return
        if choice in ("1", "optimize", "o"):
            try:
                run_optimizer()
            except SystemExit:
                pass
            print("\n  Optimization step finished. Back to the menu.")
        elif choice in ("3", "offline"):
            try:
                run_optimizer(offline=True)
            except SystemExit:
                pass
            print("  Offline test run finished. Back to the menu.")
        elif choice in ("2", "viewer", "v"):
            run_viewer()   # anonymized demo dataset (baked-in data_demo)
            return
        elif choice in ("4",):
            _dummy = os.path.join(os.environ.get("FROBOZZ_OUTPUT_DIR", ""), "OP output")
            if os.path.exists(os.path.join(_dummy, "optimizer_graph.json")):
                run_viewer(data_dir=_dummy)   # the OFFLINE test output, in its own file
                return
            print("  No offline output found yet - run option 3 first; it writes to:")
            print(f"    {os.path.join(_dummy, 'optimizer_graph.json')}")
        elif choice in ("q", "quit", "exit"):
            return
        else:
            print("  That was not 1, 2, 3, 4, or q.")


def main():
    argv = sys.argv[1:]
    low = [a.lower() for a in argv]

    # Internal: the viewer's what-if button re-launches this .exe with --scenario.
    if "--scenario" in argv:
        run_optimizer(show_panel=False)
        return
    if any(a in ("offline", "--offline", "optimize-offline") for a in low):
        run_optimizer(offline=True)
        return
    if any(a in ("optimize", "run", "op", "--optimize") for a in low):
        run_optimizer()
        return
    if any(a in ("viewer", "serve", "--viewer") for a in low):
        run_viewer()
        return
    # A bare folder/file path -> the viewer, SERVING THAT folder (user 2026-09-16: forward the path so
    # `exe "<...>\OP output"` opens the offline output, like menu 4; previously the path was ignored and
    # it silently served the anonymized demo).
    if argv and (os.path.isdir(argv[0]) or argv[0].endswith(".json")):
        run_viewer(data_dir=argv[0])
        return
    # No args: menu if we have a real console, otherwise just serve the viewer.
    if not argv:
        try:
            if sys.stdin is not None and sys.stdin.isatty():
                _menu()
            else:
                run_viewer()
        except Exception:
            run_viewer()
        return
    run_viewer()


if __name__ == "__main__":
    # Keep the window OPEN on any crash so the error is READABLE (user 2026-09-17): an unhandled
    # exception otherwise prints "Failed to execute script" and the console closes instantly, so the
    # planner just sees it "crash" with no way to tell why.  Show the traceback and wait for Enter.
    try:
        main()
    except SystemExit:
        raise
    except BaseException:
        import traceback
        print("\n" + "=" * 62)
        print("*** The app hit an error and could not continue:")
        traceback.print_exc()
        print("=" * 62)
        try:
            input("\nPress Enter to close this window... ")
        except Exception:
            pass
        sys.exit(1)
