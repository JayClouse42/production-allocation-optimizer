#!/usr/bin/env python3
"""
frobozz_app.py  -  single entry point for the Frobozz Magic OP .exe (PyInstaller).

ONE .exe, three jobs, chosen by how it is launched:

  * (double-click / no args)  -> interactive menu: Optimize or Viewer
  * optimize | run | op       -> run the full optimization
                                 (prompts each user for their OWN Snowflake login)
  * viewer | serve            -> start the graph viewer at http://localhost:8765
  * --scenario ...            -> run a what-if recompute. This is used INTERNALLY
                                 by the viewer's "what-if" button (it re-launches
                                 this same .exe); you never type this yourself.

The real logic lives in the two original scripts, bundled alongside this file:
    Frobozz OP 1.py        the optimizer
    Frobozz GraphAPI.py    the viewer server
They are run with runpy so their behaviour is identical to running them with
plain Python - this launcher only routes to the right one.
"""
import os
import sys
import runpy


def _bundle_hint():
    """NEVER CALLED. It exists only so PyInstaller's static analyzer sees these
    imports and bundles the packages (and runs their official hooks). The real
    scripts import them at runtime via runpy, which the analyzer can't follow."""
    import numpy            # noqa: F401
    import scipy            # noqa: F401
    import scipy.optimize   # noqa: F401
    import pandas           # noqa: F401
    import openpyxl         # noqa: F401
    import flask            # noqa: F401
    import snowflake.connector  # noqa: F401


def _base_dir():
    """Folder holding the bundled scripts/assets: the PyInstaller temp-unpack
    dir when frozen, else this file's own folder."""
    return getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))


def _exe_dir():
    """Stable, writable folder: next to the .exe when frozen, else this folder."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


BASE = _base_dir()
OP_SCRIPT = os.path.join(BASE, "Frobozz OP 1.py")
API_SCRIPT = os.path.join(BASE, "Frobozz GraphAPI.py")


def _output_dir():
    """Where results are written: the user's LOCAL profile folder, never next to
    the .exe (which may sit on SharePoint / a read-only share). Override with the
    FROBOZZ_OUTPUT_DIR environment variable."""
    env = os.environ.get("FROBOZZ_OUTPUT_DIR", "").strip()
    if env:
        return env
    if getattr(sys, "frozen", False):
        return os.path.join(os.path.expanduser("~"), "Frobozz Magic OP")
    return os.path.dirname(os.path.abspath(__file__))


# Publish the output folder so BOTH the optimizer and the viewer agree on it,
# and make sure it exists.
os.environ["FROBOZZ_OUTPUT_DIR"] = _output_dir()
try:
    os.makedirs(os.environ["FROBOZZ_OUTPUT_DIR"], exist_ok=True)
except Exception:
    pass

# Let the bundled scripts import their loose siblings (offline_jde_stub, ...).
for _p in (BASE, _exe_dir()):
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
    asked - never silently stuck on stock defaults.  Weights stay at stock (tuning
    them needs the lead-planner password, which is a GUI-only step).  Returns a
    config path, 'DEFAULTS', or None (cancelled)."""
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
        m = re.search(r'\d+', raw or '')        # first digit run; ignores stray BOM/whitespace
        if m is None:                            # blank / Enter -> default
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
    """Pre-run control panel.  Tries the GRAPHICAL panel first; if it can't open
    (tkinter missing/not bundled, no display, or any error) it falls back to TEXT
    questions in the console so the planner is ALWAYS asked for division + mode.
    Returns a config path (run with those settings), 'DEFAULTS', or None (cancelled)."""
    print("  Opening pre-run control panel (division / mode / weights)...")
    try:
        from frobozz_control_panel import run_control_panel
        return run_control_panel()           # path (Run) or None (Cancel)
    except Exception as _e:
        print(f"\n  *** Graphical control panel could not open "
              f"({_e.__class__.__name__}: {_e}).")
        print("  *** Falling back to text questions so you can still choose:")
        return _console_prerun()


def run_optimizer(offline=False, show_panel=True):
    # offline=True forces the fabricated test data (sets OFFLINE=1 for this run
    # only, then restores, so a later live run from the same menu isn't stuck
    # offline). offline=False leaves the environment untouched -> live Snowflake
    # unless OFFLINE was already set in the shell.
    #
    # show_panel=True pops the pre-run control panel (weights / value / division).
    # Its config is TRANSIENT: applied to THIS run via FROBOZZ_RUN_CONFIG, then
    # cleared so the next run reverts to stock defaults.  --scenario passes False.
    _prev = os.environ.get("OFFLINE")
    if offline:
        os.environ["OFFLINE"] = "1"
    _cfg = None
    if show_panel:
        _res = _show_prerun_panel()
        if _res is None:                      # planner cancelled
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
        if _cfg:                              # transient: next run reverts to defaults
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


def run_viewer(open_browser=True):
    if open_browser:
        try:
            import threading
            import webbrowser
            threading.Timer(
                2.5, lambda: webbrowser.open("http://localhost:8765/")
            ).start()
        except Exception:
            pass
    _run(API_SCRIPT)


def _menu():
    while True:
        print()
        print("==================================================")
        print("        Frobozz Magic OP")
        print("==================================================")
        print("  1) Run optimization   (LIVE Snowflake - work data)")
        print("  2) Open the graph viewer   (http://localhost:8765)")
        print("  3) Run optimization on OFFLINE test data   (no Snowflake)")
        print("  q) Quit")
        try:
            choice = input("\n  Choose 1, 2, 3, or q:").strip().lower()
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
            run_viewer()
            return
        elif choice in ("q", "quit", "exit"):
            return
        else:
            print("  That was not 1, 2, or q.")


def main():
    argv = sys.argv[1:]
    low = [a.lower() for a in argv]

    # Internal: the viewer's what-if button re-launches this .exe with --scenario.
    # No pre-run panel here - it's an automated recompute, not a planner-initiated run.
    if "--scenario" in argv:
        run_optimizer(show_panel=False)
        return
    if any(a in ("offline", "--offline", "optimize-offline") for a in low):
        run_optimizer(offline=True)        # fabricated test data, no Snowflake
        return
    if any(a in ("optimize", "run", "op", "--optimize") for a in low):
        run_optimizer()
        return
    if any(a in ("viewer", "serve", "--viewer") for a in low):
        run_viewer()
        return
    # A bare folder/file path -> the viewer (it accepts a data-folder argument).
    if argv and (os.path.isdir(argv[0]) or argv[0].endswith(".json")):
        run_viewer()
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
    # Anything else -> viewer.
    run_viewer()


if __name__ == "__main__":
    main()