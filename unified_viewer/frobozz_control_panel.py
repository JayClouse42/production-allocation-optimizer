# -*- coding: utf-8 -*-
"""
Frobozz Magic OP - Pre-Run Control Panel
========================================
A pop-up shown before an optimizer run.  Lets a planner:
  - choose the DIVISION to run (the standalone division alone, the others together, or All),
  - adjust the Lagrangian weight sliders (0-100, 50 = stock default) and a Value weight.

Settings are TRANSIENT: the panel writes a per-run JSON and points the optimizer at it
via FROBOZZ_RUN_CONFIG.  It is NOT remembered - the next run reverts to stock defaults
unless the panel is used again.

The UI logic (run_control_panel) needs a display; the config/defaults helpers below are
pure and unit-testable.
"""
import os
import json
import hashlib
import tempfile

# ---------------------------------------------------------------- weights metadata
# (key, label, one-line explanation)  - the explanation is shown under each slider.
WEIGHT_INFO = [
    ('kinetic_mass',      'Kinetic mass',
     'Jitter / whipsaw. Higher = smoother, steadier production; lower = more reactive '
     '(line ramps up and down faster).'),
    ('shortage_penalty',  'Shortage penalty',
     'How hard to chase unmet demand. Higher = fill short orders more aggressively, '
     'even at some cost; lower = relax on shorts.'),
    ('inventory_cost',    'Inventory cost',
     'Penalty for building stock early. Higher = leaner (build just-in-time); '
     'lower = allow more pre-build.'),
    ('component_overuse', 'Component over-use',
     'Penalty for tying up more of a material than a WO actually needs. Higher = '
     'tighter sharing of scarce material.'),
    ('change_cost',       'Change cost',
     'Cost of turning on an overage work order. Higher = fewer plan changes; '
     'lower = freer to add/grow WOs.'),
    # NOTE (user 2026-10-04): there is deliberately NO "WIP conservation" slider.  Kirchhoff mass
    # balance (made == used, nothing created/destroyed) is a HARD physical law, never a planner
    # dial - it is enforced unconditionally in field_a (pools clamp at max(0, total-used)) and the
    # post-flow audit (always 0 over-pull / 0 greener).  The old slider only scaled a Stage-2
    # Lagrangian SEARCH penalty and could NOT affect the final plan's conservation (proven: forcing
    # it to 0 leaves the plan byte-identical and the audit clean), so exposing it as "WIP
    # conservation" falsely implied conservation was negotiable.  The Stage-2 penalty stays pinned
    # at its internal default (OP ~1125); it is not a user control.
]
VALUE_INFO = (
    'Value weight',
    'Prioritise by TOTAL DOLLAR VALUE of demand, not just quantity. 0 = pure quantity '
    '(today); higher = a high-$ order (e.g. $10,000) outranks a high-volume low-$ order '
    '(e.g. $500) for scarce material.')

# SITE DIVISIONS: left value is passed to the optimizer (must match its division LABELS +
# the offline stub); right text is what the planner sees. Replace to match YOUR divisions.
DIVISIONS = [('', 'All divisions'), ('DIV1', 'Division 1 (runs alone)'),
             ('OTHERS', 'Other divisions (DIV2 / DIV3 / DIV4, run together)')]

MODES = [('', 'Fill rate  (default - maximize units/orders filled)'),
         ('high_value',    'High value  (fill the priciest items first)'),
         ('profit_minded', 'Profit minded  (fill the best-margin items first)')]

# ---------------------------------------------------------------- mode -> weight presets
# Selecting an objective MODE in the panel SNAPS every Lagrangian weight slider to that
# mode's preset, so a planner can SEE (and run) what the mode emphasizes (user 2026-06-21).
# Values are 0-100 (50 = stock-neutral); '__value__' is the Value weight (0 = pure quantity).
# These are intentionally EASY TO TUNE - edit the numbers to change what each mode does.
#   Fill rate ('')   -> stock-neutral, so the default run is unchanged.
#   High value       -> strongly prioritize $ revenue; ration scarce material to high-$ orders.
#   Profit minded    -> prioritize margin; a touch leaner on pre-build (higher inventory cost).
# Keys MUST match WEIGHT_INFO keys (+ '__value__'); _apply_mode_preset only sets keys it finds.
MODE_PRESETS = {
    '': {  # Fill rate (default) - matches the stock slider defaults
        'kinetic_mass': 50, 'shortage_penalty': 50, 'inventory_cost': 50,
        'component_overuse': 50, 'change_cost': 50,
        '__value__': 0,
    },
    'high_value': {
        'kinetic_mass': 50, 'shortage_penalty': 60, 'inventory_cost': 50,
        'component_overuse': 70, 'change_cost': 50,
        '__value__': 85,
    },
    'profit_minded': {
        'kinetic_mass': 50, 'shortage_penalty': 55, 'inventory_cost': 60,
        'component_overuse': 70, 'change_cost': 50,
        '__value__': 80,
    },
}


# ---------------------------------------------------------------- pure helpers
def hash_password(pw):
    return hashlib.sha256(('frobozz::' + str(pw)).encode('utf-8')).hexdigest()


# Public build: the weight-tuning password gate has been removed - the panel opens fully
# unlocked and any planner can tune the sliders.  No password ships with the code; the
# load/save_password_hash helpers below are kept only as generic, unused utilities.
DEFAULT_PASSWORD_HASH = None


def _secret_path():
    base = (os.environ.get('FROBOZZ_OUTPUT_DIR', '').strip()
            or os.path.join(os.path.expanduser('~'), 'Frobozz Magic OP'))
    try:
        os.makedirs(base, exist_ok=True)
    except Exception:
        base = tempfile.gettempdir()
    return os.path.join(base, 'frobozz_panel_secret.json')


def load_password_hash():
    p = _secret_path()
    if os.path.exists(p):
        try:
            with open(p, 'r', encoding='utf-8-sig') as f:
                _h = (json.load(f) or {}).get('password_hash')
                if _h:
                    return _h
        except Exception:
            pass
    return DEFAULT_PASSWORD_HASH   # None in this public build (no password gate)


def save_password_hash(pw_hash):
    try:
        with open(_secret_path(), 'w', encoding='utf-8') as f:
            json.dump({'password_hash': pw_hash}, f)
        return True
    except Exception:
        return False


# ---- Saved default weights (user 2026-06-22): a lead planner can set the standing DEFAULTS the
# panel opens with, not just tune for one run.  Persisted next to the secret file; loaded on open.
def _defaults_path():
    base = (os.environ.get('FROBOZZ_OUTPUT_DIR', '').strip()
            or os.path.join(os.path.expanduser('~'), 'Frobozz Magic OP'))
    try:
        os.makedirs(base, exist_ok=True)
    except Exception:
        base = tempfile.gettempdir()
    return os.path.join(base, 'frobozz_panel_defaults.json')


def load_saved_defaults():
    """Return {weight_key: 0-100} the lead planner saved as defaults, or None."""
    p = _defaults_path()
    if os.path.exists(p):
        try:
            with open(p, 'r', encoding='utf-8-sig') as f:
                w = (json.load(f) or {}).get('weights') or {}
            if isinstance(w, dict) and w:
                return {str(k): int(v) for k, v in w.items()}
        except Exception:
            return None
    return None


def save_defaults(weights):
    """Persist {weight_key: 0-100} as the standing panel defaults.

    MERGES into the existing file rather than overwriting it, so any other key already on disk
    survives a weights save."""
    try:
        _cur = {}
        _p = _defaults_path()
        if os.path.exists(_p):
            try:
                with open(_p, 'r', encoding='utf-8-sig') as f:
                    _cur = json.load(f) or {}
            except Exception:
                _cur = {}
        _cur['weights'] = {str(k): int(v) for k, v in (weights or {}).items()}
        with open(_p, 'w', encoding='utf-8') as f:
            json.dump(_cur, f, indent=2)
        return True
    except Exception:
        return False


def set_lead_password():
    """Admin step: set or replace the lead-planner password (console, no echo).
    If a password already exists it must be entered first - so a regular user can't
    silently overwrite it.  Run via:  FrobozzMagicOP.exe --set-password."""
    import getpass
    cur = load_password_hash()
    if cur:
        old = getpass.getpass('Current lead-planner password: ')
        if hash_password(old) != cur:
            print('  Incorrect current password - aborted.'); return False
    pw1 = getpass.getpass('New lead-planner password: ')
    if not pw1:
        print('  Empty password - aborted.'); return False
    if getpass.getpass('Re-enter new password: ') != pw1:
        print('  Passwords did not match - aborted.'); return False
    if save_password_hash(hash_password(pw1)):
        print('  Lead-planner password saved:', _secret_path()); return True
    print('  Failed to save the password.'); return False


def write_run_config(division, weight_sliders, value_slider, mode='',
                     daily_spread=True, daily_reclaim=False, alloc_temp=100,
                     commit_lock=100, so_priority=100, freeze_days=7):
    """Write a transient per-run config and return its path.
    weight_sliders: {key: 0-100}; value_slider: 0-100; division: '', 'DIV1', 'OTHERS';
    mode: '', 'high_value', 'profit_minded' (objective MODE).
    daily_spread: distribute WO production daily over its run window (hydraulic timing).
    daily_reclaim: OPT-IN daily reclamation mode (default off = stable committed plan).
    alloc_temp: lambda-allocation sharpness slider 0-100-200 (100 = full Lagrangian/today;
                0 = greedy winner-take-all; 200 = lambda nullified, even split).
    commit_lock: how hard JDE's existing commitments (F3111 QNTA) hold their supply. 100 = HARD LOCK
                (default = today: committed WOs draw first, above the fill objective); 0 = OFF
                (commitment ignored, optimize freely); 1-99 = SOFT (a bias fill can overcome).
    NOTE: supply exceptions (force-available / use-stranded-plant) are deliberately NOT here -
    they are post-run, graph-driven what-ifs applied from the cascade side panel once a planner
    SEES the bottleneck (you don't know what to override before the data is run)."""
    cfg = {
        'weights':       {k: int(v) for k, v in (weight_sliders or {}).items()},
        'value_weight':  int(value_slider or 0),
        'division':      str(division or '').strip().upper(),
        'mode':          str(mode or '').strip().lower(),
        'daily_spread':  bool(daily_spread),
        'daily_reclaim': bool(daily_reclaim),
        'alloc_temp':    int(alloc_temp),
        'commit_lock':   int(commit_lock),
        'so_priority':   int(so_priority),
        'freeze_days':   int(freeze_days),
    }
    fd, path = tempfile.mkstemp(prefix='frobozz_runcfg_', suffix='.json')
    with os.fdopen(fd, 'w', encoding='utf-8') as f:
        json.dump(cfg, f, indent=2)
    return path


# ---------------------------------------------------------------- the UI
def run_control_panel(parent=None):
    """Show the panel. Returns the path to a written run-config JSON, or None if the
    planner cancelled.  Requires a display (tkinter)."""
    import tkinter as tk
    from tkinter import messagebox, simpledialog, ttk

    state = {'path': None, 'unlocked': False}
    win = tk.Toplevel(parent) if parent is not None else tk.Tk()
    win.title('Frobozz Magic OP  -  Pre-Run Control')
    win.configure(bg='#10162b')
    PAD = dict(padx=10, pady=4)

    def _lbl(parent_, text, **kw):
        kw.setdefault('bg', '#10162b')   # let callers override fg/bg without colliding with
        kw.setdefault('fg', '#e8edf7')   # the defaults (was 'multiple values for fg')
        return tk.Label(parent_, text=text, **kw)

    # Scrollable body (user 2026-06-22: panel was too tall to reach the Run button on smaller
    # screens).  All settings go in `body`, which scrolls inside a canvas; the Run/Cancel bar is
    # pinned OUTSIDE the scroll area (in _btnbar) so it is always reachable.  Window height is
    # capped to ~88% of the screen below.
    _btnbar = tk.Frame(win, bg='#0c1124')
    _btnbar.pack(side='bottom', fill='x')              # reserve the bottom BEFORE the canvas
    _scrollwrap = tk.Frame(win, bg='#10162b')
    _scrollwrap.pack(side='top', fill='both', expand=True)
    _canvas = tk.Canvas(_scrollwrap, bg='#10162b', highlightthickness=0)
    _vsb = ttk.Scrollbar(_scrollwrap, orient='vertical', command=_canvas.yview)
    _canvas.configure(yscrollcommand=_vsb.set)
    _vsb.pack(side='right', fill='y')
    _canvas.pack(side='left', fill='both', expand=True)
    body = tk.Frame(_canvas, bg='#10162b')
    _body_win = _canvas.create_window((0, 0), window=body, anchor='nw')
    body.bind('<Configure>', lambda e: _canvas.configure(scrollregion=_canvas.bbox('all')))
    _canvas.bind('<Configure>', lambda e: _canvas.itemconfigure(_body_win, width=e.width))
    def _on_wheel(e):
        _canvas.yview_scroll(int(-1 * (e.delta / 120)), 'units')
    _canvas.bind('<Enter>', lambda e: _canvas.bind_all('<MouseWheel>', _on_wheel))
    _canvas.bind('<Leave>', lambda e: _canvas.unbind_all('<MouseWheel>'))

    _lbl(body, 'Pre-Run Control', font=('Segoe UI', 15, 'bold'), fg='#7aa2ff').pack(anchor='w', **PAD)
    _lbl(body, 'Stock defaults are shown. Choose a division to run; unlock to tune the\n'
              'weights (lead planner only). Settings apply to THIS run only.',
         font=('Segoe UI', 9), fg='#9fb0d0', justify='left').pack(anchor='w', padx=10)

    # -- Division ------------------------------------------------------------
    divbox = tk.LabelFrame(body, text=' Division to run ', bg='#10162b', fg='#cfe',
                           font=('Segoe UI', 10, 'bold'))
    divbox.pack(fill='x', **PAD)
    div_var = tk.StringVar(value='')
    for code, label in DIVISIONS:
        tk.Radiobutton(divbox, text=label, value=code, variable=div_var, bg='#10162b',
                       fg='#e8edf7', selectcolor='#1a2550', activebackground='#10162b',
                       font=('Segoe UI', 10)).pack(anchor='w', padx=12, pady=1)

    # -- Objective mode ------------------------------------------------------
    modebox = tk.LabelFrame(body, text=' Objective mode ', bg='#10162b', fg='#cfe',
                            font=('Segoe UI', 10, 'bold'))
    modebox.pack(fill='x', **PAD)
    mode_var = tk.StringVar(value='')
    for code, label in MODES:
        tk.Radiobutton(modebox, text=label, value=code, variable=mode_var, bg='#10162b',
                       fg='#e8edf7', selectcolor='#1a2550', activebackground='#10162b',
                       font=('Segoe UI', 10)).pack(anchor='w', padx=12, pady=1)
    _lbl(modebox, 'Selecting a mode snaps the weights below to its preset '
                  '(unlock to fine-tune from there).',
         font=('Segoe UI', 8), fg='#8da0c4', justify='left').pack(anchor='w', padx=12, pady=(2, 4))

    # -- Hydraulic timing (daily distribution + opt-in daily reclamation) ----
    hbox = tk.LabelFrame(body, text=' Hydraulic timing ', bg='#10162b', fg='#cfe',
                         font=('Segoe UI', 10, 'bold'))
    hbox.pack(fill='x', **PAD)
    spread_var  = tk.BooleanVar(value=True)
    reclaim_var = tk.BooleanVar(value=False)
    tk.Checkbutton(hbox, text='Distribute production daily over each WO window',
                   variable=spread_var, bg='#10162b', fg='#e8edf7', selectcolor='#1a2550',
                   activebackground='#10162b', font=('Segoe UI', 10)).pack(anchor='w', padx=12, pady=1)
    tk.Checkbutton(hbox, text='Daily reclamation mode  (re-point uncommitted supply - experimental)',
                   variable=reclaim_var, bg='#10162b', fg='#e8edf7', selectcolor='#1a2550',
                   activebackground='#10162b', font=('Segoe UI', 10)).pack(anchor='w', padx=12, pady=1)
    _lbl(hbox, 'Daily reclamation is OFF by default - the normal plan stays the stable, committed '
               'plan.  Turn it on to A/B "with vs without daily reclamation".',
         font=('Segoe UI', 8), fg='#8da0c4', justify='left').pack(anchor='w', padx=12, pady=(2, 4))

    # (No display options here.  Some things are not for the control panel.  Ctrl+Shift+W.)

    # -- Lambda allocation sharpness (0-100-200 slider, user 2026-06-28) ------
    abox = tk.LabelFrame(body, text=' Lambda allocation  (100 = full Lagrangian = default) ',
                         bg='#10162b', fg='#cfe', font=('Segoe UI', 10, 'bold'))
    abox.pack(fill='x', **PAD)
    afr = tk.Frame(abox, bg='#10162b'); afr.pack(fill='x', padx=10, pady=(4, 0))
    alloc_scale = tk.Scale(afr, from_=0, to=200, orient='horizontal', length=300, resolution=5,
                           bg='#10162b', fg='#e8edf7', troughcolor='#1a2550',
                           highlightthickness=0, state='disabled')
    alloc_scale.set(100)
    alloc_scale.pack(side='left', padx=8)
    _lbl(abox, '0 = greedy / winner-takes-all (highest-lambda branch fills first)     '
               '100 = full Lagrangian (the current proportional split)     '
               '200 = lambda nullified (even split, priority off).  Whole-batch allocation is kept '
               'at every setting.  Locked - unlock (below) to change.',
         font=('Segoe UI', 8), fg='#8da0c4', wraplength=470, justify='left').pack(anchor='w', padx=12, pady=(0, 4))

    # -- Commitment lock (0-100 slider, user 2026-07-22) ---------------------
    cbox = tk.LabelFrame(body, text=' Commitment lock  (100 = honour JDE commitments first = default) ',
                         bg='#10162b', fg='#cfe', font=('Segoe UI', 10, 'bold'))
    cbox.pack(fill='x', **PAD)
    cfr = tk.Frame(cbox, bg='#10162b'); cfr.pack(fill='x', padx=10, pady=(4, 0))
    commit_scale = tk.Scale(cfr, from_=0, to=100, orient='horizontal', length=300, resolution=5,
                            bg='#10162b', fg='#e8edf7', troughcolor='#1a2550',
                            highlightthickness=0, state='disabled')
    commit_scale.set(100)
    commit_scale.pack(side='left', padx=8)
    _lbl(cbox, 'How hard existing JDE commitments (F3111 QNTA) hold their supply against a better '
               'reallocation.     100 = HARD LOCK (committed WOs draw first, above the fill objective '
               '- today)     0 = OFF (commitment ignored - move supply wherever it fills best)     '
               '1-99 = SOFT (a bias a strong-enough fill gain can overcome).  Locked - unlock (below) '
               'to change.',
         font=('Segoe UI', 8), fg='#8da0c4', wraplength=470, justify='left').pack(anchor='w', padx=12, pady=(0, 4))

    # -- Store-order priority (0-100 slider, user 2026-09-20) ----------------
    sobox = tk.LabelFrame(body, text=' Store-order priority  (0 = blend = default, 100 = strict order-first) ',
                          bg='#10162b', fg='#cfe', font=('Segoe UI', 10, 'bold'))
    sobox.pack(fill='x', **PAD)
    sofr = tk.Frame(sobox, bg='#10162b'); sofr.pack(fill='x', padx=10, pady=(4, 0))
    so_scale = tk.Scale(sofr, from_=0, to=100, orient='horizontal', length=300, resolution=5,
                        bg='#10162b', fg='#e8edf7', troughcolor='#1a2550',
                        highlightthickness=0, state='disabled')
    so_scale.set(100)   # STRICT is the default (user 2026-10-04: SO before SS before forecast before top-off)
    so_scale.pack(side='left', padx=8)
    _lbl(sobox, 'How hard a sales order out-ranks safety stock + forecast for a scarce shared component. '
                '    0 = BLEND (soft weight, SO 1.0 vs forecast 0.2 - today; a big forecast can pull supply '
                'off a short order)     100 = STRICT (fill every store order that can be filled before any '
                'safety stock, all safety stock before forecast, forecast before topping a WO off)     '
                '1-99 = graduated.  Locked - unlock (below) to change.',
         font=('Segoe UI', 8), fg='#8da0c4', wraplength=470, justify='left').pack(anchor='w', padx=12, pady=(0, 4))

    # -- Committed-production freeze fence (days, user 2026-10-26) -----------
    fzbox = tk.LabelFrame(body, text=' Committed-production freeze  (days out; 0 = off, 7 = one week = default) ',
                          bg='#10162b', fg='#cfe', font=('Segoe UI', 10, 'bold'))
    fzbox.pack(fill='x', **PAD)
    fzfr = tk.Frame(fzbox, bg='#10162b'); fzfr.pack(fill='x', padx=10, pady=(4, 0))
    freeze_scale = tk.Scale(fzfr, from_=0, to=28, orient='horizontal', length=300, resolution=1,
                            bg='#10162b', fg='#e8edf7', troughcolor='#1a2550',
                            highlightthickness=0, state='disabled')
    freeze_scale.set(7)   # one week out, the default committed horizon
    freeze_scale.pack(side='left', padx=8)
    _lbl(fzbox, 'Protect production that is already scheduled to run soon.  Any work order whose RUN date is '
                'within this many days has its components reserved FIRST - the optimizer can add more (up to '
                'the planned qty) but can never pull those committed components away to a later or '
                'higher-priority order, so a line set up to run does not find its materials promised '
                'elsewhere.     0 = OFF (optimize freely)     7 = one week     higher = a longer frozen '
                'horizon.  Locked - unlock (below) to change.',
         font=('Segoe UI', 8), fg='#8da0c4', wraplength=470, justify='left').pack(anchor='w', padx=12, pady=(0, 4))

    # -- Weights (locked) ----------------------------------------------------
    wbox = tk.LabelFrame(body, text=' Lagrangian weights  (50 = stock default) ',
                         bg='#10162b', fg='#cfe', font=('Segoe UI', 10, 'bold'))
    wbox.pack(fill='x', **PAD)
    sliders = {}
    rows = list(WEIGHT_INFO) + [('__value__',) + VALUE_INFO]
    for item in rows:
        key, label, expl = item
        fr = tk.Frame(wbox, bg='#10162b'); fr.pack(fill='x', padx=10, pady=3)
        top = tk.Frame(fr, bg='#10162b'); top.pack(fill='x')
        _lbl(top, label, font=('Segoe UI', 10, 'bold'), width=18, anchor='w').pack(side='left')
        s = tk.Scale(top, from_=0, to=100, orient='horizontal', length=240,
                     bg='#10162b', fg='#e8edf7', troughcolor='#1a2550',
                     highlightthickness=0, state='disabled')
        s.set(0 if key == '__value__' else 50)
        s.pack(side='left', padx=8)
        sliders[key] = s
        _lbl(fr, expl, font=('Segoe UI', 8), fg='#8da0c4',
             wraplength=470, justify='left').pack(anchor='w')

    # -- Mode -> weight preset snap (user 2026-06-21) ------------------------
    # Selecting an objective mode snaps every slider to that mode's MODE_PRESETS values so
    # the planner SEES what the mode emphasizes.  Programmatic .set() works even while the
    # sliders are LOCKED (state='disabled' only blocks mouse drag, not .set), so this is a
    # safe, curated change that does not bypass the lead-planner lock on free tuning.
    # On Run, whatever the sliders show (snapped, or hand-tuned after unlocking) is written.
    _saved_defaults = load_saved_defaults() or {}   # lead-planner standing defaults (user 2026-06-22)
    def _apply_mode_preset(*_):
        _m = mode_var.get()
        preset = dict(MODE_PRESETS.get(_m) or MODE_PRESETS.get('', {}))
        if _m == '' and _saved_defaults:
            preset.update(_saved_defaults)   # Fill-rate (default) mode opens on the SAVED defaults
        for _k, _s in sliders.items():
            if _k in preset:
                _s.set(preset[_k])
    try:
        mode_var.trace_add('write', _apply_mode_preset)   # tk 8.6+
    except AttributeError:
        mode_var.trace('w', _apply_mode_preset)           # older tkinter
    _apply_mode_preset()   # apply the default (Fill rate) preset on open

    # NOTE (user 2026-06-22): supply exceptions (force-available / use-stranded-plant) are
    # deliberately NOT in this pre-run panel - you don't know which component/WO to override until
    # you SEE the bottleneck.  They live in the cascade graph side panel as post-run what-ifs.

    # -- Unlock --------------------------------------------------------------
    def _toggle_unlock():
        # Public build: no password gate - weight tuning is open to everyone.
        if state['unlocked']:
            return
        state['unlocked'] = True
        for s in sliders.values():
            s.configure(state='normal')
        alloc_scale.configure(state='normal')
        commit_scale.configure(state='normal')
        so_scale.configure(state='normal')
        freeze_scale.configure(state='normal')
        unlock_btn.configure(text='\U0001F513 Weights unlocked', state='disabled')
        savedef_btn.configure(state='normal')

    btnrow = tk.Frame(_btnbar, bg='#0c1124'); btnrow.pack(fill='x', **PAD)
    unlock_btn = tk.Button(btnrow, text='\U0001F512 Unlock weights (lead planner)',
                           command=_toggle_unlock, bg='#23306a', fg='#e8edf7',
                           activebackground='#2c3c80', relief='flat', font=('Segoe UI', 9))
    unlock_btn.pack(side='left')

    # Save the current sliders as the STANDING defaults (user 2026-06-22) - enabled only once
    # unlocked, so only a lead planner can change what the panel opens on (Fill-rate mode).
    def _save_defaults_now():
        if not state['unlocked']:
            return
        wv = {k: sliders[k].get() for k, *_ in WEIGHT_INFO}
        wv['__value__'] = sliders['__value__'].get()
        if save_defaults(wv):
            messagebox.showinfo('Defaults saved',
                'These weights are now the panel defaults - Fill-rate mode will open on them '
                'from now on.\n\nSaved to: ' + _defaults_path())
        else:
            messagebox.showerror('Save failed', 'Could not write the defaults file.')
    savedef_btn = tk.Button(btnrow, text='\U0001F4BE Save as defaults',
                            command=_save_defaults_now, bg='#23306a', fg='#e8edf7',
                            activebackground='#2c3c80', relief='flat', font=('Segoe UI', 9),
                            state='disabled')
    savedef_btn.pack(side='left', padx=6)

    # Public build: open fully unlocked (no password gate).
    _toggle_unlock()

    def _do_run():
        wv = {k: sliders[k].get() for k, *_ in WEIGHT_INFO}
        state['path'] = write_run_config(div_var.get(), wv, sliders['__value__'].get(),
                                         mode_var.get(),
                                         daily_spread=spread_var.get(),
                                         daily_reclaim=reclaim_var.get(),
                                         alloc_temp=alloc_scale.get(),
                                         commit_lock=commit_scale.get(),
                                         so_priority=so_scale.get(),
                                         freeze_days=freeze_scale.get())
        win.destroy()

    def _do_cancel():
        state['path'] = None; win.destroy()

    tk.Button(btnrow, text='Run optimizer  ▶', command=_do_run, bg='#1f8a4c',
              fg='white', activebackground='#27a85c', relief='flat',
              font=('Segoe UI', 10, 'bold')).pack(side='right')
    tk.Button(btnrow, text='Cancel', command=_do_cancel, bg='#3a2030', fg='#e8a',
              activebackground='#4a2535', relief='flat').pack(side='right', padx=6)

    win.update_idletasks()
    # Size to content but CAP the height to ~88% of the screen so the window always fits and the
    # body scrolls for the rest (user 2026-06-22).  The pinned button bar stays visible.
    _bw = max(560, body.winfo_reqwidth() + _vsb.winfo_reqwidth() + 8)
    _bh_full = body.winfo_reqheight() + _btnbar.winfo_reqheight() + 8
    _cap = int(win.winfo_screenheight() * 0.88)
    win.geometry(f"{_bw}x{min(_bh_full, _cap)}")
    win.minsize(_bw, min(420, _bh_full))
    if parent is not None:
        win.transient(parent); win.grab_set(); win.wait_window()
    else:
        win.mainloop()
    return state['path']


if __name__ == '__main__':
    p = run_control_panel()
    print('config written to:', p)
