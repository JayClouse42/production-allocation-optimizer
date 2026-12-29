#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Frobozz AUTOCUT - suggest the best set of WO cuts to reduce demand shorts (value/margin).

SEPARATE, opt-in, and OP1 is never edited.  When autocuts is chosen at the pre-run menu
this runs after OP1's pegging and reads OP1's saved state (optimizer_state.pkl); OP1's
solver is reused exactly, through its `--scenario` re-solve, with `wo_uorg` = cut a WO.
Every number therefore comes straight from OP1's solver (apples-to-apples).

Scope of the search (this is what keeps it tractable):
  * The objective is the value/margin of DEMAND SATISFIED.  A WO's fillable demand is its
    sales-order + forecast demand (from the state's wo_window_pressure).  Producing beyond
    demand earns nothing, so a WO with little/no demand contributes little/nothing - it is a
    FREE DONOR whose supply is better spent on demand-bearing WOs.
  * Cut candidates are therefore the LOW-value/no-demand WOs that CONTEND (share a scarce
    component) with a demand-bearing WO that is short.  Most planned WOs are make-to-forecast
    and never enter the hard core; the competitive core is small (measured: on realistic data
    the demand-bearing clusters are tens of WOs, not thousands).

Search: greedy hill-climb.  From OP1's baseline, repeatedly cut the candidate whose whole-WO
cut most improves the objective (scored by a REAL re-solve, so a cut's gain is what actually
re-fills, never fabricated), until no cut helps or the budget/cap is hit.  Whole-WO cuts for
v1 (a WO is left at 0); partial whole-batch cuts are a later refinement.  This is a strong,
honest heuristic - a good set of cuts, not a proven global optimum.

NOT in scope (stay MANUAL, by design): firing ghost WIPs, new POs, plant transfers.

Outputs (into <output dir>/Autocut output/): autocut_result.json + autocut_report.xlsx (the
WO cut list + running total before/after, incl. collateral), plus a console summary.

Run:  OFFLINE=1 python frobozz_autocut.py [path-to-optimizer_state.pkl]
"""

import os
import sys
import json
import time
import pickle
import shutil
import tempfile
import subprocess
from datetime import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
OP1_SCRIPT = os.path.join(HERE, 'Frobozz OP 1.py')

OBJECTIVE  = os.environ.get('FROBOZZ_AUTOCUT_OBJECTIVE', 'value').strip().lower()   # value|margin|fill
BUDGET_S   = float(os.environ.get('FROBOZZ_AUTOCUT_BUDGET_S', '1800'))
MAX_CUTS   = int(os.environ.get('FROBOZZ_AUTOCUT_MAX_CUTS', '40'))
MIN_GAIN   = float(os.environ.get('FROBOZZ_AUTOCUT_MIN_GAIN', '0.01'))            # in objective units
MAX_CAND   = int(os.environ.get('FROBOZZ_AUTOCUT_MAX_CANDIDATES', '80'))          # cap per round for scale
RESOLVE_TO = int(os.environ.get('FROBOZZ_AUTOCUT_RESOLVE_TIMEOUT', '600'))


def _find_state_pkl(argv):
    if len(argv) > 1 and str(argv[1]).strip() and os.path.exists(argv[1]):
        return argv[1]
    cands = []
    env_out = os.environ.get('FROBOZZ_OUTPUT_DIR', '').strip()
    if env_out:
        cands.append(os.path.join(env_out, 'OP output', 'optimizer_state.pkl'))
    cands += [os.path.join(HERE, 'OP output', 'optimizer_state.pkl'),
              os.path.join(os.path.expanduser('~'), 'Frobozz Brain Analytics', 'OP output', 'optimizer_state.pkl'),
              os.path.join(os.path.expanduser('~'), 'Frobozz Magic OP', 'OP output', 'optimizer_state.pkl')]
    for c in cands:
        if os.path.exists(c):
            return c
    raise SystemExit(f"autocut: no optimizer_state.pkl found. Run OP1 first, or pass the path.\n  {cands}")


def _df_map(df, key_terms, val_terms):
    m = {}
    try:
        cols = [str(c).lower() for c in df.columns]
        kc = next((df.columns[i] for i, c in enumerate(cols) if any(k in c for k in key_terms)), None)
        vc = next((df.columns[i] for i, c in enumerate(cols) if any(k in c for k in val_terms)), None)
        if kc is not None and vc is not None:
            for _, r in df.iterrows():
                try:
                    m[str(r[kc]).strip()] = float(r[vc])
                except Exception:
                    pass
    except Exception:
        pass
    return m


class Evaluator:
    """Scores a set of cuts by a REAL OP1 --scenario re-solve (the only source of truth)."""
    def __init__(self, state_pkl):
        self.state_pkl = state_pkl
        self.tmp = tempfile.mkdtemp(prefix='autocut_')
        self.n = 0

    def close(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def run(self, cuts):
        self.n += 1
        tag = str(self.n)
        ov = os.path.join(self.tmp, f'ov_{tag}.json')
        scn = os.path.join(self.tmp, f'scn_{tag}.pkl')
        dl = os.path.join(self.tmp, f'dl_{tag}.json')
        with open(ov, 'w', encoding='utf-8') as f:
            json.dump({'wo_uorg': {str(k): float(v) for k, v in (cuts or {}).items()},
                       'force_available': [], 'create_wo': [], 'priority_fg': [],
                       'baseline_force_available': [], 'baseline_create_wo': []}, f)
        env = dict(os.environ); env['FROBOZZ_BIND_SEQ'] = '0'
        try:
            subprocess.run([sys.executable, OP1_SCRIPT, '--scenario', self.state_pkl,
                            '--snapshot', scn, '--overrides', ov, '--out', dl],
                           capture_output=True, text=True, timeout=RESOLVE_TO, env=env)
        except Exception as e:
            print(f"  [autocut] re-solve failed: {e}")
            return None
        if not os.path.exists(scn):
            return None
        try:
            fa = (pickle.load(open(scn, 'rb')) or {}).get('field_a_feas_by_wo', {}) or {}
        except Exception:
            return None
        out = {}
        for wo, rec in fa.items():
            w = str(wo).replace('.0', '').strip()
            out[w] = {'item': str(rec.get('item', '') or '').strip(),
                      'feas_cs': float(rec.get('feas_cs') or 0.0)}
        return out


def main():
    t0 = time.time()
    state_pkl = _find_state_pkl(sys.argv)
    print(f"[autocut] state file: {state_pkl}")
    print(f"[autocut] objective={OBJECTIVE} | budget={int(BUDGET_S)}s | max_cuts={MAX_CUTS}")
    if not os.path.exists(OP1_SCRIPT):
        raise SystemExit(f"autocut: OP1 engine not found at {OP1_SCRIPT}")

    st = pickle.load(open(state_pkl, 'rb'))
    wtc = st.get('wo_time_constraints', {}) or {}
    fg_wos = {}                                   # wo -> item
    for wo, wc in wtc.items():
        fg_wos[str(wo).replace('.0', '').strip()] = str((wc or {}).get('item_number', '') or '').strip()
    # per-WO fillable demand (SO + forecast) from wo_window_pressure keyed by (fg, wo)
    demand = {}
    for k, v in (st.get('wo_window_pressure', {}) or {}).items():
        wo = str(k[1] if isinstance(k, (tuple, list)) and len(k) > 1 else k).replace('.0', '').strip()
        try:
            demand[wo] = float(v.get('so_demand', 0) or 0) + float(v.get('fcst_demand', 0) or 0)
        except Exception:
            pass
    price = _df_map(st.get('item_selling_price'), ('item', 'number', 'fg'), ('price', 'sell', 'revenue')) \
        if hasattr(st.get('item_selling_price'), 'columns') else {}
    cost = _df_map(st.get('item_costs'), ('item', 'number'), ('cost', 'unit', 'loaded')) \
        if hasattr(st.get('item_costs'), 'columns') else {}
    item_to_comps = st.get('item_to_comps', {}) or {}

    def unit_weight(item):
        if OBJECTIVE == 'value':
            return price.get(item, 0.0)
        if OBJECTIVE == 'margin':
            return max(0.0, price.get(item, 0.0) - cost.get(item, 0.0))
        return 1.0                                 # 'fill' = cases

    def objective(by_wo):
        if not by_wo:
            return 0.0
        tot = 0.0
        for w, it in fg_wos.items():
            rec = by_wo.get(w)
            if not rec:
                continue
            cs = rec['feas_cs']
            cap = demand.get(w)
            served = min(cs, cap) if (cap is not None and cap > 0) else cs
            tot += served * unit_weight(it)
        return tot

    ev = Evaluator(state_pkl)
    try:
        base = ev.run({})
        if base is None:
            raise SystemExit("autocut: baseline re-solve failed - is OFFLINE set / OP1 runnable?")
        base_obj = obj0 = objective(base)
        best_by_wo = base
        best_obj = base_obj
        cuts = {}

        # contested components = ones a SHORT, demand-bearing WO needs and can't fully get
        def short_demand_wos(by_wo):
            out = set()
            for w, it in fg_wos.items():
                cap = demand.get(w, 0.0)
                if cap and by_wo.get(w, {}).get('feas_cs', 0.0) < cap - 0.5:
                    out.add(w)
            return out
        shortset = short_demand_wos(best_by_wo)
        contested = set()
        for w in shortset:
            for c in item_to_comps.get(fg_wos[w], set()) or set():
                contested.add(str(c).strip())
        print(f"[autocut] baseline {OBJECTIVE}={base_obj:,.1f} | FG WOs={len(fg_wos)} | "
              f"short demand-bearing WOs={len(shortset)} | contested comps={len(contested)}")

        # cut candidates = WOs that consume a contested comp, ranked by LOW unit-value first
        # (forecast / no-demand / cheap WOs are the natural donors).  Bounded for scale.
        def candidate_list():
            cc = []
            for w, it in fg_wos.items():
                if w in cuts:
                    continue
                comps = {str(c).strip() for c in (item_to_comps.get(it, set()) or set())}
                if comps & contested:
                    # donor score: cheap + low-demand first
                    cc.append((unit_weight(it), demand.get(w, 0.0), w))
            cc.sort(key=lambda x: (x[0], x[1]))          # lowest value, lowest demand first
            return [w for *_ , w in cc[:MAX_CAND]]

        while len(cuts) < MAX_CUTS and time.time() - t0 < BUDGET_S:
            best_gain, best_wo, best_res = 0.0, None, None
            for w in candidate_list():
                if time.time() - t0 >= BUDGET_S:
                    break
                res = ev.run({**cuts, w: 0.0})
                if res is None:
                    continue
                gain = objective(res) - best_obj
                if gain > best_gain:
                    best_gain, best_wo, best_res = gain, w, res
            if best_wo is not None and best_gain > MIN_GAIN:
                cuts[best_wo] = 0.0
                best_obj = objective(best_res)
                best_by_wo = best_res
                # refresh the contested set as the plan changes
                shortset = short_demand_wos(best_by_wo)
                contested = set()
                for w in shortset:
                    for c in item_to_comps.get(fg_wos[w], set()) or set():
                        contested.add(str(c).strip())
                print(f"[autocut] + CUT {best_wo} ({fg_wos.get(best_wo,'')}) "
                      f"-> {OBJECTIVE}={best_obj:,.1f} (+{best_gain:,.1f})")
            else:
                break

        elapsed = time.time() - t0
        print(f"\n[autocut] DONE {int(elapsed)}s, {ev.n} re-solves | "
              f"{OBJECTIVE} {obj0:,.1f} -> {best_obj:,.1f} (+{best_obj - obj0:,.1f}) | cuts={len(cuts)}")
        _write_outputs(state_pkl, base, best_by_wo, obj0, best_obj, cuts, fg_wos, demand, elapsed, ev.n)
    finally:
        ev.close()


def _write_outputs(state_pkl, base, best, obj0, best_obj, cuts, fg_wos, demand, elapsed, n):
    outd = os.path.join(os.path.dirname(os.path.dirname(state_pkl)), 'Autocut output')
    os.makedirs(outd, exist_ok=True)
    rows = []
    for w, it in sorted(fg_wos.items()):
        bc = base.get(w, {}).get('feas_cs', 0.0)
        ac = best.get(w, {}).get('feas_cs', 0.0)
        if abs(ac - bc) > 0.05 or w in cuts:
            rows.append({'wo': w, 'item': it, 'before_cs': round(bc, 1), 'after_cs': round(ac, 1),
                         'delta_cs': round(ac - bc, 1), 'demand': round(demand.get(w, 0.0), 1),
                         'cut': (w in cuts)})
    result = {'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'), 'objective': OBJECTIVE,
              'baseline': round(obj0, 2), 'after_autocuts': round(best_obj, 2),
              'gain': round(best_obj - obj0, 2), 'cuts': sorted(cuts.keys()),
              'changed_wos': rows, 'elapsed_s': int(elapsed), 'resolves': n}
    with open(os.path.join(outd, 'autocut_result.json'), 'w', encoding='utf-8') as f:
        json.dump(result, f, indent=2, default=str)
    print(f"[autocut] wrote {os.path.join(outd, 'autocut_result.json')}")
    try:
        import openpyxl
        from openpyxl.styles import Font
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Summary'
        ws.append(['Frobozz Autocut - suggested WO cuts']); ws['A1'].font = Font(bold=True, size=13)
        for k in ('generated_at', 'objective', 'baseline', 'after_autocuts', 'gain', 'resolves', 'elapsed_s'):
            ws.append([k, result[k]])
        ws.append([]); ws.append(['CUT THESE WORK ORDERS:']); ws[f'A{ws.max_row}'].font = Font(bold=True)
        ws.append(result['cuts'] or ['(none)'])
        ws2 = wb.create_sheet('WO before-after')
        ws2.append(['WO', 'Item', 'Demand', 'Before (cs)', 'After (cs)', 'Delta', 'Cut?'])
        for c in ws2[1]:
            c.font = Font(bold=True)
        for r in result['changed_wos']:
            ws2.append([r['wo'], r['item'], r['demand'], r['before_cs'], r['after_cs'], r['delta_cs'],
                        'CUT' if r['cut'] else ''])
        wb.save(os.path.join(outd, 'autocut_report.xlsx'))
        print(f"[autocut] wrote {os.path.join(outd, 'autocut_report.xlsx')}")
    except Exception as e:
        print(f"[autocut] (xlsx skipped: {e})")


if __name__ == '__main__':
    main()
