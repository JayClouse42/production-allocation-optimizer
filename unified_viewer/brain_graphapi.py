"""
graph_api.py
------------
BUILD: 2026-07-06 late — fire-splice + R2/R3 consistency + binding-plank + column fix (write-test marker).
Minimal local API server for the Supply Chain Flow viewer.
Serves subgraph slices from optimizer_graph.json so the browser
never loads the full graph  -  only the relevant neighborhood.

Usage:
    python graph_api.py

Then open http://localhost:5000 in any browser.
No install needed beyond Flask:  pip install flask
"""

import io
import json
import math
import os
import re
from datetime import date as _dt_date
from flask import Flask, jsonify, request, send_from_directory, send_file

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    _HAS_OPENPYXL = True
except ImportError:
    _HAS_OPENPYXL = False


def _parse_dt(s):
    """Parse an ISO date string YYYY-MM-DD; return None if unparseable."""
    try:
        return _dt_date.fromisoformat(str(s)[:10])
    except Exception:
        return None


def _batch_floor(qty: float, batch_mult, batch_min) -> float:
    """Largest valid batch â‰¤ qty (round DOWN  -  don't over-consume components)."""
    bm = max(float(batch_mult or 1), 1.0)
    mn = max(float(batch_min  or 0), 0.0)
    if qty < mn:
        return 0.0
    batches = math.floor((qty - mn) / bm)
    return mn + batches * bm


def _batch_ceil(qty: float, batch_mult, batch_min) -> float:
    """Smallest valid batch â‰¥ qty (round UP  -  don't underfill committed demand)."""
    bm = max(float(batch_mult or 1), 1.0)
    mn = max(float(batch_min  or 0), 0.0)
    if qty <= mn:
        return mn
    batches = math.ceil((qty - mn) / bm)
    return mn + batches * bm

HERE      = os.path.dirname(os.path.abspath(__file__))

# -- UOM CONVERSION HELPERS --------------------------------------------------
# Supply-chain items have a native stocking UOM (CS, EA, TOTES, LB, ...).
# All BOM "need" quantities on graph edges are stored in lbs regardless of UOM.
# The RAW node field _lbs_per_unit holds lbs per one native unit.
#
# Rule: oh/inventory on RAW nodes is in NATIVE units (e.g. 10 totes).
#       need_lbs on supply edges is in LBS (e.g. 5 000 lbs).
#       Coverage = (oh_native * lbs_per_unit) / need_lbs
# -----------------------------------------------------------------------------

def _node_uom(node):
    """Normalised stocking UOM string for a graph node ('LB', 'CS', 'TOTES', ...)."""
    return (node.get('uom') or 'LB').strip().upper()


def _native_to_lbs(qty_native, node):
    """Convert a quantity in node's native stocking UOM to lbs."""
    f = float(node.get('_lbs_per_unit', 1.0) or 1.0)
    return qty_native * f


def _lbs_to_native(qty_lbs, node):
    """Convert a lbs quantity to the node's native stocking UOM."""
    f = float(node.get('_lbs_per_unit', 1.0) or 1.0)
    return qty_lbs / f if f > 0 else qty_lbs


# â"€â"€ Find optimizer_graph.json â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
# Search order:
#   1. Same folder as this script
#   2. Explicit path passed as command-line argument:  python graph_api.py C:\path\to\folder
#   3. The default OP_Flat.py output folder (OneDrive Linked Excel)
import sys

def find_data_file():
    # Command-line override: python graph_api.py "C:\path\to\folder"
    if len(sys.argv) > 1:
        candidate = os.path.join(sys.argv[1], 'optimizer_graph.json')
        if os.path.exists(candidate):
            return candidate
        # Maybe they passed the file directly
        if sys.argv[1].endswith('.json') and os.path.exists(sys.argv[1]):
            return sys.argv[1]

    # PORTFOLIO / DEMO DEFAULT: if an anonymized dataset is present, serve it by default
    # so the viewer (and the packaged .exe) show the scrubbed data with no arguments.
    # An explicit command-line path (handled above) still overrides this to load real data;
    # delete the data_demo folder to fall back to the real optimizer output below.
    for _root in (HERE, os.path.join(HERE, '..'), getattr(sys, '_MEIPASS', HERE)):
        _demo = os.path.join(_root, 'data_demo', 'optimizer_graph.json')
        if os.path.exists(_demo):
            return _demo

    # The optimizer writes to the user's LOCAL output folder (set by the launcher
    # via FROBOZZ_OUTPUT_DIR; defaults to ~/Frobozz Magic OP when frozen), NOT
    # next to the .exe (which may live on SharePoint). Look there first.
    _out = os.environ.get('FROBOZZ_OUTPUT_DIR', '').strip()
    if not _out and getattr(sys, 'frozen', False):
        _out = os.path.join(os.path.expanduser('~'), 'Frobozz Magic OP')
    if _out:
        for _c in (os.path.join(_out, 'OP output', 'optimizer_graph.json'),
                   os.path.join(_out, 'optimizer_graph.json')):
            if os.path.exists(_c):
                return _c

    # Same folder as this script
    local = os.path.join(HERE, 'optimizer_graph.json')
    if os.path.exists(local):
        return local

    # The "OP output" subfolder next to this script -- where OP-GUI TEST2.py
    # writes optimizer_graph.json by default. Checked before the OneDrive paths
    # so `python GraphAPI-0528.py` (no args) just works after a TEST2 run.
    op_out = os.path.join(HERE, 'OP output', 'optimizer_graph.json')
    if os.path.exists(op_out):
        return op_out

    # Common OP_Flat output locations on Windows
    user = os.path.expanduser('~')
    candidates = [
        os.path.join(user, 'OneDrive - YOUR_ORG', 'Documents', 'Linked Excel', 'optimizer_graph.json'),  # org OneDrive - edit to your org's folder name
        os.path.join(user, 'OneDrive', 'Documents', 'Linked Excel', 'optimizer_graph.json'),
        os.path.join(user, 'Documents', 'Linked Excel', 'optimizer_graph.json'),
        os.path.join(user, 'Documents', 'Python Scripts', 'optimizer_graph.json'),
    ]
    for c in candidates:
        if os.path.exists(c):
            return c

    return local   # default  -  will fail with a clear error message

DATA_FILE = find_data_file()
app       = Flask(__name__, static_folder=HERE)

# Surface an UNHANDLED exception as JSON (name + traceback tail) instead of an opaque HTTP 500,
# so a failing report (e.g. Cut Effects) returns a diagnosable message to the viewer instead of
# just "Http 500" (user 2026-07-01).  HTTP errors (404 etc.) pass through unchanged.
@app.errorhandler(Exception)
def _json_error(_e):
    import traceback as _tb
    from werkzeug.exceptions import HTTPException as _HTTPExc
    if isinstance(_e, _HTTPExc):
        return _e
    return jsonify({'error': f'{type(_e).__name__}: {_e}',
                    'trace': _tb.format_exc()[-1400:]}), 500

# Allow browser to fetch from localhost without CORS issues
@app.after_request
def add_headers(response):
    response.headers['Access-Control-Allow-Origin'] = '*'
    # NEVER cache anything (user 2026-09-23): the /api/* JSON was cacheable (no-store was only on a few
    # routes), so a browser could serve a STALE /api/chain result over a server that now returns a
    # corrected chain.  Force every response fresh so the panel can never render stale data.
    response.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    response.headers['Pragma'] = 'no-cache'
    response.headers['Expires'] = '0'
    return response

# â"€â"€ Load graph once at startup â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
G = None
_sim_state:       'dict | None' = None   # {fg_nid: {feas_pct, qty_planned, qty_feasible, ...}}
_sim_ledger:      dict          = {}      # restoration ledger {fg_nid: {orig_cut_qty, remaining_cut_qty, raw_released, wip_released}}
_sim_actions:     list          = []      # per-WO action records for canvas display
_sim_inv_balance: dict          = {}      # {nid/key: {kind, label, desc, gl_type, start_oh, po_arrivals, wip_produced, total_avail, consumed, end_oh, orphan}}
_sim_wo_consumption:    dict    = {}      # {fg_nid:  {'raw':{raw_nid:lbs}, 'wip':{item:lbs}, 'produced':cs}}
_sim_wipwo_consumption: dict    = {}      # {wip_nid: {'raw':{raw_nid:lbs}, 'produced':lbs, 'item':str}}
_sim_so_st:       dict          = {}      # {so_nid:  {'item', 'qty', 'ship_dt', 'filled', 'wo_nid'}}
_sim_daily:       list          = []      # daily inventory snapshots for the Run-Out report (set by _run_daily_sim)
_sim_overrides:   dict          = {}      # {wo_nid: new_qty} - accepted manual WO UORG changes from the last /api/run_scenario (drives the what-if before/after columns)
_whatif_overrides:      dict     = {}      # {clean_wo: new_qty} - CUMULATIVE accepted what-if UORG changes (full-OP recompute); the Excel before/after applies all at once
_whatif_node_overrides: dict     = {}      # {node_id: new_qty} - same changes keyed by graph node id
_whatif_delta:    'dict | None' = None   # last OP --scenario delta {so_deltas,wo_deltas,comp_deltas,stock_deltas} - the FAITHFUL source for the Excel what-if columns (NOT the daily sim)
_whatif_force_avail: set         = set()  # {component item} a planner marked ALWAYS-AVAILABLE from the graph (post-run what-if) - sent to the OP --scenario as force_available, presumed unlimited supply (user 2026-06-22)
_whatif_create_wo: dict           = {}     # {ghost WIP item -> {qty, plant}} FIRE-GHOST (user 2026-07-05): a planner "turned on" a 0% ghost WIP by adding a WO for it - sent to the OP --scenario as create_wo so the OP computes its feasibility from real supply, then the FIRE_<item> WO delta is mapped back onto the ghost node
_whatif_cut_deltas: dict          = {}     # {cut_wo: ISOLATED --scenario delta of THAT cut alone} - the GRAPH paints one cut's isolated trace, the RUNNING TOTAL sums all of these (cumulative), so graph=this cut / total=all cuts (user 2026-06-23)
_whatif_po_changes: list          = []     # TIME-&-PLACE what-if (user 2026-10-10): accumulated PO date/qty changes [{po_number,item?,new_date?,new_qty?}] sent to the OP --scenario; a date moves EVERY item on the PO, a qty scales one line
_whatif_wip_dates:  list          = []     # accumulated WIP-WO completion-date changes [{wo_num,new_date}] - shift a WIP WO's time-phased arrival
_whatif_transfers:  list          = []     # accumulated inter-plant transfers [{item,qty,from_plant,to_plant,effective_date,lead_days}] - qty leaves origin on effective_date, usable at dest on effective+lead
_graph_committed: bool            = False  # user 2026-06-24: a planner "committed" the accepted what-if INTO the graph as the new baseline (the VIEWER sees the post-what-if numbers/colors).  Pure DISPLAY overlay applied only when the chain SERVES nodes - the real G node dicts are NEVER mutated, so the Excel / run_scenario / reports / running_total all keep reading the original baseline.
_committed_vals: dict             = {}     # {node_id: {field: baked_value}} the post-what-if display values the chain overlays onto its served node COPIES when _graph_committed (originals untouched)
_committed_edge_vals: dict        = {}     # {edge_id: {field: baked_value}} same for EDGE supply (nf_got_lbs/_got_lbs) so a baked WO's draws match its baked feasibility - no green-node-on-0-edge
_commit_version: int              = 0      # user 2026-09-10: bumped on every commit/uncommit so the 3D influence/flow_web caches (keyed by it) refresh, and the 3D views reflect the SAME accepted-cut state the 2D graph shows via _committed_vals ("all accepted cuts on BOTH graphs, colors + values")
_whatif_fa_by_wo: dict            = {}     # user 2026-09-27: the LAST force/fire re-solve's per-WO field_a_feas_by_wo (feas_pct, binding_comp, limiting_comp, comp_shortage w/ lambda_allowed<need, timing) - retained from the --scenario snapshot (which was written then discarded).  Overlaid onto served WO node COPIES so the panel's binding_sequence shows the CURRENT post-force bottleneck (a binder that only becomes short AFTER freeing the others) + can explain why an idle edge stays idle.  Cleared on reset / no-what-if.

# PLANNER NOTES (user 2026-07-05): "the nodes should have a space where planners can add notes, and
# those notes can be recalled without having to hunt down the node later."  Keyed by a STABLE identity
# (real JDE WO# for FG WOs, item number otherwise) so a note survives graph rebuilds / option-1 reruns
# - node ids are synthetic and not stable, but item/WO numbers are.  Persisted to a JSON file next to
# the data so notes also survive a GraphAPI restart.
_NOTES_FILE = os.path.join(os.path.dirname(DATA_FILE), 'planner_notes.json') if DATA_FILE \
              else os.path.join(HERE, 'planner_notes.json')
_planner_notes: dict = {}   # {stable_key: {text, node_id, label, type, item, wo_num, ts}}

def _note_key(nd):
    """Stable note identity across graph rebuilds: FG WOs by real JDE WO#, everything else by item."""
    t  = str(nd.get('type', '')).strip()
    it = str(nd.get('item') or nd.get('label') or '').strip()
    wo = str(nd.get('wo_num') or nd.get('wo') or '').replace('.0', '').strip()
    if t == 'FG_WO' and wo:
        return f'FG_WO:{wo}'
    if t == 'SO':
        so = str(nd.get('so_num') or '').replace('.0', '').strip()
        return f'SO:{so}:{it}'
    if it:
        return f'{t}:{it}'
    if wo:
        return f'{t}:{wo}'
    return f'ID:{nd.get("id", "")}'

def _load_notes():
    global _planner_notes
    try:
        if os.path.exists(_NOTES_FILE):
            with open(_NOTES_FILE, 'r', encoding='utf-8') as _f:
                _planner_notes = json.load(_f) or {}
    except Exception as _e:
        print(f"[NOTES] load failed ({_e}) - starting empty")
        _planner_notes = {}

def _save_notes():
    try:
        with open(_NOTES_FILE, 'w', encoding='utf-8') as _f:
            json.dump(_planner_notes, _f, indent=1)
    except Exception as _e:
        print(f"[NOTES] save failed: {_e}")

_load_notes()

# â"€â"€ Legacy aliases (kept so any code that reads these still gets safe defaults) â"€
_run1_state = _run2_state = _run3_state = _run4_state = None
_run2_cuts: list = []; _run3_dials: list = []; _run4_redials: list = []

def _reconcile_received_pos():
    """A PO whose arrival date is BEFORE this graph's own as-of date (meta.snapshot_time) has already
    been received - its quantity is in on-hand (F41021) - so it must NOT also appear as a future receipt.
    The engine drops these at solve time (since 2026-07-03), but any graph solved earlier baked them in,
    so reconcile at LOAD using the graph's OWN run date (never wall-clock today).

    Display-only: drop the past PO lines and shrink po_qty proportionally.  po_qty is in NATIVE units
    while po_lines[].qty_lbs is in lbs, so scale by the kept-lbs fraction to stay UOM-correct.  The source
    JSON is never rewritten and on-hand is left exactly as the engine reported it."""
    if not G:
        return
    meta = G.get('meta', {}) or {}
    asof_raw = meta.get('snapshot_time') or meta.get('generated_at') or meta.get('run_date')
    if not asof_raw:
        return
    asof = str(asof_raw)[:10]   # 'YYYY-MM-DD' - ISO dates compare correctly as strings
    _dropped = 0
    _nodes = 0
    for n in G['nodes']:
        pls = n.get('po_lines')
        if not pls:
            continue
        keep = []
        for pl in pls:
            dt = str(pl.get('arrive_dt') or pl.get('date') or '')[:10]
            if dt and dt < asof:
                continue   # arrived before the as-of date -> already received (in on-hand); drop
            keep.append(pl)
        if len(keep) == len(pls):
            continue
        _nodes += 1
        _dropped += len(pls) - len(keep)
        total_lbs = sum(float(pl.get('qty_lbs') or pl.get('qty') or 0) for pl in pls)
        kept_lbs = sum(float(pl.get('qty_lbs') or pl.get('qty') or 0) for pl in keep)
        n['po_lines'] = keep
        n['po_qty'] = round(float(n.get('po_qty', 0) or 0) * kept_lbs / total_lbs, 3) if total_lbs > 0 else 0.0
    if _dropped:
        print(f'  Reconciled {_dropped} already-received PO line(s) across {_nodes} node(s) '
              f'(arrival before as-of {asof}) - already in on-hand, not shown as incoming')


def _synthesize_missing_producer_inputs():
    """Every producer must show its inputs.  A GHOST_WIP / WIP_WO whose recipe (bom.wip_bom) lists
    components but which has NO incoming ingredient edge looks like it produces from nothing - this
    happens when the ONLY consumer of an ingredient is an unscheduled (ghost) WIP, so that ingredient
    was never exploded into a node/edge.  Synthesize the missing ingredient node (on-hand from bom.oh)
    and the SUPPLY_TO_WIP edge, so the producer shows what it needs and whether that supply exists.
    In-memory only; the source JSON is never rewritten (user 2026-09-14)."""
    if not G:
        return
    bom = G.get('bom') or {}
    wip_bom = bom.get('wip_bom') or {}
    oh_map = bom.get('oh') or {}
    if not wip_bom:
        return
    ni = G['_node_index']
    # nodes that already have a real (non-demand) incoming edge - computed once
    have_input = {e.get('target') for e in G['edges'] if e.get('type') != 'UORG_DEMAND'}
    _syn_nodes = 0
    _syn_edges = 0
    for n in list(G['nodes']):
        if n.get('type') not in ('GHOST_WIP', 'WIP_WO'):
            continue
        if n['id'] in have_input:
            continue
        recipe = wip_bom.get(str(n.get('item') or '').strip())
        if not recipe:
            continue
        for comp_item, qty_per in recipe.items():
            comp_item = str(comp_item).strip()
            comp_id = 'RAW_' + comp_item
            comp_node = ni.get(comp_id)
            if comp_node is None:
                comp_oh = float(oh_map.get(comp_item, 0) or 0)
                comp_node = {
                    'id': comp_id, 'type': 'RAW', 'item': comp_item, 'label': comp_item,
                    'desc': comp_item, 'oh': comp_oh, 'po_qty': 0.0, 'wip_oh': 0.0, 'uom': 'LB',
                    'feas_pct': None, 'wo_num': None, 'qty': 0.0, 'qty_planned': 0.0,
                    'status': 'GREEN' if comp_oh > 0 else 'RED',
                    'color': '#27ae60' if comp_oh > 0 else '#e74c3c', '_synthesized': True,
                }
                G['nodes'].append(comp_node)
                ni[comp_id] = comp_node
                _syn_nodes += 1
            # need = per-unit recipe qty x the number of units this producer must MAKE (its demand),
            # NOT the per-unit qty alone (user 2026-09-14: a synthesized edge read "need 1 lb" because
            # it stamped qty_per=1.0 instead of qty_per x the WO's quantity).  A ghost carries the
            # shortfall in wip_qty_needed / short_qty; a real WIP_WO carries qty_planned / qty.
            _units = float(n.get('wip_qty_needed') or n.get('short_qty')
                           or n.get('qty_planned') or n.get('qty') or 0)
            if _units <= 0:
                _units = 1.0
            need = float(qty_per or 0) * _units
            _comp_oh = float(comp_node.get('oh', 0) or 0)
            got = min(need, _comp_oh) if need > 0 else 0.0
            G['edges'].append({
                'id': f'SYN_{comp_id}__{n["id"]}', 'source': comp_id, 'target': n['id'],
                'type': 'SUPPLY_TO_WIP', 'component': comp_item, 'need_lbs': need, 'nf_got_lbs': got,
                '_total_avail_lbs': _comp_oh, 'competed': False,
                '_synthesized': True,
            })
            _syn_edges += 1
    if _syn_edges:
        print(f'  Synthesized {_syn_edges} missing ingredient edge(s) + {_syn_nodes} node(s) '
              f'so ghost/WIP producers show their inputs')


def _reconcile_limiter_labels():
    """Make each WO's SUMMARY (limiting_comp / fill_reason + edge `competed`) agree with the engine's
    own per-component detail (comp_shortage).  Bug (user 2026-09-16, PKG03): a WO stuck at 0% because a
    DIFFERENT component is MISSING (supply-bound) had its packaging PKG03 - which comp_shortage marks
    AVAILABLE and allows IN FULL - named as limiting_comp AND flagged competed=True on its edge.  Two
    WOs then both read 'out-competed for PKG03', though PKG03 has plenty for both (15,000 on hand vs
    9,200 needed): PKG03 drew 0 only because each WO is blocked by its own missing WIP - it is IDLE,
    not competed.  Fix, using comp_shortage as the source of truth: (a) an edge whose component is
    AVAILABLE-and-allowed-in-full is NOT competed (renders green+X idle, not pink); (b) if limiting_comp
    points at such an available component, re-point it at the real binder - a supply-bound/missing one
    first, else the lowest-allowance short one - and set fill_reason to match.  In-memory only;
    conservative (only overrides a provably-available limiter)."""
    if not G:
        return
    ins = {}
    for e in G['edges']:
        if e.get('type') in ('SUPPLY_TO_FG', 'SUPPLY_TO_WIP', 'WIP_TO_FG'):
            ins.setdefault(e.get('target'), []).append(e)
    def _f(x):
        try: return float(x or 0)
        except (TypeError, ValueError): return 0.0
    def _avail_idle(c):
        # engine says AVAILABLE and it is allowed its FULL need (not supply-bound, not λ-capped),
        # yet it drew short -> idle because the WO is blocked by a different component, NOT competed.
        if c.get('is_supply_bound'):
            return False
        need = _f(c.get('need_lbs'))
        return (str(c.get('status') or '').upper() == 'AVAILABLE'
                and _f(c.get('lambda_allowed_lbs')) >= need - 1e-6
                and _f(c.get('total_avail_lbs')) >= need - 1e-6)
    _fixed_edges = 0
    _fixed_lims = 0
    for n in G['nodes']:
        if n.get('type') not in ('FG_WO', 'WIP_WO'):
            continue
        cs = n.get('comp_shortage')
        if not isinstance(cs, list) or not cs:
            continue
        by_comp = {}
        for c in cs:
            comp = str(c.get('comp') or '').strip()
            if comp:
                by_comp[comp] = c
        avail_comps = {comp for comp, c in by_comp.items() if _avail_idle(c)}
        # (a) an edge on an available component must not read 'competed'
        for e in ins.get(n['id'], []):
            comp = str(e.get('component') or '').strip()
            if comp and comp in avail_comps and e.get('competed'):
                e['competed'] = False
                e['_avail_idle'] = True
                _fixed_edges += 1
        # (b) re-point limiting_comp if it names an available (non-binding) component
        cur = str(n.get('limiting_comp') or '').strip()
        if cur and cur in avail_comps:
            def _rank(c):
                need = _f(c.get('need_lbs')) or 1.0
                return (0 if c.get('is_supply_bound') else 1,
                        _f(c.get('lambda_allowed_lbs')) / need, -_f(c.get('need_lbs')))
            cands = [c for comp, c in by_comp.items()
                     if comp not in avail_comps and _f(c.get('cover_pct')) < 99.9]
            if cands:
                cands.sort(key=_rank)
                b = cands[0]
                n['limiting_comp'] = str(b.get('comp'))
                n['fill_reason'] = 'SUPPLY_BOUND' if b.get('is_supply_bound') else (b.get('fill_reason') or n.get('fill_reason'))
                _fixed_lims += 1
    if _fixed_edges or _fixed_lims:
        print(f'  Reconciled {_fixed_lims} mislabeled limiter(s) + {_fixed_edges} false-competed edge(s) against comp_shortage')


# LEARNED BOM DEPTH (user 2026-11-04): mirrors the engine's graph meta.max_bom_depth so the API's
# chain-walk / triage / run-out caps scale with the real BOM instead of a hardcoded 4-8 (deep 7-10
# level BOMs).  _depth_cap() never drops below the site's legacy literal (shallow BOMs byte-identical),
# grows with learned depth + a margin, and is hard-ceiled.  Set in load_graph() from the graph meta.
MAX_BOM_DEPTH = 0
# The graph's OWN run day (plan day-0), NOT wall-clock today (user 2026-11-24): a transfer's arrival date
# (ship date + transit days) is judged against the consuming production range in THIS plan's calendar, so
# the run day must come from the same clock the engine solved on (meta snapshot/run date), falling back to
# the earliest WO start when the meta is silent.  ISO 'YYYY-MM-DD' - compares correctly as a string.
_TODAY_ISO = ''
def _depth_cap(legacy, margin=2, ceil=64):
    return max(int(legacy), min(int(MAX_BOM_DEPTH) + int(margin), int(ceil)))


def load_graph():
    global G, MAX_BOM_DEPTH, _TODAY_ISO
    with open(DATA_FILE, 'r', encoding='utf-8') as f:
        G = json.load(f)
    G['_node_index'] = {n['id']: n for n in G['nodes']}
    MAX_BOM_DEPTH = int((G.get('meta') or {}).get('max_bom_depth', 0) or 0)
    if MAX_BOM_DEPTH:
        print(f'  Learned max BOM depth from meta = {MAX_BOM_DEPTH} '
              f'(diagnostic depth caps scale to this)')
    _meta = G.get('meta', {}) or {}
    _asof = str(_meta.get('snapshot_time') or _meta.get('generated_at') or _meta.get('run_date') or '')[:10]
    if not (len(_asof) == 10 and _asof[4] == '-' and _asof[7] == '-'):
        _starts = [str(n.get('start_dt') or '')[:10] for n in G['nodes']
                   if 'WO' in str(n.get('type', '')) and str(n.get('start_dt') or '')]
        _starts = [s for s in _starts if len(s) == 10 and s[4] == '-']
        _asof = min(_starts) if _starts else _dt_date.today().isoformat()
    _TODAY_ISO = _asof

    # â"€â"€ Deduplicate RAW nodes by label â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # OP-GUI may emit one RAW node per demand context (one per FG WO that needs it).
    # That inflates the canvas  -  same ingredient appears N times, each showing the
    # full global OH. Fix: pick one canonical node per label, redirect all edges to it,
    # drop the duplicates. One node, N edges (each colored by its own allocation).
    _raw_canon: dict = {}   # label â†’ canonical node
    for n in G['nodes']:
        if n.get('type') != 'RAW':
            continue
        lbl = n.get('label') or n.get('item') or n['id']
        existing = _raw_canon.get(lbl)
        if not existing or float(n.get('oh', 0) or 0) > float(existing.get('oh', 0) or 0):
            _raw_canon[lbl] = n

    _raw_redir: dict = {}   # duplicate node id â†’ canonical node id
    for n in G['nodes']:
        if n.get('type') != 'RAW':
            continue
        lbl = n.get('label') or n.get('item') or n['id']
        canon = _raw_canon[lbl]
        if n['id'] != canon['id']:
            _raw_redir[n['id']] = canon['id']

    if _raw_redir:
        for e in G['edges']:
            if e.get('source') in _raw_redir:
                e['source'] = _raw_redir[e['source']]
            if e.get('target') in _raw_redir:
                e['target'] = _raw_redir[e['target']]
        G['nodes'] = [n for n in G['nodes'] if n['id'] not in _raw_redir]
        G['_node_index'] = {n['id']: n for n in G['nodes']}
        print(f'  Merged {len(_raw_redir)} duplicate RAW nodes into canonical nodes')

    # ── Shared-raw edge re-split (user 2026-10-04: "is it 87 or 174?") ───────────────────────────────
    # A premix phantom is 1:1 private to its FG.  After the 09-29 inline-flatten, a raw used BOTH directly
    # by the FG AND inside its premix (ZITI uses PEPPER 0.05/unit direct + PREMIX, which is 0.30 PEPPER/unit)
    # lands on TWO forward edges that each carried the FG's TOTAL need (87) → reads as 174.  The real total is
    # 87, split ≈42 direct + ≈45 via premix.  Here we make the two paths SUM to the one real total: the premix
    # edge carries the premix's OWN consumption (its got ÷ its fill), and the FG-direct edge carries the
    # remainder (FG total − premix).  The per-edge GOT already splits correctly (29.4 + 31.5 = 60.9), so this
    # only corrects the NEED labels; it is conserving and idempotent (the FG comp_shortage TOTAL is untouched).
    try:
        _ni = G['_node_index']
        def _nf(x):
            try: return float(x or 0)
            except (TypeError, ValueError): return 0.0
        _ph_parent = {}                      # phantom id -> parent FG id (the FG its single output feeds)
        # The OP side now divides each shared raw's need/got/lambda proportionately across the FG-direct and
        # premix edges and flags the graph (user 2026-10-09) - the authoritative split lives in the engine.
        # So when the flag is set, leave _ph_parent EMPTY: every re-split loop below iterates it and becomes a
        # no-op.  Older graphs without the flag still fall through to this legacy serve-side re-split.
        if not G.get('_shared_raw_split_op'):
            for _e in G['edges']:
                _s = _ni.get(_e.get('source'))
                if _s and _s.get('is_phantom'):
                    _t = _ni.get(_e.get('target'))
                    if _t and (_t.get('type') == 'FG_WO' or str(_t.get('id', '')).startswith('FGWO_')):
                        _ph_parent[_s['id']] = _t['id']
        from collections import defaultdict as _dd
        _own_need = {}                       # (phantom, comp) -> premix's own need
        _fg_sum_need = _dd(float); _fg_sum_got = _dd(float)   # (fg, comp) -> Σ premix need / got
        for _pid, _fid in _ph_parent.items():
            _p = _ni.get(_pid)
            if not _p:
                continue
            _feas = _nf(_p.get('feas_pct')) / 100.0
            if _feas <= 1e-6:
                continue                     # 0% premix: can't infer its own need from got; leave as-is
            for _e in G['edges']:
                if _e.get('target') != _pid:
                    continue
                _c = str(_e.get('component') or '').strip()
                if not _c:
                    continue
                _got = _nf(_e.get('nf_got_lbs') if _e.get('nf_got_lbs') is not None else _e.get('_got_lbs'))
                if _got <= 1e-6:
                    continue
                _own = round(_got / _feas, 2)
                _e['need_lbs'] = _own        # the premix's OWN need for this raw (≈45 for pepper, not 87)
                _e['lambda_allowed_lbs'] = _own   # neutral base λ=need (overlay refines to the real ceiling)
                _own_need[(_pid, _c)] = _own
                _fg_sum_need[(_fid, _c)] += _own
                _fg_sum_got[(_fid, _c)] += _got
            for _cs in (_p.get('comp_shortage') or []):
                _c = str(_cs.get('comp') or '').strip()
                if (_pid, _c) in _own_need:
                    _cs['need_lbs'] = _own_need[(_pid, _c)]
                    if _cs.get('total_need_lbs') is not None:
                        _cs['total_need_lbs'] = _own_need[(_pid, _c)]
        _rs_direct = 0
        for (_fid, _c), _psum in _fg_sum_need.items():
            _f = _ni.get(_fid)
            if not _f:
                continue
            _tot_need = None; _tot_got = None
            for _cs in (_f.get('comp_shortage') or []):
                if str(_cs.get('comp') or '').strip() == _c:
                    _tot_need = _nf(_cs.get('need_lbs') or _cs.get('total_need_lbs'))
                    _tot_got  = _nf(_cs.get('got_lbs'))
                    break
            if _tot_need is None:
                continue
            _direct_need = round(max(0.0, _tot_need - _psum), 2)
            _direct_got  = round(max(0.0, (_tot_got if _tot_got is not None else 0.0) - _fg_sum_got[(_fid, _c)]), 2)
            for _e in G['edges']:
                if _e.get('target') != _fid or str(_e.get('component') or '').strip() != _c:
                    continue
                _s = _ni.get(_e.get('source'))
                if _s and _s.get('is_phantom'):
                    continue                 # that's the premix output edge, not the direct raw edge
                _e['need_lbs'] = _direct_need
                _e['lambda_allowed_lbs'] = _direct_need   # neutral base λ=need (overlay refines)
                if _tot_got is not None:
                    _e['nf_got_lbs'] = _direct_got; _e['_got_lbs'] = _direct_got
                # A premix-ONLY raw (sugar/salt: all consumption is inside the premix) leaves a 0/0 direct
                # edge - the FG uses it ONLY via the premix.  Hide it so it doesn't render as a false red
                # shortage line (eColor paints a 0-need/0-got edge red).
                if _direct_need < 0.01 and _direct_got < 0.01:
                    _e['_resplit_hidden'] = True
                _rs_direct += 1
        if _own_need:
            print(f'  Re-split {len(_own_need)} premix raw edges + {_rs_direct} FG-direct edges '
                  f'to the true shared-raw total (no more 87-shown-as-174)')
    except Exception as _rs_exc:
        print(f'  shared-raw re-split skipped: {_rs_exc}')

    # â"€â"€ _lbs_per_unit: conversion factor for non-LB RAW nodes â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # The optimizer stores need_lbs / _got_lbs in lbs for all items regardless of UOM.
    # To display "10 totes" instead of "10000 lbs", derive lbs_per_native_unit from
    # PO lines: po_lines[].qty_lbs (lbs) vs parent po_qty (native units).
    # Falls back to 1.0 (no conversion) when data is unavailable or UOM is LB.
    for n in G['nodes']:
        if n.get('type') != 'RAW':
            continue
        uom = (n.get('uom') or 'LB').strip().upper()
        if uom in ('LB', 'LBS'):
            n['_lbs_per_unit'] = 1.0
            continue
        po_qty_native = float(n.get('po_qty', 0) or 0)
        po_lines      = n.get('po_lines') or []
        po_lbs_total  = sum(float(pl.get('qty_lbs', 0) or 0) for pl in po_lines)
        if po_qty_native > 0 and po_lbs_total > 0:
            n['_lbs_per_unit'] = round(po_lbs_total / po_qty_native, 6)
        else:
            n['_lbs_per_unit'] = 1.0  # fallback  -  numbers already in planning units

    # Drop already-received POs (arrival before the graph's own as-of date) so they don't show as
    # incoming - their quantity is already in on-hand.  Runs after _lbs_per_unit so the conversion
    # factor is derived from the full PO data first (user 2026-09-14).
    _reconcile_received_pos()

    # Every producer shows its inputs: draw ingredient edges for ghost/WIP nodes whose recipe exists
    # but whose ingredient was never exploded into the graph (user 2026-09-14).  Before edge indexing
    # so the synthesized edges are included in the up/down walks.
    _synthesize_missing_producer_inputs()

    # Make each WO's summary agree with its own comp_shortage detail: an AVAILABLE component is never
    # the out-competed limiter, and its edge isn't 'competed' - it's idle because a different, missing
    # component blocks the WO (user 2026-09-16, PKG03).
    _reconcile_limiter_labels()

    # Index edges for fast upstream/downstream walks
    G['_up']  = {}
    G['_dn']  = {}
    G['_edge_index'] = {}
    for e in G['edges']:
        s, t = e['source'], e['target']
        G['_up'].setdefault(t, []).append(s)
        G['_dn'].setdefault(s, []).append(t)
        G['_edge_index'][(s, t)] = e

    # Build item_to_comps from graph structure  -  any item that receives BOM edges
    # has children (sub-components). Used for leaf detection in column assignment.
    _itc = {}
    # Also build reverse: comp_item â†’ set of WO node IDs that consume it
    # Used by resource view to show ALL global consumers, not just graph-connected ones
    _comp_to_wo_nodes = {}  # {comp_item: [node_id, ...]}
    for e in G['edges']:
        if e.get('bom_derived') or e.get('type','') in (
            'WIP_TO_FG','SUPPLY_TO_FG','WIP_TO_WIP','SUPPLY_TO_WIP','GHOST_TO_FG'
        ):
            tgt = G['_node_index'].get(e['target'], {})
            tgt_item = str(tgt.get('item', tgt.get('fg', ''))).strip()
            src = G['_node_index'].get(e['source'], {})
            src_item = str(src.get('item', src.get('fg', ''))).strip()
            if tgt_item and src_item:
                _itc.setdefault(tgt_item, set()).add(src_item)
            # Reverse: source component â†’ target WO nodes that consume it
            if src_item and e['target']:
                _comp_to_wo_nodes.setdefault(src_item, set()).add(e['target'])
    G['_item_to_comps']    = _itc
    G['_comp_to_wo_nodes'] = _comp_to_wo_nodes

    # BOM lookup tables  -  written by OP_Flat.py section 8.
    bom = G.get('bom') or {}
    G['_fg_bom']  = bom.get('fg_bom',  {})
    G['_wip_bom'] = bom.get('wip_bom', {})
    G['_oh']      = bom.get('oh',      {})
    G['_po']      = bom.get('po',      {})
    G['_wip_wos'] = bom.get('wip_wos', {})
    G['_desc']    = bom.get('desc',    {})

    # â"€â"€ Fallback: reconstruct from nodes and edges â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # If BOM tables are missing (old graph), rebuild from what we have.
    # This won't have qty-per-unit data but will show the structural chain.
    if not G['_fg_bom']:
        print('  [WARN] bom tables missing  -  reconstructing from edges (re-run OP_Flat.py)')
        ni = G['_node_index']

        # Rebuild _oh and _po from RAW node attributes
        for n in G['nodes']:
            if n['type'] == 'RAW':
                item = n.get('label') or n['id'].replace('RAW_','')
                G['_oh'][item] = float(n.get('oh', 0) or 0)
                G['_po'][item] = float(n.get('po_qty', 0) or 0)
            if n.get('desc'):
                item_key = (n.get('fg') or n.get('item') or
                            n['id'].replace('RAW_','').replace('WIPWO_','').split('_')[0])
                G['_desc'][item_key] = n['desc']

        # Rebuild _wip_wos from WIP_WO nodes
        for n in G['nodes']:
            if n['type'] in ('WIP_WO',):
                item = n.get('item', '')
                if item:
                    G['_wip_wos'].setdefault(item, []).append({
                        'wo_number':   n.get('wo_num', ''),
                        'qty':         float(n.get('qty_planned', n.get('qty', 0)) or 0),
                        'complete_dt': n.get('due_dt', ''),
                        'start_dt':    n.get('start_dt', ''),
                    })

        # Rebuild _fg_bom from existing BOM-derived edges
        for e in G['edges']:
            etype = e.get('type','')
            if etype not in ('SUPPLY_TO_FG','WIP_TO_FG','SUPPLY_TO_WIP','BOM_DERIVED'):
                continue
            src_n = ni.get(e['source'], {})
            tgt_n = ni.get(e['target'], {})
            src_t = src_n.get('type','')
            tgt_t = tgt_n.get('type','')

            if tgt_t == 'FG_WO':
                fg_item  = tgt_n.get('fg','')
                fg_qty   = float(tgt_n.get('qty_planned') or tgt_n.get('qty') or 1)
                if src_t == 'RAW':
                    comp = src_n.get('label') or e['source'].replace('RAW_','')
                    need = float(e.get('need_lbs') or e.get('avail_lbs') or 0)
                    qpu  = need / fg_qty if fg_qty > 0 and need > 0 else 1.0
                    G['_fg_bom'].setdefault(fg_item, {})[comp] = qpu
                elif src_t == 'WIP_WO':
                    comp = src_n.get('item','')
                    need = float(e.get('need_lbs') or 0)
                    qpu  = need / fg_qty if fg_qty > 0 and need > 0 else 1.0
                    if comp:
                        G['_fg_bom'].setdefault(fg_item, {})[comp] = qpu

            if tgt_t == 'WIP_WO':
                wip_item = tgt_n.get('item','')
                wip_qty  = float(tgt_n.get('qty', tgt_n.get('wip_planned', 0)) or 1)
                if src_t == 'RAW' and wip_item:
                    comp = src_n.get('label') or e['source'].replace('RAW_','')
                    need = float(e.get('need_lbs') or e.get('avail_lbs') or 0)
                    qpu  = need / wip_qty if wip_qty > 0 and need > 0 else 1.0
                    G['_wip_bom'].setdefault(wip_item, {})[comp] = qpu

        print(f'  Reconstructed: {len(G["_fg_bom"])} FG BOMs, '
              f'{len(G["_wip_bom"])} WIP BOMs, '
              f'{len(G["_wip_wos"])} WIP WO items')

    # Build FGâ†’SO index
    G['_fg_sos'] = {}
    for n in G['nodes']:
        if n['type'] == 'SO' and n.get('fg'):
            G['_fg_sos'].setdefault(n['fg'], []).append(n)

    # â"€â"€ Time-windowed FG_TO_SO demand pegging â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # Each WO's demand window: [WO.start_dt, next_sibling_WO.start_dt).
    # SOs shipping before the WO starts can't physically be filled by it.
    # SOs shipping after the next sibling's start belong to that later WO.
    # Zero any FG_TO_SO edge outside the source WO's window before the
    # conservation pass so that SO fill and so_shortage are computed correctly.
    ni = G['_node_index']
    _item_fg_wos: dict = {}
    for n in G['nodes']:
        if n.get('type') == 'FG_WO' and n.get('fg'):
            _item_fg_wos.setdefault(str(n['fg']), []).append(n)

    for wos in _item_fg_wos.values():
        wos.sort(key=lambda w: (
            _parse_dt(w.get('start_dt')) or _dt_date.max,
            _parse_dt(w.get('due_dt'))   or _dt_date.max,
            str(w.get('wo_num', ''))
        ))
        for i, wo in enumerate(wos):
            wo['_win_start'] = _parse_dt(wo.get('start_dt'))
            wo['_win_end']   = _parse_dt(wos[i + 1].get('start_dt')) if i + 1 < len(wos) else None

    for e in G['edges']:
        if e.get('type') != 'FG_TO_SO':
            continue
        src = ni.get(e['source'], {})
        tgt = ni.get(e['target'], {})
        if src.get('type') != 'FG_WO':
            continue
        ship    = _parse_dt(tgt.get('ship_dt'))
        w_start = src.get('_win_start')
        w_end   = src.get('_win_end')
        if ship is not None:
            if (w_start is not None and ship < w_start) or (w_end is not None and ship >= w_end):
                e['_out_of_window'] = True

    # ── Pure display mode ──────────────────────────────────────────────────────
    # All feasibility numbers, UOM conversions, lot traceability, and edge
    # annotations (_got_lbs, _got_qty, _got_uom, _feas_pct, _bom_items,
    # _supply_bom_items, source_lots) are pre-computed by OP and embedded in
    # optimizer_graph.json.  GraphAPI NEVER recomputes business logic.
    print('>>> Pure display mode — all data pre-computed by OP')
    ni = G['_node_index']

    # Safe back-fill for graph files built before the UOM-aware schema.
    # No-op on current files (all _got_* fields stamped by OP at export time).
    for e in G['edges']:
        if '_got_lbs' not in e:
            e['_got_lbs'] = round(float(e.get('nf_got_lbs',
                                          e.get('qty_lbs', 0)) or 0), 2)
        if '_got_uom' not in e:
            src = ni.get(e.get('source', ''), {})
            e['_got_uom'] = (src.get('uom') or 'LB').strip().upper()

    # Structural display flags — NOT calculations, just graph topology checks.
    # _has_components: FG WO has at least one supply edge (shows connectivity)
    # _zero_uorg: FG WO has qty_planned < 1 (filters empty WOs from triage)
    _fg_has_supply: set = set()
    for e in G['edges']:
        if e.get('type') in ('SUPPLY_TO_FG', 'WIP_TO_FG', 'GHOST_TO_FG'):
            _fg_has_supply.add(e['target'])
    for n in G['nodes']:
        if n.get('type') == 'FG_WO':
            n['_has_components'] = n['id'] in _fg_has_supply
    for n in G['nodes']:
        if n.get('type') == 'FG_WO':
            if float(n.get('qty_planned', 0) or 0) < 0.5:
                n['_zero_uorg'] = True


    # Force tooltip title for WIP nodes that have _bom_items pre-computed by OP.
    # No-op if OP already set title; safety net for older graph files.
    for n in G['nodes']:
        if n.get('type') in ('WIP_WO', 'WIP') and '_bom_items' in n:
            if not n.get('title'):
                _fp  = float(n.get('_individual_feas_pct', n.get('feas_pct', 100)) or 0)
                _lbl = n.get('item') or n.get('label') or n.get('id', '')
                n['title'] = f'WIP {_lbl} - {_fp:.1f}%'
    # _so_demand_windowed: in-window SO demand (annotation only  -  so_shortage is OP-GUI's)
    _wo_win_dem: dict = {}
    for e in G['edges']:
        if e.get('type') == 'FG_TO_SO' and not e.get('_out_of_window'):
            so_qty = float(ni.get(e['target'], {}).get('qty', 0) or 0)
            _wo_win_dem[e['source']] = _wo_win_dem.get(e['source'], 0.0) + so_qty
    for n in G['nodes']:
        if n.get('type') != 'FG_WO':
            continue
        n['_so_demand_windowed'] = round(_wo_win_dem.get(n['id'], 0.0), 1)

    # â"€â"€ PO timing: compute po_ontime / po_future on RAW nodes â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # OP-GUI may not write these fields. Derive them from po_lines.timing so the
    # time-phased display and available-supply calculation in the frontend are correct.
    for n in G['nodes']:
        if n.get('type') != 'RAW':
            continue
        po_lines = n.get('po_lines', []) or []
        if not po_lines:
            continue
        if 'po_ontime' not in n:
            on_time = sum(float(pl.get('qty_lbs', 0) or 0) for pl in po_lines
                          if pl.get('timing', '') in ('ON_TIME', 'PARTIAL'))
            future  = sum(float(pl.get('qty_lbs', 0) or 0) for pl in po_lines
                          if pl.get('timing', '') not in ('ON_TIME', 'PARTIAL'))
            n['po_ontime'] = round(on_time, 1)
            n['po_future'] = round(future, 1)

    # â"€â"€ PO timing: annotate SUPPLY_TO_FG edges where late POs inflate coverage â"€â"€
    # If a RAW ingredient's on-time supply (OH + on-time POs) is less than what
    # was allocated to an FG WO, flag the edge so the ingredient panel can warn.
    for e in G['edges']:
        if e.get('type') != 'SUPPLY_TO_FG':
            continue
        src = ni.get(e['source'], {})
        tgt = ni.get(e['target'], {})
        if src.get('type') != 'RAW' or tgt.get('type') != 'FG_WO':
            continue
        nf_got   = float(e.get('nf_got_lbs', 0) or e.get('qty', 0) or 0)
        if nf_got <= 0:
            continue
        oh       = float(src.get('oh', 0) or 0)
        po_on    = float(src.get('po_ontime', 0) or 0)
        timely   = oh + po_on
        late_po  = float(src.get('po_future', 0) or 0)
        if late_po > 0 and timely < nf_got - 0.5:
            e['_timing_warn']    = True
            e['_timely_lbs']     = round(timely, 1)
            e['_late_po_lbs']    = round(late_po, 1)
            e['_timing_gap_lbs'] = round(nf_got - timely, 1)

    print(f"  Loaded {len(G['nodes'])} nodes, {len(G['edges'])} edges")
    print(f"  BOM tables: {'present' if G.get('bom') else 'reconstructed from edges  -  re-run OP_Flat.py for full accuracy'}")


# â"€â"€ Neighborhood traversal â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
def get_neighborhood(start_ids, hops, pressure_min=0, show_ghost=True):
    """Return set of node_ids in the neighborhood of start_ids."""
    ni  = G['_node_index']
    adj = {}
    for e in G['edges']:
        adj.setdefault(e['source'], []).append(e)
        adj.setdefault(e['target'], []).append(e)

    visited  = set(start_ids)
    frontier = set(start_ids)

    for _ in range(hops):
        nxt = set()
        for nid in frontier:
            for e in adj.get(nid, []):
                other = e['target'] if e['source'] == nid else e['source']
                if other not in visited:
                    nxt.add(other)
                    visited.add(other)
        frontier = nxt

    if pressure_min > 0:
        visited = {
            nid for nid in visited
            if (ni[nid].get('pressure', 0) or 0) * 100 >= pressure_min
            or ni[nid].get('status') in ('RED', 'YELLOW')
            or ni[nid]['type'].startswith('GHOST')
            or nid in start_ids
        }

    if not show_ghost:
        visited = {nid for nid in visited
                   if not ni[nid]['type'].startswith('GHOST')}

    return visited


# â"€â"€ Routes â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€

CYTOSCAPE_PATH = os.path.join(HERE, 'cytoscape.min.js')

def ensure_cytoscape():
    """Download Cytoscape once and cache it locally so Edge tracking prevention can't block it."""
    if os.path.exists(CYTOSCAPE_PATH) and os.path.getsize(CYTOSCAPE_PATH) > 100000:
        print(f'  Cytoscape:    {CYTOSCAPE_PATH} (cached)')
        return
    print('  Downloading Cytoscape.js (one-time)...')
    import urllib.request
    try:
        url = 'https://cdnjs.cloudflare.com/ajax/libs/cytoscape/3.28.1/cytoscape.min.js'
        urllib.request.urlretrieve(url, CYTOSCAPE_PATH)
        print(f'  Cytoscape downloaded: {os.path.getsize(CYTOSCAPE_PATH):,} bytes')
    except Exception as e:
        print(f'  [WARN] Could not download Cytoscape: {e}')
        print(f'  Manually download from:')
        print(f'  https://cdnjs.cloudflare.com/ajax/libs/cytoscape/3.28.1/cytoscape.min.js')
        print(f'  and save as: {CYTOSCAPE_PATH}')

@app.route('/cytoscape.min.js')
def serve_cytoscape():
    """Serve Cytoscape from local file  -  bypasses Edge tracking prevention."""
    if os.path.exists(CYTOSCAPE_PATH):
        return send_from_directory(HERE, 'cytoscape.min.js',
                                   mimetype='application/javascript')
    # Fallback redirect to CDN
    from flask import redirect
    return redirect('https://cdnjs.cloudflare.com/ajax/libs/cytoscape/3.28.1/cytoscape.min.js')

@app.route('/favicon.ico')
def favicon():
    return '', 204  # suppress 404 noise

@app.route('/')
def index():
    viewer = os.path.join(HERE, 'graph_viewer.html')
    if not os.path.exists(viewer):
        files = '\n'.join(f'  {f}' for f in sorted(os.listdir(HERE))
                         if f.endswith(('.html','.py','.json','.bat')))
        return (f'<pre style="font-family:monospace;padding:20px">'
                f'graph_viewer.html not found.\n\n'
                f'Looking in: {HERE}\n\n'
                f'Files here:\n{files}\n\n'
                f'Copy graph_viewer.html into that folder.</pre>'), 404
    # NEVER let the browser serve a STALE viewer (user 2026-09-22: kept seeing the OLD panel / edge
    # behaviour after rebuilds because the cached graph_viewer.html lacked the new renderer).  The page is
    # small; always send it fresh so a server update is picked up on a plain reload.
    # BUILD STAMP (user 2026-10-04): inject this served file's build time + the PID/port so the planner can
    # confirm at a glance they're on FRESH code and not a stale server left on 8791 (a recurring confusion).
    try:
        import time as _t_bs, datetime as _dt_bs
        _html = open(viewer, 'r', encoding='utf-8').read()
        _mt = _dt_bs.datetime.fromtimestamp(os.path.getmtime(viewer)).strftime('%Y-%m-%d %H:%M')
        _stamp = f'build {_mt} · pid {os.getpid()}'
        _html = _html.replace('__BUILD_STAMP__', _stamp)
        from flask import Response as _Resp_bs
        resp = _Resp_bs(_html, mimetype='text/html')
    except Exception:
        resp = send_from_directory(HERE, 'graph_viewer.html')
    resp.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    resp.headers['Pragma'] = 'no-cache'
    resp.headers['Expires'] = '0'
    return resp

@app.route('/api/meta')
def meta():
    """Graph summary stats  -  loaded on page open.
    Returns slim summaries only (no comp_diag etc.) to keep response fast.
    Full node detail is fetched on demand via /api/node/<id> or /api/chain.
    """
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500

    ni  = G.get('_node_index', {})   # node lookup  -  same pattern as chain endpoint
    _ni = ni

    TRIAGE_FIELDS = {
        'id','type','status','fg','label','desc','wo_num','due_dt',
        'feas_pct','pressure','so_shortage','shortage','qty_planned','qty_feasible',
        'start_dt','item','for_fg','for_fg_desc','affects_fgs',
        'binding_comp','short_qty','arrive_dt','component','wp_suggestions',
        'nf_fill','produce_to_stock','nf_cut',
        'has_so','uorg_gt_so','uorg_excess',
        'timing_gap','timing_comp','timing_avail_day','has_later_wo',
        'batch_multiple','_so_demand_windowed','_zero_uorg','_has_components','_wip_pool_feas_pct',
        'uom', '_lbs_per_unit',
    }

    def slim(n):

        return {k: v for k, v in n.items() if k in TRIAGE_FIELDS}

    # Build SO lookup: which FG WOs have at least one SO connected?
    # Count both: FG_TO_SO edges AND SO nodes whose fg field matches the FG item
    fg_has_so = set()
    fg_so_demand = {}
    counted_so_ids: set = set()   # avoid double-counting SOs that have edges AND match by item

    for e in G['edges']:
        if e.get('type') == 'FG_TO_SO' and not e.get('_out_of_window'):
            fg_has_so.add(e['source'])
            so_n = _ni.get(e['target'], {})
            so_qty = float(so_n.get('qty', 0) or 0)
            if e['target'] not in counted_so_ids:
                counted_so_ids.add(e['target'])
                fg_so_demand[e['source']] = fg_so_demand.get(e['source'], 0) + so_qty

    # Fallback: PQOH-covered SOs have no FG_TO_SO edge; assign each to its time-windowed WO.
    # Use the _win_start/_win_end already stamped on WO nodes by load_graph().
    # Build item â†’ sorted [(win_start, win_end, wo_id)] once for O(1) lookup per SO.
    _item_windows: dict = {}
    for n in G['nodes']:
        if n.get('type') == 'FG_WO' and n.get('fg'):
            _item_windows.setdefault(str(n['fg']), []).append(
                (n.get('_win_start'), n.get('_win_end'), n['id'])
            )
    for wins in _item_windows.values():
        wins.sort(key=lambda t: t[0] or _dt_date.max)

    for n in G['nodes']:
        if n['type'] != 'SO' or not n.get('fg') or n['id'] in counted_so_ids:
            continue
        ship  = _parse_dt(n.get('ship_dt'))
        wo_id = None
        for w_start, w_end, wid in _item_windows.get(str(n['fg']), []):
            in_lower = (w_start is None or ship is None or ship >= w_start)
            in_upper = (w_end   is None or ship is None or ship <  w_end)
            if in_lower and in_upper:
                wo_id = wid
                break
        if wo_id:
            fg_has_so.add(wo_id)
            fg_so_demand[wo_id] = fg_so_demand.get(wo_id, 0) + float(n.get('qty', 0) or 0)

    ghost_wip = [slim(n) for n in G['nodes']
                 if n['type'] == 'GHOST_WIP']
    ghost_raw = [slim(n) for n in G['nodes']
                 if n['type'] == 'GHOST_RAW']
    short_fgs = [slim(n) for n in G['nodes']
                 if n['type'] == 'FG_WO' and n.get('status') != 'GREEN']
    # Feasible (GREEN) FG WOs  -  these are cut candidates.
    # They have supply allocated and can free components for short WOs.
    feasible_fgs = [slim(n) for n in G['nodes']
                    if n['type'] == 'FG_WO' and n.get('status') == 'GREEN']

    # Overage FG WOs  -  suggested cuts (nf_cut=True or nf_fill<0 or produce_to_stock)
    overage_fgs = [slim(n) for n in G['nodes']
                   if n['type'] == 'FG_WO' and (
                       n.get('nf_cut') or
                       float(n.get('nf_fill',0) or 0) < -0.5 or
                       n.get('produce_to_stock')
                   )]

    # Tag each with has_so and uorg_gt so triage can filter
    for n in short_fgs + overage_fgs + feasible_fgs:
        n['has_so'] = n['id'] in fg_has_so
        n['has_so'] = n['id'] in fg_has_so
        planned = float(n.get('qty_planned', 0) or 0)
        so_total = fg_so_demand.get(n['id'], 0)
        n['uorg_gt_so'] = planned > so_total + 0.5 and so_total >= 0
        n['uorg_excess'] = round(planned - so_total, 0)

    return jsonify({
        'meta':          G.get('meta', {}),
        'short_fgs':     short_fgs,
        'ghost_nodes':   ghost_wip,
        'raw_zero':      ghost_raw,
        'overage_fgs':   overage_fgs,
        'feasible_fgs':  feasible_fgs,
        'total_nodes':   len(G['nodes']),
        'total_edges':   len(G['edges']),
    })

@app.route('/api/subgraph')
def subgraph():
    """
    Return a subgraph slice.
    Query params:
      mode          triage | component | chain | focus
      focus         comma-separated node IDs (for component/chain/focus modes)
      hops          int, default 2
      pressure_min  int 0-100, default 0
      show_ghost    1|0, default 1
      show_uorg     1|0, default 1
      show_supply   1|0, default 1
    """
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500

    mode         = request.args.get('mode', 'triage')
    focus_raw    = request.args.get('focus', '')
    hops         = min(int(request.args.get('hops', 2)), 4)
    pressure_min = int(request.args.get('pressure_min', 0))
    show_ghost   = request.args.get('show_ghost',   '1') == '1'
    show_uorg    = request.args.get('show_uorg',    '1') == '1'
    show_supply  = request.args.get('show_supply',  '1') == '1'
    show_po      = request.args.get('show_po',      '1') == '1'
    show_late_po = request.args.get('show_late_po', '1') == '1'

    ni = G['_node_index']

    # â"€â"€ Determine seed nodes â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    if mode == 'triage':
        # Only FG WOs that are genuinely short  -  sort by pressure, take top 20
        # This keeps the initial view focused and fast
        short_fgs = sorted(
            [n for n in G['nodes']
             if n['type'] == 'FG_WO' and n['status'] in ('RED', 'YELLOW')],
            key=lambda n: float(n.get('pressure', 0) or 0),
            reverse=True
        )[:20]
        ghost_nodes = [n for n in G['nodes'] if n['type'].startswith('GHOST')][:10]
        seeds = [n['id'] for n in short_fgs + ghost_nodes]
        hops = 1  # direct neighbors only  -  keeps node count manageable

    elif mode == 'focus' and focus_raw:
        seeds = [s.strip() for s in focus_raw.split(',') if s.strip() in ni]

    elif mode == 'component' and focus_raw:
        # Component mode: seed from the clicked RAW node
        seeds = [s.strip() for s in focus_raw.split(',') if s.strip() in ni]

    elif mode == 'chain' and focus_raw:
        # Chain mode: seed from clicked FG WO
        seeds = [s.strip() for s in focus_raw.split(',') if s.strip() in ni]

    else:
        # Fallback  -  triage
        seeds = [n['id'] for n in G['nodes'] if n['status'] in ('RED', 'YELLOW')]
        hops  = 1

    if not seeds:
        return jsonify({'nodes': [], 'edges': [], 'total': 0})

    visited_set = get_neighborhood(seeds, hops, pressure_min, show_ghost)
    nodes = [ni[nid] for nid in visited_set if nid in ni]
    edges = [e for e in G['edges'] if e['source'] in visited_set and e['target'] in visited_set]

    # â"€â"€ Remove orphan nodes (no edges) unless they are seeds or ghosts â"€â"€â"€â"€â"€â"€â"€â"€
    # Isolated nodes with no connections just create visual noise
    connected = set()
    for e in edges:
        connected.add(e['source'])
        connected.add(e['target'])
    seed_set = set(seeds)
    nodes = [n for n in nodes
             if n['id'] in connected
             or n['id'] in seed_set
             or n['type'].startswith('GHOST')]

    # â"€â"€ Hard cap  -  never send more than 150 nodes at once â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # If over cap, keep seeds + their direct neighbors, drop the rest
    NODE_CAP = 150
    if len(nodes) > NODE_CAP:
        seed_set    = set(seeds)
        # Priority: seeds first, then by pressure desc
        nodes_sorted = sorted(nodes,
                               key=lambda n: (0 if n['id'] in seed_set else 1,
                                              -float(n.get('pressure', 0) or 0)))
        nodes = nodes_sorted[:NODE_CAP]
        kept  = {n['id'] for n in nodes}
        edges = [e for e in edges
                 if e['source'] in kept and e['target'] in kept]

    # ── Re-check orphans after NODE_CAP edge strip ───────────────────────────
    # NODE_CAP may have removed edges whose endpoints are still in the node
    # list.  Every non-seed node that now has no edges is a floating orphan.
    _cap_endpoints = set()
    for e in edges:
        _cap_endpoints.add(e['source'])
        _cap_endpoints.add(e['target'])
    nodes = [n for n in nodes
             if n['id'] in _cap_endpoints
             or n['id'] in seed_set
             or n.get('type', '').startswith('GHOST')]
    _cap_kept = {n['id'] for n in nodes}
    edges = [e for e in edges if e['source'] in _cap_kept and e['target'] in _cap_kept]
    # ────────────────────────────────────────────────────────────────────────

    # â"€â"€ Filter edge types and node types â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    if not show_uorg:
        edges = [e for e in edges if 'uorg' not in (e.get('type','') or '').lower()]
    if not show_supply:
        edges = [e for e in edges if 'uorg' in (e.get('type','') or '').lower()]

    # PO visibility
    if not show_po:
        po_ids = {n['id'] for n in nodes if n['type'] == 'PO'}
        nodes  = [n for n in nodes if n['id'] not in po_ids]
        edges  = [e for e in edges if e.get('source') not in po_ids and e.get('target') not in po_ids]
    elif not show_late_po:
        late_ids = {n['id'] for n in nodes if n['type'] == 'PO' and n.get('timing') == 'TOO_LATE'}
        nodes = [n for n in nodes if n['id'] not in late_ids]
        edges = [e for e in edges if e.get('source') not in late_ids and e.get('target') not in late_ids]

    # When a what-if has been BAKED (committed), overlay the baked node/edge values here too so the
    # MAIN/triage graph shows the post-what-if state, not just the focused chain (user 2026-06-25).
    if _graph_committed and (_committed_vals or _committed_edge_vals):
        nodes = [dict(n, **_committed_vals.get(n.get('id'), {})) for n in nodes]
        edges = [dict(e, **_committed_edge_vals.get(e.get('id'), {})) for e in edges]
    return jsonify({
        'nodes':           nodes,
        'edges':           edges,
        'seeds':           seeds,
        'total':           len(nodes),
        'total_available': len(G['nodes']),
        'capped':          len(nodes) == NODE_CAP,
        'mode':            mode,
        'hops':            hops,
    })


@app.route("/api/nf_cuts")
def nf_cuts():
    """
    Return actionable items for the NF-JDE Cuts panel.

    CUT candidates  -  derived directly from graph state, not from OP-GUI flags:
      Any FG_WO where feas_pct > 0  AND  qty_planned > _so_demand_windowed.
      These are WOs that are actually producing something beyond their window's
      SO demand. Cutting them frees real components. The planner runs the
      whatif simulation to see where those components go on the map.

    INCREASE candidates  -  UORG < windowed SO demand (demand-constrained):
      Planner should raise UORG in JDE and re-run OP Flat.
    """
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500

    ni: dict = G.get('_node_index', {})

    # â"€â"€ 1. CUT candidates â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # Source priority:
    #   a) Optimizer DIAL_DOWN / nf_cut suggestions (globally optimal per Lagrangian)
    #   b) Graph-derived surplus (qty_feas > windowed SO demand)
    # Both run through the same two validity gates before being surfaced:
    #   Gate 1: cut_to â‰¥ windowed SO demand (no SO loses fill)
    #   Gate 2: FG OH + cut_to_prod â‰¥ safe_stock (inventory floor maintained)

    # Build SO demand lookup from graph
    _so_fill_by_fg: dict = {}   # {fg item string: total filled qty across its SOs}
    for _n2 in G['nodes']:
        if _n2.get('type') == 'SO' and _n2.get('fg'):
            _fg_key = str(_n2['fg']).strip()
            _so_fill_by_fg[_fg_key] = _so_fill_by_fg.get(_fg_key, 0.0) + float(_n2.get('filled_qty', 0) or 0)

    # â"€â"€ Gate 3 pre-screen: only surface cuts where freed supply can benefit a short FG â"€â"€
    # Supply competition happens at the RAW ingredient level: two FG WOs that each consume
    # the same RAW (possibly through different WIP WOs) are genuine competitors.
    # Gate 3 checks 2 hops: FG â†’ WIP â†’ RAW.  If no short FG shares any RAW ingredient
    # with the cut candidate, cutting it frees nothing useful and is hidden entirely.
    _fg_node_ids: set  = {_nx['id'] for _nx in G['nodes'] if _nx.get('type') == 'FG_WO'}
    _raw_node_ids: set = {_nx['id'] for _nx in G['nodes'] if _nx.get('type') == 'RAW'}
    _wip_node_ids: set = {_nx['id'] for _nx in G['nodes'] if _nx.get('type') == 'WIP_WO'}
    _supply_node_ids   = _raw_node_ids | _wip_node_ids

    # edge_tgt_to_srcs: target_nid â†’ set of source_nids (excluding demand edges)
    _edge_tgt_to_srcs: dict = {}
    for _e in G.get('edges', []):
        if _e.get('type') in ('UORG_DEMAND', 'FG_TO_SO', 'PO_TO_RAW'):
            continue
        _es, _et = _e.get('source', ''), _e.get('target', '')
        if _es and _et:
            _edge_tgt_to_srcs.setdefault(_et, set()).add(_es)

    def _fg_supply_set(fg_nid: str) -> set:
        """
        All RAW + WIP nodes reachable upstream from fg_nid at any depth.

        A single cut rarely frees every bottleneck ingredient on its own.
        Gate 3 asks only: "could this cut contribute supply toward any short FG?"
        That means we include the cut if ANY freed resource (RAW or WIP, at any
        hop depth through the BOM chain) is also consumed by a short FG  -  even
        if the freed amount alone wouldn't complete that FG's BOM.  The planner
        stages multiple cuts; the whatif simulation shows the combined effect.
        """
        supply: set = set()
        frontier: set = set(_edge_tgt_to_srcs.get(fg_nid, set()))
        while frontier:
            nxt: set = set()
            for nid in frontier:
                if nid in supply or nid not in _supply_node_ids:
                    continue
                supply.add(nid)
                for _up in _edge_tgt_to_srcs.get(nid, set()):
                    if _up not in supply:
                        nxt.add(_up)
            frontier = nxt
        return supply

    # FG items that have at least one SO node in the graph
    _fg_items_with_so: set = set()
    for _nx in G['nodes']:
        if _nx.get('type') == 'SO' and _nx.get('fg'):
            _fg_items_with_so.add(str(_nx['fg']).strip())

    # Short FG WOs: feas < 99% AND has SO demand by ANY indicator:
    #   â€¢ _so_demand_windowed > 0 (in-window SOs)
    #   â€¢ has_so flag from graph builder
    #   â€¢ matching SO node exists in graph
    #   â€¢ status RED/YELLOW (OP already identified as short)
    # Using all four ensures we never miss a short FG because SOs fell outside
    # the planning window (_so_demand_windowed=0 even though demand is real).
    _short_fg_ids: set = set()
    for _nx in G['nodes']:
        if _nx.get('type') == 'FG_WO':
            _feas_nx = float(_nx.get('feas_pct', 0) or 0)
            if _feas_nx >= 98.5:
                continue
            _fg_item_nx = str(_nx.get('fg') or _nx.get('item') or '').strip()
            _has_so = (
                float(_nx.get('_so_demand_windowed', 0) or 0) > 0.5
                or bool(_nx.get('has_so'))
                or _fg_item_nx in _fg_items_with_so
                or _nx.get('status') in ('RED', 'YELLOW')
            )
            if _has_so:
                _short_fg_ids.add(_nx['id'])

    # All supply nodes (RAW + WIP) consumed by at least one short FG at any depth.
    # Used to find cut candidates that share any supply node with a short FG  - 
    # individually or as part of a multi-cut combination.
    _short_supply_set: set = set()
    for _sfid in _short_fg_ids:
        _short_supply_set.update(_fg_supply_set(_sfid))

    print(f"[nf_cuts] Gate3 pre-screen: {len(_short_fg_ids)} short FGs, "
          f"{len(_short_supply_set)} shared supply nodes (RAW+WIP)")

    # Pre-build FG_STOCK pool lookup for pool-simulation gate (Gate 1b).
    # Avoids O(edgesÂ²) scanning inside the cut loop.
    _nf_ft_feeders: dict = {}   # {stock_nid: [(fg_nid, feas_frac, qty_planned)]}
    _nf_ft_sos:     dict = {}   # {stock_nid: [(so_nid, qty, ship_dt)]}
    _nf_ft_oh:      dict = {}   # {stock_nid: oh_initial}
    _nf_fg_to_stk:  dict = {}   # {fg_nid: stock_nid}
    for _ne in G.get('edges', []):
        _net = _ne.get('type', '')
        if _net == 'FG_TO_STOCK':
            _nfg, _nsk = _ne['source'], _ne['target']
            _nf_fg_to_stk[_nfg] = _nsk
            _nfn = ni.get(_nfg, {})
            _nf_ft_feeders.setdefault(_nsk, []).append((
                _nfg,
                float(_nfn.get('feas_pct', 0) or 0) / 100.0,
                float(_nfn.get('qty_planned', 0) or 0),
            ))
            if _nsk not in _nf_ft_oh:
                _nf_ft_oh[_nsk] = float(ni.get(_nsk, {}).get('oh_initial', 0) or 0)
        elif _net == 'STOCK_TO_SO':
            _nsk2, _nson = _ne['source'], _ne['target']
            _nf_ft_sos.setdefault(_nsk2, []).append((
                _nson,
                float(ni.get(_nson, {}).get('qty', 0) or 0),
                str(ni.get(_nson, {}).get('ship_dt', '9999')),
            ))

    cuts = []
    seen_ids: set = set()
    for n in G['nodes']:
        if n.get('type') != 'FG_WO': continue
        feas_pct   = float(n.get('feas_pct', 0) or 0)
        qty_plan   = float(n.get('qty_planned', 0) or 0)
        win_dem    = float(n.get('_so_demand_windowed', 0) or 0)
        qty_feas   = float(n.get('qty_feasible', 0) or 0)
        fg_oh      = float(n.get('fg_oh', 0) or 0)
        safe_stock = float(n.get('safe_stock', 0) or 0)
        if qty_feas <= 0: qty_feas = qty_plan * feas_pct / 100.0

        # Demand floor = windowed SO demand only: SOs with ship_dt in
        # [WO.start_dt, next_sibling_WO.start_dt).  Out-of-window SOs belong
        # to the adjacent WO for this item and must not inflate this WO's floor.
        demand_floor = win_dem   # _so_demand_windowed  -  already computed at graph load

        if qty_feas <= demand_floor + 0.5: continue   # production at or below demand
        if qty_plan <= demand_floor + 0.5: continue

        ba_size = float(n.get('batch_multiple', 1) or 1)
        ba_min  = float(n.get('batch_min',      0) or 0)

        # Determine cut_to target:
        # (a) If optimizer flagged this WO with a nf_cut suggestion, use that target
        _opt_cut_to = float(n.get('nf_cut_to') or n.get('nf_suggested_qty') or 0)
        if _opt_cut_to > 0.5 and _opt_cut_to < qty_plan:
            cut_to = _opt_cut_to
            source = 'optimizer'
        else:
            # (b) Graph-derived: cut to demand floor + safety stock gap
            ss_gap = max(0.0, safe_stock - fg_oh)
            cut_to = demand_floor + ss_gap
            source = 'graph'

        # Feas-adjusted floor: UORG needed so that production at current feas%
        # still covers (windowed_SO + SS_gap).  Never cut below this.
        ss_gap = max(0.0, safe_stock - fg_oh)
        floor_cs = demand_floor + ss_gap   # cases needed after cut
        if feas_pct > 0:
            cut_to_uorg = floor_cs * 100.0 / feas_pct
        else:
            cut_to_uorg = floor_cs
        cut_to  = _batch_ceil(cut_to_uorg, ba_size, ba_min)
        net_cut = qty_plan - cut_to
        if net_cut < 0.5: continue

        # â"€â"€ Gate 1: SO fill check â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
        # After cutting UORG to cut_to, actual production at current feas must cover
        # demand_floor.  Using original feas_pct is the conservative bound (feas can
        # only stay equal or drop slightly as freed supply goes to other FGs).
        _actual_after_cut = cut_to * feas_pct / 100.0
        _gate1_ok = _actual_after_cut >= demand_floor - 0.5
        _gate1_msg = ('' if _gate1_ok else
                      f'would reduce SO fill: {round(_actual_after_cut,1)} cs produced '
                      f'< {round(demand_floor,1)} cs SO demand at {round(feas_pct,0)}% feas')

        # â"€â"€ Gate 1b: pool simulation  -  ensure no SO loses fill â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
        # Uses the full FG_STOCK pool (OH + all WO yields) rather than just this
        # WO's contribution, so cuts that look fine in isolation can't reduce
        # fill on a partially-covered SO that this WO was the sole supplier for.
        _stk_nid = _nf_fg_to_stk.get(n['id'])
        if _stk_nid:
            _p_orig = _nf_ft_oh.get(_stk_nid, 0.0) + sum(
                f * q for _, f, q in _nf_ft_feeders.get(_stk_nid, []))
            _p_new  = _nf_ft_oh.get(_stk_nid, 0.0) + sum(
                (cut_to * feas_pct / 100.0 if _nid2 == n['id'] else _f2 * _q2)
                for _nid2, _f2, _q2 in _nf_ft_feeders.get(_stk_nid, []))
            _sos_s = sorted(_nf_ft_sos.get(_stk_nid, []), key=lambda x: x[2])
            _ao, _an = _p_orig, _p_new
            _max_loss = 0.0
            for _, _sneed, _ in _sos_s:
                _fo = min(_ao, _sneed); _fn = min(_an, _sneed)
                _ao -= _fo; _an -= _fn
                _max_loss = max(_max_loss, _fo - _fn)
            if _max_loss > 0.5:
                _gate1_ok = False
                _gate1_msg = (f'pool simulation: SO fill drops {round(_max_loss,1)} cs '
                              f'(pool {round(_p_orig,1)}â†’{round(_p_new,1)} cs vs '
                              f'{len(_sos_s)} SOs)')

        # â"€â"€ Gate 2: safety stock check â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
        # Net remaining = FG OH + new production - total SO demand â‰¥ safe_stock
        _new_prod     = cut_to
        _net_after    = fg_oh + _new_prod - demand_floor
        _gate2_ok     = _net_after >= safe_stock - 0.5 or safe_stock <= 0
        _gate2_msg    = '' if _gate2_ok else f'net {round(_net_after,1)} cs below SS {round(safe_stock,1)} cs'

        # â"€â"€ Gate 3: SO fill benefit check â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
        # Only surface cuts whose freed RAW ingredients are consumed by at least
        # one short FG WO (feas < 99%, has SO demand).  Supply competition is at
        # the RAW level  -  two FG WOs may use different WIP nodes but both pull
        # from the same RAW pool, so check 2 hops upstream.
        # Safety valve: if the pre-screen couldn't identify any short FGs (empty
        # graph, all SOs out of window, etc.) skip Gate 3 so the list isn't blank.
        if _short_supply_set:
            _cut_supply = _fg_supply_set(n['id'])
            if not _cut_supply or not _cut_supply.intersection(_short_supply_set):
                continue

        valid       = _gate1_ok and _gate2_ok
        if not valid:
            continue   # blocked cuts are not shown in the NF panel

        wo_clean = str(n.get('wo_num', '') or n.get('wo_number', '')).replace('.0', '').strip()
        _fg_item = n.get('fg', '') or n.get('item', '') or n.get('fg_item', '') or n.get('label', '') or wo_clean
        _fg_desc = n.get('desc', '') or n.get('description', '') or n.get('label', '') or _fg_item
        seen_ids.add(n['id'])
        cuts.append({
            'id':             n['id'],
            'wo_num':         wo_clean,
            'fg':             _fg_item,
            'desc':           _fg_desc,
            'due_dt':         n.get('due_dt', ''),
            'start_dt':       n.get('start_dt', ''),
            'qty_planned':    qty_plan,
            'nf_cut_to':      round(cut_to, 1),
            'nf_net_cut':     round(net_cut, 1),
            'nf_so_demand':        round(win_dem, 1),
            'nf_total_so_demand':  round(win_dem, 1),   # windowed only  -  out-of-window SOs belong to adjacent WO
            'nf_demand_floor':     round(demand_floor, 1),
            'safe_stock':     round(safe_stock, 1),
            'fg_oh':          round(fg_oh, 1),
            'ss_gap':         round(max(0.0, safe_stock - fg_oh), 1),
            'net_after_cut':  round(_net_after, 1),
            'feas_pct':       round(feas_pct, 1),
            'status':         n.get('status', ''),
            'batch_multiple': ba_size,
            'source':         source,
            'impotent':       False,
        })

    cuts.sort(key=lambda x: -x['nf_net_cut'])

    # â"€â"€ 2. INCREASE  -  UORG < windowed SO demand (demand-constrained) â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # WO is sized too small for its committed orders. Planner must raise UORG
    # in JDE and re-run OP Flat  -  the whatif simulation cannot conjure supply.
    increases = []
    cut_ids = seen_ids
    for n in G['nodes']:
        if n.get('type') != 'FG_WO': continue
        if n['id'] in cut_ids: continue
        qty_plan = float(n.get('qty_planned', 0) or 0)
        win_dem  = float(n.get('_so_demand_windowed', 0) or 0)
        so_short = float(n.get('so_shortage', 0) or 0)
        feas     = float(n.get('feas_pct', 0) or 0)
        if so_short < 0.5: continue          # no open SO shortage
        gap = win_dem - qty_plan             # how much UORG is below window demand
        if gap < 0.5: continue              # UORG already covers window demand
        ba_size = float(n.get('batch_multiple', 1) or 1)
        ba_min  = float(n.get('batch_min',      0) or 0)
        dial_to = _batch_ceil(win_dem, ba_size, ba_min)
        wo_clean = str(n.get('wo_num','')).replace('.0','').strip()
        increases.append({
            'type':           'INCREASE',
            'id':             n['id'],
            'wo_num':         wo_clean,
            'fg':             n.get('fg',''),
            'desc':           n.get('desc',''),
            'due_dt':         n.get('due_dt',''),
            'start_dt':       n.get('start_dt',''),
            'uorg':           qty_plan,
            'so_demand':      round(win_dem, 1),
            'so_short':       round(so_short, 1),
            'uorg_gap':       round(gap, 1),
            'dial_to':        round(dial_to, 1),
            'feas_pct':       round(feas, 1),
            'status':         n.get('status',''),
            'batch_multiple': ba_size,
            'limiting_comp':  n.get('limiting_comp',''),
        })
    increases.sort(key=lambda x: -x['so_short'])

    return jsonify({
        'cuts':      cuts,
        'increases': increases[:100],
        'total':     len(cuts),
        'total_inc': len(increases),
    })


@app.route("/api/export_cuts_excel")
def export_cuts_excel():
    """
    Export current graph state + NF cut recommendations to Excel.

    Three tabs:
      1. WO Feasibility   -  all FG_WOs: planned, feasible, feas%, SO demand, cut target
      2. SO Fill          -  all SOs: need, filled, fill%, short qty
      3. Inventory        -  FG_STOCK nodes: OH, total pool, SO allocated, remaining, SS

    Does NOT simulate cascade effects  -  snapshot of current state only.
    Cut recommendations come from the /api/nf_cuts logic applied inline.
    """
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    if not _HAS_OPENPYXL:
        return jsonify({'error': 'openpyxl not installed  -  run: pip install openpyxl'}), 500

    ni = G['_node_index']

    # â"€â"€ helpers â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    _HDR  = Font(bold=True, color='FFFFFF')
    _HDR_FILL_BLUE  = PatternFill('solid', fgColor='1E3A5F')
    _HDR_FILL_GREEN = PatternFill('solid', fgColor='1A4731')
    _HDR_FILL_AMBER = PatternFill('solid', fgColor='4D2E00')
    _RED_FILL   = PatternFill('solid', fgColor='3D1010')
    _AMB_FILL   = PatternFill('solid', fgColor='3D2800')
    _GRN_FILL   = PatternFill('solid', fgColor='0D2E1A')
    _CENTER     = Alignment(horizontal='center')

    def _style_header(ws, row, fill):
        for cell in ws[row]:
            cell.font      = _HDR
            cell.fill      = fill
            cell.alignment = _CENTER

    def _autowidth(ws, min_w=10, max_w=40):
        for col in ws.columns:
            best = min_w
            for cell in col:
                try:
                    best = max(best, min(max_w, len(str(cell.value or '')) + 2))
                except Exception:
                    pass
            ws.column_dimensions[get_column_letter(col[0].column)].width = best

    def _pct_color(pct):
        if pct >= 99: return _GRN_FILL
        if pct > 0:   return _AMB_FILL
        return _RED_FILL

    wb = openpyxl.Workbook()

    # â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
    # Tab 1  -  WO Feasibility
    # â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
    ws1 = wb.active
    ws1.title = 'WO Feasibility'
    hdr1 = ['WO#', 'FG Item', 'Description', 'Start', 'Due',
            'Planned cs', 'Feasible cs', 'Feas%',
            'SO Demand cs', 'FG OH cs', 'Safe Stock cs',
            'Cut To cs', 'Net Cut cs', 'Valid Cut?', 'Block Reason', 'Source']
    ws1.append(hdr1)
    _style_header(ws1, 1, _HDR_FILL_BLUE)

    for n in sorted(G['nodes'], key=lambda x: (x.get('fg',''), x.get('due_dt',''))):
        if n.get('type') != 'FG_WO': continue
        feas_pct  = float(n.get('feas_pct', 0) or 0)
        qty_plan  = float(n.get('qty_planned', 0) or 0)
        qty_feas  = float(n.get('qty_feasible', 0) or 0)
        win_dem   = float(n.get('_so_demand_windowed', 0) or 0)
        fg_oh     = float(n.get('fg_oh', 0) or 0)
        safe_stk  = float(n.get('safe_stock', 0) or 0)
        if qty_feas <= 0: qty_feas = qty_plan * feas_pct / 100.0
        # compute cut target same as nf_cuts endpoint
        _opt_cut  = float(n.get('nf_cut_to') or n.get('nf_suggested_qty') or 0)
        if _opt_cut > 0.5 and _opt_cut < qty_plan:
            cut_to = _opt_cut; src = 'optimizer'
        else:
            ba = float(n.get('batch_multiple', 1) or 1)
            ba_min = float(n.get('batch_min', 0) or 0)
            ss_gap = max(0.0, safe_stk - fg_oh)
            cut_to = _batch_floor(win_dem + ss_gap, ba, ba_min); src = 'graph'
        net_cut   = qty_plan - cut_to
        # gates
        _cur_so   = min(qty_feas, win_dem)
        _net_aft  = fg_oh + cut_to - win_dem
        g1 = cut_to >= _cur_so - 0.5
        g2 = _net_aft >= safe_stk - 0.5 or safe_stk <= 0
        valid     = g1 and g2 and net_cut > 0.5
        block     = '; '.join(m for m in [
            ('' if g1 else f'SO fill loss {round(_cur_so-cut_to,1)} cs'),
            ('' if g2 else f'net {round(_net_aft,1)} < SS {round(safe_stk,1)}'),
        ] if m)
        row1 = [
            str(n.get('wo_num','')).replace('.0',''),
            n.get('fg',''), n.get('desc',''),
            n.get('start_dt',''), n.get('due_dt',''),
            round(qty_plan,1), round(qty_feas,1), round(feas_pct,1),
            round(win_dem,1), round(fg_oh,1), round(safe_stk,1),
            round(cut_to,1) if net_cut > 0.5 else '',
            round(net_cut,1) if net_cut > 0.5 else '',
            ('YES' if valid else ('NO' if net_cut > 0.5 else '')),
            block,
            (src if net_cut > 0.5 else ''),
        ]
        ws1.append(row1)
        r = ws1.max_row
        # colour feas% cell
        ws1.cell(r, 8).fill = _pct_color(feas_pct)
        if net_cut > 0.5:
            ws1.cell(r, 14).fill = _GRN_FILL if valid else _RED_FILL
    _autowidth(ws1)

    # â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
    # Tab 2  -  SO Fill
    # â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
    ws2 = wb.create_sheet('SO Fill')
    hdr2 = ['SO#', 'FG Item', 'Description', 'Ship Date',
            'Need cs', 'Filled cs', 'Fill%', 'Short cs', 'Status']
    ws2.append(hdr2)
    _style_header(ws2, 1, _HDR_FILL_GREEN)

    for n in sorted(G['nodes'], key=lambda x: (x.get('fg',''), x.get('ship_dt',''))):
        if n.get('type') != 'SO': continue
        need   = float(n.get('qty', 0) or 0)
        filled = float(n.get('filled_qty', 0) or 0)
        pct    = round(min(100, filled / need * 100), 1) if need > 0 else 0
        short  = max(0.0, need - filled)
        row2 = [
            str(n.get('so_num', n.get('id',''))).replace('.0',''),
            n.get('fg',''), n.get('desc',''), n.get('ship_dt',''),
            round(need,1), round(filled,1), pct, round(short,1),
            n.get('status',''),
        ]
        ws2.append(row2)
        r = ws2.max_row
        ws2.cell(r, 7).fill = _pct_color(pct)
        ws2.cell(r, 9).fill = (_GRN_FILL if n.get('status')=='GREEN'
                               else _AMB_FILL if n.get('status')=='YELLOW'
                               else _RED_FILL)
    _autowidth(ws2)

    # â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
    # Tab 3  -  Inventory (FG_STOCK snapshot + RAW on-hand)
    # â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
    ws3 = wb.create_sheet('Inventory')
    hdr3 = ['Node Type', 'Item / FG', 'Description',
            'OH cs/lbs', 'Total Pool cs', 'SO Allocated cs', 'Remaining cs',
            'Safety Stock cs', 'vs SS', 'Status']
    ws3.append(hdr3)
    _style_header(ws3, 1, _HDR_FILL_AMBER)

    for n in sorted(G['nodes'], key=lambda x: (x.get('type',''), x.get('fg', x.get('item','')))):
        ntype = n.get('type','')
        if ntype == 'FG_STOCK':
            oh_v   = float(n.get('oh_initial', 0) or 0)
            pool   = float(n.get('total_pool', 0) or 0)
            rem    = float(n.get('remaining', 0) or 0)
            so_all = round(pool - rem, 1) if pool > 0 else 0.0
            ss     = float(n.get('safe_stock', 0) or 0)
            vs_ss  = round(rem - ss, 1)
            row3   = ['FG_STOCK', n.get('fg',''), n.get('desc',''),
                      round(oh_v,1), round(pool,1), so_all, round(rem,1),
                      round(ss,1), vs_ss, 'OK' if vs_ss >= 0 else 'LOW']
            ws3.append(row3)
            r = ws3.max_row
            ws3.cell(r, 9).fill = _GRN_FILL if vs_ss >= 0 else (_AMB_FILL if rem > 0 else _RED_FILL)
        elif ntype == 'RAW':
            oh_v = float(n.get('oh', 0) or 0)
            po   = float(n.get('po_qty', 0) or 0)
            row3 = ['RAW', n.get('item', n.get('label','')), n.get('desc',''),
                    round(oh_v,1), round(oh_v+po,1), '', '', '', '', '']
            ws3.append(row3)
    _autowidth(ws3)

    # â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
    # Tab 4  -  NF Cut Recommendations (valid only, sorted by most freed)
    # â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
    ws4 = wb.create_sheet('NF Cut Recommendations')
    hdr4 = ['WO#', 'FG Item', 'Description', 'Due Date',
            'Current UORG cs', 'Cut To cs', 'Net Cut cs',
            'SO Demand cs', 'FG OH cs', 'Safe Stock cs', 'Net After cs',
            'Feas%', 'Source']
    ws4.append(hdr4)
    _style_header(ws4, 1, _HDR_FILL_BLUE)

    for n in sorted(G['nodes'], key=lambda x: -(float(x.get('qty_planned',0) or 0)
                                                 - float(x.get('_so_demand_windowed',0) or 0))):
        if n.get('type') != 'FG_WO': continue
        feas_pct = float(n.get('feas_pct', 0) or 0)
        qty_plan = float(n.get('qty_planned', 0) or 0)
        qty_feas = float(n.get('qty_feasible', 0) or qty_plan * feas_pct / 100.0)
        win_dem  = float(n.get('_so_demand_windowed', 0) or 0)
        if qty_feas <= win_dem + 0.5 or qty_plan <= win_dem + 0.5: continue
        fg_oh    = float(n.get('fg_oh', 0) or 0)
        safe_stk = float(n.get('safe_stock', 0) or 0)
        _opt_cut = float(n.get('nf_cut_to') or n.get('nf_suggested_qty') or 0)
        if _opt_cut > 0.5 and _opt_cut < qty_plan:
            cut_to = _opt_cut; src = 'optimizer'
        else:
            ba = float(n.get('batch_multiple', 1) or 1)
            ba_min = float(n.get('batch_min', 0) or 0)
            cut_to = _batch_floor(win_dem + max(0.0, safe_stk - fg_oh), ba, ba_min)
            src = 'graph'
        net_cut  = qty_plan - cut_to
        if net_cut < 0.5: continue
        _cur_so  = min(qty_feas, win_dem)
        _net_aft = fg_oh + cut_to - win_dem
        if cut_to < _cur_so - 0.5: continue          # skip gate-1 failures
        if _net_aft < safe_stk - 0.5 and safe_stk > 0: continue  # skip gate-2 failures
        row4 = [
            str(n.get('wo_num','')).replace('.0',''),
            n.get('fg',''), n.get('desc',''), n.get('due_dt',''),
            round(qty_plan,1), round(cut_to,1), round(net_cut,1),
            round(win_dem,1), round(fg_oh,1), round(safe_stk,1),
            round(_net_aft,1), round(feas_pct,1), src,
        ]
        ws4.append(row4)
        r = ws4.max_row
        ws4.cell(r, 12).fill = _pct_color(feas_pct)
    _autowidth(ws4)

    # â"€â"€ Stream the workbook â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    buf = io.BytesIO()
    _wz_save(wb, buf)
    buf.seek(0)
    fname = f"nf_cuts_export_{_dt_date.today().isoformat()}.xlsx"
    return send_file(buf, as_attachment=True, download_name=fname,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route("/api/fg_chain")
def fg_chain():
    """
    Full deterministic chain for one FG item.
    No hop limits. No filtering. No approximation.

    Walk:
      1. Find ALL FG_WO nodes for this FG item
      2. Find ALL SO nodes for this FG item
      3. Walk FULL upstream BOM closure from every FG WO (RAWâ†’WIPâ†’FG)
      4. Collect ALL edges between included nodes
      5. Return everything  -  mirrors OP output exactly

    This endpoint replaces the hop-based neighborhood walk for
    the primary planner view. The result is complete and deterministic.
    """
    if not G:
        return jsonify({"error": "graph not loaded"}), 500

    fg_item = request.args.get("fg", "").strip()
    if not fg_item:
        return jsonify({"error": "fg parameter required"}), 400

    ni   = G["_node_index"]
    # SUPPLY-ONLY adjacency (BOM relationships only).  The shared G["_up"]/G["_dn"] are built
    # from ALL edges including UORG_DEMAND pull-arrows; walking those upstream traverses a
    # demand edge BACKWARDS and drags in a DOWNSTREAM consumer (a sibling FG's WIP) that is
    # NOT in this FG's BOM (user 2026-06-15: "components not in the BOM for the FG appeared in
    # the chain").  Build our own from supply edges so the walk = the true BOM closure.
    up = {}; dn = {}
    for _e in G["edges"]:
        if _e.get("type") in ("UORG_DEMAND", "PO_TO_RAW"):
            continue
        _s, _t = _e["source"], _e["target"]
        up.setdefault(_t, []).append(_s)
        dn.setdefault(_s, []).append(_t)

    # â"€â"€ Step 1: All FG WO nodes for this item â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    fg_wos = {n["id"] for n in G["nodes"]
              if n.get("type") == "FG_WO" and str(n.get("fg","")).strip() == fg_item}

    if not fg_wos:
        return jsonify({"error": f"No FG WO nodes found for fg={fg_item}",
                        "available": list({n.get("fg","") for n in G["nodes"]
                                           if n.get("type")=="FG_WO"})[:20]}), 404

    # â"€â"€ Step 2: All SO and FG_STOCK nodes for this item â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    so_nodes = {n["id"] for n in G["nodes"]
                if n.get("type") == "SO" and str(n.get("fg","")).strip() == fg_item}
    fg_stock_nodes = {n["id"] for n in G["nodes"]
                      if n.get("type") == "FG_STOCK" and str(n.get("fg","")).strip() == fg_item}

    # â"€â"€ Step 3: Full upstream BOM closure from every FG WO â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # Walk upstream exhaustively  -  no hop limit.
    # Exclude: SO nodes (downstream), other FG WOs (different product)
    # FG_STOCK nodes are downstream  -  include explicitly, not via upstream walk.
    included = set(fg_wos) | set(so_nodes) | fg_stock_nodes
    stack = list(fg_wos)
    while stack:
        nid = stack.pop()
        for parent in up.get(nid, []):
            if parent in included:
                continue
            p_type = ni.get(parent, {}).get("type", "")
            # Never cross into another FG's WO or downstream nodes
            if p_type in ("SO", "FG_WO", "FG_STOCK"):
                continue
            included.add(parent)
            stack.append(parent)

    # -- Step 3c: EVERY BOM component MUST be visible (user invariant 2026-09-09) --------------
    # The walk above follows graph EDGES; if the export dropped a component's edge (a real WIP or
    # raw ingredient that got 0 allocation), that ingredient never entered the chain and the planner
    # saw an incomplete BOM.  Pull in EVERY component the engine recorded on each FG WO's
    # comp_shortage, SYNTHESIZE a supply edge when the graph has none, and walk that node's own
    # upstream (so a dropped WIP brings its own ingredients too).  Nothing in the BOM is ever hidden.
    _edge_pairs = set((e["source"], e["target"]) for e in G["edges"])
    _synth_edges = []
    for _fgid in list(fg_wos):
        _fgn = ni.get(_fgid, {})
        _cd_by = {str(_cd.get("comp")): _cd for _cd in (_fgn.get("comp_diag") or [])}
        for _cs in (_fgn.get("comp_shortage") or []):
            _comp = str(_cs.get("comp") or "").strip()
            if not _comp:
                continue
            _is_wip = bool(_cd_by.get(_comp, {}).get("is_wip"))
            # Resolve this component to its NODE.  A PHANTOM is 1:1 with its FG - its WO number encodes the
            # parent FG WO (PHANT_<fgwo>_<item>) - so there are as many PREMIX phantom nodes as FGs that use
            # PREMIX.  Binding "the first node with item==PREMIX" grabs an ARBITRARY FG's phantom and (since
            # no real edge exists from it to THIS FG) synthesizes a bogus edge from that foreign phantom to
            # this FG.  So a phantom whose parent_fg_wo != THIS FG WO is NEVER eligible (user 2026-09-27:
            # "the number in the phant WO should match the WO number").  Order: real RAW node; else THIS
            # FG WO's OWN phantom (whose real WIP_TO_FG edge already exists, so nothing is synthesized);
            # else a real (shared, non-phantom) WIP producer.
            _fgwo_s = str(_fgn.get("wo_num") or "").replace(".0", "").strip()
            _cnid = ("RAW_" + _comp) if ("RAW_" + _comp) in ni else None
            if _cnid is None:
                _cnid = next((nid for nid, nn in ni.items()
                              if str(nn.get("item", "")).strip() == _comp and nn.get("is_phantom")
                              and str(nn.get("parent_fg_wo") or "").replace(".0", "").strip() == _fgwo_s), None)
            if _cnid is None:
                _cnid = next((nid for nid, nn in ni.items()
                              if str(nn.get("item", "")).strip() == _comp and not nn.get("is_phantom")), None)
            if _cnid is None:
                continue                                   # no node exists for this item at all (rare)
            if _cnid not in included:
                included.add(_cnid)
                _st = [_cnid]                              # walk the added component's OWN upstream
                while _st:
                    _x = _st.pop()
                    for _par in up.get(_x, []):
                        if _par in included or ni.get(_par, {}).get("type", "") in ("SO", "FG_WO", "FG_STOCK"):
                            continue
                        included.add(_par); _st.append(_par)
            if (_cnid, _fgid) not in _edge_pairs and (_fgid, _cnid) not in _edge_pairs:
                _synth_edges.append({
                    "id": "SYN_%s_%s" % (_cnid, _fgid),
                    "source": _cnid, "target": _fgid,
                    "type": "WIP_TO_FG" if _is_wip else "SUPPLY_TO_FG",
                    "component": _comp,
                    "need_lbs": _cs.get("need_lbs", 0),
                    "nf_got_lbs": _cs.get("got_lbs", 0),
                    "_got_lbs": _cs.get("got_lbs", 0),
                    "_total_avail_lbs": _cs.get("total_avail_lbs", 0),
                    "_avail_remaining_lbs": _cs.get("total_avail_lbs", 0),
                    "competed": (str(_cs.get("fill_reason", "")) == "LAMBDA_LIMITED"),
                    "status": _cs.get("status", ""),
                    "_synthesized": True,   # graph had no edge for this BOM item; drawn so it's never hidden
                })

    # â"€â"€ Step 3b: never lose an ingredient â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # The upstream walk follows edge DIRECTION; an always-available raw (or any raw whose
    # supply edge is drawn reversed) can therefore be missed even though it feeds a node
    # in this chain.  Pull in EVERY raw connected - either direction - to an already-
    # included node.  Restricted to RAW/GHOST_RAW so it can't drag in sibling FGs or WIPs.
    for e in G["edges"]:
        if e.get("type") in ("UORG_DEMAND", "PO_TO_RAW"):
            continue   # only pull a raw in via a SUPPLY edge - a raw connected ONLY by a
                       # demand-pull arrow would be added here but then stripped by Step 4
                       # (which skips UORG_DEMAND), leaving it floating with no edge.
        _es, _et = e["source"], e["target"]
        for _ea, _eb in ((_es, _et), (_et, _es)):
            if (_ea in included and _eb not in included
                    and ni.get(_eb, {}).get("type", "") in ("RAW", "GHOST_RAW")):
                included.add(_eb)

    # â"€â"€ Step 4: Collect all edges between included nodes â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    edges = []
    seen_edges = set()
    for e in G["edges"]:
        if e.get("type") == "UORG_DEMAND":
            continue  # skip demand-pull arrows  -  they clutter the supply view
        s, t = e["source"], e["target"]
        if s in included and t in included:
            eid = e.get("id", f"{s}_{t}")
            if eid not in seen_edges:
                seen_edges.add(eid)
                if _graph_committed and eid in _committed_edge_vals:
                    edges.append(dict(e, **_committed_edge_vals[eid]))   # baked edge supply
                else:
                    edges.append(e)
    edges.extend(_synth_edges)   # Step 3c: BOM items the graph left edgeless get their synthesized edge

    # â"€â"€ Step 5: Build node list with layout columns â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    nodes = []
    for nid in included:
        n = ni.get(nid)
        if n:
            _nc = dict(n)
            if _graph_committed and nid in _committed_vals:
                _nc.update(_committed_vals[nid])   # baked what-if values (also on the main FG view)
            nodes.append(_nc)

    # FIRE-GHOST SPLICE - must run here too, BEFORE depth/column assignment.  /api/chain applied it but
    # this endpoint did not, so switching to the FG view reverted a fired ghost to a dotted 0% ghost even
    # though it was still turned on (user 2026-07-10).  Shared helper = both views stay consistent.
    _apply_fire_splice(nodes, edges)

    # Assign layout columns by type for the viewer
    # RAW=0, WIP_WO levels=1..n, FG_WO=n+1, SO=n+2
    # Compute BOM depth: distance upstream from FG WO.
    # depth=0 â†’ FG WO, depth=1 â†’ directly feeds FG (WIP L1), depth=2 â†’ feeds L1 (WIP L2) etc.
    # Edges point childâ†’parent (source=child, target=parent).
    depth_map = {}
    for nid in fg_wos:
        depth_map[nid] = 0
    changed = True
    while changed:
        changed = False
        for e in edges:
            s, t = e["source"], e["target"]
            if t in depth_map:
                if ni.get(s, {}).get("type", "") not in ("SO",):
                    # Use max depth: a node appearing at multiple BOM levels
                    # should be displayed at its deepest (furthest upstream) position.
                    new_d = depth_map[t] + 1
                    if depth_map.get(s, -1) < new_d:
                        depth_map[s] = new_d
                        changed = True

    max_depth = max(depth_map.values()) if depth_map else 1
    # Columns: RAW(0) | WIP_L<max>..WIP_L1 | FG | [FG_STOCK] | SO
    has_fg_stock = any(n.get("type") == "FG_STOCK" for n in nodes)
    if has_fg_stock:
        n_cols    = max(5, max_depth + 4)
        fg_col    = n_cols - 3
        stock_col = n_cols - 2
        so_col    = n_cols - 1
    else:
        n_cols    = max(4, max_depth + 3)
        fg_col    = n_cols - 2
        stock_col = None
        so_col    = n_cols - 1

    # â"€â"€ Leaf detection: three rules, ANY one makes a node RAW (col 0) â"€â"€â"€â"€â"€â"€â"€â"€
    #
    # Rule 1  -  Item prefix: PS* = packaging, purchased regardless of GL type.
    #          Labels, shrink wrap, cartons, bags, liners all start with PS.
    # Rule 2  -  Child count: if item_to_comps has no children for this item,
    #          it is a leaf  -  nothing feeds into it, so it cannot be a WIP.
    # Rule 3  -  BOM edge check: if no BOM edge points TO this node (i.e. nothing
    #          in this chain feeds it), it is a leaf in this specific chain.
    #
    # A node must pass ALL three to be placed in a WIP column.

    # Build set of nodes that ARE the TARGET of a BOM edge (something feeds into them)
    has_incoming_bom = set()
    for e in edges:
        if e.get("bom_derived") or e.get("type", "") in (
            "WIP_TO_FG", "SUPPLY_TO_FG",
            "WIP_TO_WIP", "SUPPLY_TO_WIP", "GHOST_TO_FG"
        ):
            # Target is the parent (receiver); source is the child (sender).
            # We want nodes that RECEIVE supply  -  they are WIP/FG/POOL nodes with sub-BOMs.
            has_incoming_bom.add(e["target"])

    # Build itemâ†’children lookup from node items present in this chain
    item_to_node_children = {}  # {item: set of child item strings in this chain}
    for e in edges:
        src_n = ni.get(e["source"], {})
        tgt_n = ni.get(e["target"], {})
        src_item = str(src_n.get("item", src_n.get("fg", ""))).strip()
        tgt_item = str(tgt_n.get("item", tgt_n.get("fg", ""))).strip()
        if src_item and tgt_item:
            item_to_node_children.setdefault(tgt_item, set()).add(src_item)

    def _is_raw_leaf(n):
        """Return True if this node should be in col 0 (RAW/purchased/leaf).
        Only scheduled WIP WOs with actual production belong in WIP columns.
        WIP on-hand stock is supply, same as RAW  -  it goes in col=0."""
        ntype = n.get("type", "")
        item  = str(n.get("item", n.get("fg", ""))).strip()
        nid   = n["id"]
        # Always RAW/GHOST_RAW types
        if ntype in ("RAW", "GHOST_RAW"):
            return True
        # GHOST_WIP -> never raw, belongs in WIP column
        if ntype == "GHOST_WIP":
            return False
        # A WO IS A PROCESS, NEVER A MATERIAL (user 2026-07-13: "a WO is always to the right of the
        # raw materials").  _apply_fire_splice promotes a fired GHOST_WIP to a real WIP_WO but its node
        # id stays the ghost's `RAW_<item>` - so the id-prefix rule below dropped the fired WO into
        # col 0, where its own BOM inputs (RAW07/RAW09/PKG03) became VERTICAL same-column edges.
        # Type beats id prefix: a fired ghost is production and always belongs in a WIP column.
        if n.get("is_fired_ghost") or n.get("_fired_ghost"):
            return False
        # Explicit WIP on-hand / OH pool nodes -> col=0 (they are supply, not production)
        if n.get("is_wip_oh") or n.get("wo_num") == "OH":
            return True
        # WIPOH_ prefix is always on-hand supply -> col=0
        if nid.startswith("WIPOH_"):
            return True
        # RAW_ prefix node: col=0 UNLESS it is a scheduled WIP WO (has a real wo_num)
        # _ensure_raw_node creates RAW_{item} for WIP OH pools with wo_num=’OH’ or None.
        # A real scheduled WIP WO should never have a RAW_ prefix; if one does, check wo_num.
        if nid.startswith("RAW_") or nid.startswith("GHOST_RAW_"):
            return True
        # Non-WIP_WO types that made it here -> not a WIP column candidate
        if ntype != "WIP_WO":
            return False
        # PS* packaging  -  always purchased, never a production WO
        if item.upper().startswith("PS"):
            return True
        # A WIPWO_ node with a real WO number is always a production order -> WIP column
        # regardless of whether sub-BOM data is available in this graph view.
        return False

    for n in nodes:
        ntype = n.get("type", "")
        nid   = n["id"]
        if ntype == "SO":
            n["_col"] = so_col
        elif ntype == "FG_STOCK":
            n["_col"] = stock_col if stock_col is not None else so_col - 1
        elif ntype == "FG_WO":
            # The focus FG and any terminal FG sit in the FG column.  But an FG that
            # FEEDS another FG (an intermediate / co-product, depth>0 from the BFS) must
            # be placed UPSTREAM by its depth - otherwise both FGs land in fg_col and the
            # supply edge between them renders VERTICALLY in the same column.
            _fd = depth_map.get(nid, 0)
            n["_col"] = fg_col if (nid in fg_wos or _fd <= 0) else max(1, fg_col - _fd)
        elif _is_raw_leaf(n):
            n["_col"] = 0
        else:
            # WIP: depth from FG.
            # depth=1 â†’ WIP L1 (closest to FG) â†’ column fg_col-1
            # depth=2 â†’ WIP L2 â†’ column fg_col-2
            d = depth_map.get(nid, 1)
            n["_col"] = max(1, fg_col - d)
        n["_row"] = 0.5

    # LAYOUT INVARIANT (user 2026-07-13: "a WO is always to the right of the raw materials, edges
    # always go left to right, never an edge between anything in the same column").  Col 0 is
    # MATERIALS ONLY.  Anything that RECEIVES supply is a process, not a material - if it sits in
    # col 0 its own BOM inputs render as VERTICAL edges inside the RAW column.  So: any col-0 node
    # that is the target of a supply/BOM edge is re-placed by its BOM depth.  This is a backstop -
    # the fired-ghost root cause is fixed in _is_raw_leaf above - but it kills the whole bug class
    # no matter which classifier misfires.
    for n in nodes:
        if n.get("_col") == 0 and n["id"] in has_incoming_bom:
            n["_col"] = max(1, fg_col - depth_map.get(n["id"], 1))

    # Row assignment: align each node near its CONSUMERS' rows so edges run FLAT (left->right),
    # not steep/near-vertical - especially phantom sub-WIP chains (user 2026-06-15: "phantom
    # subwips are almost always drawn as vertical edges").  Median heuristic: walk columns from
    # the demand side (rightmost) to supply (leftmost); the rightmost column keeps due_dt order
    # as the anchor, and each upstream column is ordered by the average row of the consumers it
    # feeds.  So a node sits across from what it supplies, and the edge is horizontal.
    by_col = {}
    for n in nodes:
        by_col.setdefault(n.get("_col", 0), []).append(n)
    _cons_rows = {}                         # node id -> list of consumer ids (target of its edges)
    for e in edges:
        _cons_rows.setdefault(e["source"], []).append(e["target"])
    _row_of = {}
    _max_col = max(by_col.keys()) if by_col else 0
    for col in sorted(by_col.keys(), reverse=True):
        col_nodes = by_col[col]
        if col == _max_col:
            col_nodes.sort(key=lambda n: (str(n.get("due_dt") or ""), str(n.get("label") or "")))
        else:
            def _consumer_row(n):
                _rs = [_row_of[c] for c in _cons_rows.get(n["id"], []) if c in _row_of]
                return (sum(_rs) / len(_rs)) if _rs else 0.5
            col_nodes.sort(key=lambda n: (_consumer_row(n),
                                          str(n.get("due_dt") or ""), str(n.get("label") or "")))
        for i, n in enumerate(col_nodes):
            n["_row"] = (i + 0.5) / len(col_nodes)
            _row_of[n["id"]] = n["_row"]

    # Summary stats
    n_fg   = sum(1 for n in nodes if n.get("type") == "FG_WO")
    n_wip  = sum(1 for n in nodes if n.get("type") == "WIP_WO")
    n_raw  = sum(1 for n in nodes if n.get("type") in ("RAW","GHOST_RAW"))
    n_so   = sum(1 for n in nodes if n.get("type") == "SO")
    n_ghost= sum(1 for n in nodes if n.get("type") in ("GHOST_WIP","GHOST_RAW"))


    # LIVE BINDING SEQUENCE under a what-if (user 2026-09-27): the triage panel opens THIS endpoint, but
    # it served the STALE baked binding_sequence, so after a planner forced a component always-available it
    # kept listing that component as a problem and never showed the current remaining ones.  When a what-if
    # is active, recompute each stuck WO's chain from the live graph exactly as /api/chain does -
    # _wo_graph_chain EXCLUDES force-available components (infinite ⇒ never a problem) and rebuilds the
    # full phantom-raw list.  No what-if -> serve the engine's baked chain verbatim.
    if (os.environ.get('FROBOZZ_WO_CHAIN', '1').strip().lower() not in ('0', 'false', 'no')
            and (_whatif_overrides or _whatif_force_avail or _whatif_create_wo)):
        for _n in nodes:
            if (_n.get('type') in ('FG_WO', 'WIP_WO')
                    and _n.get('feas_pct') is not None and float(_n.get('feas_pct')) < 99.9):
                try:
                    _apply_whatif_shortage(_n)        # overlay the POST-force re-solve's NEW comp_shortage first
                    _pc = _wo_graph_chain(_n)
                    if _pc is not None:
                        _n['binding_sequence'] = _pc      # [] clears a solved WO's stale problem list
                except Exception:
                    pass

    # OPTION (ii): append each stuck FG WO's ACCURATE forward cascade (one cached re-solve per WO) so the
    # triage panel shows what binds NEXT once its current binders are fixed (user 2026-09-27, e.g. CHICKEN).
    if os.environ.get('FROBOZZ_WO_FORWARD', '1').strip().lower() not in ('0', 'false', 'no'):
        for _n in nodes:
            if (_n.get('type') == 'FG_WO' and _n.get('feas_pct') is not None
                    and float(_n.get('feas_pct')) < 99.9
                    and isinstance(_n.get('binding_sequence'), list) and _n.get('binding_sequence')):
                try:
                    _fwd = _wo_forward_cascade(_n)
                    if _fwd:
                        _have = {str(_s.get('comp') or '').strip() for _s in _n['binding_sequence']}
                        _n['binding_sequence'] = list(_n['binding_sequence']) + \
                            [_s for _s in _fwd if str(_s.get('comp') or '').strip() not in _have]
                except Exception:
                    pass

    # UNIVERSAL phantom guard (user 2026-10-04), LAST word: a phantom may name ONLY its own ingredients -
    # never a parent-FG component (chicken, dough).  Runs for EVERY served phantom, base or what-if, after
    # every label/chain pass, so none of them can leave a non-own-ingredient binder on a premix.
    for _pn in nodes:
        if _pn.get('is_phantom'):
            _sanitize_phantom(_pn)

    return jsonify({
        "fg":           fg_item,
        "nodes":        nodes,
        "edges":        edges,
        "n_cols":       n_cols,
        "has_fg_stock": has_fg_stock,
        "n_fg":         n_fg,
        "n_wip":        n_wip,
        "n_raw":        n_raw,
        "n_so":         n_so,
        "n_ghost":      n_ghost,
        "total":        len(nodes),
        "focus_type":   "FG_WO",
        "is_resource":  False,
        "is_overage":   any(ni.get(nid,{}).get("nf_cut") for nid in fg_wos),
        "competition_summary": None,
    })


def _whatif_affected_node_ids(delta, ni):
    """Graph node ids the OP --scenario recompute ACTUALLY changed (|delta| > 0.5), mapped onto
    nodes the SAME way /api/whatif_op maps them - so the what-if map can show EXACTLY the
    affected trail (cut WO -> freed/orphaned raw -> reabsorbing WO -> FG stock -> reissued SO)
    and NOTHING unaffected (user 2026-06-16).  Returns a set of node ids (empty if no delta)."""
    aff = set()
    if not delta:
        return aff
    # WO deltas -> FG_WO AND WIP_WO nodes (phantom/WIP WOs change too on a cut)
    _wo2nid = {str(n.get('wo_num', '')).replace('.0', '').strip(): nid
               for nid, n in ni.items()
               if n.get('type') in ('FG_WO', 'WIP_WO') and n.get('wo_num')}
    # KIRCHHOFF (user 2026-06-22): account for EVERY unit - show every accounted flow regardless of
    # how small it is relative to the pool.  Threshold is ~0 (the engine already rounds + drops only
    # < 0.01), so any flow the engine emitted is shown.  A REALLOCATED component (net~0 but a real
    # freed/reconsumed flow) MUST appear so its edge is drawn.
    _EPS = 1e-9
    for x in delta.get('wo_deltas', []):
        if abs(float(x.get('delta', 0) or 0)) > _EPS:
            _n = _wo2nid.get(str(x.get('wo', '')).replace('.0', '').strip())
            if _n:
                aff.add(_n)
    # component deltas -> RAW_/WIP/GHOST nodes  (net change OR a freed/reconsumed reallocation)
    for x in delta.get('comp_deltas', []):
        if (abs(float(x.get('delta', 0) or 0)) > _EPS
                or float(x.get('freed', 0) or 0) > _EPS
                or float(x.get('reconsumed', 0) or 0) > _EPS):
            _comp = str(x.get('comp', '')).strip()
            _n = ('RAW_' + _comp) if ('RAW_' + _comp) in ni else None
            if not _n:
                for _i2, _n2 in ni.items():
                    if _n2.get('item') == _comp and _n2.get('type') in ('RAW', 'WIP_WO', 'GHOST_WIP'):
                        _n = _i2
                        break
            if _n:
                aff.add(_n)
    # demand-side: SO fills + FG stock levels
    _so2nid = {}
    _stk2nid = {}
    for _i, _n in ni.items():
        if _n.get('type') == 'SO':
            _so2nid[(str(_n.get('so_num', '')).replace('.0', '').strip(),
                     str(_n.get('fg', '')).strip())] = _i
        elif _n.get('type') == 'FG_STOCK':
            _stk2nid[str(_n.get('fg', '')).strip()] = _i
    for x in delta.get('so_deltas', []):
        if abs(float(x.get('delta', 0) or 0)) > _EPS:
            _so = str(x.get('so', '')).replace('.0', '').strip()
            _n = _so2nid.get((_so, str(x.get('fg', '')).strip())) or next(
                (v for (s, f), v in _so2nid.items() if s == _so), None)
            if _n:
                aff.add(_n)
    for x in delta.get('stock_deltas', []):
        if abs(float(x.get('delta', 0) or 0)) > _EPS:
            _n = _stk2nid.get(str(x.get('fg', '')).strip())
            if _n:
                aff.add(_n)
    return aff


def _scenario_delta(wo_uorg=None, force_available=None, create_wo=None, priority_fg=None,
                    baseline_force_available=None, baseline_create_wo=None,
                    po_changes=None, wip_wo_dates=None, transfers=None, timeout=180):
    """Run the REAL optimizer (`--scenario`) once with these overrides and return its delta doc.

    The one honest way to price a what-if: the OP re-settles supply and tells us exactly which SOs
    move, what the WOs produce, and what gets orphaned - including the WIP a cut strands.  Used by the
    SUGGESTED CUTS section to VERIFY its top candidates (an analytic score ranks them; this proves
    them).  Returns None when the state snapshot is missing or the run fails - callers then fall back
    to the estimate rather than pretending."""
    import subprocess, tempfile, shutil, json as _json, sys as _sys   # not module-level; matches the
    op_script = os.path.join(HERE, 'Frobozz OP 1.py')                 # other --scenario callers
    state_pkl = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')
    if not (os.path.exists(op_script) and os.path.exists(state_pkl)):
        return None
    tmpd = tempfile.mkdtemp(prefix='sugcut_')
    try:
        ov_path    = os.path.join(tmpd, 'ov.json')
        delta_path = os.path.join(tmpd, 'delta.json')
        scn_pkl    = os.path.join(tmpd, 'scn.pkl')
        with open(ov_path, 'w', encoding='utf-8') as f:
            _json.dump({'wo_uorg': wo_uorg or {}, 'force_available': force_available or [],
                        'create_wo': create_wo or [], 'priority_fg': priority_fg or [],
                        # STANDING force-available = the active world (both runs), so a cut/steal on an
                        # FG feasible ONLY via a forced comp re-solves from the forced baseline and the
                        # cut actually frees supply (user 2026-07-21).
                        'baseline_force_available': baseline_force_available
                                                    or sorted(_whatif_force_avail),
                        # STANDING fired ghosts = the active world too (user 2026-09-16), so a cut of an
                        # FG fed by a fired WIP re-solves from the FIRED baseline instead of showing the
                        # fire's own +production; defaults to the committed fires.
                        'baseline_create_wo': baseline_create_wo if baseline_create_wo is not None
                                              else [{'item': _it, 'qty': _v.get('qty', 0),
                                                     'plant': _v.get('plant', ''), 'date': _v.get('date', '')}
                                                    for _it, _v in _whatif_create_wo.items()],
                        # TIME-&-PLACE what-ifs (user 2026-10-10): PO date/qty, WIP-WO date, transfer.
                        'po_changes':   po_changes   or [],
                        'wip_wo_dates': wip_wo_dates or [],
                        'transfers':    transfers    or []}, f)
        _env = dict(os.environ); _env['OFFLINE'] = os.environ.get('OFFLINE', '1')
        subprocess.run([_sys.executable, op_script, '--scenario', state_pkl,
                        '--snapshot', scn_pkl, '--overrides', ov_path, '--out', delta_path],
                       capture_output=True, text=True, timeout=timeout, env=_env)
        if not os.path.exists(delta_path):
            return None
        with open(delta_path, 'r', encoding='utf-8') as f:
            return _json.load(f)
    except Exception:
        return None
    finally:
        shutil.rmtree(tmpd, ignore_errors=True)


_wo_chain_cache = {}   # (wo_num, frozenset(force), frozenset(create)) -> [{comp, feas, reason, la, need, competed}]
_wo_true_lambda_cache = {}   # (wo_num, frozenset(force), frozenset(create)) -> {comp: {lambda_allowed_lbs, need_lbs, got_lbs, ceiling_pct}}


def _wo_resolve_feas(wo_num, forced, create_list, timeout=120):
    """One `--scenario` re-solve with `forced` available; return (feas_pct, comp_shortage_list) for THIS
    WO from the snapshot's field_a_feas_by_wo, or (None, None) on failure.  `feas_pct` is the ONLY value in
    that record trustworthy under force-available - `binding_comp`, `got_lbs` and per-comp `fill_reason`
    all report stale/pre-force values once a comp is forced, so the chain leans on feas alone (+ the BASE
    round's counterfactual `lambda_allowed_lbs` for labelling)."""
    import subprocess, tempfile, shutil, json as _json, sys as _sys, pickle as _pk
    op_script = os.path.join(HERE, 'Frobozz OP 1.py')
    state_pkl = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')
    tmpd = tempfile.mkdtemp(prefix='wochain_')
    try:
        ov = os.path.join(tmpd, 'ov.json'); scn = os.path.join(tmpd, 'scn.pkl'); dl = os.path.join(tmpd, 'dl.json')
        _json.dump({'wo_uorg': {}, 'force_available': sorted(forced), 'create_wo': create_list,
                    'priority_fg': [], 'baseline_force_available': [], 'baseline_create_wo': []}, open(ov, 'w'))
        _env = dict(os.environ)
        _env['OFFLINE'] = os.environ.get('OFFLINE', '1')
        _env['FROBOZZ_BIND_SEQ'] = '0'          # never recurse into the engine's own trace from the child
        subprocess.run([_sys.executable, op_script, '--scenario', state_pkl, '--snapshot', scn,
                        '--overrides', ov, '--out', dl], capture_output=True, text=True, timeout=timeout, env=_env)
        if not os.path.exists(scn):
            return None, None
        fa = (_pk.load(open(scn, 'rb')) or {}).get('field_a_feas_by_wo', {}) or {}
    except Exception:
        return None, None
    finally:
        shutil.rmtree(tmpd, ignore_errors=True)
    rec = fa.get(wo_num) or fa.get(wo_num + '.0') or {}
    if not rec:
        return None, None
    _fp = rec.get('feas_pct')
    _fp = (float(_fp) if _fp is not None
           else 100.0 * float(rec.get('feas_cs', 0) or 0) / max(1e-9, float(rec.get('uorg', 1) or 1)))
    return _fp, (rec.get('comp_shortage') or [])


def _wo_true_lambda(wo_num, node, timeout=120):
    """TRUE competition ceiling per component (user 2026-10-04) = the planner's real definition of
    "lambda allowed": how much of a component THIS WO could draw if ONLY that component's competition
    limited it.  Computed as the LEAVE-ONE-OUT counterfactual - force every OTHER component available,
    re-solve, and the WO's resulting fill is that component's ceiling (the WO limited by C alone).  Then
    lambda_allowed[C] = ceiling_fraction x need[C].  Under this, your rule reads straight off the number:
    a BINDER has lambda_allowed/need == the WO's fill (actual == allowed, that IS the cap); a NON-binder
    has lambda_allowed/need > fill (it could give more, held short by a different cap).  Replaces the
    engine's pass-0 `_lam_allow` (a worst-case figure that does NOT obey the rule, e.g. dough read 94%
    when its true ceiling is 70%).  In-process PARALLEL re-solves, cached per (wo, force/create state).
    Returns {comp: {lambda_allowed_lbs, need_lbs, got_lbs, ceiling_pct}}."""
    wo_num = str(wo_num or '').replace('.0', '').strip()
    if not wo_num or not node:
        return {}
    _base_force = frozenset(str(x).strip() for x in (_whatif_force_avail or set()))
    _ckey = (wo_num, _base_force, frozenset(_whatif_create_wo.keys()))
    if _ckey in _wo_true_lambda_cache:
        return _wo_true_lambda_cache[_ckey]
    _create_list = [{'item': _it, 'qty': _v.get('qty', 0), 'plant': _v.get('plant', ''),
                     'date': _v.get('date', '')} for _it, _v in _whatif_create_wo.items()]
    # A PHANTOM is never a forceable lever (made on demand); its raws (already direct FG components)
    # carry the ceiling, so it is excluded from the component set here.
    _ph = set()
    if G:
        for _n in G.get('nodes', []):
            if _n.get('is_phantom') and str(_n.get('item') or '').strip():
                _ph.add(str(_n['item']).strip())
    comps = {}
    for c in (node.get('comp_shortage') or []):
        _cmp = str(c.get('comp') or '').strip()
        _nd = 0.0
        try:
            _nd = float(c.get('need_lbs') or c.get('total_need_lbs') or 0)
        except (TypeError, ValueError):
            _nd = 0.0
        if _cmp and _nd > 1e-9 and _cmp not in _ph:
            try:
                _gt = float(c.get('got_lbs') or 0)
            except (TypeError, ValueError):
                _gt = 0.0
            try:
                _br = float(c.get('batch_req_lbs') or 0)   # baked by the engine λ-clamp (batch-aware)
            except (TypeError, ValueError):
                _br = 0.0
            comps[_cmp] = {'need': _nd, 'got': _gt, 'batch_req': _br}
    if not comps:
        _wo_true_lambda_cache[_ckey] = {}
        return {}
    # ONE engine invocation computes the leave-one-out ceiling for EVERY component (the engine loops
    # _run_p2 in-process via the `true_lambda` override directive - see Frobozz OP 1.py ~9190).  This
    # replaces the old N-subprocess fan-out: in the frozen single-file exe each subprocess re-unpacks the
    # binary (~10 s), so N comps x 10 s meant the overlay never landed before the planner looked (pepper
    # never pinked, a forced comp "stayed" short).  One unpack now serves the whole WO.
    import subprocess, tempfile, shutil, json as _json, sys as _sys
    op_script = os.path.join(HERE, 'Frobozz OP 1.py')
    state_pkl = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')
    out = {}
    if os.path.exists(op_script) and os.path.exists(state_pkl):
        tmpd = tempfile.mkdtemp(prefix='wotl_')
        try:
            ov = os.path.join(tmpd, 'ov.json'); scn = os.path.join(tmpd, 'scn.pkl'); dl = os.path.join(tmpd, 'dl.json')
            _json.dump({'wo_uorg': {}, 'force_available': [], 'create_wo': _create_list,
                        'priority_fg': [], 'baseline_force_available': [], 'baseline_create_wo': [],
                        'true_lambda': {'wo': wo_num, 'comps': sorted(comps),
                                        'base_force': sorted(_base_force)}}, open(ov, 'w'))
            _env = dict(os.environ)
            _env['OFFLINE'] = os.environ.get('OFFLINE', '1')
            _env['FROBOZZ_BIND_SEQ'] = '0'       # never recurse into the engine's own trace from the child
            subprocess.run([_sys.executable, op_script, '--scenario', state_pkl, '--snapshot', scn,
                            '--overrides', ov, '--out', dl], capture_output=True, text=True,
                           timeout=timeout, env=_env)
            _ceils = {}; _avail = {}
            if os.path.exists(dl):
                _dj = _json.load(open(dl)) or {}
                _ceils = _dj.get('true_lambda', {}) or {}
                _avail = _dj.get('avail', {}) or {}
            for _C, _m in comps.items():
                _feas = _ceils.get(_C)
                if _feas is None:
                    continue
                _feas = max(0.0, min(100.0, float(_feas)))
                _av = _avail.get(_C)
                # SUPPLY-SHORT (yellow: not enough exists, fix=PO) vs OUT-COMPETED (pink: a rival took it,
                # fix=cut/force).  avail = on-hand + PO + WIP production; supply-short ⟺ avail < this WO's need.
                _is_ns = (_av is not None and float(_av) < _m['need'] - max(1e-6, _m['need'] * 1e-4))
                # BATCH-AWARE λ (user 2026-11-16): floor the leave-one-out ceiling to whole component-
                # batches, exactly as the engine bakes it, so the panel λ == the edge λ (no two-view
                # divergence).  A ceiling below one batch funds 0 batches -> λ 0.  Then clamp [got, need].
                _la_raw = _feas / 100.0 * _m['need']
                _br = _m.get('batch_req', 0) or 0
                if _br > 1e-9:
                    import math as _m_tl
                    _la_raw = _m_tl.floor((_la_raw + 1e-6) / _br) * _br
                out[_C] = {'lambda_allowed_lbs': round(max(_m['got'], min(_m['need'], _la_raw)), 2),  # batch-aware, used ≤ λ ≤ need
                           'need_lbs': round(_m['need'], 2),
                           'got_lbs': round(_m['got'], 2),
                           'ceiling_pct': round(_feas, 1),
                           'avail_lbs': (round(float(_av), 1) if _av is not None else None),
                           'supply_short': bool(_is_ns)}
        except Exception:
            out = {}
        finally:
            shutil.rmtree(tmpd, ignore_errors=True)
    _wo_true_lambda_cache[_ckey] = out
    return out


_resource_lambda_cache = {}   # (item, frozenset(force)) -> {'ceils':{wo:pct}, 'avail':lbs}


def _wo_resource_lambda(item, timeout=180):
    """RESOURCE-view per-WO ceilings for ONE ingredient (user 2026-10-04).  In the resource view (one raw/WIP
    → many WOs) each C→WO edge needs its own competition ceiling.  Computed in ONE subprocess: force EVERY
    other component available, re-solve once, and each WO's resulting fill is its ceiling FOR C (the WO
    limited by C alone).  Returns {'ceils':{wo:pct}, 'avail':lbs}.  This is a GLOBAL C-contention lens (all
    WOs fight only over C), so a WO's number here can be tighter than its FG-focus ceiling (which also frees
    that WO's OTHER inputs) - they answer different questions."""
    item = str(item or '').strip()
    if not item:
        return {}
    _base_force = frozenset(str(x).strip() for x in (_whatif_force_avail or set()))
    _ckey = (item, _base_force)
    if _ckey in _resource_lambda_cache:
        return _resource_lambda_cache[_ckey]
    import subprocess, tempfile, shutil, json as _json, sys as _sys
    op_script = os.path.join(HERE, 'Frobozz OP 1.py')
    state_pkl = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')
    res = {}
    if os.path.exists(op_script) and os.path.exists(state_pkl):
        tmpd = tempfile.mkdtemp(prefix='worl_')
        try:
            ov = os.path.join(tmpd, 'ov.json'); scn = os.path.join(tmpd, 'scn.pkl'); dl = os.path.join(tmpd, 'dl.json')
            _json.dump({'resource_lambda': {'item': item, 'base_force': sorted(_base_force)}}, open(ov, 'w'))
            _env = dict(os.environ)
            _env['OFFLINE'] = os.environ.get('OFFLINE', '1')
            _env['FROBOZZ_BIND_SEQ'] = '0'
            subprocess.run([_sys.executable, op_script, '--scenario', state_pkl, '--snapshot', scn,
                            '--overrides', ov, '--out', dl], capture_output=True, text=True,
                           timeout=timeout, env=_env)
            if os.path.exists(dl):
                _dj = _json.load(open(dl)) or {}
                res = {'ceils': _dj.get('resource_lambda', {}) or {}, 'avail': _dj.get('avail')}
        except Exception:
            res = {}
        finally:
            shutil.rmtree(tmpd, ignore_errors=True)
    _resource_lambda_cache[_ckey] = res
    return res


def _wo_binding_chain(wo_num, node, max_depth=6, budget_s=120, max_probe=8):
    """PER-WO ISOLATED binding chain (user 2026-09-21).  For ONE stuck WO, discover the ordered set of
    components that must each be freed for the WO to run - e.g. SAUCE_CHZ -> CHICKEN -> DOUGH_SEM
    (0% -> 0% -> 75% -> 100%) - and return it as [{comp, feas, reason, la, need, competed}].

    Membership is the user's OPERATIONAL rule: a component is out-competed (a chain link) iff forcing it
    available ACTUALLY raises this WO's fill.  A component whose lambda_allowed >= need but that is short
    only because a LOWER input caps the WO (e.g. CREAM/BOX8 here) is SECONDARY - forcing it moves nothing -
    so it is excluded (green+X, not the chain).  Two stages per round, both driven by the trustworthy
    `feas_pct` since `binding_comp`/`got_lbs`/`fill_reason` go stale under force:
      1. FAST: any component still counterfactually out-competed (lambda_allowed < need) is an unambiguous
         binder; force the tightest and re-solve.
      2. PROBE: when none remain counterfactually short yet feas < 100, force each remaining component in
         PARALLEL and keep the one that lifts feas most (strictly).  Stop when nothing advances the WO.

    Why not the engine's `[BIND SEQ]` trace: it shares ONE forced set across every stuck WO, so freeing
    WO-B's binder can mask WO-A's own later links (and B's forced comps can drain shared supply and make A
    look more stuck).  Isolating one WO makes "fix these, in this order -> the WO runs" actually hold.

    Starts from the CURRENT what-if world (`_whatif_force_avail` + committed fires).  Cached per
    (wo, force-state, create-state).  Returns [] / None on miss.  Lives in the API layer, never the engine
    solver (standing 'OP1 core stays safe' rule)."""
    import time as _t
    from concurrent.futures import ThreadPoolExecutor
    wo_num = str(wo_num or '').replace('.0', '').strip()
    if not wo_num:
        return None
    op_script = os.path.join(HERE, 'Frobozz OP 1.py')
    state_pkl = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')
    if not (os.path.exists(op_script) and os.path.exists(state_pkl)):
        return None
    _base_force  = frozenset(str(x).strip() for x in (_whatif_force_avail or set()))
    _base_create = frozenset(_whatif_create_wo.keys())
    _ckey = (wo_num, _base_force, _base_create)
    if _ckey in _wo_chain_cache:
        return _wo_chain_cache[_ckey]
    _create_list = [{'item': _it, 'qty': _v.get('qty', 0), 'plant': _v.get('plant', ''),
                     'date': _v.get('date', '')} for _it, _v in _whatif_create_wo.items()]

    def _eps(need):
        return max(1e-6, float(need) * 1e-4)

    # REAL-LEVER expansion (user 2026-09-22): a PHANTOM has no WO - it's made on demand - so "add phantom"
    # is not a lever; the MOST UPSTREAM real cause is the phantom's own inputs (competition for a phantom's
    # ingredients is upstream of the phantom shortage, which is upstream of the WO short; the primary cause
    # is the most upstream one, and resolving IT resolves the rest).  So a phantom candidate is REPLACED by
    # its inputs, recursively, tracking the phantom(s) passed through as `via` for display.  A real WIP is
    # kept as its own lever (you expedite/fire it, and opening it shows its own chain).
    _phantom_items, _ph_in = set(), {}
    if G:
        for _n in G.get('nodes', []):
            if _n.get('is_phantom') and str(_n.get('item') or '').strip():
                _pit = str(_n['item']).strip(); _phantom_items.add(_pit)
                if _pit not in _ph_in:
                    _ins = []
                    for _e in G.get('edges', []):
                        if _e.get('target') == _n.get('id') and _e.get('type') in ('SUPPLY_TO_WIP', 'WIP_TO_WIP'):
                            _c = str(_e.get('component') or '').strip()
                            if _c and _c not in _ins:
                                _ins.append(_c)
                    _ph_in[_pit] = _ins

    # distinct consuming WOs per component — out-competed needs ≥2 rivals (user 2026-10-10 general rule);
    # a sole-consumer short input is supply-bound, never "cut a rival".
    _cons_ct = {}
    if G:
        _ntype_g = {str(_n.get('id')): _n.get('type') for _n in G.get('nodes', [])}
        for _e in G.get('edges', []):
            _c = str(_e.get('component') or '').strip()
            if _c and _ntype_g.get(str(_e.get('target'))) in ('FG_WO', 'WIP_WO', 'GHOST_WIP'):
                _cons_ct.setdefault(_c, set()).add(_e.get('target'))

    def _levers(comp, via=(), d=0):
        comp = str(comp).strip()
        if comp in _phantom_items and d < 4 and _ph_in.get(comp):
            out = []
            for _i in _ph_in[comp]:
                out.extend(_levers(_i, via + (comp,), d + 1))
            return out
        return [(comp, tuple(via))]

    # Base resolve (current world) -> the WO's direct components + their counterfactual meta.
    feas0, cs0 = _wo_resolve_feas(wo_num, set(_base_force), _create_list)
    if feas0 is None:
        return None
    base_meta = {}
    for c in cs0:
        _cmp = str(c.get('comp') or '').strip()
        if _cmp:
            base_meta[_cmp] = {'reason': str(c.get('fill_reason') or '').strip(),
                               'la': float(c.get('lambda_allowed_lbs') or 0.0),
                               'need': float(c.get('need_lbs') or 0.0)}
    _direct = [str(c.get('comp')).strip() for c in cs0
               if str(c.get('comp') or '').strip() and float(c.get('need_lbs') or 0) > 1e-9]
    if not _direct and str(node.get('type')) == 'WIP_WO' and G:   # producer WIP: no comp_shortage -> use edges
        _seen_i = set()
        for _e in (G.get('edges') or []):
            if _e.get('target') == node.get('id') and _e.get('type') in ('SUPPLY_TO_WIP', 'WIP_TO_WIP'):
                _it = str(_e.get('component') or '').strip()
                if _it and _it not in _seen_i:
                    _seen_i.add(_it); _direct.append(_it)
    # expand direct components to REAL levers (phantoms -> their inputs), remembering the via-path
    _via, _cand = {}, []
    for _c in _direct:
        for _lev, _v in _levers(_c):
            if _lev not in _via:
                _via[_lev] = list(_v); _cand.append(_lev)
    if feas0 >= 99.9 or not _cand:
        _wo_chain_cache[_ckey] = []
        return []

    def _mklink(comp, feas, joint=False):
        _m = base_meta.get(comp, {})
        _via_l = _via.get(comp) or []
        # a raw reached THROUGH a phantom is out-competed (that's why the phantom is short) unless the base
        # reason says NO_SUPPLY; a direct comp keeps its own reason.
        _rsn = _m.get('reason') or ('LAMBDA_LIMITED' if _via_l else 'SUPPLY_BOUND')
        _lk = {'comp': comp, 'feas': round(float(feas), 1), 'reason': _rsn,
               'la': _m.get('la'), 'need': _m.get('need'), 'via': _via_l,
               'competed': (str(_rsn).upper() not in ('NO_SUPPLY', 'NO SUPPLY'))
                           and len(_cons_ct.get(comp, ())) >= 2}
        if joint:
            _lk['joint'] = True
        return _lk

    def _probe(cands, forced):
        gains = {}
        with ThreadPoolExecutor(max_workers=min(6, max(1, len(cands)))) as _ex:
            _futs = {_ex.submit(_wo_resolve_feas, wo_num, forced | {c}, _create_list): c for c in cands}
            for _fut, _c in _futs.items():
                try:
                    _f2, _ = _fut.result()
                except Exception:
                    _f2 = None
                if _f2 is not None:
                    gains[_c] = _f2
        return gains

    seq = []; forced = set(_base_force); feas = feas0; _t0 = _t.time()
    for _depth in range(_depth_cap(max_depth)):
        if (_t.time() - _t0) > budget_s:
            break
        rem = [c for c in _cand if c not in forced and c not in {s['comp'] for s in seq}][:max_probe]
        if not rem:
            break
        # OPERATIONAL probe: force each remaining real lever; the one that lifts feas MOST (strictly) is the
        # next binder.  Every pick is VERIFIED by a re-solve - an la<need heuristic can lie for a batch/
        # timing cap (user 2026-09-22: WO 600048 read PREMIX out-competed, but forcing PREMIX/its ingredients/
        # everything left it at 5/6 - a whole-batch cap, not a material shortage).
        gains = _probe(rem, forced)
        _best = max(gains, key=lambda k: gains[k]) if gains else None
        if _best is not None and gains[_best] > feas + 0.05:
            seq.append(_mklink(_best, feas)); forced.add(_best); feas = gains[_best]
            if feas >= 99.9:
                break
            continue
        # No SINGLE lever advances.  Force ALL remaining together: if THAT lifts the WO it's a JOINT (Liebig)
        # cap - report the contended set; if even forcing everything does nothing, the shortfall is
        # STRUCTURAL (whole-batch / timing), NOT a material shortage - say so instead of faking a blocker.
        _fall = _wo_resolve_feas(wo_num, forced | set(rem), _create_list)[0]
        if _fall is not None and _fall > feas + 0.5:
            _joint = [c for c in rem if base_meta.get(c, {}).get('need')
                      and base_meta[c]['la'] < base_meta[c]['need'] - _eps(base_meta[c]['need'])]
            if not _joint:                     # leave-one-out: a lever matters if dropping it lowers the all-force
                _loo = {}
                with ThreadPoolExecutor(max_workers=6) as _ex:
                    _futs = {_ex.submit(_wo_resolve_feas, wo_num, (forced | set(rem)) - {c}, _create_list): c for c in rem}
                    for _fut, _c in _futs.items():
                        try:
                            _loo[_c] = _fut.result()[0]
                        except Exception:
                            _loo[_c] = None
                _joint = [c for c in rem if _loo.get(c) is not None and _loo[c] < _fall - 0.5]
            for c in (_joint or rem):
                seq.append(_mklink(c, feas, joint=True))
            break
        # structural / batch / timing cap
        if not seq:
            seq = [{'comp': None, 'structural': True, 'feas': round(float(feas), 1),
                    'planned': float(node.get('qty_planned') or 0),
                    'feasible': float(node.get('qty_feasible') or 0)}]
        break
    _wo_chain_cache[_ckey] = seq
    return seq


def _wo_graph_chain(node):
    """PER-WO binding chain, GRAPH-ONLY / INSTANT (user 2026-09-22).  Computed purely from the served graph -
    NO --scenario subprocesses.  Critical for the packaged single-file exe: every subprocess re-unpacks the
    whole binary (~10 s), so the re-solve chain (`_wo_binding_chain`, a dozen re-solves) never finished and
    the panel fell back to the engine's stale baked list.  This runs in milliseconds.

    Root cause = the MOST UPSTREAM competed input.  Seed from the engine's binder(s) - `limiting_comp` plus any
    comp_shortage entry with lambda_allowed < need (this excludes any input whose lambda_allowed >= need: it
    CAN cover the WO's full share, so it is not the cause, just blocked downstream).  RECURSE through PHANTOMs
    (made-on-demand, never a lever) to their own short inputs.  An input is OUT-COMPETED (pink) iff its shared
    pool is USED UP - no leftover on hand while other WOs drew some (the user's exact rule: "if any is
    distributed to the edges they are in competition; if the pool still has qty to give, this WO's short is
    only a downstream block -> it flows once that clears -> green+X").  Returns
    [{comp, via, competed, need, got, reason, feas}] (or [] when feasible)."""
    if not G or not node:
        return None
    _fp = node.get('feas_pct')
    if _fp is not None and float(_fp) >= 99.9:
        return []
    ni = G.get('_node_index') or {}
    _edges = G.get('edges') or []
    # FORCE-AVAILABLE items are presumed INFINITE (user 2026-09-26): they can never be short, out-competed,
    # or a cause - forcing one gives unlimited supply, so it must read green, never pink.  Exclude them
    # from the chain entirely (both as a binder and as a recursed input).
    _forced = {str(x).strip() for x in (_whatif_force_avail or set())}

    def _got_of(_e):
        _g = _e.get('nf_got_lbs')
        return float(_g if _g is not None else (_e.get('_got_lbs') or 0) or 0)

    # pool availability + consumption per item (for the leftover / "used up" test) + distinct consuming WOs
    # (out-competed needs ≥2 rivals — user 2026-10-10 general rule)
    _avail = {}; _consumed = {}; _consumers = {}
    _ntype_c = {str(_n.get('id')): _n.get('type') for _n in G.get('nodes', [])}
    for _n in G.get('nodes', []):
        _it = str(_n.get('item') or _n.get('label') or '').strip()
        if not _it:
            continue
        _t = _n.get('type')
        if _t == 'RAW' or _n.get('is_wip_oh'):
            _avail[_it] = _avail.get(_it, 0.0) + float(_n.get('oh', 0) or 0) \
                          + float(_n.get('po_qty', 0) or _n.get('po_ontime', 0) or 0)
        elif _t == 'WIP_WO':
            _avail[_it] = _avail.get(_it, 0.0) + float(_n.get('qty_feasible', 0) or 0)   # what it can actually make
    for _e in _edges:
        _c = str(_e.get('component') or '').strip()
        if _c:
            _consumed[_c] = _consumed.get(_c, 0.0) + _got_of(_e)
            if _ntype_c.get(str(_e.get('target'))) in ('FG_WO', 'WIP_WO', 'GHOST_WIP'):
                _consumers.setdefault(_c, set()).add(_e.get('target'))
    _phantom_items = {str(_n.get('item')).strip() for _n in G.get('nodes', [])
                      if _n.get('is_phantom') and _n.get('item')}
    # STRANDED stock (user 2026-09-27): a raw with on-hand at a plant this WO can't source from - the fix is a
    # TRANSFER, not "add supply".  _oh_stranded is the qty stuck at a non-eligible plant; _oh_by_plant/_oh_
    # sourcing_plant give the plant.  A component with stranded qty is ACTIONABLE (transfer) even if short.
    _strand = {}
    for _n in G.get('nodes', []):
        _it = str(_n.get('item') or _n.get('label') or '').strip()
        try:
            _sq = float(_n.get('_oh_stranded') or 0)
        except (TypeError, ValueError):
            _sq = 0.0
        if _it and _sq > 1.0 and _it not in _strand:
            _byp = _n.get('_oh_by_plant') or {}
            _elig = {str(_x) for _x in (_n.get('_oh_sourcing_plant') or [])}
            _plant = next((str(_p) for _p in _byp if str(_p) not in _elig), None)
            _strand[_it] = (round(_sq, 1), _plant)

    def _used_up(_it, _need):
        if str(_it).strip() in _forced:              # forced = infinite -> never used up / competed
            return False
        _lo = _avail.get(_it, 0.0) - _consumed.get(_it, 0.0)
        return (_lo <= max(1.0, 0.05 * float(_need or 0))) and (_consumed.get(_it, 0.0) > max(1.0, 0.01 * float(_need or 0)))

    def _classify(_it, _need):
        # ACTIONABILITY of a short component (user 2026-09-27): STRANDED (transfer) > NO_SUPPLY (raise/expedite
        # PO) > LAMBDA_LIMITED (out-competed -> cut a rival) are all fixable; SUPPLY_BOUND = short with NO lever
        # (not stranded, not competed, no PO) -> nothing to do, it CAPS the producer; IDLE = ample supply, just
        # not drawn (flows once the real blocker clears) -> not a problem of its own.
        _it = str(_it).strip()
        if _it in _forced:
            return 'IDLE'
        if _it in _strand:
            return 'STRANDED'
        _av = _avail.get(_it, 0.0)
        if _av <= 1.0:
            return 'NO_SUPPLY'
        # out-competed needs ≥2 rival consumers; a sole consumer that drew down a small pool is SUPPLY_BOUND
        if _used_up(_it, _need) and len(_consumers.get(_it, ())) >= 2:
            return 'LAMBDA_LIMITED'
        if _av < float(_need or 0) * 0.999:          # insufficient on hand, no lever -> caps the producer
            return 'SUPPLY_BOUND'
        return 'IDLE'                                # ample -> not drawn only because a real blocker holds it

    def _short_ins(_nid):
        out = []
        for _e in _edges:
            if _e.get('target') != _nid or _e.get('type') not in ('SUPPLY_TO_FG', 'WIP_TO_FG', 'SUPPLY_TO_WIP', 'WIP_TO_WIP'):
                continue
            _c = str(_e.get('component') or '').strip(); _need = float(_e.get('need_lbs') or 0)
            if _c and _c not in _forced and _need > 0 and _got_of(_e) < _need * 0.999:
                out.append((_c, _need, _got_of(_e), ni.get(_e.get('source')) or {}))
        return out

    _leaves = []; _seen_paths = set()

    def _recurse(_comp, _need, _got, _src, _via, _depth):
        _comp = str(_comp).strip()
        if not _comp or (_comp, _via) in _seen_paths or _depth > _depth_cap(6):
            return
        _seen_paths.add((_comp, _via))
        # GLOBAL ROOT RULE (user 2026-09-26): Y is MORE PRIMARY than X when fixing Y improves X but fixing
        # X does not improve Y — i.e. Y is UPSTREAM of X in the material flow.  If this component is made by
        # an intermediate WO (phantom OR a real WIP WO) that is itself short, recurse THROUGH it to the
        # most-upstream shortage and never name the producer: freeing the producer's own short input lifts
        # it and everything below, but adding more of the producer does nothing about that input.  Only a
        # USED-UP (competed) input is a true upstream cause; an input with leftover was merely not drawn.
        _is_producer = bool(_src) and (_src.get('is_phantom') or _src.get('type') == 'WIP_WO')
        if _is_producer:
            # A producer (phantom OR real WIP WO) is NEVER the fix - name its ACTIONABLE short inputs instead
            # (user 2026-09-27).  Recurse into inputs that have a real lever: STRANDED (transfer), NO_SUPPLY
            # (PO) or LAMBDA_LIMITED (cut a rival).  An input that is short with NO lever (SUPPLY_BOUND) or
            # ample-but-idle is NOT named - the no-lever one CAPS the producer (append it as CAPPED /
            # "insufficient, uncurable"); the idle one just flows once the blocker clears.
            _subs = _short_ins(_src.get('id'))
            _acted = False; _capped = False
            for (_c2, _n2, _g2, _s2) in _subs:
                _cl = _classify(_c2, _n2)
                if _cl in ('STRANDED', 'NO_SUPPLY', 'LAMBDA_LIMITED'):
                    _recurse(_c2, _n2, _g2, _s2, _via + (_comp,), _depth + 1); _acted = True
                elif _cl == 'SUPPLY_BOUND':
                    _capped = True                    # insufficient input, no lever -> producer is capped
            if _capped or (not _acted and _subs):
                _leaves.append((_comp, _via, _need, _got, 'CAPPED'))
            return
        _leaves.append((_comp, _via, _need, _got, _classify(_comp, _need)))

    # seed binders: engine limiting_comp + any comp_shortage entry with lambda_allowed < need.
    # A FORCE-AVAILABLE component is excluded — it's infinite now, so it can't be a cause even if the
    # engine's stale comp_shortage still tags it LAMBDA_LIMITED (user 2026-09-26).
    _la_of = {}; _need_of = {}
    for _cs in (node.get('comp_shortage') or []):
        _cc = str(_cs.get('comp') or '').strip()
        if _cc:
            _la_of[_cc] = _cs.get('lambda_allowed_lbs'); _need_of[_cc] = _cs.get('need_lbs')
    _binders = []
    _lc = str(node.get('limiting_comp') or node.get('binding_comp') or '').strip()
    # Seed limiting_comp ONLY if genuinely competed (la<need) / no-supply / unknown; skip a COVERABLE one
    # (la>=need) — forcing it doesn't help and it auto-fills once the real cause clears, so it is NOT a
    # to-do item (user 2026-09-26).
    if _lc and _lc not in _forced:
        _lla = _la_of.get(_lc); _lnd = _need_of.get(_lc); _loh = _avail.get(_lc, 0.0)
        if (_loh <= 1.0 or _lla is None or _lnd is None
                or float(_lla) < float(_lnd) - max(0.5, 0.005 * float(_lnd))):
            _binders.append(_lc)
    for _cs in (node.get('comp_shortage') or []):
        _c = str(_cs.get('comp') or '').strip(); _la = _cs.get('lambda_allowed_lbs'); _nd = _cs.get('need_lbs')
        if (_c and _c not in _forced and _c not in _binders and _la is not None and _nd is not None
                and float(_la) < float(_nd) - max(0.5, 0.005 * float(_nd))):
            _binders.append(_c)
    # Map each binder to its input edge, PREFERRING a real producer (WIP_WO) source over a WIP on-hand
    # (WIPOH) source: WIP on-hand and the WIP WO feed the SAME need (OH is drawn first, like a WIP WO
    # completed in the past), so when the WIP is short the actionable cause is the WO's OWN components,
    # NEVER the on-hand (user 2026-09-27: "fix it at the WO not the WIP OH").
    _in = {}
    for _e in _edges:
        if _e.get('target') != node.get('id') or _e.get('type') not in ('SUPPLY_TO_FG', 'WIP_TO_FG'):
            continue
        _c = str(_e.get('component') or '').strip()
        _sn = ni.get(_e.get('source')) or {}
        if _c and (_c not in _in or (_sn.get('type') == 'WIP_WO' and not _sn.get('is_wip_oh'))):
            _in[_c] = _e

    def _prod_src(_comp, _src):
        # A WIP on-hand node is never the actionable cause - redirect to the item's real WIP_WO producer so
        # the chain recurses into the WO's short components (e.g. CHICKEN feeding SAUCE_CHZ), not the OH.
        if _src and _src.get('is_wip_oh'):
            _wo = next((_n for _n in G.get('nodes', [])
                        if _n.get('type') == 'WIP_WO' and not _n.get('is_wip_oh') and not _n.get('is_phantom')
                        and str(_n.get('item') or '').strip() == _comp), None)
            return _wo or _src
        return _src

    for _b in _binders:
        _e = _in.get(_b)
        if _e is None:
            _recurse(_b, 0.0, 0.0, None, (), 0)
        else:
            _recurse(_b, float(_e.get('need_lbs') or 0), _got_of(_e),
                     _prod_src(_b, ni.get(_e.get('source')) or {}), (), 0)

    _chain = []; _seenc = set()
    for (_c, _via, _need, _got, _rsn) in _leaves:
        if _c in _seenc or _rsn == 'IDLE':           # IDLE = ample, just not drawn -> not an actionable problem
            continue
        _seenc.add(_c)
        _entry = {'comp': _c, 'via': list(_via), 'need': round(float(_need), 1), 'got': round(float(_got), 1),
                  'competed': (_rsn == 'LAMBDA_LIMITED'), 'reason': _rsn, 'feas': round(float(_fp or 0), 1)}
        if _rsn == 'STRANDED':                        # actionable = TRANSFER from the stranded plant
            _sq, _pl = _strand.get(_c, (0.0, None))
            _entry['stranded_qty'] = _sq; _entry['stranded_plant'] = _pl
        if _rsn == 'CAPPED':                          # producer short with no lever -> "insufficient, uncurable"
            _entry['capped'] = True
        _chain.append(_entry)
    # order by fixability: STRANDED (transfer) / NO_SUPPLY (PO) / LAMBDA_LIMITED (cut a rival) first; a CAPPED
    # "insufficient, uncurable" note last (user 2026-09-27).
    _rank = {'STRANDED': 0, 'NO_SUPPLY': 1, 'LAMBDA_LIMITED': 1, 'SUPPLY_BOUND': 2, 'CAPPED': 3}
    _chain.sort(key=lambda s: _rank.get(s.get('reason'), 2))
    return _chain


def _phantom_own_comps(node):
    """The phantom's OWN ingredient items, read from the graph edges feeding it - never its parent FG's
    components.  None when not a phantom or the graph is absent."""
    if not G or not isinstance(node, dict) or not node.get('is_phantom'):
        return None
    _nid = node.get('id')
    _own = set()
    for _e in G.get('edges', []):
        if _e.get('target') == _nid and _e.get('type') in (
                'SUPPLY_TO_WIP', 'WIP_TO_WIP', 'RAW_TO_WIP', 'GHOST_TO_WIP'):
            _c = str(_e.get('component') or '').strip()
            if _c:
                _own.add(_c)
    return _own


def _sanitize_phantom(node):
    """UNIVERSAL phantom guard (user 2026-10-04): a phantom (premix) is 1:1 private to its FG and is NEVER
    a cause itself - the only thing that can block it is one of ITS OWN ingredients (pepper/sugar/salt),
    NEVER a component of the parent FG (chicken, dough, boxes).  Whatever upstream path set the binder /
    chain / comp_shortage on a served phantom node - base inheritance, the --scenario reconstruction, or the
    force-available `_whatif_fa_by_wo` overlay - strip anything that isn't one of the phantom's own inputs,
    so 'the premix is blocked by chicken' can never appear again.  Mutates the served COPY only."""
    if not isinstance(node, dict) or not node.get('is_phantom'):
        return
    _own = _phantom_own_comps(node)
    if not _own:
        return
    _cs = node.get('comp_shortage')
    if isinstance(_cs, list):
        node['comp_shortage'] = [c for c in _cs if str(c.get('comp') or '').strip() in _own]
    # A phantom's binder must be an OWN ingredient AND genuinely short (λ_allowed < need, or supply-bound).
    # An idle own-ingredient (λ ≥ need, e.g. the premix's sugar at a 70% mirror of its FG) is NOT the cause -
    # the phantom is capped UPSTREAM by its parent FG, so it should name NO binder of its own.
    def _f(x):
        try: return float(x or 0)
        except (TypeError, ValueError): return 0.0
    _csmap = {str(c.get('comp') or '').strip(): c for c in (node.get('comp_shortage') or [])}
    def _genuinely_short(_b):
        _c = _csmap.get(_b)
        if not _c:
            return False
        _need = _f(_c.get('need_lbs') or _c.get('total_need_lbs'))
        return bool(_c.get('is_supply_bound')) or (_f(_c.get('lambda_allowed_lbs')) < _need - max(1e-6, _need * 1e-4))
    for _k in ('limiting_comp', 'binding_comp', 'hopeless_comp', 'timing_comp'):
        _b = str(node.get(_k) or '').strip()
        if _b and (_b not in _own or not _genuinely_short(_b)):
            node[_k] = None
    if not (str(node.get('limiting_comp') or '').strip() or str(node.get('binding_comp') or '').strip()):
        node['fill_reason'] = None
    _bs = node.get('binding_sequence')
    if isinstance(_bs, list):
        node['binding_sequence'] = [s for s in _bs if str(s.get('comp') or '').strip() in _own]


def _apply_whatif_shortage(node):
    """Overlay the LAST force/fire re-solve's per-WO NEW comp_shortage + binders (from `_whatif_fa_by_wo`,
    retained from the --scenario snapshot) onto a SERVED node COPY, so the panel's binding_sequence shows
    the CURRENT post-force bottleneck - a binder that only becomes short AFTER the forced ones are freed -
    and can name what still blocks an idle edge (user 2026-09-27).  Mutates the copy only.  ALWAYS runs the
    universal phantom guard at the end (base OR what-if) so a phantom can never show a non-own-ingredient
    binder (e.g. chicken on a premix) no matter which path set it."""
    if not isinstance(node, dict):
        return
    if _whatif_fa_by_wo:
        _wo = str(node.get('wo_num') or '').replace('.0', '').strip()
        _fa = (_whatif_fa_by_wo.get(_wo) or _whatif_fa_by_wo.get(_wo + '.0')) if _wo else None
        if _fa:
            if _fa.get('comp_shortage') is not None:
                node['comp_shortage'] = _fa['comp_shortage']   # POST-force per-component la / need / fill_reason
            for _k in ('limiting_comp', 'binding_comp', 'feas_pct', 'timing_gap', 'timing_comp'):
                if _fa.get(_k) is not None:
                    node[_k] = _fa[_k]
    _sanitize_phantom(node)   # universal: strip any non-own-ingredient / idle binder from a phantom


_wo_forward_cache: dict = {}      # (wo, frozenset(forced), commit_version) -> [forward secondary dicts]


def _wo_forward_cascade(node):
    """OPTION (ii) - ACCURATE per-WO FORWARD cascade (user 2026-09-27).  Force ONLY THIS WO's current
    binders (its round-0 leaves) unlimited and RE-SOLVE ONCE (--scenario, state pkl only, no queries/anneal);
    the WO's NEW out-competed binders that appear only after that fix are the forward SECONDARIES (e.g.
    CHICKEN once THIS WO's SAUCE_CHZ raws are freed and rival chains drain it).  ONE subprocess re-solve per
    focus, cached per (wo, forced-set, commit_version).  Returns [] on any failure so the graph-only round-0
    stands.  Gate: FROBOZZ_WO_FORWARD (default on).  Note for the future agent: this reads the WHOLE plan's
    re-solve, so it stays correct even when the 2D graph is only an estimate."""
    if os.environ.get('FROBOZZ_WO_FORWARD', '1').strip().lower() in ('0', 'false', 'no'):
        return []
    if not node or node.get('feas_pct') is None or float(node.get('feas_pct')) >= 99.9:
        return []
    _seq = node.get('binding_sequence')
    if not isinstance(_seq, list) or not _seq:
        return []
    _wo = str(node.get('wo_num') or '').replace('.0', '').strip()
    if not _wo:
        return []
    # THIS WO's current leaves = the comps to "fix" (raws named by the round-0 chain, not forward ones)
    _leaves = sorted({str(_s.get('comp') or '').strip() for _s in _seq
                      if _s.get('comp') and not _s.get('secondary')})
    if not _leaves:
        return []
    _forced_now = frozenset(str(x).strip() for x in (_whatif_force_avail or set()))
    _ckey = (_wo, frozenset(_leaves) | _forced_now, _commit_version)
    if _ckey in _wo_forward_cache:
        return _wo_forward_cache[_ckey]
    _result = []
    try:
        import subprocess, tempfile, pickle as _pk, json as _js, shutil, sys as _sys
        _state  = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')
        _script = os.path.join(HERE, 'Frobozz OP 1.py')
        if os.path.exists(_state) and os.path.exists(_script):
            _tmp = tempfile.mkdtemp(prefix='fwd_')
            try:
                _ov = os.path.join(_tmp, 'ov.json'); _scn = os.path.join(_tmp, 'scn.pkl'); _dl = os.path.join(_tmp, 'd.json')
                _force = sorted(set(_leaves) | set(_forced_now))
                _js.dump({'wo_uorg': {}, 'force_available': _force, 'create_wo': [], 'priority_fg': [],
                          'baseline_force_available': [], 'baseline_create_wo': []}, open(_ov, 'w'))
                _env = dict(os.environ)
                _env['OFFLINE'] = '1'; _env['FROBOZZ_BIND_SEQ'] = '0'; _env['FROBOZZ_BIND_SEQ_RESOLVE'] = '0'
                subprocess.run([_sys.executable, _script, '--scenario', _state, '--snapshot', _scn,
                                '--overrides', _ov, '--out', _dl], capture_output=True, text=True,
                               timeout=120, env=_env)
                if os.path.exists(_scn):
                    _fa = (_pk.load(open(_scn, 'rb')) or {}).get('field_a_feas_by_wo', {}) or {}
                    _r = _fa.get(_wo) or _fa.get(_wo + '.0') or {}
                    _have = {str(_s.get('comp') or '').strip() for _s in _seq}
                    for _cs in (_r.get('comp_shortage') or []):
                        _cc = str(_cs.get('comp') or '').strip()
                        _la = _cs.get('lambda_allowed_lbs'); _nd = _cs.get('need_lbs')
                        # Mirror OP1's authoritative classification: it already gates LAMBDA_LIMITED on a
                        # rival consumer (≥2 WOs).  A sole-consumer short comp reads SUPPLY_BOUND, so never
                        # surface it here as competed ("cut a rival") — user 2026-10-10 general rule.
                        if (_cc and _cc not in _have and _cc not in _force
                                and _la is not None and _nd is not None
                                and float(_la) < float(_nd) - max(0.5, 0.005 * float(_nd))
                                and str(_cs.get('fill_reason') or '') == 'LAMBDA_LIMITED'):
                            _result.append({'comp': _cc, 'via': [], 'competed': True, 'reason': 'LAMBDA_LIMITED',
                                            'secondary': True, 'order': 1, 'feas': round(float(_r.get('feas_pct') or 0), 1)})
            finally:
                shutil.rmtree(_tmp, ignore_errors=True)
    except Exception:
        _result = []
    _wo_forward_cache[_ckey] = _result
    return _result


def _estimate_whatif_delta(node_overrides):
    """Graph-only ESTIMATE of a WO-cut cascade in the SAME delta shape `_scenario_delta` returns, so
    the 2D what-if can paint a cascade even with NO optimizer_state.pkl (e.g. the anonymized dataset) -
    matching the 3D cut's estimate fallback (user 2026-09-09).  Reuses the tested graph estimate
    `influence.flow_cut` over the cut WO's component-sharing family: fg_feas -> wo_deltas (before/after
    qty), orphans -> comp_deltas.  Labeled estimated:True; returns None if it can't run."""
    try:
        import sys as _s2
        _s2.path.insert(0, os.path.abspath(os.path.join(HERE, '..')))
        from brain import influence as _bi
        from collections import defaultdict as _dd
    except Exception:
        return None
    if not G:
        return None
    ni = G['_node_index']
    data = _brain_data()

    def _numf(v):
        try:
            return float(v)
        except (TypeError, ValueError):
            return 0.0

    # component-sharing map (built once): which FG WOs draw each component
    comps_of, fgs_of_comp = _dd(set), _dd(set)
    for e in data.get('edges', []):
        if e.get('type') in ('SUPPLY_TO_FG', 'WIP_TO_FG') and e.get('component'):
            c = str(e['component']); t = e.get('target')
            comps_of[t].add(c)
            if ni.get(t, {}).get('type') == 'FG_WO':
                fgs_of_comp[c].add(t)

    wo_deltas, comp_deltas, seen_wo, seen_comp = [], [], set(), set()
    for nid, newq in (node_overrides or {}).items():
        nd = ni.get(nid)
        if not nd:
            continue
        plan = _numf(nd.get('qty_planned'))
        if plan <= 0:
            continue
        factor = max(0.0, min(1.0, _numf(newq) / plan))
        fam = {nid}                                        # the cut WO + FGs sharing its components
        for c in comps_of.get(nid, ()):
            fam |= fgs_of_comp.get(c, set())
        fam = list(fam)[:150]
        if nid not in fam:
            fam.append(nid)
        R = _bi.flow_cut(data, fam, nid, factor)
        if not R or R.get('error'):
            continue
        for f in (R.get('fg_feas') or []):
            fnd = ni.get(f['id'], {})
            wo = str(fnd.get('wo_num', '')).replace('.0', '').strip()
            if not wo and str(f['id']).startswith('FGWO_'):
                wo = str(f['id']).split('_')[-1]
            if not wo or wo in seen_wo:
                continue
            seen_wo.add(wo)
            pl = _numf(fnd.get('qty_planned'))
            bq = _numf(f.get('before')) * pl / 100.0
            aq = _numf(f.get('after')) * pl / 100.0
            wo_deltas.append({'wo': wo, 'item': fnd.get('item', ''),
                              'before': round(bq, 1), 'after': round(aq, 1),
                              'delta': round(aq - bq, 1), 'changed': (f['id'] == nid)})
        for o in (R.get('orphans') or []):
            _cm = str(ni.get(o['id'], {}).get('item') or o['id'])
            if _cm.startswith('RAW_'):
                _cm = _cm[4:]
            if _cm in seen_comp:
                continue
            seen_comp.add(_cm)
            _q = round(_numf(o.get('qty')), 1)
            comp_deltas.append({'comp': _cm, 'before': 0, 'after': 0, 'delta': 0,
                                'freed': _q, 'reconsumed': 0, 'orphan': _q, 'kind': 'orphan'})
    return {'wo_deltas': wo_deltas, 'comp_deltas': comp_deltas,
            'so_deltas': [], 'stock_deltas': [], 'estimated': True}


def _apply_fire_splice(nodes, edges):
    """FIRE-GHOST SPLICE: promote every fired ghost into a REAL work order - solid in/out edges, its
    OP-computed feasibility, in a WIP column (not RAW/PO).  Must run on EVERY serve and from EVERY view
    endpoint, or switching views re-serves the raw ghost (dotted, 0%) even though it is still fired
    (user 2026-07-10).  Mutates `nodes`/`edges` in place; no-op when nothing is fired."""
    if not _whatif_create_wo:
        return
    _fired_by_item = {str(k).strip(): v for k, v in _whatif_create_wo.items()
                      if v.get('feas') is not None}
    if not _fired_by_item:
        return
    _nid_by  = {n['id']: n for n in nodes}
    _wip_bom = (G.get('bom') or {}).get('wip_bom') or {}   # {parent item -> {comp: qpu}}
    _fg_bom  = (G.get('bom') or {}).get('fg_bom') or {}
    for _n in nodes:
        _it   = str(_n.get('item') or _n.get('label') or '').strip()
        _meta = _fired_by_item.get(_it)
        if not _meta or _n.get('type') not in ('GHOST_WIP', 'WIP_WO'):
            continue
        if _n.get('type') != 'GHOST_WIP' and _n['id'] != _meta.get('node_id'):
            continue
        _ff   = float(_meta.get('feas', 0) or 0)
        _frac = max(0.0, min(1.0, _ff / 100.0))
        _pl   = float(_meta.get('qty', 0) or 0)
        _pr   = float(_meta.get('produced', 0) or 0)
        _n['type'] = 'WIP_WO'; _n['is_fired_ghost'] = True; _n['_fired_ghost'] = True
        _n['feas_pct'] = round(_ff, 1); _n['_individual_feas_pct'] = round(_ff, 1)
        _n['qty_planned'] = round(_pl, 1); _n['qty_feasible'] = round(_pr, 1)
        _n['wo_num'] = 'FIRE_' + _it; _n['_fired_date'] = str(_meta.get('date', '') or '')
        _n['status'] = 'GREEN' if _frac >= 0.999 else ('YELLOW' if _frac > 0 else 'RED')
        _n.pop('is_wip_oh', None)
        # INPUT edges: the slate _wo_off ingredient edges become real supply at feas x need.  A ghost's
        # base edges carry need_lbs=0 (built with qty_planned=0), so recompute need = qpu x fired_qty.
        _recipe = (_wip_bom.get(_it) or _fg_bom.get(_it) or {})
        for _e in edges:
            if _e.get('target') == _n['id'] and _e.get('_wo_off'):
                _need = float(_e.get('need_lbs') or 0)
                if _need <= 1e-9:
                    _src  = _nid_by.get(_e.get('source'), {})
                    _cit  = str(_src.get('item') or _src.get('label') or '').strip()
                    _need = float(_recipe.get(_cit, 0) or 0) * _pl
                    _e['need_lbs'] = round(_need, 2)
                _e['_wo_off'] = False
                _e['nf_got_lbs'] = round(_frac * _need, 2); _e['_got_lbs'] = round(_frac * _need, 2)
                _e['status'] = ('GREEN' if _frac >= 0.999 else 'YELLOW' if _frac > 0 else 'RED')
                _e['type'] = 'SUPPLY_TO_WIP'
        # OUTPUT edge: the WIP OBJECT this WO produces flows to the WO that consumes it.  The consumer's
        # demand edge lives in the BASE graph (UORG_DEMAND, filtered out), so read G['edges'] to find who
        # consumes this WIP and add a real supply edge ghost -> consumer.
        _have_out = {_e.get('target') for _e in edges if _e.get('source') == _n['id']}
        _base_ni  = G.get('_node_index', {})
        for _e in G.get('edges', []):
            if _e.get('target') == _n['id'] and _e.get('type') == 'UORG_DEMAND':
                _cons = _e.get('source')
                if _cons in _have_out:
                    continue
                _cons_nd = _nid_by.get(_cons)
                if _cons_nd is None:
                    _base_c = _base_ni.get(_cons)
                    if not _base_c:
                        continue
                    _cons_nd = dict(_base_c)
                    nodes.append(_cons_nd); _nid_by[_cons] = _cons_nd
                _cons_t  = str(_cons_nd.get('type', ''))
                _out_type = 'WIP_TO_WIP' if _cons_t == 'WIP_WO' else 'WIP_TO_FG'
                _on = float(_e.get('need_lbs') or _e.get('weight') or 0) or _pl
                _deliv  = min(_on, _pr) if _on > 0 else _pr
                _oratio = (_deliv / _on) if _on > 0 else (1.0 if _pr > 0 else 0.0)
                _ostat  = 'GREEN' if _oratio >= 0.999 else ('YELLOW' if _oratio > 0 else 'RED')
                edges.append({
                    'id': f"FIREOUT_{_n['id']}_{_cons}", 'source': _n['id'], 'target': _cons,
                    'type': _out_type, 'component': _it, 'need_lbs': round(_on, 2),
                    'nf_got_lbs': round(_deliv, 2), '_got_lbs': round(_deliv, 2),
                    'status': _ostat,
                    'color': '#1fcc7a' if _oratio >= 0.999 else '#e8a020' if _oratio > 0 else '#e83c3c',
                    'weight': round(_oratio, 4), '_display_w': round(_oratio, 4), '_fired_out_edge': True,
                })
    # ── FIRED ITEM WITH NO PRE-EXISTING GHOST/WP NODE (user 2026-11-24) ────────────────────────────────
    # A demand-driven fire of a make-item whose only nodes are already-ACTIVE WIP_WOs (or an item with no WP
    # at all) had nothing above to promote, so the fired WO never appeared on the graph.  Splice a BRAND-NEW
    # fired WIP_WO node here (user: "when there is no WP ... creates a new WIP WO that didn't exist as a greyed
    # node"): it consumes its FULL BOM (wip_bom/fg_bom - what the fired WO really uses) and outputs to ALL
    # SHORT consumers (user: "always draw to all short consumers").  Runs on every serve/view like the
    # promotion above.  node_id-matched / GHOST_WIP items were handled by the loop above → skipped here.
    _already = set()
    for _n in nodes:
        if _n.get('is_fired_ghost') or _n.get('_fired_ghost'):
            _already.add(str(_n.get('item') or _n.get('label') or '').strip())
    _base_ni2 = G.get('_node_index', {})
    _GREEN = lambda f: 'GREEN' if f >= 0.999 else ('YELLOW' if f > 0 else 'RED')
    for _it, _meta in _fired_by_item.items():
        if not _it or _it in _already:
            continue
        _gid = 'FIREWIP_' + _it
        if _gid in _nid_by:
            continue
        _ff   = float(_meta.get('feas', 0) or 0); _frac = max(0.0, min(1.0, _ff / 100.0))
        _pl   = float(_meta.get('qty', 0) or 0);  _pr   = float(_meta.get('produced', 0) or 0)
        if _pl <= 0:
            continue
        _newn = {'id': _gid, 'type': 'WIP_WO', 'item': _it, 'label': _it,
                 'plant': str(_meta.get('plant', '') or '').strip(), 'wo_num': 'FIRE_' + _it,
                 'is_fired_ghost': True, '_fired_ghost': True, '_fire_new': True,
                 'qty_planned': round(_pl, 1), 'qty_feasible': round(_pr, 1),
                 'feas_pct': round(_ff, 1), '_individual_feas_pct': round(_ff, 1),
                 '_fired_date': str(_meta.get('date', '') or ''), 'status': _GREEN(_frac),
                 'comp_shortage': [], 'binding_sequence': []}
        nodes.append(_newn); _nid_by[_gid] = _newn

        def _find_item_node(_c):
            _nd = _nid_by.get('RAW_' + _c)
            if _nd is not None:
                return _nd
            _nd = next((nd for nd in nodes
                        if str(nd.get('item') or nd.get('label') or '').strip() == _c
                        and nd.get('type') in ('RAW', 'WIP_WO', 'GHOST_WIP')), None)
            if _nd is not None:
                return _nd
            _bc = next((nd for _i2, nd in _base_ni2.items()
                        if str(nd.get('item') or nd.get('label') or '').strip() == _c
                        and nd.get('type') in ('RAW', 'WIP_WO', 'GHOST_WIP')), None)
            if _bc is None:
                return None
            _cp = dict(_bc); nodes.append(_cp); _nid_by[_cp['id']] = _cp
            return _cp

        # INPUT edges: the fired WO's FULL BOM (every component it consumes).
        _recipe = (_wip_bom.get(_it) or _fg_bom.get(_it) or {})
        for _comp, _qpu in _recipe.items():
            _comp = str(_comp).strip()
            _src_nd = _find_item_node(_comp)
            if _src_nd is None:
                continue
            _need = float(_qpu or 0) * _pl
            edges.append({'id': f"FIREIN_{_gid}_{_src_nd['id']}", 'source': _src_nd['id'], 'target': _gid,
                          'type': 'SUPPLY_TO_WIP', 'component': _comp, 'need_lbs': round(_need, 2),
                          'nf_got_lbs': round(_frac * _need, 2), '_got_lbs': round(_frac * _need, 2),
                          'status': _GREEN(_frac), 'weight': round(_frac, 4), '_display_w': round(_frac, 4),
                          '_fired_in_edge': True})
        # OUTPUT edges: to ALL SHORT consumers of this item (UORG_DEMAND source → this item).
        _seen_c = set()
        for _e in G.get('edges', []):
            if _e.get('type') != 'UORG_DEMAND' or str(_e.get('component') or '').strip() != _it:
                continue
            _cons = _e.get('source')
            if not _cons or _cons in _seen_c:
                continue
            _seen_c.add(_cons)
            _cons_nd = _nid_by.get(_cons) or _base_ni2.get(_cons)
            if _cons_nd is None:
                continue
            _cf = (_base_ni2.get(_cons) or _cons_nd).get('feas_pct')   # BASE (pre-fire) feas = the real need
            if _cf is not None and float(_cf) >= 99.9:
                continue                                  # not short in the base plan → the fire isn't for it
            if _cons not in _nid_by:
                _cons_nd = dict(_cons_nd); nodes.append(_cons_nd); _nid_by[_cons] = _cons_nd
            _out_type = 'WIP_TO_WIP' if str(_cons_nd.get('type', '')) == 'WIP_WO' else 'WIP_TO_FG'
            _on = float(_e.get('need_lbs') or _e.get('weight') or 0) or _pl
            _deliv = min(_on, _pr) if _on > 0 else _pr
            _or = (_deliv / _on) if _on > 0 else (1.0 if _pr > 0 else 0.0)
            edges.append({'id': f"FIREOUT_{_gid}_{_cons}", 'source': _gid, 'target': _cons,
                          'type': _out_type, 'component': _it, 'need_lbs': round(_on, 2),
                          'nf_got_lbs': round(_deliv, 2), '_got_lbs': round(_deliv, 2),
                          'status': _GREEN(_or),
                          'color': '#1fcc7a' if _or >= 0.999 else '#e8a020' if _or > 0 else '#e83c3c',
                          'weight': round(_or, 4), '_display_w': round(_or, 4), '_fired_out_edge': True})


@app.route("/api/true_lambda")
def true_lambda():
    """On-focus TRUE lambda-allowed per component for a stuck WO (user 2026-10-04).  Computes each
    component's real competition ceiling via leave-one-out re-solves (force all OTHER components, read
    the WO's fill = that component's ceiling), so the panel can show the CORRECT `used / lambda-allowed /
    need` and name the binder(s) = the component(s) whose lambda-allowed/need equals the WO's fill.
    Replaces the engine's bogus pass-0 lambda_allowed.  Returns {comps:{C:{lambda_allowed_lbs,need_lbs,
    got_lbs,ceiling_pct}}, binders:[...], feas}."""
    if not G:
        return jsonify({"error": "graph not loaded"}), 500
    focus = request.args.get("focus", "").strip()
    ni = G.get("_node_index", {})
    if not focus or focus not in ni:
        return jsonify({"error": "node not found", "id": focus}), 404
    node = ni[focus]
    wo = str(node.get("wo_num") or "").replace(".0", "").strip()
    _feas = node.get("feas_pct")
    if not wo or (_feas is not None and float(_feas) >= 99.9):
        return jsonify({"focus": focus, "wo": wo, "feas": _feas, "comps": {}, "binders": []})
    try:
        comps = _wo_true_lambda(wo, node)
    except Exception as _e:
        return jsonify({"focus": focus, "wo": wo, "error": str(_e), "comps": {}, "binders": []})
    # Binder(s) (user 2026-10-04) = EVERY component whose true ceiling < 100: forcing all the OTHERS still
    # leaves it short, so it must be fixed directly (the user's rule - "if both dough and pepper have to be
    # fixed, neither is idle").  A joint cap thus lists ALL co-binders (dough AND pepper), not just the
    # single lowest; a ceiling >= 100 is an idle edge, fixed indirectly.
    binders = sorted([c for c, v in comps.items() if float(v["ceiling_pct"]) < 99.9])
    return jsonify({"focus": focus, "wo": wo, "feas": _feas, "comps": comps, "binders": binders})


@app.route("/api/resource_lambda")
def resource_lambda():
    """RESOURCE-view per-WO ceilings for ONE ingredient (user 2026-10-04): focus a raw/WIP → every C→WO edge
    needs its own competition ceiling.  ONE re-solve forcing all-except-C gives each WO's ceiling for C.
    Returns {item, avail, ceils:{wo:pct}}."""
    if not G:
        return jsonify({"error": "graph not loaded"}), 500
    focus = request.args.get("focus", "").strip()
    item = request.args.get("item", "").strip()
    ni = G.get("_node_index", {})
    if not item and focus and focus in ni:
        item = str(ni[focus].get("item") or "").strip()
    if not item:
        return jsonify({"error": "no item", "item": item}), 404
    try:
        res = _wo_resource_lambda(item)
    except Exception as _e:
        return jsonify({"item": item, "error": str(_e), "ceils": {}, "avail": None})
    return jsonify({"item": item, "avail": res.get("avail"), "ceils": res.get("ceils", {}) or {}})


@app.route("/api/chain")
def chain():
    """
    Return the complete supply chain for a focus node.
    Walks ALL graph edges upstream and downstream  -  no filtering.
    If it's reachable, it's shown.
    """
    if not G:
        return jsonify({"error": "graph not loaded"}), 500

    focus = request.args.get("focus", "").strip()
    expand = request.args.get("expand", "0") == "1"  # expand=1 disables WO collapsing
    if not focus or focus not in G["_node_index"]:
        return jsonify({"error": "node not found", "id": focus}), 404

    ni = G["_node_index"]

    # GHOST nodes: do NOT redirect to parent FG.
    # A GHOST_WIP or GHOST_RAW is a shared resource node  -  clicking it should
    # show ALL FGs that need it globally, not just one parent FG's chain.
    fn = ni[focus]
    seed_type = fn.get("type","")

    # Build adjacency from all non-UORG, non-PO edges
    up_adj = {}
    dn_adj = {}
    for e in G["edges"]:
        if e.get("type") in ("UORG_DEMAND","PO_TO_RAW"):
            continue
        s, t = e["source"], e["target"]
        up_adj.setdefault(t, []).append(s)
        dn_adj.setdefault(s, []).append(t)

    def walk(starts, adj, hops=999):
        """BFS walk. hops=999 means walk until exhausted."""
        vis = set(starts); fr = set(starts)
        for _ in range(hops):
            nxt = set()
            for nid in fr:
                for nb in adj.get(nid, []):
                    if nb not in vis:
                        nxt.add(nb); vis.add(nb)
            fr = nxt
            if not fr: break
        return vis

    # â"€â"€ Walk strategy â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    #
    # FG_WO (default):  ONLY this FG's chain  -  RAW â†’ WIP â†’ FG â†’ SO.
    #   No siblings. No competitors. Clean single chain.
    #   The planner sees exactly what makes this product and who it ships to.
    #
    # FG_WO (overage / suggested cut):  Show cut cascade.
    #   Walk this FG's chain, then find all shorts that share its ingredients.
    #   Those beneficiaries appear  -  connected by the freed ingredient flow.
    #
    # SO:  Walk up from the FG WO that fills it (same as FG_WO default).
    #
    # RAW / WIP_WO / GHOST_WIP:  Global competition view.
    #   Every downstream consumer of this resource. Used when planner
    #   wants to understand total demand pressure on an ingredient.

    is_resource = seed_type in ("RAW","WIP_WO","GHOST_WIP","GHOST_RAW")

    # An overage FG WO has a suggested cut  -  show who benefits
    fn_data = ni[focus]
    # The focused FG's WO number.  A phantom joins exactly ONE FG BY WO (1:1), so a phantom whose
    # parent_fg_wo != this has NO edge to the focused WO - it only reached the view through a shared raw -
    # and must not appear in an FG-focused view at all (user 2026-09-26: "the join by WO defines the edge;
    # a phantom that doesn't match the WO doesn't belong in the view").
    _focus_wo = str(fn_data.get("wo_num") or "").replace(".0", "").strip()
    is_overage = (fn_data.get("nf_cut") or
                  float(fn_data.get("nf_fill",0) or 0) < -0.5 or
                  fn_data.get("produce_to_stock") or
                  request.args.get("cut_focus") == "1")

    sibling_fgs = set()   # FGs that benefit from a cut  -  populated below
    _extra_edges = []     # demand/need edges to force-draw (orphaned-raw resource view, 2026-06-22)

    # AFFECTED-ONLY what-if map: when the planner has Run a what-if (auto-snaps here with
    # cut_focus=1) show ONLY the nodes the OP --scenario recompute actually changed, so the
    # cut->raw->reissued-SO trail is uncluttered by unaffected BOM siblings (user 2026-06-16:
    # "show only directly affected nodes and edges ... see all affected nodes and not see any
    # unaffected nodes").  Falls back to the topology preview below when no what-if is active.
    # While ANY what-if is active, EVERY chain view shows only the nodes the cut actually
    # touched (nonzero delta) - not just the cut_focus auto-snap - so untouched ingredients /
    # WOs never linger on the graph (user 2026-06-17).  No what-if -> normal full chain.
    # When the what-if has been COMMITTED into the graph (baked onto the nodes), suppress the
    # affected-only overlay filter so the planner sees the FULL graph at its new baseline; the
    # deltas are already absorbed into the node numbers (user 2026-06-24).
    _wf_affected = (_whatif_affected_node_ids(_whatif_delta, ni)
                    if ((_sim_overrides or _whatif_force_avail) and _whatif_delta
                        and not _graph_committed) else set())

    if (seed_type == "FG_WO" and not is_overage
            and not (_wf_affected and focus in _wf_affected)):
        # Clean single chain  -  only this FG, no siblings.  EXCEPTION: if a what-if is active and
        # this FG WO is one it changed, fall through to the affected-only view below so the planner
        # sees ONLY delta-touched nodes - not the whole chain of unrelated siblings (user 2026-06-23).
        visited = walk([focus], up_adj) | walk([focus], dn_adj)

    elif _wf_affected and (request.args.get("cut_focus") == "1" or focus in _wf_affected):
        # Affected-only cascade view - ONLY when the planner is actually looking at the cut (the
        # auto-snap passes cut_focus=1) or clicked a node the cut changed.  Otherwise a lingering
        # what-if would hijack EVERY click: focusing an unrelated node (e.g. a green raw) would
        # drop into this filter, which doesn't contain it -> a lone isolated node (user 2026-06-22).
        # Exactly the OP-changed nodes (cut WO, freed/orphaned raws, reabsorbing WOs, FG stock,
        # reissued SOs) + the focus.  Edges among them (collected below) are the delta trail.
        visited = set(_wf_affected)
        visited.add(focus)
        # DEGENERATE-CUT GUARD (user 2026-06-22): when a cut barely moves anything above the 0.5
        # threshold (supply-bound WO, tiny cut, or freed material that's abundant / reabsorbed in
        # lbs below the per-case cutoff), _wf_affected can collapse to JUST the focus node - which
        # renders as a lone, edgeless dot ("as if cutting freed nothing and nothing is connected").
        # Fall back to the focus node's own chain so it always has context; the genuinely-changed
        # nodes still stand out via the delta overlay.
        if len(visited) <= 2 and focus in ni:
            visited |= walk([focus], up_adj) | walk([focus], dn_adj)
            visited.add(focus)
        # DEMAND-SIDE COMPLETENESS (user 2026-06-30): the FG on-hand pool (FG_STOCK) and the store
        # orders (SO) a cut FG ships are PART of its cascade - they must always appear, parallel to
        # the bake's explicit FG_STOCK+SO cascade (commit_whatif).  The affected-set only contains
        # them if the engine delta's stock/SO change cleared the emit threshold; when that change is
        # degenerate (reabsorbed elsewhere, sub-threshold, or fill unchanged) they drop out and the
        # planner sees the cut WO but NOT where its product went.  So for every affected FG_WO,
        # force-draw its downstream FG_STOCK and that FG's SO nodes (no-op when the chain fallback
        # above already pulled them in).
        for _av in list(visited):
            if ni.get(_av, {}).get('type') != 'FG_WO':
                continue
            for _d1 in dn_adj.get(_av, []):
                _d1t = ni.get(_d1, {}).get('type', '')
                if _d1t == 'FG_STOCK':
                    visited.add(_d1)
                    for _d2 in dn_adj.get(_d1, []):
                        if ni.get(_d2, {}).get('type') == 'SO':
                            visited.add(_d2)
                elif _d1t == 'SO':
                    visited.add(_d1)

    elif seed_type == "FG_WO" and is_overage:
        # Cut cascade PREVIEW (no active what-if)  -  this FG's chain + shorts sharing ingredients
        visited = walk([focus], up_adj) | walk([focus], dn_adj)
        visited.add(focus)
        # Find all RAW/WIP nodes in this chain
        supply_nodes = {nid for nid in visited
                        if ni.get(nid,{}).get("type") in ("RAW","WIP_WO")}
        # Find SHORT FG WOs that compete for those same supply nodes
        # These are the ones that benefit when this overage is cut
        for e in G["edges"]:
            if len(sibling_fgs) >= 20: break
            tgt = e["target"]
            if (e["source"] in supply_nodes
                    and ni.get(tgt,{}).get("type") == "FG_WO"
                    and tgt != focus
                    and ni.get(tgt,{}).get("status") in ("RED","YELLOW")):
                sibling_fgs.add(tgt)
        # Add beneficiary chains
        for fg in sibling_fgs:
            visited.add(fg)
            visited |= walk([fg], dn_adj, 2)   # their SOs

    elif seed_type == "SO":
        # SO's upstream: FG_STOCK (new) or FG_WO (legacy).
        # Walk up to FG_STOCK â†’ FG_WO, then walk full chain from FG_WO.
        fg_srcs = []
        for s in up_adj.get(focus, []):
            st = ni.get(s, {}).get("type", "")
            if st == "FG_STOCK":
                # Go one more hop up to get FG_WOs
                fg_srcs += [ss for ss in up_adj.get(s, []) if ni.get(ss, {}).get("type") == "FG_WO"]
            elif st == "FG_WO":
                fg_srcs.append(s)
        if fg_srcs:
            visited = walk(fg_srcs, up_adj) | walk(fg_srcs, dn_adj) | {focus}
        else:
            visited = walk([focus], up_adj) | {focus}

    elif is_resource:
        # Global competition view  -  ALL consumers of this ingredient/component.
        # Walk downstream from component to find all WO nodes that use it.
        # Then walk downstream from those WOs to find their SO nodes.
        # Do NOT walk upstream from consumer WOs  -  that would pull in other
        # ingredients of those WOs which are unrelated to this component.
        visited = walk([focus], up_adj)  # upstream only (e.g. sub-components of this item)
        visited.add(focus)

        # Find all WO nodes directly connected downstream from this component
        focus_node = ni.get(focus, {})
        focus_item = str(focus_node.get('item', focus_node.get('label', ''))).strip()
        if focus_item.startswith('RAW_'):
            focus_item = focus_item[4:]

        # The dough ON-HAND pool is NOT the dough PRODUCTION WO (user 2026-10-05: "one is not the other ...
        # when I focus on the dough on hand I should ONLY see the data linked to that specific node, not
        # mixed in with the WIP WO dough").  So a pool-focus resource view deliberately does NOT pull in the
        # sibling producer WO; it shows only this node and what IT fed.  The old false-71,315 inflation that
        # once made us include the WO is now prevented at the source - the Liebig floor-pass (~4039) only
        # ever lifts a WIP_WO producer edge, never this on-hand edge, so the OH edge keeps its true value.

        # Does the SAME item have a PRODUCTION WO - a real producer distinct from this on-hand pool?
        _item_produced = any(
            _n.get('type') == 'WIP_WO' and str(_n.get('item') or '').strip() == focus_item
            for _nid2, _n in ni.items() if _nid2 != focus)
        # When the item IS produced elsewhere, a pool-focus view shows ONLY what THIS pool actually fed
        # (an edge with got>0).  The 0-flow edges belong to the PRODUCER's consumers and are seen by
        # focusing that WO - keeping them here is exactly the "mixed in with the WIP WO dough" the user
        # rejected (2026-10-05).  A PURE raw (no producer, e.g. pepper) is left untouched: there a 0 edge
        # IS the real shortage and must stay.
        _fed_got = {}
        if _item_produced:
            for e in G["edges"]:
                if e["source"] == focus:
                    _g = float(e.get("nf_got_lbs") if e.get("nf_got_lbs") is not None
                               else (e.get("_got_lbs") or 0))
                    if _g > 1e-6:
                        _fed_got[e["target"]] = _fed_got.get(e["target"], 0.0) + _g

        # Direct downstream: WOs that have a BOM edge FROM this component
        direct_consumers = set(dn_adj.get(focus, []))
        if _item_produced:
            direct_consumers = {c for c in direct_consumers if c in _fed_got}
        visited |= direct_consumers

        # From each consumer WO, walk downstream to SO nodes only
        # (not upstream  -  that pulls in other ingredients).
        # FG_STOCK sits between FG_WO and SO, so traverse through it.
        def _add_sos_downstream(wo_nid, _seen=None):
            # Walk DOWNSTREAM from a consumer to everything it ultimately feeds.  Crucially, traverse
            # THROUGH an intermediate WIP/phantom to the FG WO it produces (user 2026-09-28): a raw that
            # feeds a phantom (e.g. PEPPER → per-FG PREMIX) reaches its FG only via that phantom, and a
            # phantom is 1:1 with its FG — it must NEVER appear without it.  The old walk added only SO /
            # FG_STOCK and stopped at a WIP/FG_WO, so all 24 PREMIX phantoms were pulled in while only the
            # ~12 FGs the reverse-BOM lookup happened to resolve were shown ("24 phantoms for 12 FG WOs").
            if _seen is None:
                _seen = set()
            if wo_nid in _seen:
                return
            _seen.add(wo_nid)
            for _dn in dn_adj.get(wo_nid, []):
                _dnt = ni.get(_dn, {}).get('type', '')
                if _dnt == 'SO':
                    visited.add(_dn)
                elif _dnt == 'FG_STOCK':
                    visited.add(_dn)
                    for _so2 in dn_adj.get(_dn, []):
                        if ni.get(_so2, {}).get('type') == 'SO':
                            visited.add(_so2)
                elif _dnt in ('FG_WO', 'WIP_WO', 'GHOST_WIP'):
                    visited.add(_dn)                     # include the WO this WIP/phantom feeds, then
                    _add_sos_downstream(_dn, _seen)      # continue to its FG stock / sales orders

        for _cid in list(direct_consumers):
            ctype = ni.get(_cid, {}).get('type', '')
            if ctype in ('FG_WO', 'WIP_WO'):
                _add_sos_downstream(_cid)

        # Also use reverse BOM lookup for WOs not graph-connected
        comp_consumers = G.get('_comp_to_wo_nodes', {}).get(focus_item, set())
        if _item_produced:
            comp_consumers = {c for c in comp_consumers if c in _fed_got}
        for _cid in comp_consumers:
            visited.add(_cid)
            _add_sos_downstream(_cid)

        # ORPHANED-BUT-NEEDED fallback (user 2026-06-22): if NOTHING drew this raw (its consumer WOs
        # are 0% feasible so no material flowed -> a green raw with no flow edges), it would render
        # as a lone node.  Surface the WOs that NEED it via ANY edge touching it (incl. the unmet
        # UORG_DEMAND edges drawn red in the full view) so the planner can navigate from the idle raw
        # to the WOs that can't run - and force-draw those need edges (normally filtered out).
        if not direct_consumers and not comp_consumers:
            for e in G["edges"]:
                _other = (e["target"] if e["source"] == focus
                          else e["source"] if e["target"] == focus else None)
                if _other and ni.get(_other, {}).get("type") in ("FG_WO", "WIP_WO"):
                    visited.add(_other)
                    _extra_edges.append(e)
                    _add_sos_downstream(_other)

    else:
        visited = walk([focus], up_adj) | walk([focus], dn_adj)

    visited.add(focus)

    # Collect edges (no UORG, no PO_TO_RAW)
    edges = []
    seen_eids = set()
    for e in G["edges"]:
        if (e["source"] in visited and e["target"] in visited
                and e.get("type") not in ("UORG_DEMAND","PO_TO_RAW")
                and e["id"] not in seen_eids):
            _ec = dict(e)
            if _graph_committed and e["id"] in _committed_edge_vals:
                _ec.update(_committed_edge_vals[e["id"]])   # baked edge supply matches baked feas
            edges.append(_ec)
            seen_eids.add(e["id"])
    # Force-draw the orphaned-raw NEED edges (UORG_DEMAND etc.) so an idle green raw shows the WOs
    # that need it but can't run - otherwise it would be a lone node (user 2026-06-22).
    for e in _extra_edges:
        if e["id"] not in seen_eids and e["source"] in visited and e["target"] in visited:
            edges.append(dict(e))
            seen_eids.add(e["id"])

    # Nodes: everything that has an edge, plus focus and SOs
    nodes_in_edges = set()
    for e in edges:
        nodes_in_edges.add(e["source"]); nodes_in_edges.add(e["target"])

    always = {focus} | sibling_fgs
    for nid in visited:
        if ni.get(nid,{}).get("type") == "SO":
            always.add(nid)

    final_nids = (nodes_in_edges | always) & visited

    # EXCLUDE off-WO phantoms from EVERY FG-focused view (user 2026-09-26): a phantom belongs to exactly
    # one FG by WO, so one whose parent_fg_wo != the focus is a DIFFERENT WO's private sub-assembly that
    # only reached here via a shared raw - it has no edge to the focused WO.  The clean-chain ancestor
    # filter below already drops it, but overage / cut_focus views skip that filter, so a competitor's
    # phantom leaked in and looked like a 2nd phantom of the focused FG.  Its edges drop with it (edges
    # are re-filtered to final_nids below).  (A WIP focus is exempt: there the phantoms ARE the consumers.)
    if seed_type == "FG_WO" and _focus_wo:
        for _pid in list(final_nids):
            _pn = ni.get(_pid, {})
            if _pn.get("is_phantom") and str(_pn.get("parent_fg_wo") or "").replace(".0", "").strip() != _focus_wo:
                final_nids.discard(_pid)

    # For a clean single-FG chain (no cut_focus, not resource view),
    # drop WIP nodes that have no edge path to the focus FG WO.
    if seed_type == "FG_WO" and not is_resource and not is_overage:
        # BFS upstream from focus  -  which nodes can reach focus going downstream?
        # Equivalently: walk UP from focus to find all true ancestors
        ancestors = set()
        q = [focus]
        while q:
            curr = q.pop()
            for src in up_adj.get(curr, []):
                if src not in ancestors and src in final_nids:
                    ancestors.add(src)
                    q.append(src)
        ancestors.add(focus)
        # Remove WIP/GHOST nodes not in the ancestor set of focus
        for nid in list(final_nids):
            t = ni.get(nid,{}).get("type","")
            if t in ("WIP_WO","GHOST_WIP") and nid not in ancestors:
                final_nids.discard(nid)
        # Remove RAW nodes orphaned by WIP removal (no remaining downstream)
        for nid in list(final_nids):
            t = ni.get(nid,{}).get('type','')
            if t in ('RAW','GHOST_RAW'):
                has_dn = any(x in final_nids for x in dn_adj.get(nid,[]))
                if not has_dn:
                    final_nids.discard(nid)
        # Remove any remaining WIP nodes whose only downstream edges go outside final_nids
        # (e.g. WIP that feeds only other-FG WOs which were removed above)
        for nid in list(final_nids):
            t = ni.get(nid,{}).get('type','')
            if t == 'WIP_WO':
                has_dn = any(x in final_nids for x in dn_adj.get(nid,[]))
                if not has_dn:
                    final_nids.discard(nid)


    # Cap is on EDGES, not nodes (user 2026-06-15): a focus view with <=150 EDGES draws
    # EVERYTHING - every node and every edge.  A chain with many SOs (lots of nodes but one
    # edge each) is well under 150 edges, so it is NOT capped and shows in full.  ONLY a view
    # denser than 150 edges is summarized down to its highest-priority nodes (MAX_NODES bounds
    # that summary slice).  This is what keeps a normal chain from ever being node-capped (and
    # thus from stranding a node when its neighbour is dropped).
    MAX_NODES = 150
    MAX_EDGES = 150
    all_candidate_nids = list(final_nids)
    _cap_edge_ct = sum(1 for e in edges
                       if e["source"] in final_nids and e["target"] in final_nids)
    too_many = _cap_edge_ct > MAX_EDGES

    if too_many and not expand:
        def node_priority(nid):
            n = ni.get(nid, {})
            t = n.get("type","")
            # Priority: focus=0, FG_WO by pressure=1, WIP=2, RAW=3, SO=4
            if nid == focus: return (0, 0)
            if t == "FG_WO": return (1, -(float(n.get("pressure",0) or 0)))
            if t in ("WIP_WO","GHOST_WIP"): return (2, -(float(n.get("pressure",0) or 0)))
            if t in ("RAW","GHOST_RAW"): return (3, 0)
            if t == "SO": return (4, 0)
            return (5, 0)
        all_candidate_nids.sort(key=node_priority)
        final_nids = set(all_candidate_nids[:MAX_NODES])
        # Always include focus and direct neighbors
        final_nids.add(focus)
        for e in edges:
            if e["source"] == focus: final_nids.add(e["target"])
            if e["target"] == focus: final_nids.add(e["source"])

    nodes = []
    seen_nids = set()
    for nid in final_nids:
        n = ni.get(nid)
        if n and nid not in seen_nids:
            _nc = dict(n)
            if _graph_committed and nid in _committed_vals:
                _nc.update(_committed_vals[nid])   # overlay the baked post-what-if display values
            nodes.append(_nc); seen_nids.add(nid)

    edges = [e for e in edges
             if e["source"] in final_nids and e["target"] in final_nids]

    # â"€â"€ Group WOs for the same item into collapsed sets â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # Multiple WOs for the same WIP/FG item create edge hairballs.
    # Keep the earliest WO (by due_dt) as primary, mark others as collapsed.
    # Collapsed WOs are hidden from canvas but accessible via expand.
    # All their edges are redirected to the primary WO for clean display.
    from collections import defaultdict
    wip_groups = defaultdict(list)
    fg_groups  = defaultdict(list)
    for n in nodes:
        # NEVER group phantoms (user 2026-09-28): a phantom is a DISTINCT per-FG sub-assembly (1 WO → 1 FG,
        # its raws effectively inlined into that FG's BOM), NOT a duplicate WO for a shared item.  Grouping
        # the 24 per-FG PREMIX phantoms by item collapsed them into ONE node — making it look like a single
        # shared PREMIX feeding many FGs, tagging it with an unrelated parent WO, and (once "Separate all"
        # expanded it) dumping all 24 phantoms into a view that held only some of their FGs ("24 phantoms for
        # 12 FG WOs").  Real duplicate WIP/FG work orders for the same item still collapse.
        if n.get("type") == "WIP_WO" and n.get("item") and not n.get("is_phantom"):
            wip_groups[n["item"]].append(n)
        elif n.get("type") == "FG_WO" and n.get("fg"):
            fg_groups[n["fg"]].append(n)

    collapsed_ids = set()
    group_primary = {}  # collapsed_id -> primary_id

    def collapse_group(group):
        if len(group) <= 1:
            return
        # Sort by due_dt ascending  -  earliest WO is primary
        group.sort(key=lambda n: str(n.get("due_dt") or "9999"))
        primary = group[0]
        primary["_group_size"] = len(group)
        primary["_group_wos"] = [
            {"id": n["id"], "wo_num": n.get("wo_num",""),
             "due_dt": n.get("due_dt",""), "qty_planned": n.get("qty_planned",0),
             "feas_pct": n.get("feas_pct",0)}
            for n in group
        ]
        for n in group[1:]:
            n["_collapsed"] = True
            n["_primary_id"] = primary["id"]
            collapsed_ids.add(n["id"])
            group_primary[n["id"]] = primary["id"]

    for item_wos in wip_groups.values():
        collapse_group(item_wos)
    # Skip collapsing if expand=1 was requested
    if expand:
        collapsed_ids.clear()
        group_primary.clear()
        for n in nodes:
            n.pop("_collapsed", None)
            n.pop("_primary_id", None)
    # Don't collapse FG WOs  -  different FG WOs for same item are usually different
    # production runs for different SOs and all matter individually

    # Redirect edges from collapsed WOs to their primary
    for e in edges:
        if e["source"] in group_primary:
            e["source"] = group_primary[e["source"]]
        if e["target"] in group_primary:
            e["target"] = group_primary[e["target"]]

    # Remove duplicate edges (same source+target after redirect)
    seen_pairs = set()
    deduped_edges = []
    for e in edges:
        pair = (e["source"], e["target"], e.get("type",""))
        if pair not in seen_pairs:
            seen_pairs.add(pair)
            deduped_edges.append(e)
        else:
            # Merge: keep highest weight
            for ex in deduped_edges:
                if (ex["source"],ex["target"],ex.get("type","")) == pair:
                    ex["weight"] = min(1.0, (ex.get("weight",0) or 0) + (e.get("weight",0) or 0))
                    ex["_display_w"] = min(1.0, (ex.get("_display_w",0) or 0) + (e.get("_display_w",0) or 0))
                    break
    edges = deduped_edges

    # Remove collapsed nodes from visible set
    nodes = [n for n in nodes if n["id"] not in collapsed_ids]
    final_nids = {n["id"] for n in nodes}
    edges = [e for e in edges if e["source"] in final_nids and e["target"] in final_nids]

    # ── Final orphan removal ────────────────────────────────────────────────
    # After collapsed-node removal and edge filtering, any node that now has
    # no edges is floating.  Every supply-chain node (RAW, WIP_WO, FG_WO,
    # FG_STOCK, WIP component) must prove chain membership via at least one
    # edge.  Only the focus node itself and SO demand nodes are kept
    # unconditionally.
    _edge_endpoints = set()
    for _e in edges:
        _edge_endpoints.add(_e["source"])
        _edge_endpoints.add(_e["target"])
    nodes = [n for n in nodes
             if n["id"] in _edge_endpoints
             or n["id"] == focus
             or n.get("type") == "SO"
             or n.get("type", "").startswith("GHOST")]
    final_nids = {n["id"] for n in nodes}
    edges = [e for e in edges if e["source"] in final_nids and e["target"] in final_nids]
    # ── End orphan removal ──────────────────────────────────────────────────

    # ── Annotate edges with source WO pressure ───────────────────────────────
    # Lambda/pressure belongs on the EDGE from a WO toward its demand sink,
    # not on the WO node itself.  Copy the source node's pressure value onto
    # each outgoing edge from WIP_WO and FG_WO nodes so the viewer can render
    # it on the edge label / tooltip.
    _node_pressure_map = {n["id"]: float(n.get("pressure", 0) or 0) for n in nodes}
    for _e in edges:
        src_type = next((n.get("type","") for n in nodes if n["id"] == _e["source"]), "")
        if src_type in ("WIP_WO", "FG_WO"):
            _e["source_pressure"] = _node_pressure_map.get(_e["source"], 0.0)
    # ── End edge pressure annotation ─────────────────────────────────────────

    # BOM depth for layout  -  use max-depth propagation so nodes appearing at
    # multiple BOM levels are placed at their deepest (furthest upstream) position.
    depth_map = {focus: 0}
    if is_resource:
        # Walk downstream depth from focus resource (max-depth convergence)
        changed = True
        while changed:
            changed = False
            for nid in list(depth_map):
                d = depth_map[nid]
                for tgt in dn_adj.get(nid, []):
                    if tgt in final_nids:
                        new_d = d + 1
                        if depth_map.get(tgt, -1) < new_d:
                            depth_map[tgt] = new_d
                            changed = True
        # Walk upstream depth (negative = to left of focus)
        for src in up_adj.get(focus, []):
            if src in final_nids and src not in depth_map:
                depth_map[src] = -1
    else:
        # FG-focus: depth from FG upward to RAW (max-depth convergence)
        changed = True
        while changed:
            changed = False
            for nid in list(depth_map):
                d = depth_map[nid]
                for src in up_adj.get(nid, []):
                    if src in final_nids:
                        new_d = d + 1
                        if depth_map.get(src, -1) < new_d:
                            depth_map[src] = new_d
                            changed = True
    for fg in sibling_fgs:
        if fg not in depth_map: depth_map[fg] = 0

    max_wip_depth = max(
        (depth_map.get(n["id"],0) for n in nodes
         if n.get("type") in ("WIP_WO","GHOST_WIP")),
        default=1)
    # When focused on a WIP WO (resource focus), the focus node is depth 0 and its
    # downstream WIP consumers are depth 1, 2, etc.  The formula min(d+1, max_wip_depth)
    # collapses them all into the same column when max_wip_depth equals the maximum
    # downstream depth.  Add 1 so each depth level gets its own distinct column:
    #   focus WIP (d=0) â†’ col 1  |  downstream WIP (d=1) â†’ col 2  |  FG WO â†’ col 3  ...
    if is_resource:
        max_wip_depth = max(max_wip_depth + 1, 2)
    # FIRE-GHOST SPLICE (user 2026-07-06): a fired ghost must render as a REAL work order - solid in/out
    # edges, its own OP-computed feasibility, in a WIP column (not RAW/PO), affecting fills - NOT a
    # recolored placeholder.  We PROMOTE the ghost node on EVERY serve from the persisted fire result:
    # change its type to WIP_WO, stamp the recomputed feasibility, turn its slate "no-WO" input edges into
    # REAL supply edges (delivered = feas x need), and add a real supply edge to the node it feeds.  Node
    # and every edge derive from the SAME feasibility, so it can never contradict itself (the invariant
    # below then holds trivially).  Runs before column assignment so it lands in its WIP column.
    _apply_fire_splice(nodes, edges)

    # RESOURCE-VIEW COLUMNS BY BOM STAGE (user 2026-09-28): when the focus is an ingredient / WIP the
    # columns must STILL read RAW → sub-WIP → WIP → FG WO → FG STOCK → SO, strictly left→right, with EVERY
    # FG WO in the single FG column and a WIP WO (incl a phantom) NEVER sharing the FG column.  The old
    # resource layout placed FG WOs and WIPs by their DISTANCE FROM THE FOCUS, which scattered FGs across
    # WIP columns and dropped a phantom into the FG column (and reversed the order — a phantom drawn to the
    # RIGHT of the FG it feeds).  Fix: anchor every WIP to the FG instead.  A WIP's LEVEL = downstream
    # WIP-hops to the nearest FG (1 = feeds an FG directly → rightmost WIP col; 2 = feeds a WIP that feeds
    # an FG → one column further left; …).  max_wip_depth then = the deepest such level.
    _wip_levels = {}
    if is_resource:
        _ntype = {n["id"]: n.get("type", "") for n in nodes}
        def _is_wip_id(_i):
            return (_i.startswith("WIPWO_") or _i.startswith("GHOST_WIP_")
                    or _ntype.get(_i) in ("WIP_WO", "GHOST_WIP"))
        _fg_ids = [n["id"] for n in nodes
                   if n.get("type") == "FG_WO" or n["id"].startswith("FGWO_")]
        from collections import deque as _dq
        _q = _dq()
        for _f in _fg_ids:                       # WIPs feeding an FG directly are level 1
            for _s in up_adj.get(_f, []):
                if _s in _ntype and _is_wip_id(_s) and _wip_levels.get(_s, 99) > 1:
                    _wip_levels[_s] = 1; _q.append(_s)
        while _q:                                # a WIP feeding a levelled WIP is one level deeper
            _x = _q.popleft(); _lx = _wip_levels[_x]
            for _s in up_adj.get(_x, []):
                if _s in _ntype and _is_wip_id(_s) and _wip_levels.get(_s, 99) > _lx + 1:
                    _wip_levels[_s] = _lx + 1; _q.append(_s)
        max_wip_depth = max(max(_wip_levels.values(), default=1), 1)

    # Layout: col 0=RAW, 1..max_wip_depth=WIP, +1=FG_WO, [+2=FG_STOCK,] +2/+3=SO
    has_fg_stock = any(n.get("type") == "FG_STOCK" for n in nodes)
    if has_fg_stock:
        n_cols = max(max_wip_depth + 4, 5)
    else:
        n_cols = max(max_wip_depth + 3, 4)

    # Assign column to every node
    for n in nodes:
        nid = n["id"]; t = n.get("type",""); d = depth_map.get(nid, 1)
        # Node ID prefix is authoritative for column placement:
        #   RAW_*      = on-hand stock / PO supply â†’ always col 0 (RAW/PO column)
        #   WIPWO_*    = a work order producing WIP â†’ WIP column by depth
        #   FGWO_*     = a finished goods work order â†’ FG WO column
        #   FG_STOCK_* = finished goods on-hand stock pool â†’ FG STOCK column
        #   SO_*       = sales order â†’ SO column
        # A WORK ORDER never goes in the RAW column - RAW is only the materials a WO consumes (user
        # 2026-07-06: "a WO never goes in RAW").  Any PRODUCER (a GHOST_WIP, a fired ghost, or a real
        # producing WIP work order) belongs in a WIP column even when its id happens to be RAW_<item>;
        # the node TYPE overrides the id prefix.  Genuine supply - a real RAW, a PO, or WIP ON-HAND stock
        # (is_wip_oh, which a WO consumes) - stays in col 0.
        _prod_wip = (t == 'GHOST_WIP'
                     or bool(n.get('_fired_ghost')) or bool(n.get('is_fired_ghost'))
                     or (t == 'WIP_WO' and not n.get('is_wip_oh')
                         and str(n.get('wo_num', '')).strip() not in ('', 'OH')))
        _is_raw_node   = (nid.startswith('RAW_') or nid.startswith('GHOST_RAW_')
                          or nid.startswith('WIPOH_')) and not _prod_wip
        _is_wip_node   = nid.startswith('WIPWO_') or nid.startswith('GHOST_WIP_') or _prod_wip
        _is_fg_node    = nid.startswith('FGWO_')
        _is_stock_node = nid.startswith('FG_STOCK_') or t == 'FG_STOCK'
        _is_so_node    = nid.startswith('SO_')
        # With FG_STOCK: RAW | WIP... | FG_WO | FG_STOCK | SO
        # Without:       RAW | WIP... | FG_WO | SO
        _so_offset = 3 if has_fg_stock else 2
        if is_resource:
            # Columns are the BOM STAGE, NOT distance-from-focus (user 2026-09-28): a WIP sits by its
            # level-to-FG (level 1 = feeds an FG → rightmost WIP col), EVERY FG WO is in the one FG
            # column, and a WIP/phantom is never in the FG column.  A WIP with no path to an FG (orphan)
            # defaults to level 1 so it still lands just left of the FG column, never inside it.
            if _is_raw_node:                              n["_col"]=0; n["_depth"]=0
            elif _is_wip_node:                            _lvl=_wip_levels.get(nid,1); n["_col"]=max(1,max_wip_depth+1-_lvl); n["_depth"]=_lvl
            elif _is_fg_node or t=="FG_WO":              n["_col"]=max_wip_depth+1; n["_depth"]=0
            elif _is_stock_node:                          n["_col"]=max_wip_depth+2; n["_depth"]=0
            elif _is_so_node or t=="SO":                 n["_col"]=max_wip_depth+_so_offset; n["_depth"]=0
            else:                                         n["_col"]=0; n["_depth"]=0
        else:
            # FG-focus: depth is measured UPSTREAM from the FG (FG=0, raws=high), so a WIP
            # that is MORE upstream (higher depth) must sit FURTHER LEFT - supply is always
            # left of demand (user rule 2026-06-15).  Mirror the FG formula below: a WIP at
            # depth 1 (feeds FG directly) -> rightmost WIP col (max_wip_depth, just left of
            # FG); a WIP at max depth (nearest RAW) -> col 1.  The old `max(1,d)` was inverted
            # (deeper WIP -> higher col) which put a WIP L2 to the RIGHT of the WIP L1 it
            # feeds, drawing a right-to-left (backward/vertical) edge on multi-level chains.
            if _is_raw_node:                              n["_col"]=0; n["_depth"]=0
            elif _is_wip_node:                            n["_col"]=max(1, max_wip_depth + 1 - d); n["_depth"]=d
            elif _is_fg_node or t=="FG_WO":              _fgd=depth_map.get(nid,0); n["_col"]=(max_wip_depth+1 if _fgd<=0 else max(1,max_wip_depth+1-_fgd)); n["_depth"]=max(0,_fgd)
            elif _is_stock_node:                          n["_col"]=max_wip_depth+2; n["_depth"]=0
            elif _is_so_node or t=="SO":                 n["_col"]=max_wip_depth+_so_offset; n["_depth"]=0
            else:                                         n["_col"]=0; n["_depth"]=0

    col_buckets = {}
    for n in nodes:
        col_buckets.setdefault(n["_col"],[]).append(n)

    def sk(n):
        return (0 if n["id"]==focus else
                1 if n["id"] in sibling_fgs else
                2 if n["id"] in nodes_in_edges else 3,
                -(float(n.get("pressure",0) or 0)),
                str(n.get("due_dt") or "9999"))

    # Per-column cap: focus chain nodes never capped, others capped at 40 visible
    # Overflow nodes are still returned but flagged _overflow=True so canvas skips drawing
    # The viewer shows "+N more" badge and a competition summary panel for large sets
    MAX_VISIBLE_PER_COL = 40
    n_overflow = 0
    overflow_meta = {}   # col -> {count, top_items}

    for col, ns in col_buckets.items():
        ns.sort(key=sk)
        # Focus chain nodes (directly connected to focus) never overflow
        focus_adjacent = set()
        for e in edges:
            if e["source"] == focus: focus_adjacent.add(e["target"])
            if e["target"] == focus: focus_adjacent.add(e["source"])

        visible_count = 0
        for i, n in enumerate(ns):
            n["_sibling"]  = n["id"] in sibling_fgs and n["id"] != focus
            n["_is_focus"] = n["id"] == focus
            is_critical = (n["id"] == focus or
                           n["id"] in focus_adjacent or
                           n["id"] in sibling_fgs or
                           float(n.get("pressure",0) or 0) > 0.5)
            if is_critical or visible_count < MAX_VISIBLE_PER_COL:
                n["_overflow"] = False
                n["_row"] = 0.0   # will be set below
                visible_count += 1
            else:
                n["_overflow"] = True
                n_overflow += 1

        # Assign rows only to visible nodes
        visible = [n for n in ns if not n["_overflow"]]
        for i, n in enumerate(visible):
            n["_row"] = round((i + 0.5) / max(len(visible), 1), 4)

        hidden = [n for n in ns if n["_overflow"]]
        if hidden:
            overflow_meta[col] = {
                "count": len(hidden),
                "top": [{"id": n["id"],
                          "desc": n.get("desc",""),
                          "pressure": round(float(n.get("pressure",0) or 0),3)}
                        for n in hidden[:5]]
            }

    # Re-align visible nodes to their CONSUMERS' rows (median heuristic, demand->supply) so edges
    # run FLAT not steep/near-vertical - especially multi-level phantom sub-WIP chains
    # (user 2026-06-15: "phantom subwips are almost always drawn as vertical edges").  Additive:
    # runs AFTER the overflow/visibility decision above, only reorders the rows of visible nodes.
    # Anchor = rightmost (demand) column, kept in its sk-derived order via the row just assigned;
    # each upstream column is ordered by the average row of the consumers it feeds.
    _vis_by_col = {}
    for n in nodes:
        if not n.get("_overflow"):
            _vis_by_col.setdefault(n["_col"], []).append(n)
    _cons_c = {}
    for e in edges:
        _cons_c.setdefault(e["source"], []).append(e["target"])
    _row_c = {}
    _mx_col = max(_vis_by_col.keys()) if _vis_by_col else 0
    def _cons_med(n):
        _rs = [_row_c[c] for c in _cons_c.get(n["id"], []) if c in _row_c]
        return (sum(_rs) / len(_rs)) if _rs else 0.5
    for col in sorted(_vis_by_col.keys(), reverse=True):
        vis = _vis_by_col[col]
        if col == _mx_col:
            vis.sort(key=lambda n: n.get("_row", 0.5))
        else:
            vis.sort(key=lambda n: (_cons_med(n), n.get("_row", 0.5)))
        for i, n in enumerate(vis):
            n["_row"] = round((i + 0.5) / max(len(vis), 1), 4)
            _row_c[n["id"]] = n["_row"]

    ni_all = {n["id"]: n for n in nodes}

    # Competition summary for universal RAW ingredients (100+ downstream FG WOs)
    # Instead of rendering 200 FG WO nodes, return a ranked summary the panel can display
    competition_summary = None
    if is_resource and seed_type in ("RAW","GHOST_RAW"):
        fg_nodes = [n for n in nodes if n.get("type") == "FG_WO"]
        if len(fg_nodes) > 20:
            # Rank by pressure desc, include shortage info
            fg_sorted = sorted(fg_nodes,
                key=lambda n: -(float(n.get("pressure",0) or 0)))
            total_demand_lbs = sum(
                float(e.get("need_lbs",0) or 0)
                for e in edges
                if ni_all.get(e["source"],{}).get("id") == focus
                   or e["source"] == focus)
            focus_n = ni.get(focus, {})
            _fitem = str(focus_n.get("item","") or "").strip()
            total_avail = (float(focus_n.get("oh") or focus_n.get("wip_oh") or focus_n.get("qty_planned") or 0)
                           + float(focus_n.get("po_qty",0) or 0))
            # Include sibling PRODUCTION of the same item (user 2026-10-05): a WIP like DOUGH_SEM has only
            # 8,550 ON HAND but a production WO MAKES ~75,000 more, so "available" must be OH + production
            # (qty_feasible = what the WO can actually make), not the on-hand alone — otherwise the summary
            # reads "available 8,550 / shortfall 133,178" when the true shortfall is ~58,000.
            for _sn in nodes:
                if (_sn.get("id") != focus and _sn.get("type") == "WIP_WO"
                        and str(_sn.get("item","") or "").strip() == _fitem):
                    total_avail += float(_sn.get("qty_feasible", _sn.get("qty_planned", 0)) or 0)
            competition_summary = {
                "total_fg_wos": len(fg_nodes),
                "total_demand_lbs": round(total_demand_lbs, 0),
                "total_avail_lbs":  round(total_avail, 0),
                "shortfall_lbs":    round(max(0, total_demand_lbs - total_avail), 0),
                "top_consumers": [{
                    "id":       n["id"],
                    "fg":       n.get("fg",""),
                    "desc":     n.get("desc",""),
                    "wo":       n.get("wo_num",""),
                    "due_dt":   n.get("due_dt",""),
                    "pressure": round(float(n.get("pressure",0) or 0), 3),
                    "shortage": round(float(n.get("so_shortage", n.get("shortage",0)) or 0), 0),
                    "feas_pct": round(float(n.get("feas_pct",0) or 0), 1),
                } for n in fg_sorted[:30]]  # top 30 by pressure
            }

    # CONSISTENCY INVARIANT (user 2026-07-06): "a WO that is infeasible cannot supply the next node."
    # The rules the planner stated: a NODE's colour is a direct function of its own feasibility (0% red,
    # partial yellow, 100% green); an EDGE is green when the qty supplied meets 100% of the receiver's
    # need.  The ONE hard consistency rule that follows: a producer that makes NOTHING (0% feasible) must
    # deliver nothing - so a red/0% node can NEVER feed a green "it supplied me" edge.  A PARTIAL (yellow)
    # producer is NOT capped: an 80%-feasible WO that still makes far more than a small downstream need can
    # legitimately 100%-fill it, so we leave the engine's computed delivery for feas > 0 (capping it at
    # feas x need was wrong - it under-reported real fills).  Applied to every PRODUCER source (WO / phantom
    # / ghost / fired); RAW & on-hand supply pools are never zeroed (finite stock, partial draw is fine).
    # Look the source up in the SERVED nodes first (they carry the fire-splice promotion); fall back to the
    # base index - ni_all alone would read a fired ghost as still 0%.  (edges here are per-request copies.)
    _srv_idx = {n["id"]: n for n in nodes}
    for e in edges:
        src_n = _srv_idx.get(e["source"]) or ni_all.get(e["source"], {})
        st    = str(src_n.get("type", ""))
        _is_pool = (st in ("RAW", "GHOST_RAW") or src_n.get("is_wip_oh")
                    or str(src_n.get("wo_num", "")).strip() == "OH")
        _is_producer = (st in ("FG_WO", "WIP_WO", "GHOST_WIP") or src_n.get("is_phantom")) and not _is_pool
        w = float(e.get("weight", 0) or 0)
        if _is_producer and e.get("type") != "UORG_DEMAND":
            _sf = src_n.get("_individual_feas_pct")
            if _sf is None:
                _sf = src_n.get("feas_pct")
            if _sf is None:
                _sf = 0.0 if st == "GHOST_WIP" else 100.0   # a real WO always carries feas; a bare ghost = 0
            if float(_sf or 0) <= 1e-6:          # 0% producer makes nothing -> ALL its output edges go red
                for _gk in ("nf_got_lbs", "_got_lbs"):
                    if e.get(_gk) is not None:
                        e[_gk] = 0.0
                w = 0.0
                e["weight"] = 0.0
        e["_display_w"] = round(w, 4)

    # R3 + BINDING PLANK (user 2026-07-06): a WO can NEVER read greener than its worst input - it needs
    # what feeds it (Liebig).  Everything derives from the ONE quantity the planner named: supplied / needed
    # per component.  For each producing WO we sum delivered vs need PER COMPONENT, take the worst ratio as
    # the feasibility CAP (the shortest plank), and mark that component's edge(s) as the BINDING edge so a
    # planner can see WHICH input is blocking production even when several inputs are red.  We only ever
    # LOWER a node to match its inputs (never raise it - the engine may know an off-graph constraint), and
    # we iterate a few times so a 0% cap propagates up a multi-level chain (its output edges then go red via
    # the same rule as the invariant above).  RAW / on-hand pools are coloured by their own coverage (they
    # have no "planned" - their need is the sum of what the in-view WOs pull), handled in the viewer.
    def _feas_of(_nd):
        _sf = _nd.get("_individual_feas_pct")
        if _sf is None:
            _sf = _nd.get("feas_pct")
        return float(_sf) if _sf is not None else None
    _in_by_tgt = {}
    for _e in edges:
        if (_e.get("type") in ("SUPPLY_TO_WIP", "SUPPLY_TO_FG", "WIP_TO_FG", "WIP_TO_WIP")
                and _e.get("component") is not None):
            _in_by_tgt.setdefault(_e["target"], []).append(_e)
    _fa_set = set(str(x).strip() for x in (_whatif_force_avail or set()))  # forced = unlimited, never binds
    for _pass in range(6):
        _changed = False
        for _nd in nodes:
            if _nd.get("type") not in ("FG_WO", "WIP_WO") or _nd.get("is_wip_oh"):
                continue
            _ins = _in_by_tgt.get(_nd["id"])
            if not _ins:
                continue
            _by_comp = {}        # component -> [summed delivered, max need, max supply]
            for _e in _ins:
                _c   = str(_e.get("component"))
                _got = float(_e.get("nf_got_lbs") if _e.get("nf_got_lbs") is not None
                             else (_e.get("_got_lbs") or 0))
                _nl  = float(_e.get("need_lbs") or 0)
                _src = _srv_idx.get(_e.get("source")) or {}
                _sup = (1e18 if _c in _fa_set
                        else float(_src.get("qty_feasible", 0) or 0) if _src.get("type") == "WIP_WO"
                        else (float(_src.get("oh", 0) or 0)
                              + float(_src.get("po_qty", _src.get("po_ontime", 0)) or 0)))
                _rec = _by_comp.setdefault(_c, [0.0, 0.0, 0.0])
                _rec[0] += _got; _rec[1] = max(_rec[1], _nl); _rec[2] = max(_rec[2], _sup)
            # FLOOR a WIP component's delivered qty at what field_a ACTUALLY drew (comp_diag nf_got).
            # A WIP that produced and fed this WO can have a STALE / wrong-sourced 0 edge - e.g. the only
            # WIP->FG edge is tagged to an EMPTY EARLY WO lot while field_a drew from the feasible LATE WO
            # (user 2026-07-22: FG STOCK recorded WO 2823681 making 50/50, but the node read 0% because
            # its WIP edge was 0).  Without this, that 0 edge falsely caps a WO that was truly built.
            # WIPs stock in LB so comp_diag's native qty == lbs here (unit-safe); raws are left untouched.
            _cd_by_comp = {str(_cd.get('comp', '')).strip(): _cd
                           for _cd in (_nd.get('comp_diag') or [])}
            for _c, _rec in _by_comp.items():
                _cdc = _cd_by_comp.get(_c)
                if _cdc and _cdc.get('is_wip'):
                    _fl = float(_cdc.get('nf_got_lbs', 0) or 0)
                    if _fl > _rec[0] + 1e-6:
                        # The WIP DID deliver (field_a drew _fl) but its edge reads short/0.  LIFT the
                        # edge(s) to the real delivery so the graph AND the "N left" label show the truth
                        # (not "0 supply"), and MARK them so the "0%-source delivers nothing" propagate
                        # below leaves them alone - the delivery is real; the 0 was a mis-sourced / un-
                        # synced edge (user 2026-07-22: a baked what-if / real draw must read as ACTUAL
                        # state everywhere - node, edge, and label alike).
                        # Only ever lift a WIP_WO PRODUCER edge - never an on-hand / RAW pool edge
                        # (user 2026-10-05: "dough on hand is not the same as WIP WO ... one is not the
                        # other").  The stale-0 case this pass fixes is a PRODUCER whose edge reads 0; the
                        # on-hand edge already carries its true (small) draw.  When the producer WO is
                        # filtered OUT of a pool-focus view, _c_es is empty and we lift NOTHING, so an
                        # 8,550 on-hand node can never be inflated to the WO's full delivery (the old
                        # false Kirchhoff break where the OH node "delivered" 71,315).
                        _c_es = [_e2 for _e2 in _ins
                                 if str(_e2.get('component')) == _c
                                 and (_srv_idx.get(_e2.get('source')) or {}).get('type') == 'WIP_WO']
                        if _c_es:
                            _te = max(_c_es, key=lambda e: float(e.get('need_lbs', 0) or 0))
                            _te['nf_got_lbs'] = float(_te.get('nf_got_lbs', 0) or 0) + (_fl - _rec[0])
                            if _te.get('_got_lbs') is not None:
                                _te['_got_lbs'] = _te['nf_got_lbs']
                            _te['_wip_delivered'] = True
                        # Node-feasibility bookkeeping still uses the REAL delivery even when the producer
                        # edge is not shown in this view (so SHEET stays 71.9%, not the OH-only ratio).
                        _rec[0] = _fl
            _min_ratio = 1.0; _bind_c = None
            for _c, (_g, _nl, _sup) in _by_comp.items():
                # A FORCE-AVAILABLE component is presumed unlimited - it can NEVER be the binding
                # constraint (user 2026-07-08: "the blue always-available item can't be binding").
                if _nl <= 0 or _c in _fa_set:
                    continue
                _r = max(0.0, min(1.0, _g / _nl))
                if _r < _min_ratio:
                    _min_ratio = _r; _bind_c = _c
            if _bind_c is None:
                continue
            _cap = _min_ratio * 100.0
            _cur = _feas_of(_nd)
            _newf = _cap if _cur is None else min(_cur, _cap)
            if _cur is None or _newf < _cur - 1e-6:
                _nd["_individual_feas_pct"] = round(_newf, 1)
                _nd["feas_pct"] = round(_newf, 1)
                _nd["qty_feasible"] = round((_newf / 100.0) * float(_nd.get("qty_planned", 0) or 0), 2)
                _changed = True
            # Mark the binding plank ONLY for a REAL shortage.  For a FIRED ghost the input draws are
            # scaled by the WO's own (engine) feas, so when it is batch/timing-capped EVERY edge reads
            # 0 and would falsely nominate a fully-stocked or forced input; require supply < need there.
            _mark = None
            if _min_ratio < 0.999:
                _short = (_by_comp[_bind_c][2] + 1e-6) < _by_comp[_bind_c][1]
                if _short or not _nd.get("is_fired_ghost"):
                    _nd["binding_comp"] = _bind_c
                    _mark = _bind_c
            for _e in _ins:                     # flag the shortest-plank edge(s)
                _e["_binding"] = (_mark is not None and str(_e.get("component")) == _mark)
        # propagate: a node just lowered to 0% must deliver nothing downstream
        for _e in edges:
            if _e.get('_wip_delivered'):
                continue   # a REAL field_a WIP delivery (lifted above) - its lot is feasible; never re-zero
            _src = _srv_idx.get(_e["source"]) or {}
            if (_src.get("type") in ("FG_WO", "WIP_WO", "GHOST_WIP") and not _src.get("is_wip_oh")
                    and _e.get("type") != "UORG_DEMAND" and (_feas_of(_src) or 0) <= 1e-6):
                for _gk in ("nf_got_lbs", "_got_lbs"):
                    if _e.get(_gk) is not None and float(_e.get(_gk) or 0) != 0:
                        _e[_gk] = 0.0; _changed = True
        if not _changed:
            break

    # -- FORCE-AVAILABLE / SUPPLY WHAT-IF OVERLAY (user 2026-07-18) --------------------------
    # The edge-Liebig pass above re-derives each WO's feasibility from BASELINE edges and only
    # ever LOWERS it, so a SUPPLY what-if (force-available / fire-ghost) that RAISES a WO off 0%
    # cannot show through: a forced component stops binding, but its sibling components' baseline
    # edges still read 0, so the WO stays 0% and the panel keeps calling the forced item "lacking".
    # The OP `--scenario` recompute IS the authoritative re-solve (it re-ran field_a with the forced
    # supply); apply its wo_deltas as the served feasibility for the affected WOs, lift their input
    # edges to the Liebig-proportional draw (delivered = need x- feas, so the supply panel + edge
    # colours match the node), and mark forced components covered.  UORG-only dials already flow
    # through the edges above, so restrict this to supply what-ifs.
    # WOs whose feasibility the force/create re-solve set AUTHORITATIVELY (the OP re-ran the whole plan).
    # The FINAL LIEBIG CAP below must not re-derive over these - for a producer WIP with no comp_diag it
    # would re-cap by DOWNSTREAM output coverage and clobber the re-solve (user 2026-09-22: forced a WIP's
    # own input SEMOLINA, the engine unblocked it 86%->100%, but the served node dropped to 37.6% because
    # the output-coverage cap read the still-low WIP_TO_FG deliveries - "can it produce" != "is it all
    # consumed").  Populated in the overlay below; consulted in the cap.
    _force_resolved_ids = set()
    if _whatif_delta and (_whatif_force_avail or _whatif_create_wo):
        _wd_by_wo = {str(_wd.get('wo', '')).replace('.0', '').strip(): _wd
                     for _wd in (_whatif_delta.get('wo_deltas') or [])}
        for _nd in nodes:
            if _nd.get('type') not in ('FG_WO', 'WIP_WO') or _nd.get('is_wip_oh'):
                continue
            _wo = str(_nd.get('wo_num', '')).replace('.0', '').strip()
            _wd = _wd_by_wo.get(_wo)
            if _wd is not None:
                _force_resolved_ids.add(_nd['id'])
                _after = float(_wd.get('after', 0) or 0)
                _uorg  = float(_wd.get('uorg', 0) or _nd.get('qty_planned', 0) or 0)
                _newf  = (max(0.0, min(100.0, round(100.0 * _after / _uorg, 1)))
                          if _uorg > 0 else (_feas_of(_nd) or 0.0))
                _nd['feas_pct']             = _newf
                _nd['_individual_feas_pct'] = _newf
                _nd['qty_feasible']         = round(_after, 2)
                # Keep status in lock-step with the recomputed feasibility (user 2026-09-20: a forced
                # WO re-solved to 100% still showed RED/YELLOW because status stayed at the baseline -
                # every status-keyed view - FG list, badges, triage - then contradicts the node colour).
                _nd['status'] = 'GREEN' if _newf >= 99.9 else ('YELLOW' if _newf > 0 else 'RED')
                if _newf >= 99.9:
                    _nd['binding_comp'] = None
            else:
                # WO NOT in this incremental delta (its output didn't change vs the PREVIOUS forced set).
                # Do NOT fall back to the UN-forced base feasibility: forcing only ever helps, and when a
                # WO already produced its full plan via earlier forces, its 200->200 shows no delta - so
                # resetting it to base snapped an already-green WO back to 0%/RED as soon as the LAST
                # component was forced (user 2026-09-21: forced every component incl. an abundant box, the
                # WO went green then red; likewise a WIP-WO stuck at its base % after all its inputs were
                # forced).  If EVERY need>0 component of this WO is forced-available, it is fully feasible
                # by definition (all inputs presumed unlimited) - hold it green.  Otherwise keep base.
                _cds0 = [_cd for _cd in (_nd.get('comp_diag') or [])
                         if float(_cd.get('need_lbs', 0) or 0) > 0]
                _all_forced = bool(_cds0) and all(
                    (str(_cd.get('comp', '')).strip() in _fa_set) or _cd.get('is_forced_available')
                    for _cd in _cds0)
                if _all_forced:
                    _force_resolved_ids.add(_nd['id'])
                    _newf = 100.0
                    _nd['feas_pct']             = _newf
                    _nd['_individual_feas_pct'] = _newf
                    _nd['qty_feasible']         = round(float(_nd.get('qty_planned', 0) or 0), 2)
                    _nd['_individual_feas_qty'] = _nd['qty_feasible']
                    _nd['status']               = 'GREEN'
                    _nd['binding_comp']         = None
                else:
                    _newf = _feas_of(_nd) or 0.0
            _f = max(0.0, min(1.0, _newf / 100.0))
            # Forced components are unlimited -> not the blocker; show their real (Liebig-
            # proportional) draw.  Copy the comp_diag entries first: the served node is a shallow
            # dict(n) copy that still SHARES the baseline comp_diag list.
            # A FORCED item is presumed unlimited on EVERY WO that uses it - not just the ones whose
            # feasibility changed - so clear its "not available" verdict in BOTH diagnostic structures
            # and drop it as any WO's binding/limiting/hopeless plank.  comp_diag feeds the tooltip's
            # used/available/needed line (whose SHORT test reads avail_plant, so lift that too);
            # comp_shortage feeds the viewer's _blocker pick and the panel notes (user 2026-07-21:
            # forcing Shrink wrap cleared it on the FG I set it from, but siblings still called it "not
            # available" in the tooltip + panel).
            _cds = _nd.get('comp_diag')
            if _cds:
                _new_cds = []
                for _cd in _cds:
                    if str(_cd.get('comp', '')).strip() in _fa_set:
                        _cd = dict(_cd)
                        _need_c = float(_cd.get('need_lbs', 0) or 0)
                        _cd['nf_got_lbs']  = round(_need_c * _f, 1)
                        _cd['cover_pct']   = round(100.0 * _f, 1)
                        _cd['category']    = 'OK' if _f >= 0.999 else 'AVAILABLE_UNUSED'
                        # presumed unlimited -> its reachable supply can never read < need
                        _cd['avail_plant'] = max(float(_cd.get('avail_plant', 0) or 0), _need_c)
                        _cd['avail_chain'] = max(float(_cd.get('avail_chain', 0) or 0), _need_c)
                        _cd['oh_eligible'] = max(float(_cd.get('oh_eligible', 0) or 0), _need_c)
                        _cd['is_forced_available'] = True
                        _cd['why'] = (f"{_cd.get('comp', '')}: planner set ALWAYS-AVAILABLE "
                                      f"(unlimited supply) - not a binding constraint for this WO.")
                    elif _wd is not None:
                        # This WO's feasibility was RECOMPUTED by the force what-if, and the edge-lift
                        # below rewrites its edges to need x _f - so lift its NON-forced comps' received
                        # to MATCH.  Otherwise the tooltip (comp_diag) keeps a STALE 0 while the edge
                        # shows the supply, AND the FINAL LIEBIG CAP re-reads that stale 0 and undoes the
                        # force (user 2026-07-23: forced a 0-node available -> edge showed the given qty,
                        # tooltip still said received 0, and the FG stayed 0%).  Copy first (shared base).
                        _need_c = float(_cd.get('need_lbs', 0) or 0)
                        if _need_c > 0:
                            _cd = dict(_cd)
                            _cd['nf_got_lbs'] = round(_need_c * _f, 2)
                            if _cd.get('cover_pct') is not None:
                                _cd['cover_pct'] = round(100.0 * _f, 1)
                    _new_cds.append(_cd)
                _nd['comp_diag'] = _new_cds
            _css = _nd.get('comp_shortage')
            if _css:
                _new_css = []
                for _c2 in _css:
                    if str(_c2.get('comp', '')).strip() in _fa_set:
                        _c2 = dict(_c2)
                        _need2 = float(_c2.get('need_lbs', 0) or 0)
                        _c2['got_lbs']         = round(_need2 * _f, 1)
                        _c2['pool_lbs']        = round(_need2 * _f, 1)
                        _c2['cover_pct']       = round(100.0 * _f, 1)
                        _c2['status']          = 'AVAILABLE'
                        _c2['fill_reason']     = None
                        _c2['is_supply_bound'] = False
                    _new_css.append(_c2)
                _nd['comp_shortage'] = _new_css
            for _bk in ('binding_comp', 'limiting_comp', 'hopeless_comp'):
                if str(_nd.get(_bk, '') or '').strip() in _fa_set:
                    _nd[_bk] = None
            # Lift THIS WO's input edges to the recomputed feasibility so the supply panel + edge
            # colours agree with the node (no green-node-on-0-edge).
            if _wd is not None:
                for _e in _in_by_tgt.get(_nd['id'], []):
                    _need_e = float(_e.get('need_lbs') or 0)
                    if _need_e > 0:
                        _drawn = round(_need_e * _f, 2)
                        _e['nf_got_lbs'] = _drawn
                        if _e.get('_got_lbs') is not None:
                            _e['_got_lbs'] = _drawn

    # ══ FINAL LIEBIG CAP — the served graph MUST obey the base principle (user 2026-07-21, emphatic):
    # "if a WO is missing ANY item in its BOM it can NOT produce anything."  A WO can NEVER read more
    # feasible than its worst NON-FORCED ingredient can DELIVER to it.  For each served FG_WO/WIP_WO,
    # cap feas at 100 x min over its comp_diag components of (reachable-deliverable / needed-for-full-
    # UORG) — the SAME "available" the tooltip shows: avail_plant for a stocked comp (OH+PO at plants
    # this WO can source); for a WIP, its TIMELY output (drawn + still-drawable), which is 0 when the
    # WIP completes after this WO's due date.  Forced comps are presumed unlimited (skipped).  This ONLY
    # lowers, so a real force-unblock (every other comp available) is untouched — it purely kills the
    # "green node fed by a red 0-edge" contradiction and makes the header match its ingredient panel.
    _out_by_src = {}
    for _e in edges:
        _out_by_src.setdefault(_e.get('source'), []).append(_e)
    for _nd in nodes:
        # BAKE PARITY (user 2026-07-26: "bake means ALL views/focuses, not 100% here and 50% there").
        # A node the planner BAKED already carries its post-what-if feasibility (the commit's forward
        # re-solve, capped at the cut's new planned).  This serve-time cap re-derives feas from the node's
        # comp_diag, which the overlay does NOT re-stamp - so on the focus/chain view it re-read the STALE
        # un-baked components and UNDID the bake (baked WO read 100% on the FG view, 50% here).  The MAIN
        # FG view + triage have no such cap, so they kept the baked number -> the same node disagreed
        # across focuses.  When committed, the bake IS the source of truth: never re-cap a baked node.
        if _graph_committed and _nd.get('id') in _committed_vals:
            continue
        if _nd.get('type') not in ('FG_WO', 'WIP_WO') or _nd.get('is_wip_oh'):
            continue
        # FORCE/CREATE RE-SOLVE PARITY (user 2026-09-22): a WO whose feasibility the force what-if set from
        # the OP's own re-solve is authoritative - never re-derive it here.  Critical for a producer WIP
        # (no comp_diag): the output-coverage cap below reads its downstream WIP_TO_FG deliveries, which the
        # force didn't lift, and would drag a genuinely-unblocked WIP (100%) back down to what's consumed.
        if _nd.get('id') in _force_resolved_ids:
            continue
        _cds = _nd.get('comp_diag') or []
        if not _cds:
            # A phantom/producer WIP carries NO comp_diag, so the comp_diag received/needed cap can't reach
            # it.  Cap by INPUT coverage always: min over its input edges of (given / needed) - "feasibility
            # = what's actually GIVEN to the WO", so a WIP fed a 0 edge reads 0, never green.  Lot edges
            # repeat the SAME total need, so sum the given but take MAX need per component.
            #   OUTPUT coverage (delivered / needed downstream) caps ONLY a PHANTOM: a phantom sub-assembly
            #   exists solely to feed its parent FG, so it can't be more feasible than it hands on.  A NORMAL
            #   WIP produces TO STOCK and MAY OVER-PRODUCE demand (the excess becomes on-hand raw for later),
            #   so its feasibility is "can it make its plan" (input-limited) - never what's consumed
            #   downstream (user 2026-09-22: don't cap a real producer WIP, e.g. DOUGH_SEM, by downstream
            #   pull; that read 37.6% when it can actually make 85.5% of its plan).
            _is_phantom = bool(_nd.get('is_phantom') or _nd.get('is_phantom_wip'))
            _cov_parts = []
            _in_by_comp = {}
            for _ie in _in_by_tgt.get(_nd['id'], []):
                _cc = str(_ie.get('component', '')).strip()
                if not _cc:
                    continue
                _rec = _in_by_comp.setdefault(_cc, [0.0, 0.0])
                _rec[0] += float(_ie.get('nf_got_lbs', 0) or 0)
                _rec[1] = max(_rec[1], float(_ie.get('need_lbs', 0) or 0))
            _in_ratios = [min(1.0, _g / _nn) for _g, _nn in _in_by_comp.values() if _nn > 0]
            if _in_ratios:
                _cov_parts.append(min(_in_ratios))
            if _is_phantom:
                _oes2 = [_e for _e in _out_by_src.get(_nd['id'], [])
                         if _e.get('type') != 'UORG_DEMAND' and float(_e.get('need_lbs', 0) or 0) > 0]
                _sn2 = sum(float(_e.get('need_lbs', 0) or 0) for _e in _oes2)
                if _sn2 > 0:
                    _cov_parts.append(max(0.0, min(1.0,
                        sum(float(_e.get('nf_got_lbs', 0) or 0) for _e in _oes2) / _sn2)))
            if _cov_parts:
                _cov2 = min(_cov_parts)
                _cap2 = round(_cov2 * 100.0, 1)
                _cur2 = _feas_of(_nd)
                if _cur2 is None or _cap2 < _cur2 - 1e-6:
                    _nd['feas_pct']             = _cap2
                    _nd['_individual_feas_pct'] = _cap2
                    _nd['qty_feasible']         = round(_cov2 * float(_nd.get('qty_planned', 0) or 0), 2)
                    _nd['_individual_feas_qty'] = _nd['qty_feasible']
            continue
        _cap_ratio = 1.0; _cap_comp = None
        for _cd in _cds:
            _c = str(_cd.get('comp', '')).strip()
            if not _c or _cd.get('is_forced_available') or _c in _fa_set:
                continue                                      # forced = presumed unlimited, never caps
            _need_c = float(_cd.get('need_lbs', 0) or 0)
            if _need_c <= 0:
                continue
            # RECEIVED / needed — ONE rule, no exceptions (user 2026-07-23, emphatic: "Use Received /
            # needed and the lowest component caps the whole work order").  The deliverable is what the
            # WO ACTUALLY RECEIVED (nf_got), NOT what is merely reachable: a component that is reachable
            # at 100% but only received 30% caps the WO at 30% — reachable-but-undrawn stock must never
            # inflate a WO's feasibility, or the node reads 100% while the ingredient sits at 30%.  This
            # matches the tooltip's per-comp `received/needed` exactly, so node = panel = tooltip.
            # SUPERSEDES the 2026-07-22 max(avail_plant, nf_got): that guarded against a stale
            # avail_plant=0 pulling a PRODUCING WO below its output, but nf_got IS the production floor
            # (to make P% the WO consumed P% of every input → nf_got ≥ P%·need), so pure received keeps
            # a true producer at its % (FG50: nf_got=45=100%) AND caps an over-reported one at what it got.
            _deliv = float(_cd.get('nf_got_lbs', 0) or 0)
            _r = max(0.0, min(1.0, _deliv / _need_c))
            if _r < _cap_ratio:
                _cap_ratio = _r; _cap_comp = _c
        if _cap_comp is None:
            continue
        _capf = round(_cap_ratio * 100.0, 1)
        _cur  = _feas_of(_nd)
        if _cur is not None and _capf >= _cur - 1e-6:
            continue                                          # already at/below the cap
        _nd['feas_pct']             = _capf
        _nd['_individual_feas_pct'] = _capf
        _nd['qty_feasible']         = round(_cap_ratio * float(_nd.get('qty_planned', 0) or 0), 2)
        # The PANEL headline reads `_individual_feas_qty / qty_planned` (graph_viewer.html ~2212) while
        # the NODE label reads feas_pct/qty_feasible — set ALL of them from the SAME cap so the node,
        # the panel and the tooltip's `received/needed` show ONE number (user 2026-07-23: node 100% /
        # panel 98% / tooltip 30% for one WO was indefensible).
        _nd['_individual_feas_qty'] = _nd['qty_feasible']
        _nd['binding_comp']         = _cap_comp
        if _cap_ratio <= 1e-6:
            # a WO capped to 0 delivers nothing downstream — zero its OUTPUT supply edges so no green
            # FG_STOCK / SO reads as fed by a red 0% producer.
            for _oe in _out_by_src.get(_nd['id'], []):
                if _oe.get('type') != 'UORG_DEMAND':
                    for _gk in ('nf_got_lbs', '_got_lbs'):
                        if _oe.get(_gk) is not None:
                            _oe[_gk] = 0.0

    # CONNECTED-COMPONENT enforcement (user rule 2026-06-15: "nodes present that have no edge
    # to the node I focused in on" must not appear).  Keep ONLY nodes that still have an edge
    # PATH to the focus.  ALWAYS applied - it is a no-op for a normally-connected chain (the
    # walk built every node from the focus), and it removes anything stray pulled in by the
    # overage cascade, a redirect, or the 150-edge cap.  Cascade beneficiaries stay because
    # they ARE connected (through the shared supply node).
    _adj_c = {}
    for e in edges:
        _adj_c.setdefault(e["source"], set()).add(e["target"])
        _adj_c.setdefault(e["target"], set()).add(e["source"])
    _reach_c = {focus}; _stack_c = [focus]
    while _stack_c:
        _x = _stack_c.pop()
        for _y in _adj_c.get(_x, ()):
            if _y not in _reach_c:
                _reach_c.add(_y); _stack_c.append(_y)
    nodes = [n for n in nodes if n["id"] in _reach_c]
    edges = [e for e in edges if e["source"] in _reach_c and e["target"] in _reach_c]

    # ══ BAKE PARITY — re-assert the commit LAST (user 2026-07-26: "bake means ALL views/focuses, not
    # 100% here and 50% there").  Several passes in THIS focus endpoint re-derive a WO's feasibility from
    # BASELINE edges/comp_diag and only ever LOWER it — the edge-Liebig pass (~2731) and the final Liebig
    # cap (~2952).  They exist to keep the BASE plan honest, but they clawed a COMMITTED bake back down on
    # the focus view, while the MAIN FG view / triage (which have no such pass) kept the baked number — so
    # the SAME node read 100% on one focus and 50% on another.  The committed overlay IS the source of
    # truth for a baked graph, so stamp it back onto the served node/edge COPIES after every re-derivation,
    # exactly as the commit computed it.  Inert unless a bake is committed (does not touch the base plan).
    if _graph_committed and (_committed_vals or _committed_edge_vals):
        for _n in nodes:
            _bv = _committed_vals.get(_n.get('id'))
            if _bv:
                _n.update(_bv)
        for _e in edges:
            _be = _committed_edge_vals.get(_e.get('id'))
            if _be:
                _e.update(_be)

    # PLANNER NOTES (user 2026-07-05): attach any saved note to each served node so the detail panel
    # shows it and the canvas can badge a noted node - recalled by the node's STABLE key, so it sticks
    # even after a graph rebuild renumbered the node ids.
    if _planner_notes:
        for _n in nodes:
            _rec = _planner_notes.get(_note_key(_n))
            if _rec:
                _n["note"] = _rec.get("text", "")

    # PER-WO BINDING CHAIN: the engine now BAKES the correct graph-only topological chain onto each stuck
    # WO's `binding_sequence` at solve time (see [BIND SEQ] in Frobozz OP 1.py).  We SERVE THAT VERBATIM —
    # NO serve-time overwrite (user 2026-09-26: "stop chasing this in the viewer... fix the OP engine where
    # it started").  This kills the disconnect where the browser read a stale baked list while the server
    # recomputed a different one.  We recompute with `_wo_graph_chain` (the IDENTICAL logic) ONLY as a
    # fallback: a graph with no new-shape baked chain (older/anonymized JSON), or an ACTIVE what-if
    # (force-available / cut / UORG change) whose re-allocation the base bake can't reflect.
    if os.environ.get('FROBOZZ_WO_CHAIN', '1').strip().lower() not in ('0', 'false', 'no'):
        try:
            _fn = next((_n for _n in nodes if _n.get('id') == focus), None)
            if (_fn is not None and _fn.get('type') in ('FG_WO', 'WIP_WO')
                    and _fn.get('feas_pct') is not None and float(_fn.get('feas_pct')) < 99.9):
                _pc = _fn.get('binding_sequence')
                _baked_ok = (isinstance(_pc, list) and _pc
                             and any(isinstance(_s, dict) and ('via' in _s or 'reason' in _s or 'structural' in _s)
                                     for _s in _pc))
                _whatif_active = bool(_whatif_overrides or _whatif_force_avail or _whatif_create_wo)
                if (not _baked_ok) or _whatif_active:
                    _apply_whatif_shortage(_fn)    # overlay the POST-force re-solve's NEW comp_shortage first
                    _pc = _wo_graph_chain(_fn)      # INSTANT, graph-only, identical to the engine bake
                    if _pc:
                        _fn['binding_sequence'] = _pc
                # Propagate a via-phantom link's UPSTREAM raw onto the phantom node(s) that feed this WO, so
                # drawEdge paints the raw->phantom edge pink too (user 2026-09-22: the competed ingredient
                # feeding the phantom is the real cause and must read pink, not green+X).  Runs for BOTH the
                # baked-verbatim path and the recompute path — the phantom nodes' view-only edge label is a
                # serve-time enrichment, never baked.
                if isinstance(_pc, list) and _pc:
                    _fwo = str(_fn.get('wo_num') or '').replace('.0', '').strip()
                    _via_up = {}
                    for _lk in _pc:
                        if not isinstance(_lk, dict):
                            continue
                        for _vp in (_lk.get('via') or []):
                            _via_up.setdefault(str(_vp).strip(), []).append(_lk.get('comp'))
                    if _via_up:
                        for _n2 in nodes:
                            if (_n2.get('is_phantom') and str(_n2.get('item') or '').strip() in _via_up
                                    and str(_n2.get('parent_fg_wo') or '').replace('.0', '').strip() == _fwo):
                                _n2['binding_sequence'] = [{'comp': _rw, 'competed': True}
                                                           for _rw in _via_up[str(_n2.get('item')).strip()] if _rw]
                # OPTION (ii): append THIS focused WO's ACCURATE forward cascade (one re-solve, cached) so the
                # panel shows what binds NEXT once its current binders are fixed (user 2026-09-27, e.g. CHICKEN).
                _fwd = _wo_forward_cascade(_fn)
                if _fwd:
                    _have = {str(_s.get('comp') or '').strip() for _s in (_fn.get('binding_sequence') or [])}
                    _fn['binding_sequence'] = list(_fn.get('binding_sequence') or []) + \
                        [_s for _s in _fwd if str(_s.get('comp') or '').strip() not in _have]
        except Exception:
            pass

    # UNIVERSAL phantom guard (user 2026-10-04), LAST word: a phantom names ONLY its own ingredients -
    # never a parent-FG component (chicken/dough).  Every served phantom, base or what-if.
    for _pn in nodes:
        if _pn.get('is_phantom'):
            _sanitize_phantom(_pn)

    return jsonify({
        "focus":         focus,
        "nodes":         nodes,
        "edges":         edges,
        "depth":         max_wip_depth,
        "n_cols":        n_cols,
        "has_fg_stock":  has_fg_stock,
        "total":         len(all_candidate_nids) if too_many else len(nodes),
        "n_visible":     len(nodes) - n_overflow,
        "n_overflow":    n_overflow,
        "overflow_meta": overflow_meta,
        "n_siblings":    len(sibling_fgs),
        "is_resource":   is_resource,
        "is_overage":    is_overage,
        "focus_type":    seed_type,
        "competition_summary": competition_summary,
        "too_many":      too_many,
        "shown":         len(nodes),
        "count":         len(all_candidate_nids) if too_many else len(nodes),
    })

@app.route('/api/diag')
def diag():
    """Diagnostic: show what edges exist for a node and what the chain walk finds."""
    if not G:
        return jsonify({'error': 'not loaded'}), 500
    focus = request.args.get('focus','').strip()
    if not focus or focus not in G['_node_index']:
        # Return graph summary instead
        type_counts = {}
        edge_type_counts = {}
        for n in G['nodes']:
            t = n.get('type','?')
            type_counts[t] = type_counts.get(t,0) + 1
        for e in G['edges']:
            t = e.get('type','?')
            edge_type_counts[t] = edge_type_counts.get(t,0) + 1
        # Sample FG WO
        sample_fg = next((n for n in G['nodes'] if n.get('type')=='FG_WO'), None)
        return jsonify({
            'node_types': type_counts,
            'edge_types': edge_type_counts,
            'sample_fg_id': sample_fg['id'] if sample_fg else None,
            'sample_fg_fg': sample_fg.get('fg') if sample_fg else None,
        })

    ni = G['_node_index']
    n = ni[focus]
    # All edges touching this node
    edges_in  = [e for e in G['edges'] if e['target']==focus]
    edges_out = [e for e in G['edges'] if e['source']==focus]
    return jsonify({
        'node': {k:v for k,v in n.items() if k not in ('comp_diag','po_lines')},
        'edges_in_count':  len(edges_in),
        'edges_out_count': len(edges_out),
        'edges_in':  [{
            'id':e['id'],'source':e['source'],
            'type':e.get('type'),'label':e.get('label',''),
            'src_type': ni.get(e['source'],{}).get('type')
        } for e in edges_in[:20]],
        'edges_out': [{
            'id':e['id'],'target':e['target'],
            'type':e.get('type'),'label':e.get('label',''),
            'tgt_type': ni.get(e['target'],{}).get('type')
        } for e in edges_out[:20]],
    })


@app.route('/api/fg_list')
def fg_list():
    """Return all FG items in the graph for the full selector dropdown."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    seen = {}
    for n in G['nodes']:
        if n.get('type') == 'FG_WO' and n.get('fg'):
            fg = str(n['fg']).strip()
            if fg not in seen:
                seen[fg] = {
                    'fg':     fg,
                    'desc':   n.get('desc', ''),
                    'status': n.get('status', ''),
                    'pressure': float(n.get('pressure', 0) or 0),
                    'id':     n['id'],
                }
            else:
                # Keep worst status
                if n.get('status') == 'RED':
                    seen[fg]['status'] = 'RED'
                elif n.get('status') == 'YELLOW' and seen[fg]['status'] != 'RED':
                    seen[fg]['status'] = 'YELLOW'
                seen[fg]['pressure'] = max(seen[fg]['pressure'],
                                           float(n.get('pressure', 0) or 0))
    items = sorted(seen.values(), key=lambda x: -x['pressure'])
    return jsonify({'items': items, 'total': len(items)})


# ── LAPLACIAN "PAIN POINT" SCREEN (user 2026-11-06) ──────────────────────────────
# A read-only DETECTOR for the left-bar "Pain points" filter.  NOT a solver and NOT a
# recompute of any verdict (governing principle: the viewer/API MIRROR OP1's final
# state): it reads the BAKED edge diagnostics and ranks nodes by UNMET-NEED DIVERGENCE,
# the discrete-Laplacian divergence of the flow-deficit field.  A deficit is charged to
# a SOURCE only on a material edge where that source is the BINDING side (so an abundant
# input on an FG that's short for another reason scores 0 -- no phantom blame):
#     competed==True                -> out-competed  : deficit = need - got
#     lambda_allowed>0 & allow<need  -> supply-bound  : deficit = need - got
#     is_idle / allow>=need / else   -> capped elsewhere: deficit = 0
#     div(v) = unmet_out(v) - unmet_in(v)   >>0 = ROOT source ;  <=0 = pass-through SYMPTOM
# Validated (2026-11-06) at BOM depth 3 AND depth 8 against the known trouble (PARM,
# CREAM, FILLING, SAUCE_CHZ pools) and a planted 8-level-deep root (STARTERGRAIN).
# Two rankings: 'standout' (out-fraction, DEFAULT -- the depth test showed lbs BURIES a
# tiny-volume deep root, fraction surfaces it) and 'impact' (divergence lbs).
_PAIN_SCORED   = {'RAW', 'WIP_WO', 'FG_WO'}
_PAIN_MATERIAL = {'SUPPLY_TO_WIP', 'SUPPLY_TO_FG', 'WIP_TO_WIP', 'WIP_TO_FG'}

def _pain_num(v, d=0.0):
    return float(v) if isinstance(v, (int, float)) else d

def _pain_got(e):
    for k in ('nf_got_lbs', '_got_lbs', 'delivery_lbs'):
        if isinstance(e.get(k), (int, float)):
            return float(e[k])
    return 0.0

def _pain_source_deficit(e):
    """lbs this edge's SOURCE failed to deliver *as the binding side*; else 0."""
    need = _pain_num(e.get('need_lbs'))
    if need <= 0:
        return 0.0
    got   = _pain_got(e)
    allow = e.get('lambda_allowed_lbs')
    if e.get('competed') is True:
        return max(0.0, need - got)
    if e.get('is_idle') is True:
        return 0.0
    if isinstance(allow, (int, float)) and allow > 0:
        return max(0.0, need - got) if allow < need - 1e-6 else 0.0
    return 0.0

@app.route('/api/pain_points')
def pain_points():
    """Ranked 'pain point' nodes for the left-bar standout filter (read-only screen)."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    by    = (request.args.get('by', 'standout') or 'standout').strip().lower()
    limit = max(1, min(int(request.args.get('limit', 60) or 60), 500))
    floor = _pain_num(request.args.get('min_lbs', 1.0), 1.0)   # drop pure numeric noise
    ni    = G.get('_node_index') or {n['id']: n for n in G['nodes']}

    from collections import defaultdict
    unmet_out = defaultdict(float); unmet_in = defaultdict(float)
    need_out  = defaultdict(float)
    worst     = defaultdict(lambda: (None, 0.0))
    for e in G['edges']:
        if str(e.get('type')) not in _PAIN_MATERIAL:
            continue
        s, t = e.get('source'), e.get('target')
        if str((ni.get(s) or {}).get('type')) not in _PAIN_SCORED:    continue
        if str((ni.get(t) or {}).get('type')) not in _PAIN_SCORED:    continue
        d = _pain_source_deficit(e)
        unmet_out[s] += d; unmet_in[t] += d
        need_out[s]  += _pain_num(e.get('need_lbs'))
        if d > worst[s][1]:
            worst[s] = (t, d)

    rows = []
    for nid, n in ni.items():
        if str(n.get('type')) not in _PAIN_SCORED:
            continue
        uo, ui = unmet_out[nid], unmet_in[nid]
        if uo < floor:                 # only nodes that actually fail a consumer
            continue
        div  = uo - ui
        frac = uo / need_out[nid] if need_out[nid] > 1e-9 else 0.0
        w_id = worst[nid][0]
        rows.append({
            'id':    nid,
            'type':  n.get('type'),
            'fg':    n.get('fg', ''),
            'item':  n.get('item', ''),
            'label': n.get('label', '') or n.get('desc', '') or nid,
            'desc':  n.get('desc', ''),
            'status': n.get('status', ''),
            'feas':  (None if n.get('feas_pct') is None else round(float(n.get('feas_pct') or 0), 1)),
            'depth': int(n.get('bom_depth', 0) or 0),
            'div':   round(div, 1),
            'out_lbs': round(uo, 1),
            'in_lbs':  round(ui, 1),
            'frac':  round(frac, 4),
            'worst':      w_id,
            'worst_desc': (ni.get(w_id, {}) or {}).get('desc', '') if w_id else '',
            'worst_lbs':  round(worst[nid][1], 1),
        })

    if by == 'impact':
        rows.sort(key=lambda r: -r['div'])
    else:                              # 'standout' (default): fraction, div as tiebreak
        by = 'standout'
        rows.sort(key=lambda r: (-r['frac'], -r['div']))
    return jsonify({'items': rows[:limit], 'total': len(rows),
                    'by': by, 'max_bom_depth': MAX_BOM_DEPTH})


@app.route('/api/cut_donors')
def cut_donors():
    """READ-ONLY cut-suggestion graph for a short FG WO (user 2026-11-27).

    Given ?fg=<wo id>, answer "which other FGs could I cut to help THIS one, and
    where would the freed material go" WITHOUT a re-solve - it is a pure read of
    the competing-edge fields the solver already baked:

      1. my binders   = my incoming SUPPLY_TO_FG edges where a real contest left
                        recoverable headroom (competed, not idle, lambda_allowed > got).
      2. donors       = the OTHER WOs drawing that same component (nf_got>0),
                        aggregated per consuming WO, ranked by what a cut releases.
      3. does-it-reach-me = freed amount is first-order capped at my headroom; a
                        donor whose output also feeds me is flagged shared_with_me
                        (cutting it would hurt me). batch floor flagged via batch_req.

    This is a SUGGESTION layer; committing a cut (and combining cuts, where the
    first-order read under-reports) hands off to /api/whatif_op + commit."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    fg_id = (request.args.get('fg') or '').strip()
    if not fg_id:
        return jsonify({'error': 'missing ?fg=<wo id>'}), 400

    # overlay the committed what-if so donor amounts match the DISPLAYED plan
    ni = {}
    for _n in G['nodes']:
        _nid = _n.get('id')
        ni[_nid] = (dict(_n, **_committed_vals[_nid])
                    if (_graph_committed and _nid in _committed_vals) else _n)
    edges = [(dict(_e, **_committed_edge_vals[_e['id']])
              if (_graph_committed and _e.get('id') in _committed_edge_vals) else _e)
             for _e in G['edges']]

    me = ni.get(fg_id)
    if not me:
        return jsonify({'error': 'fg not found', 'fg': fg_id}), 404

    def _num(v):
        try:    return float(v)
        except Exception: return 0.0
    def _lab(n):
        return str((n or {}).get('fg') or (n or {}).get('item')
                   or (n or {}).get('label') or (n or {}).get('id') or '')

    # forward attribution: which FG_WOs does a consuming node ultimately feed?
    from collections import defaultdict as _dd
    _OUT = _dd(list)
    for _e in edges:
        if _e.get('type') in ('WIP_TO_FG', 'WIP_TO_WIP'):
            _OUT[_e.get('source')].append(_e.get('target'))
    _reach = {}
    def _fed(nid, seen=None):
        # all production nodes (FG *and* WIP WOs) this node's output reaches, incl. itself -
        # so a WIP SUBJECT is detectable as "downstream of" a donor, not only FG subjects.
        if nid in _reach: return _reach[nid]
        seen = seen or set()
        if nid in seen:  return set()
        seen = seen | {nid}
        out = {nid}
        for nxt in _OUT.get(nid, []):
            out |= _fed(nxt, seen)
        _reach[nid] = out
        return out

    # comp -> the WIP WO(s) that PRODUCE it (so a WIP-type binder can drill into its own maker)
    _makers = {}
    for _n in G['nodes']:
        if _n.get('type') == 'WIP_WO':
            _it = str(_n.get('item') or _n.get('fg') or '').strip()
            if _it:
                _makers.setdefault(_it, []).append(_n.get('id'))

    SUPPLY_CONSUMER = ('SUPPLY_TO_FG', 'SUPPLY_TO_WIP', 'WIP_TO_FG', 'WIP_TO_WIP')
    # inputs INTO the subject - works for an FG WO *or* a WIP WO (level-1 only, by design:
    # a deeper contest is reached by focusing the WIP that pulls it and asking again).
    IN_TYPES = ('SUPPLY_TO_FG', 'WIP_TO_FG', 'SUPPLY_TO_WIP', 'WIP_TO_WIP')

    # 1. binders = my contested inputs with recoverable headroom, AGGREGATED PER COMPONENT.
    #    A component can arrive on several split edges (fresh WIP + on-hand pool), each repeating
    #    the full need/lambda with got split - so got SUMS while need/lambda are the MAX (the total).
    _bagg = {}
    for e in edges:
        if e.get('target') != fg_id or e.get('type') not in IN_TYPES:
            continue
        c = str(e.get('component'))
        a = _bagg.setdefault(c, {'got': 0.0, 'need': 0.0, 'la': 0.0,
                                 'competed': False, 'all_idle': True, 'batch': 0.0})
        a['got']     += _num(e.get('nf_got_lbs'))
        a['need']     = max(a['need'], _num(e.get('need_lbs')))
        a['la']       = max(a['la'],   _num(e.get('lambda_allowed_lbs')))
        a['competed'] = a['competed'] or bool(e.get('competed'))
        a['all_idle'] = a['all_idle'] and bool(e.get('is_idle'))
        a['batch']    = max(a['batch'], _num(e.get('batch_req_lbs')))
    binders = []
    for c, a in _bagg.items():
        headroom = a['la'] - a['got']
        if a['competed'] and not a['all_idle'] and headroom > 1e-6:
            binders.append({'comp': c, 'got': round(a['got'], 1), 'need': round(a['need'], 1),
                            'lambda_allowed': round(a['la'], 1), 'headroom': round(headroom, 1),
                            'batch_req': a['batch']})
    binders.sort(key=lambda b: (b['got'] / b['need']) if b['need'] else 1.0)   # tightest first

    # 2+3. donors per binder
    _so_dem = _wo_so_demand_map()     # per-WO SO demand (cases) for the tier-cut slider marks
    out_binders = []
    for b in binders:
        comp = b['comp']
        agg = {}
        for e in edges:
            if (str(e.get('component')) == comp and e.get('type') in SUPPLY_CONSUMER
                    and _num(e.get('nf_got_lbs')) > 1e-6):
                tgt = e.get('target')
                if tgt == fg_id:
                    continue
                agg[tgt] = agg.get(tgt, 0.0) + _num(e.get('nf_got_lbs'))
        donors = []
        for tgt, holds in agg.items():
            fed = _fed(tgt)
            shared = fg_id in fed            # donor's output also reaches the subject → cutting it hurts
            served = sorted({_lab(ni[f]) for f in fed if f in ni
                             and 'FG' in str(ni[f].get('type', '')) and 'WO' in str(ni[f].get('type', ''))}) \
                     or [_lab(ni.get(tgt, {}))]
            tn = ni.get(tgt, {})
            donors.append({
                'consumer': tgt, 'consumer_label': _lab(tn),
                'donor_wo': str(tn.get('wo_num') or '').replace('.0', '').strip(),
                'donor_type': tn.get('type', ''),
                'served_fgs': served, 'holds_lbs': round(holds, 1),
                'shared_with_me': shared,
                'feas': (None if tn.get('feas_pct') is None else round(_num(tn.get('feas_pct')), 1)),
                'status': tn.get('status', ''),
                # TIER-CUT slider marks (user 2026-11-28) — the WO's quantity stack, all in cases:
                # order total, current fill (produced now), and the demand tiers SO / SS / forecast.
                'planned_uorg': round(_num(tn.get('qty_planned')), 1),
                'fill_cs':      round(_num(tn.get('qty_feasible')), 1),
                'so_cs':        round(_so_dem.get(tgt, 0.0), 1),
                'ss_cs':        round(_num(tn.get('safe_stock')), 1),
                'fcst_cs':      round(_num(tn.get('fcst_demand')), 1),
                'batch_uorg':   round(_num(tn.get('batch_multiple')), 1),
            })
        donors.sort(key=lambda d: (d['shared_with_me'], -d['holds_lbs']))
        reachable = min(b['headroom'], sum(d['holds_lbs'] for d in donors if not d['shared_with_me']))
        out_binders.append({
            'comp': comp, 'got': b['got'], 'need': b['need'],
            'lambda_allowed': b['lambda_allowed'], 'headroom': b['headroom'],
            'reachable_to_me': round(reachable, 1),
            'below_batch_floor': bool(b['batch_req'] > 0 and reachable < b['batch_req']),
            'batch_req': round(b['batch_req'], 1),
            'makers': [m for m in _makers.get(comp, []) if m != fg_id],   # WIP(s) to drill into for this input
            'donors': donors,
        })

    return jsonify({
        'fg': fg_id, 'fg_label': _lab(me), 'subject_type': me.get('type', ''),
        'wo_num': str(me.get('wo_num') or '').replace('.0', '').strip(),
        'feas': (None if me.get('feas_pct') is None else round(_num(me.get('feas_pct')), 1)),
        'status': me.get('status', ''),
        'binders': out_binders, 'count': len(out_binders),
    })


@app.route('/api/cut_destination')
def cut_destination():
    """READ-ONLY first-order 'where would the freed material go' (user 2026-11-27).

    Given ?fg=<short fg>&donor=<donor wo>&comp=<component>: freed = the donor's current
    draw of comp (what cutting it releases); allocate it greedily to the unmet shortfall
    (need - got) of the OTHER consumers of comp - the FG you're helping first, then the rest
    by largest shortfall; whatever is left stays idle / back in the pool.  FIRST-ORDER ONLY:
    the exact split is the Actions re-solve.  Pure read of baked edge fields - no re-solve."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    fg_id    = (request.args.get('fg') or '').strip()
    donor_id = (request.args.get('donor') or '').strip()
    comp     = (request.args.get('comp') or '').strip()
    if not (donor_id and comp):
        return jsonify({'error': 'need ?donor=<wo>&comp=<component>'}), 400

    ni = {}
    for _n in G['nodes']:
        _nid = _n.get('id')
        ni[_nid] = (dict(_n, **_committed_vals[_nid])
                    if (_graph_committed and _nid in _committed_vals) else _n)
    edges = [(dict(_e, **_committed_edge_vals[_e['id']])
              if (_graph_committed and _e.get('id') in _committed_edge_vals) else _e)
             for _e in G['edges']]

    def _num(v):
        try:    return float(v)
        except Exception: return 0.0
    def _lab(n):
        return str((n or {}).get('fg') or (n or {}).get('item')
                   or (n or {}).get('label') or (n or {}).get('id') or '')

    SUPPLY_CONSUMER = ('SUPPLY_TO_FG', 'SUPPLY_TO_WIP', 'WIP_TO_FG', 'WIP_TO_WIP')
    carry = [e for e in edges if str(e.get('component')) == comp
             and e.get('type') in SUPPLY_CONSUMER and _num(e.get('nf_got_lbs')) > 0]
    freed = sum(_num(e.get('nf_got_lbs')) for e in carry if e.get('target') == donor_id)

    agg = {}
    for e in carry:
        t = e.get('target')
        if t == donor_id:
            continue
        a = agg.setdefault(t, {'got': 0.0, 'need': 0.0, 'la': 0.0})
        a['got']  += _num(e.get('nf_got_lbs'))                    # got splits across source edges → sum
        a['need']  = max(a['need'], _num(e.get('need_lbs')))      # need/λ repeat the total per edge → max
        a['la']    = max(a['la'],   _num(e.get('lambda_allowed_lbs')))
    takers = []
    for t, a in agg.items():
        # absorb up to the λ-contest headroom (matches the cut-donor map's "recover ≤ X");
        # fall back to the physical shortfall when an edge carries no λ (e.g. some WIP draws).
        cap  = a['la'] if a['la'] > 1e-6 else a['need']
        room = cap - a['got']
        if room > 1e-6:
            tn = ni.get(t, {})
            takers.append({'id': t, 'label': _lab(tn), 'room': room,
                           'is_me': (t == fg_id),
                           'kind': ('WIP' if 'WIP' in str(tn.get('type', '')) else 'FG'),
                           'feas': (None if tn.get('feas_pct') is None else round(_num(tn.get('feas_pct')), 1))})
    takers.sort(key=lambda d: (not d['is_me'], -d['room']))   # the FG you're helping first, then biggest shortfall
    remaining = freed
    for d in takers:
        take = min(remaining, d['room']) if remaining > 0 else 0.0
        d['gets'] = round(take, 1)
        remaining -= take

    to_me  = round(sum(d['gets'] for d in takers if d['is_me']), 1)
    to_fg  = round(sum(d['gets'] for d in takers if d['kind'] == 'FG' and not d['is_me']), 1)
    to_wip = round(sum(d['gets'] for d in takers if d['kind'] == 'WIP'), 1)
    to_idle = round(max(0.0, remaining), 1)
    return jsonify({
        'fg': fg_id, 'donor': donor_id, 'donor_label': _lab(ni.get(donor_id, {})),
        'comp': comp, 'freed_lbs': round(freed, 1),
        'to_me': to_me, 'to_other_fg': to_fg, 'to_wip': to_wip, 'to_idle': to_idle,
        'takers': [d for d in takers if d['gets'] > 0][:12],
    })


def _wip_date_candidates():
    """WIP-date MOVE candidates (user 2026-11-20): a WIP WO that COMPLETES after a consumer's due date
    (timing_late edge, WIP source) — window-shift it EARLIER so it finishes by the tightest consumer's due.
    new start = start - (wip_due - tightest_consumer_due).  Returns
    [{wo_num,item,new_date,by_days,consumer_due,for_wos}].  Guarded; [] if dates are unparseable."""
    from datetime import datetime as _dtp, timedelta as _td
    ni = G.get('_node_index') or {n['id']: n for n in G['nodes']}
    def _pd(s):
        try:    return _dtp.strptime(str(s)[:10], '%Y-%m-%d')
        except Exception: return None
    agg = {}
    for e in G.get('edges', []):
        if not e.get('timing_late'):
            continue
        s = ni.get(e.get('source')) or {}
        if str(s.get('type')) != 'WIP_WO':
            continue
        t = ni.get(e.get('target')) or {}
        wn = str(s.get('wo_num', '') or '').replace('.0', '').strip()
        sd, dd, cd = _pd(s.get('start_dt')), _pd(s.get('due_dt')), _pd(t.get('due_dt'))
        if not (wn and sd and dd and cd) or dd <= cd:
            continue
        a = agg.setdefault(wn, {'item': s.get('item') or s.get('label') or '', 'start': sd, 'due': dd,
                                'cons_due': cd, 'for_wos': set()})
        if cd < a['cons_due']:
            a['cons_due'] = cd
        twn = str(t.get('wo_num', '') or '').replace('.0', '').strip()
        if twn:
            a['for_wos'].add(twn)
    # CAP the MOVE at ~4 weeks (user 2026-11-23): pulling a real WIP run in by more than a month isn't
    # realistic.  If the material is needed that much earlier, the honest lever is to FIRE a new WIP sized to
    # the early demand (which also DRAWS DOWN the late WIP's own qty on the re-solve), not to slide a 40-day-
    # late run.  So a candidate beyond the cap is ADVISORY ('fire a new WIP'), not a checkable move.
    try:    _cap = max(1, int(os.environ.get('FROBOZZ_WIP_MOVE_MAX_DAYS', '28') or 28))
    except Exception: _cap = 28
    out = []
    for wn, a in agg.items():
        shift = (a['due'] - a['cons_due']).days
        if shift <= 0:
            continue
        _over = shift > _cap
        out.append({'wo_num': wn, 'item': str(a['item']).strip(),
                    'new_date': (a['start'] - _td(days=shift)).strftime('%Y-%m-%d'),
                    'by_days': shift, 'consumer_due': a['cons_due'].strftime('%Y-%m-%d'),
                    'over_cap': _over, 'cap_days': _cap,
                    'for_wos': sorted(a['for_wos'])[:12]})
    out.sort(key=lambda r: -r['by_days'])
    return out


def _fire_candidates(skip_items=None):
    """DEMAND-DRIVEN 'fire a new WIP' candidates (user 2026-11-23, option C): a MAKE-item (produced by a
    WIP_WO) that is SHORT for a consuming WO *and* whose OWN inputs are ON HAND (leftover pool ≥ 1 batch) —
    so firing an ADDITIONAL WO for it would really PRODUCE, not just push the shortage down a level.  Cheap
    graph-only leftover check (mirrors _wo_graph_chain's avail/consumed); the real yield is proven by the
    create_wo re-solve on apply.  Fire qty = consumer shortfall (else one producing run), capped at what the
    inputs can actually make.  Items already offered as an in-cap WIP-DATE MOVE (skip_items) are left to the
    move lever (not also fired).  Returns {'candidates': [...auto fires...], 'options': [...EVERY make-item
    (existing WP) with defaults...]} — the options feed the manual 'fire any WIP' dropdown (user 2026-11-23)."""
    if not G:
        return {'candidates': [], 'options': []}
    import collections as _co
    skip = {str(x).strip() for x in (skip_items or set())}
    ni = G.get('_node_index') or {n['id']: n for n in G['nodes']}
    E  = G.get('edges', []) or []
    def _got(e):
        v = e.get('nf_got_lbs'); return float(v if v is not None else (e.get('_got_lbs') or 0) or 0)
    # primary producing WO per make-item (largest planned qty = the BOM/batch template; skip phantoms)
    prod = {}
    for n in G['nodes']:
        if n.get('type') != 'WIP_WO' or n.get('is_phantom') or n.get('is_phantom_wip'):
            continue
        it = str(n.get('item') or '').strip()
        if not it:
            continue
        q = float(n.get('qty_planned') or n.get('qty') or 0)
        if it not in prod or q > float(prod[it].get('qty_planned') or prod[it].get('qty') or 0):
            prod[it] = n
    make_items = set(prod)
    # leftover pool per item (avail - consumed), same basis as _wo_graph_chain
    avail = {}; consumed = {}
    for n in G['nodes']:
        it = str(n.get('item') or n.get('label') or '').strip()
        if not it:
            continue
        if n.get('type') == 'RAW' or n.get('is_wip_oh'):
            avail[it] = avail.get(it, 0.0) + float(n.get('oh', 0) or 0) + float(n.get('po_qty', 0) or n.get('po_ontime', 0) or 0)
        elif n.get('type') == 'WIP_WO':
            avail[it] = avail.get(it, 0.0) + float(n.get('qty_feasible', 0) or 0)
    for e in E:
        c = str(e.get('component') or '').strip()
        if c:
            consumed[c] = consumed.get(c, 0.0) + _got(e)
    # consumer shortfall + consumers/plants/tightest due per make-item (from its consuming edges)
    cons = {}
    for e in E:
        c = str(e.get('component') or '').strip()
        if c not in make_items:
            continue
        t = ni.get(e.get('target')) or {}
        if 'WO' not in str(t.get('type', '')):
            continue
        a = cons.setdefault(c, {'need': 0.0, 'got': 0.0, 'wos': set(), 'plants': _co.Counter(), 'due': None})
        a['need'] += float(e.get('need_lbs', 0) or 0)
        a['got']  += _got(e)
        wn = str(t.get('wo_num', '') or '').replace('.0', '').strip()
        if wn: a['wos'].add(wn)
        pl = str(t.get('plant', '') or '').strip()
        if pl: a['plants'][pl] += 1
        dd = str(t.get('due_dt', '') or '')[:10]
        if dd and (a['due'] is None or dd < a['due']):
            a['due'] = dd
    cand = []; opts = []
    for it, w in prod.items():
        qtyp = float(w.get('qty_planned') or w.get('qty') or 0)
        batch = float(w.get('batch_multiple') or 1) or 1
        a = cons.get(it)
        # distinct inputs of the producing WO (dedupe multi-route edges by max need); per-unit = need/wo_qty
        needc = {}
        for e in E:
            if e.get('target') != w['id'] or not str(e.get('type', '')).startswith(('SUPPLY_TO', 'WIP_TO')):
                continue
            ic = str(e.get('component') or '').strip()
            if ic:
                needc[ic] = max(needc.get(ic, 0.0), float(e.get('need_lbs', 0) or 0))
        # INPUTS-ON-HAND: how much MORE of `it` the leftover pools can make, min over inputs (None if unknown)
        producible = None
        if qtyp > 1e-6:
            for ic, ncq in needc.items():
                if ncq <= 1e-6:
                    continue
                per_unit = ncq / qtyp
                p = (avail.get(ic, 0.0) - consumed.get(ic, 0.0)) / per_unit if per_unit > 1e-9 else 0.0
                producible = p if producible is None else min(producible, p)
        plant = (a['plants'].most_common(1)[0][0] if (a and a['plants']) else '') or str(w.get('plant', '') or '')
        due   = (a['due'] if (a and a['due']) else str(w.get('due_dt', '') or '')[:10]) or ''
        # OPTION row — EVERY existing WP (make-item), for the manual 'fire any WIP' dropdown
        opts.append({'item': it, 'plant': plant, 'batch': round(batch, 1),
                     'qty_planned': round(qtyp, 1), 'due': due,
                     'producible_lbs': (round(producible, 1) if producible is not None else None)})
        # CANDIDATE row — short make-item with inputs on hand (option C), not already a WIP-move
        if it in skip or producible is None or producible < batch - 1e-6:
            continue
        if not a or (a['need'] - a['got']) <= 0.5:
            continue
        short_qty = max(0.0, a['need'] - a['got'])
        want = short_qty if short_qty >= batch else qtyp     # shortfall, else one producing run
        qty = min(want, producible)
        if qty < batch:
            qty = batch
        cand.append({'id': f'fire::{it}', 'lever': 'fire', 'item': it, 'qty': round(qty, 1),
                     'plant': plant, 'date': due, 'producible_lbs': round(producible, 1),
                     'shortfall_lbs': round(short_qty, 1), 'batch': round(batch, 1), 'gives_up': '',
                     'modeled_gain_lbs': round(min(short_qty, producible), 1), 'for_wos': sorted(a['wos'])[:12],
                     'wo_num': str(w.get('wo_num', '') or '').replace('.0', '').strip(),
                     'title': f"Fire a new {it} WO (~{round(qty,1)} lb) to complete by {due or '?'}",
                     'confidence': 'engine-identified', 'basis': 'short make-item, inputs on hand (option C)'})
    cand.sort(key=lambda r: -r['shortfall_lbs'])
    opts.sort(key=lambda r: r['item'])
    return {'candidates': cand, 'options': opts}


def _prescription_data():
    """Build the prescription payload (transfers / PO / WIP-date screens + cut_targets) from the engine's
    ALREADY-BAKED diagnostics (binding_sequence, comp_shortage.short_cause, timing_late) — a CHEAP read-only
    screen, no re-solve (user 2026-11-20).  Shared by the /api/prescription route and the Recommended-Actions
    export, so both show the identical list.  Never mutates the graph or the solve."""
    ni = G.get('_node_index') or {n['id']: n for n in G['nodes']}
    def _pnum(v, d=0.0):
        try:    return float(v)
        except (TypeError, ValueError): return d

    # ── TRANSFERS — engine already found the supply stranded at another plant (binding_sequence STRANDED).
    # A transfer is NOT tied to firing a WIP (user 2026-11-24): the moved component feeds whatever consuming
    # production REMAINS from its arrival day onward (the daily-distribution model the engine already settles),
    # so each transfer carries the consuming PRODUCTION RANGE [earliest start .. latest completion].  The
    # viewer compares the chosen ship-date + transit-days against that range: an arrival INSIDE the range feeds
    # the remaining production; an arrival AFTER the whole range can't feed anything and gets a warning.
    def _isodate(x):
        s = str(x or '')[:10]
        return s if (len(s) == 10 and s[4] == '-' and s[7] == '-') else ''
    _tr = {}   # (comp, from_plant) -> aggregate
    for nid, n in ni.items():
        if 'WO' not in str(n.get('type', '')):
            continue
        wp = str(n.get('plant', '') or '').strip()
        _st = _isodate(n.get('start_dt') or n.get('start_date'))
        _dd = _isodate(n.get('due_dt') or n.get('completion_date') or n.get('complete_dt'))
        for s in (n.get('binding_sequence') or []):
            if not isinstance(s, dict) or str(s.get('reason')) != 'STRANDED':
                continue
            comp = str(s.get('comp') or '').strip()
            fp   = str(s.get('stranded_plant') or '').strip()
            pool = _pnum(s.get('stranded_qty'))
            if not comp or pool <= 1e-6:
                continue
            a = _tr.setdefault((comp, fp), {'pool': 0.0, 'unmet': 0.0, 'wos': [], 'to': set(),
                                            'starts': [], 'dues': []})
            a['pool']   = max(a['pool'], pool)
            a['unmet'] += max(0.0, _pnum(s.get('need')) - _pnum(s.get('got')))
            wn = str(n.get('wo_num', '')).replace('.0', '').strip()
            if wn: a['wos'].append(wn)
            if wp: a['to'].add(wp)
            if _st: a['starts'].append(_st)
            if _dd: a['dues'].append(_dd)
    transfers = []
    for (comp, fp), a in _tr.items():
        to_plants = sorted(p for p in a['to'] if p and p != fp)
        to_p = to_plants[0] if to_plants else ''
        qty  = min(a['pool'], a['unmet']) if a['unmet'] > 1e-6 else a['pool']
        dest = f" → {to_p}" if to_p else " → this plant"
        _earliest = min(a['starts']) if a['starts'] else ''
        _deadline = max(a['dues']) if a['dues'] else (max(a['starts']) if a['starts'] else '')
        transfers.append({
            'id': f'tr::{comp}::{fp}', 'lever': 'transfer', 'item': comp,
            'from_plant': fp, 'to_plant': to_p, 'qty_lbs': round(qty, 1), 'pool_lbs': round(a['pool'], 1),
            'title': f"Transfer {round(qty,1)} lb {comp} — plant {fp}{dest}",
            'gives_up': '', 'modeled_gain_lbs': round(qty, 1),
            'for_wos': sorted(set(a['wos']))[:12],
            'earliest_start_dt': _earliest, 'deadline_dt': _deadline, 'run_day': _TODAY_ISO,
            'confidence': 'engine-identified', 'basis': 'binding_sequence STRANDED'})
    transfers.sort(key=lambda r: -r['modeled_gain_lbs'])

    # ── PO — PO_SHORT (an existing PO, late/partial) is APPLYABLE: expedite its arrival to the earliest
    # consuming WO AND increase its qty to cover the shortfall (po_changes what-if, reflects in the running
    # total).  NO_PO (no PO exists) stays ADVISORY — nothing to simulate until the planner raises one.
    _po_lines = {}   # item -> first PO line {po_num, qty_lbs, earliest_wo}
    for nid, n in ni.items():
        if str(n.get('type')) != 'RAW':
            continue
        it = str(n.get('item') or (n.get('label') or '').replace('RAW_', '')).strip()
        pls = n.get('po_lines') or []
        if it and pls and it not in _po_lines:
            _po_lines[it] = pls[0]
    # production WINDOW START (earliest WO start) — to be useful a PO must be EXPEDITED to arrive INSIDE
    # the window (user 2026-11-20: increasing a still-late PO is pointless; expediting = receive in-window).
    _win_start = ''
    for nid, n in ni.items():
        if 'WO' in str(n.get('type', '')):
            _sd = str(n.get('start_dt') or '').strip()
            if _sd and (not _win_start or _sd < _win_start):
                _win_start = _sd
    _po = {}
    for nid, n in ni.items():
        if 'WO' not in str(n.get('type', '')):
            continue
        wp = str(n.get('plant', '') or '').strip()
        for c in (n.get('comp_shortage') or []):
            sc = str(c.get('short_cause') or '')
            if sc not in ('PO_SHORT', 'NO_PO'):
                continue
            comp = str(c.get('comp') or '').strip()
            if not comp:
                continue
            short = max(0.0, _pnum(c.get('need_lbs') or c.get('total_need_lbs')) - _pnum(c.get('pool_lbs')))
            a = _po.setdefault((comp, wp, sc), {'short': 0.0, 'wos': []})
            a['short'] += short
            wn = str(n.get('wo_num', '')).replace('.0', '').strip()
            if wn: a['wos'].append(wn)
    import datetime as _dt2
    def _dparse(s):
        try:    return _dt2.datetime.strptime(str(s)[:10], '%Y-%m-%d').date()
        except Exception: return None
    _wsd = _dparse(_win_start)
    po = []
    for (comp, wp, sc), a in _po.items():
        _pl = _po_lines.get(comp) or {}
        _ponum = str(_pl.get('po_num') or '').strip()
        _curq  = _pnum(_pl.get('qty_lbs'))
        _arr   = _dparse(_pl.get('arrive_dt'))
        _base = {'id': f'po::{comp}::{wp}::{sc}', 'lever': 'po', 'item': comp, 'plant': wp, 'short_cause': sc,
                 'need_more_lbs': round(a['short'], 1), 'gives_up': '', 'modeled_gain_lbs': round(a['short'], 1),
                 'for_wos': sorted(set(a['wos']))[:12]}
        # EXPEDITE: pull arrival toward the window start, but NO MORE than 1 week earlier (user 2026-11-20).
        # Only useful if that legal pull-in actually lands INSIDE the window (else it's still late = advisory).
        _exp_date = ''; _reaches = False
        if _arr:
            _earliest = _arr - _dt2.timedelta(days=7)            # cap: at most one week sooner
            _tgt      = _wsd if (_wsd and _wsd < _arr) else _arr  # aim for the window start if it's earlier
            _chosen   = max(_earliest, _tgt)
            if _chosen < _arr:
                _exp_date = _chosen.isoformat()
                _reaches  = bool(_wsd and _chosen <= _wsd)        # landed in-window ⇒ genuinely usable
        # CHECKABLE whenever a late PO can be pulled in at all; apply the ≤1-week expedite.  INCREASE only
        # when that pull-in lands IN-WINDOW (increasing a still-late PO is pointless, user 2026-11-20), and
        # cap the bump at +100% (never more than double).
        # EDITABLE whenever a real PO exists (PO_SHORT): the planner sets the arrival date + qty BY HAND (user
        # 2026-11-23 — no blind auto-apply; a PO's date changes PER PO, its qty per line).  The engine still
        # SUGGESTS a default (expedite ≤1 wk toward the window, raise ≤100% to cover the short) to prefill the
        # form.  NO_PO has no PO to change → stays advisory (ERP action, not checkable).
        _editable = bool(sc == 'PO_SHORT' and _ponum)
        if _editable:
            _sugg_date = _exp_date or (_arr.isoformat() if _arr else '')
            _newq = round(min(_curq + a['short'], 2.0 * _curq), 1) if _curq > 1e-9 else round(_curq + a['short'], 1)
            _incr = (' + increase to %s lb' % _newq) if _newq > _curq + 1e-6 else ''
            _note = '' if _reaches else ('The ≤1-wk auto-expedite still lands after the window starts — set the '
                                         'date you can actually receive it, or raise a new / earlier PO.')
            _base.update({'applyable': True, 'editable': True, 'po_number': _ponum,
                          'new_date': _sugg_date, 'new_qty': _newq, 'cur_qty': round(_curq, 1),
                          'arrive_dt': _pl.get('arrive_dt'), 'reaches_window': _reaches, 'note': _note,
                          'title': (f"Expedite PO {_ponum} ({comp}) to {_exp_date} (≤1 wk){_incr}" if _exp_date
                                    else f"PO {_ponum} ({comp}) — arrives {_pl.get('arrive_dt') or '?'}, {round(a['short'],1)} lb short"),
                          'confidence': 'engine-identified', 'basis': 'comp_shortage PO_SHORT + po_lines'})
        else:
            _base.update({'applyable': False, 'editable': False,
                          'title': ('Raise a PO' if sc == 'NO_PO' else 'Expedite the PO')
                                   + f" for {comp}{(' @ ' + wp) if wp else ''} — ~{round(a['short'],1)} lb short — ERP action"
                                   + (' (no PO yet)' if sc == 'NO_PO' else ''),
                          'confidence': 'engine-identified', 'basis': f'comp_shortage {sc}'})
        po.append(_base)
    po.sort(key=lambda r: (-int(r.get('applyable', False)), -r['modeled_gain_lbs']))

    # ── CUTS — deliberately NOT generated as a baked-only screen (user 2026-11-20, option B): a cut's
    # honest gain and its specific DONOR WO only exist AFTER a re-solve.  Instead we list the SHORT FG WOs
    # worth stealing for ("cut_targets"); the viewer routes each to the existing Steal-From finder
    # (/api/steal_for), which PROVES every donor cut by a real forward re-solve and names it.  So cuts
    # stay re-solve-confirmed only, with no overstated baked estimate.
    cuts = []
    cut_targets = []
    for nid, n in ni.items():
        if str(n.get('type')) != 'FG_WO':
            continue
        _ps = _pnum(n.get('qty_planned')) - _pnum(n.get('qty_feasible'))
        _fp = _pnum(n.get('feas_pct'), 100.0)
        if _ps <= 0.5 or _fp >= 99.9:
            continue
        cut_targets.append({
            'wo_num': str(n.get('wo_num', '')).replace('.0', '').strip(),
            'fg': n.get('fg', '') or n.get('item', ''),
            'feas_pct': round(_fp, 1), 'prod_short_cs': round(_ps, 1), 'due_dt': n.get('due_dt', '')})
    cut_targets.sort(key=lambda r: -r['prod_short_cs'])
    cut_targets = cut_targets[:25]

    # ── WIP-DATE MOVES — a WIP that finishes after a consumer's due; shift its window earlier ──
    wip_dates = []
    try:
        for w in _wip_date_candidates():
            _ov = bool(w.get('over_cap')); _capd = int(w.get('cap_days', 28) or 28); _wk = max(1, _capd // 7)
            wip_dates.append({
                'id': f'wip::{w["wo_num"]}', 'lever': 'wip_date', 'wo_num': w['wo_num'], 'item': w['item'],
                'new_date': w['new_date'], 'by_days': w['by_days'], 'consumer_due': w['consumer_due'],
                'applyable': (not _ov), 'over_cap': _ov, 'cap_days': _capd,
                'title': (f'Move WIP {w["item"]} (WO {w["wo_num"]}) earlier by {w["by_days"]}d — finish by {w["consumer_due"]}'
                          if not _ov else
                          f'WIP {w["item"]} (WO {w["wo_num"]}) finishes {w["by_days"]}d late — too far to pull in (> {_wk} wk); fire a new WIP to cover the early demand'),
                'gives_up': '', 'modeled_gain_lbs': 0, 'for_wos': w['for_wos'],
                'confidence': 'engine-identified', 'basis': 'timing_late edge'})
    except Exception:
        wip_dates = []

    # ── FIRES — DEMAND-DRIVEN (user 2026-11-23, option C): a short MAKE-item whose own inputs are on hand →
    # fire a NEW WO for it (sized to the shortfall, dated to the consumer due).  A make-item already offered
    # as an in-cap WIP-DATE MOVE is left to the move lever.  PLUS any actual planned-WP "ghost" nodes
    # (supply-side, de-duped by item) — none in the offline set, populates on real data with planned WPs.
    _incap_moves = {str(w.get('item') or '').strip() for w in wip_dates if not w.get('over_cap')}
    _fc = _fire_candidates(_incap_moves)
    fires = _fc['candidates']; fire_options = _fc['options']
    _fire_items = {f['item'] for f in fires}
    for nid, n in ni.items():
        if not (str(n.get('type')) == 'GHOST_WIP' or n.get('is_ghost') or n.get('is_planned_wp')):
            continue
        it = str(n.get('item') or (n.get('label') or '')).strip()
        qy = _pnum(n.get('qty_planned') or n.get('qty'))
        if not it or qy <= 1e-6 or it in _fire_items:
            continue
        fires.append({'id': f'fire::{it}', 'lever': 'fire', 'item': it, 'qty': round(qy, 1),
                      'plant': str(n.get('plant', '') or ''), 'node_id': nid, 'date': '',
                      'producible_lbs': 0, 'shortfall_lbs': round(qy, 1), 'batch': 0,
                      'title': f"Fire ghost WIP {it} ({round(qy,1)})",
                      'gives_up': '', 'modeled_gain_lbs': round(qy, 1), 'for_wos': [],
                      'confidence': 'engine-identified', 'basis': 'ghost / planned-WP WIP'})

    return {
        'groups': {'transfers': transfers, 'po': po, 'wip_dates': wip_dates, 'fires': fires, 'cuts': cuts},
        'cut_targets': cut_targets,
        'fire_options': fire_options,   # every existing WP (make-item) for the manual 'fire any WIP' dropdown
        'counts': {'transfers': len(transfers), 'po': len(po), 'wip_dates': len(wip_dates),
                   'fires': len(fires), 'cuts': len(cuts), 'cut_targets': len(cut_targets),
                   'fire_options': len(fire_options)},
        'note': 'Transfers + PO + WIP-date + fire moves are engine-identified; cuts are NOT suggested (the '
                'base plan is lambda-optimal — a cut never improves global fill; it is a manual reprioritization '
                'proven per-FG in the Steal-From finder). Authoritative combined effect = the running total.'}


@app.route('/api/prescription')
def prescription():
    """Read-only prescription screen — see `_prescription_data`."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    return jsonify(_prescription_data())


@app.route('/api/export_prescription_xlsx', methods=['POST'])
def export_prescription_xlsx():
    """Download the "Recommended Actions" workbook (user 2026-11-20): the prescription (transfers / PO /
    cut targets) plus, when the client sends the greedy result, the PROVEN ranked order.  A planner sheet
    to carry the moves into the ERP.  Read-only: built from the baked prescription + the client's ranked
    list; never mutates the graph or the solve."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    import io as _io
    from datetime import date as _d
    body    = request.get_json(silent=True) or {}
    ranked  = body.get('ranked') or []
    summary = body.get('summary') or {}
    data    = _prescription_data()
    g      = data.get('groups', {})
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = 'Recommended Actions'
    _b = Font(bold=True)
    r = 1
    ws.cell(r, 1, 'Recommended Actions').font = Font(bold=True, size=14); r += 1
    ws.cell(r, 1, f'generated {_d.today().isoformat()} — modeled screen; ranked order is re-solve-proven').font = Font(italic=True, size=9)
    r += 2
    if ranked:
        ws.cell(r, 1, 'PROVEN RANKED ORDER  (greedy — each step a real re-solve; interactions included)').font = _b; r += 1
        for c, h in enumerate(['Step', 'Action', 'Marginal $', 'Marginal cs', 'Cumulative $', 'Cumulative cs'], 1):
            ws.cell(r, c, h).font = _b
        r += 1
        for o in ranked:
            ws.cell(r, 1, o.get('step')); ws.cell(r, 2, str(o.get('label', '')))
            ws.cell(r, 3, o.get('marginal_value')); ws.cell(r, 4, o.get('marginal_qty'))
            ws.cell(r, 5, o.get('cum_value')); ws.cell(r, 6, o.get('cum_qty')); r += 1
        if summary.get('gap_closed_pct') is not None:
            ws.cell(r, 1, f"Closes {summary.get('gap_closed_pct')}% of the gap to ideal "
                          f"(ideal +${summary.get('ideal_value')}); prescribed +${summary.get('cum_value')}; "
                          f"remaining +${summary.get('remaining_value')} = hard supply short (new supply or a manual cut only).").font = Font(italic=True, size=9)
            r += 1
        r += 2
    # Transfers
    ws.cell(r, 1, 'PLANT -> PLANT TRANSFERS  (engine-identified: stranded supply at another plant)').font = _b; r += 1
    for c, h in enumerate(['Item', 'From plant', 'To plant', 'Qty (lb)', 'Modeled gain (lb)', 'Helps WOs'], 1):
        ws.cell(r, c, h).font = _b
    r += 1
    for t in g.get('transfers', []):
        ws.cell(r, 1, t.get('item')); ws.cell(r, 2, t.get('from_plant')); ws.cell(r, 3, t.get('to_plant'))
        ws.cell(r, 4, t.get('qty_lbs')); ws.cell(r, 5, t.get('modeled_gain_lbs'))
        ws.cell(r, 6, ', '.join(t.get('for_wos', []) or [])); r += 1
    r += 1
    # PO
    ws.cell(r, 1, 'PO ADJUSTMENTS  (engine-identified shortage — raise / expedite in the ERP)').font = _b; r += 1
    for c, h in enumerate(['Item', 'Plant', 'Short cause', 'Short (lb)', 'Helps WOs'], 1):
        ws.cell(r, c, h).font = _b
    r += 1
    for p in g.get('po', []):
        ws.cell(r, 1, p.get('item')); ws.cell(r, 2, p.get('plant')); ws.cell(r, 3, p.get('short_cause'))
        ws.cell(r, 4, p.get('need_more_lbs')); ws.cell(r, 5, ', '.join(p.get('for_wos', []) or [])); r += 1
    r += 1
    # WIP-date moves
    ws.cell(r, 1, 'WIP-DATE MOVES  (window-shift a late WIP earlier to finish by the consumer due)').font = _b; r += 1
    for c, h in enumerate(['WO', 'Item', 'New start date', 'Earlier by (days)', 'Finish by', 'Helps WOs'], 1):
        ws.cell(r, c, h).font = _b
    r += 1
    for w in g.get('wip_dates', []):
        ws.cell(r, 1, w.get('wo_num')); ws.cell(r, 2, w.get('item')); ws.cell(r, 3, w.get('new_date'))
        ws.cell(r, 4, w.get('by_days')); ws.cell(r, 5, w.get('consumer_due'))
        ws.cell(r, 6, ', '.join(w.get('for_wos', []) or [])); r += 1
    r += 1
    # Cut targets
    ws.cell(r, 1, 'WO CUTS — short FGs to steal for  (open each in the Steal-From finder; re-solve-proven)').font = _b; r += 1
    for c, h in enumerate(['WO', 'FG', 'Feasible %', 'Short (cs)'], 1):
        ws.cell(r, c, h).font = _b
    r += 1
    for t in data.get('cut_targets', []):
        ws.cell(r, 1, t.get('wo_num')); ws.cell(r, 2, t.get('fg'))
        ws.cell(r, 3, t.get('feas_pct')); ws.cell(r, 4, t.get('prod_short_cs')); r += 1
    for _c in range(1, 7):
        ws.column_dimensions[get_column_letter(_c)].width = [10, 34, 14, 14, 16, 30][_c - 1]
    buf = _io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True,
                     download_name=f'recommended_actions_{_d.today().isoformat()}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/api/prescription_greedy')
def prescription_greedy():
    """GREEDY RANKED PRESCRIPTION (user 2026-11-20) — order the ADDITIVE adjustment candidates
    (plant->plant transfers, ghost-WIP fires; WIP-date moves added next) by PROVEN marginal GLOBAL gain:
    apply the best, re-solve, re-rank, repeat.  Each step is a REAL re-solve (`_scenario_delta`), so the
    list is ordered by what it actually DELIVERS (Liebig interactions included), not a baked estimate.
    Gain metric = $-weighted NET SO-fill change (sum over so_deltas of (after-before) x price(fg)).  CUTS
    are trade-offs (they sacrifice an order) and are handled by the Steal-From finder, not this additive
    greedy.  READ-ONLY: override sets are passed straight to `_scenario_delta`; the global what-if state is
    never touched.  Bounded by max_steps / pool / a wall-clock budget so it can't run away.  Returns the
    ordered plan with per-step + cumulative gain."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    import time as _t
    # NOTE: the UI no longer calls this for the default plan (apply-all-additive is monotone-maximal and
    # one re-solve, vs this greedy's many).  Kept for optional per-move contribution ranking; bounded.
    _cap      = max(1, min(int(request.args.get('max_steps', 6) or 6), 12))
    _pool_cap = max(1, min(int(request.args.get('pool', 8) or 8), 20))
    _budget   = max(20, min(int(request.args.get('budget', 150) or 150), 280))
    econ = G.get('fg_econ') or {}
    ni   = G.get('_node_index') or {n['id']: n for n in G['nodes']}
    def _pnum(v, d=0.0):
        try:    return float(v)
        except (TypeError, ValueError): return d
    def _price(fg):
        return float((econ.get(str(fg).strip()) or {}).get('price', 0.0) or 0.0)

    # ---- CANDIDATE POOL (lever-agnostic: each carries its own `ov` override bucket) ----
    cands = []
    _tr = {}
    for nid, n in ni.items():
        if 'WO' not in str(n.get('type', '')):
            continue
        wp = str(n.get('plant', '') or '').strip()
        for s in (n.get('binding_sequence') or []):
            if not isinstance(s, dict) or str(s.get('reason')) != 'STRANDED':
                continue
            comp = str(s.get('comp') or '').strip(); fp = str(s.get('stranded_plant') or '').strip()
            pool = _pnum(s.get('stranded_qty'))
            if not comp or pool <= 1e-6:
                continue
            a = _tr.setdefault((comp, fp), {'pool': 0.0, 'to': set()})
            a['pool'] = max(a['pool'], pool)
            if wp: a['to'].add(wp)
    for (comp, fp), a in _tr.items():
        to_plants = sorted(p for p in a['to'] if p and p != fp)
        if not to_plants:
            continue
        cands.append({'id': f'tr::{comp}::{fp}', 'kind': 'transfer',
                      'label': f'Transfer {round(a["pool"],1)} lb {comp} — plant {fp} → {to_plants[0]}',
                      'ov': {'transfers': [{'item': comp, 'from_plant': fp, 'to_plant': to_plants[0],
                                            'qty': round(a['pool'], 2)}]},
                      'est': a['pool']})
    # ghost-WIP fires (none in the offline set; populated from real-data ghosts)
    for nid, n in ni.items():
        if not (str(n.get('type')) == 'GHOST_WIP' or n.get('is_ghost')):
            continue
        it = str(n.get('item') or n.get('label') or '').strip()
        qy = _pnum(n.get('qty_planned') or n.get('qty'))
        if not it or qy <= 1e-6:
            continue
        cands.append({'id': f'fire::{it}', 'kind': 'fire', 'label': f'Fire ghost WIP {it} ({round(qy,1)})',
                      'ov': {'create_wo': [{'item': it, 'qty': round(qy, 2), 'plant': str(n.get('plant', '') or '')}]},
                      'est': qy})
    # WIP-date moves (window-shift a late WIP earlier)
    try:
        for w in _wip_date_candidates():
            cands.append({'id': f'wip::{w["wo_num"]}', 'kind': 'wip_date',
                          'label': f'Move WIP {w["item"]} (WO {w["wo_num"]}) earlier by {w["by_days"]}d',
                          'ov': {'wip_wo_dates': [{'wo_num': w['wo_num'], 'new_date': w['new_date']}]},
                          'est': float(w['by_days'])})
    except Exception:
        pass
    # PO expedite+increase candidates (applyable PO_SHORT only — reuse the prescription's resolved PO)
    try:
        for p in (_prescription_data().get('groups', {}).get('po', [])):
            if not p.get('applyable'):
                continue
            cands.append({'id': p['id'], 'kind': 'po', 'label': p['title'],
                          'ov': {'po_changes': [{'po_number': p['po_number'], 'item': p['item'],
                                                 'new_date': p['new_date'], 'new_qty': p['new_qty']}]},
                          'est': float(p.get('need_more_lbs') or 0)})
    except Exception:
        pass
    # CUTS are deliberately NOT auto-prescribed (user 2026-11-20): a cut is a MANUAL trade-off — the
    # planner intentionally shorts one product to fill another, even at a lower global optimum — so it is
    # never auto-suggested here.  This greedy is the ADDITIVE "make it better without sacrificing anything"
    # set (transfers / WIP-date moves / fires); cuts stay in the Steal-From finder for manual use.
    # fair pool: cap PER lever kind (est units differ across kinds: lbs vs days), then combine — so
    # WIP-date moves aren't crowded out by the larger-magnitude transfer estimates.  The greedy re-ranks
    # by REAL marginal gain anyway; this only bounds how many candidates each step re-solves.
    _by_kind = {}
    for c in cands:
        _by_kind.setdefault(c['kind'], []).append(c)
    cands = []
    for _lst in _by_kind.values():
        _lst.sort(key=lambda c: -c['est']); cands.extend(_lst[:_pool_cap])
    cands.sort(key=lambda c: -c['est'])
    if not cands:
        return jsonify({'ordered': [], 'pool': 0, 'cum_value': 0, 'cum_qty': 0,
                        'note': 'No additive candidates (transfers / WIP-date moves / fires) in the current plan.'})

    # ---- gain of an override SET (merge buckets, one re-solve) ----
    _cache = {}
    def _gain(sel):
        key = tuple(sorted(c['id'] for c in sel))
        if key in _cache:
            return _cache[key]
        merged = {}
        for c in sel:
            for b, rows in c['ov'].items():
                if b == 'wo_uorg':
                    merged.setdefault('wo_uorg', {}).update(rows)   # cut overrides are a dict, not a list
                else:
                    merged.setdefault(b, []).extend(rows)
        d = _scenario_delta(wo_uorg=merged.get('wo_uorg') or None,
                            transfers=merged.get('transfers') or None,
                            wip_wo_dates=merged.get('wip_wo_dates') or None,
                            po_changes=merged.get('po_changes') or None,
                            create_wo=merged.get('create_wo') or None)
        g = qy = 0.0
        if d:
            for r in (d.get('so_deltas') or []):
                dq = _pnum(r.get('after')) - _pnum(r.get('before'))
                qy += dq; g += dq * _price(r.get('fg'))
        _cache[key] = (g, qy)
        return _cache[key]

    # ---- greedy: apply best marginal, re-rank, repeat ----
    selected = []; ordered = []; cum_g = 0.0; cum_q = 0.0
    remaining = list(cands); _t0 = _t.time(); _stopped = ''
    for _step in range(_cap):
        if _t.time() - _t0 > _budget:
            _stopped = 'time budget reached'; break
        best = None; best_marg = 1e-6; best_abs = (cum_g, cum_q)
        for c in remaining:
            if _t.time() - _t0 > _budget:
                _stopped = 'time budget reached'; break
            g, qy = _gain(selected + [c])
            if (g - cum_g) > best_marg:
                best_marg = g - cum_g; best = c; best_abs = (g, qy)
        if not best:
            break
        selected.append(best); remaining.remove(best)
        step_q = best_abs[1] - cum_q; cum_g, cum_q = best_abs
        ordered.append({'step': len(ordered) + 1, 'id': best['id'], 'kind': best['kind'], 'label': best['label'],
                        'marginal_value': round(best_marg, 0), 'marginal_qty': round(step_q, 1),
                        'cum_value': round(cum_g, 0), 'cum_qty': round(cum_q, 1), 'ov': best['ov']})
    # ---- IDEAL CEILING — the fill/$ reachable if EVERY material is forced available (one re-solve).
    # "Closest to ideal" = how much of (ideal - baseline) the prescribed set closes; the rest is HARD,
    # unfixable supply short this plan cannot reach (user 2026-11-20).
    _ideal_v = _ideal_q = 0.0
    try:
        _raws = sorted({(n.get('item') or n.get('label') or '').replace('RAW_', '').strip()
                        for n in G['nodes'] if n.get('type') == 'RAW'})
        _di = _scenario_delta(force_available=[x for x in _raws if x])
        if _di:
            for r in (_di.get('so_deltas') or []):
                dq = _pnum(r.get('after')) - _pnum(r.get('before'))
                _ideal_q += dq; _ideal_v += dq * _price(r.get('fg'))
    except Exception:
        pass
    _gap_pct = round(100.0 * cum_g / _ideal_v, 1) if _ideal_v > 1e-6 else None
    return jsonify({'ordered': ordered, 'pool': len(cands), 'evaluated': len(_cache),
                    'cum_value': round(cum_g, 0), 'cum_qty': round(cum_q, 1), 'stopped': _stopped,
                    'ideal_value': round(_ideal_v, 0), 'ideal_qty': round(_ideal_q, 1),
                    'gap_closed_pct': _gap_pct, 'remaining_value': round(max(0.0, _ideal_v - cum_g), 0),
                    'note': 'ADDITIVE moves (transfers / WIP-date / fire) ordered by PROVEN marginal $ gain '
                            '(net SO-fill x price), each step a real re-solve (interactions included). Cuts are '
                            'a manual trade-off (Steal-From finder), not auto-prescribed. "Ideal" = every '
                            'material forced available; the remainder is hard supply short only new supply fixes.'})


@app.route('/api/search')
def search():
    """
    Search nodes by WO number, item number, SO number, or description.
    Query param: q (search term)
    Returns matching nodes with their type and id for the viewer to focus on.
    """
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500

    q = request.args.get('q', '').strip().lower()
    all_nodes = request.args.get('all', '0') == '1'
    if not q or (len(q) < 2 and not all_nodes):
        return jsonify({'results': [], 'query': q})

    results = []
    for n in G['nodes']:
        label  = str(n.get('label',  '')).lower()
        desc   = str(n.get('desc',   '')).lower()
        wo_num = str(n.get('wo_num', n.get('wo_number', ''))).lower()
        # Also strip .0 suffix from float-origin WO numbers
        wo_num_clean = wo_num.replace('.0','')
        fg     = str(n.get('fg',     '')).lower()
        item   = str(n.get('item',   '')).lower()
        so_num = str(n.get('so_num', '')).lower()
        po_num = str(n.get('po_num', '')).lower()
        comp   = str(n.get('component', '')).lower()
        node_id = str(n.get('id', '')).lower()  # catches FGWO_xxx_2805590 format

        fields = [label, desc, wo_num, wo_num_clean, fg, item,
                  so_num, po_num, comp, node_id]
        if any(q in f for f in fields if f):
            results.append({
                'id':     n['id'],
                'type':   n['type'],
                'label':  n['label'],
                'desc':   n.get('desc', ''),
                'status': n.get('status', ''),
                'wo_num': n.get('wo_num', n.get('wo_number', '')),
                'fg':     n.get('fg', n.get('item', '')),
                'so_num': n.get('so_num', ''),
                'pressure': n.get('pressure', 0),
            })

    # Sort: exact matches first, then by pressure desc
    results.sort(key=lambda r: (
        0 if q == str(r.get('wo_num','')).lower() or q == str(r.get('so_num','')).lower() else
        1 if q in str(r.get('label','')).lower() else 2,
        -float(r.get('pressure', 0) or 0)
    ))

    return jsonify({'results': results[:40], 'query': q, 'total': len(results)})


@app.route('/api/node/<node_id>')
def node_detail(node_id):
    """Full detail for a single node."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    n = G['_node_index'].get(node_id)
    if not n:
        return jsonify({'error': 'node not found'}), 404
    _rec = _planner_notes.get(_note_key(n))
    n = dict(n); n['note'] = (_rec or {}).get('text', '')   # copy so we never mutate the base index
    if _graph_committed and node_id in _committed_vals:
        n.update(_committed_vals[node_id])   # a single-node fetch must ALSO reflect a baked what-if
    return jsonify(n)


@app.route('/api/note', methods=['POST'])
def set_note():
    """PLANNER NOTES (user 2026-07-05): save/clear a planner note on a node.  Keyed by the node's STABLE
    identity (_note_key) so it's recalled after a graph rebuild without hunting for the node.  Empty text
    deletes the note.  Persisted to disk so it survives a GraphAPI restart."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    body = request.get_json(force=True) or {}
    nid  = str(body.get('node_id', '')).strip()
    nd   = G['_node_index'].get(nid)
    # Allow noting by explicit stable key too (from the Notes panel), even if the node id has changed.
    key  = str(body.get('key', '')).strip() or (_note_key(nd) if nd else '')
    if not key:
        return jsonify({'error': 'node not found', 'id': nid}), 404
    text = str(body.get('text', '') or '').strip()
    if not text:
        _planner_notes.pop(key, None)
        _save_notes()
        return jsonify({'ok': True, 'key': key, 'deleted': True, 'count': len(_planner_notes)})
    import datetime as _dtn
    _planner_notes[key] = {
        'text':    text[:2000],
        'node_id': nid or (_planner_notes.get(key, {}) or {}).get('node_id', ''),
        'label':   str((nd or {}).get('label') or (nd or {}).get('item') or key),
        'type':    str((nd or {}).get('type') or (_planner_notes.get(key, {}) or {}).get('type', '')),
        'item':    str((nd or {}).get('item') or ''),
        'wo_num':  str((nd or {}).get('wo_num') or (nd or {}).get('wo') or '').replace('.0', ''),
        'ts':      _dtn.datetime.now().strftime('%Y-%m-%d %H:%M'),
    }
    _save_notes()
    return jsonify({'ok': True, 'key': key, 'count': len(_planner_notes)})


@app.route('/api/notes')
def list_notes():
    """Every planner note in one place (user 2026-07-05: "recalled without hunting down the node").  Each
    carries its stable key + the last-known node_id/item/wo so the viewer can jump to the node - by the
    live id if it still exists, else by item/wo lookup after a rebuild."""
    ni = (G or {}).get('_node_index', {})
    # Best-effort resolve each note's CURRENT node id (ids change across rebuilds; the key doesn't).
    _key_to_live = {}
    for _id, _nd in ni.items():
        _key_to_live.setdefault(_note_key(_nd), _id)
    out = []
    for _k, _v in _planner_notes.items():
        _live = _key_to_live.get(_k) or _v.get('node_id', '')
        out.append({'key': _k, 'text': _v.get('text', ''), 'node_id': _live,
                    'label': _v.get('label', _k), 'type': _v.get('type', ''),
                    'item': _v.get('item', ''), 'wo_num': _v.get('wo_num', ''),
                    'ts': _v.get('ts', ''), 'stale': (_k not in _key_to_live)})
    out.sort(key=lambda d: d.get('ts', ''), reverse=True)
    return jsonify({'notes': out, 'count': len(out)})


@app.route('/api/whatif', methods=['POST'])
def whatif():
    """
    Full BOM cascade simulation of UORG cuts.

    When a planner cuts FG1 UORG, the cascade is:

      Step 1: Record which WOs were cut and by how much.
              RAW pools are FIXED  -  a UORG cut never adds supply.

      Step 2: Propagate demand reduction backwards through BOM.
              Cut FG1 by 100cs â†’ FG1 needs less WIP-A â†’ WIP-A needs less SEMOLINA.
              New WIP demand = sum of (each FG's new qty Ã -  edge_weight / wip_cap).

      Step 3: Reallocate RAW pools to WIP WOs in priority order.
              Pool is fixed. Less demand from cut FG1 means other WIP WOs
              can claim the freed slot  -  but only if the pool was contested.

      Step 4: Derive FG feasibility from WIP feasibility.

      Step 5: Fill SOs FIFO from new FG feasible qty.

      Step 6: Annotate every node and edge with before/after/delta.
              _cut=True     â†’ directly cut (purple dashed, thinner)
              _freed=True   â†’ gains supply or fill (blue, thicker)
              _reduced=True â†’ demand dropped (purple dashed, thinner)
    """
    if not G:
        return jsonify({"error": "graph not loaded"}), 500

    body    = request.get_json(force=True) or {}
    changes = {c["node_id"]: float(c["new_qty"])
               for c in body.get("changes", []) if "node_id" in c}
    focus   = body.get("focus", "")

    ni = G["_node_index"]

    # Build adjacency (same as chain endpoint)
    supply_types = {"SUPPLY_TO_WIP","SUPPLY_TO_FG","WIP_TO_FG",
                    "PO_TO_RAW","FG_TO_SO","BOM_DERIVED"}
    up_adj  = {}   # {nid: [supplier_nid, ...]}
    dn_adj  = {}   # {nid: [consumer_nid, ...]}
    for e in G["edges"]:
        if e.get("type") == "UORG_DEMAND":
            continue
        s, t = e["source"], e["target"]
        up_adj.setdefault(t, []).append(s)
        dn_adj.setdefault(s, []).append(t)

    def walk_up(starts, hops):
        vis = set(starts); fr = set(starts)
        for _ in range(hops):
            nxt = set()
            for n in fr:
                for s in up_adj.get(n, []):
                    if s not in vis: nxt.add(s); vis.add(s)
            fr = nxt
        return vis

    def walk_dn(starts, hops):
        vis = set(starts); fr = set(starts)
        for _ in range(hops):
            nxt = set()
            for n in fr:
                for t in dn_adj.get(n, []):
                    if t not in vis: nxt.add(t); vis.add(t)
            fr = nxt
        return vis

    # Walk strategy: tight cascade only
    # Step 1: walk the cut WO's own chain (up to RAW, down to SO)
    if focus and focus in ni:
        own_chain = walk_up([focus], 3) | walk_dn([focus], 2)
    else:
        all_changed = [nid for nid in changes if nid in ni]
        own_chain = set()
        for nid in all_changed:
            own_chain |= walk_up([nid], 3) | walk_dn([nid], 2)

    visited = set(own_chain)

    # Step 2: find BINDING RAW/WIP nodes directly upstream of the cut FG WOs
    binding_nodes = {nid for nid in own_chain
                     if ni.get(nid,{}).get("type") in ("RAW","WIP_WO","GHOST_RAW")}

    # Step 3: find ALL short FG WOs that:
    #   a) directly use a binding ingredient (any FG_TO_RAW or WIP_TO_RAW edge)
    #   b) have at least one SO (by fg field match to SO nodes)
    #   c) are RED or YELLOW status
    # Scan the full graph  -  no hop limit  -  this is what GPT correctly identified
    fg_has_so_set = {n.get("fg","") for n in G["nodes"]
                     if n.get("type") == "SO" and n.get("fg")}
    sibling_fgs = set()
    for e in G["edges"]:
        s, t = e["source"], e["target"]
        # Edge from binding node to a FG WO (or via WIP)
        if s in binding_nodes:
            cand = ni.get(t, {})
            if cand.get("type") == "FG_WO":
                candidate = t
            else:
                continue
        elif t in binding_nodes:
            cand = ni.get(s, {})
            if cand.get("type") == "FG_WO":
                candidate = s
            else:
                continue
        else:
            continue
        if candidate in visited: continue
        cn = ni.get(candidate, {})
        # Must be short AND have SOs
        if (cn.get("status") in ("RED","YELLOW") and
                cn.get("fg","") in fg_has_so_set):
            sibling_fgs.add(candidate)

    # Sort and cap beneficiary FGs by SO shortage descending (same priority as redistribution)
    # Only the top 10 most-shorted SOs matter  -  the rest get nothing from this cut
    sibling_fgs = set(sorted(sibling_fgs,
        key=lambda n: -(float(ni.get(n,{}).get("so_shortage",
                              ni.get(n,{}).get("shortage", 0)) or 0)))[:10])

    # Snapshot visited BEFORE sibling expansion  -  freed computation must only
    # use the cut FG's own supply chain, not WIP WOs pulled in by sibling chains.
    # Sibling WIP WOs may have edges to the cut FG in the graph (shared pool),
    # but their need_lbs on those edges reflects the sibling's share, not the
    # cut FG's  -  including them inflates freed by N_sibling_wip_wos Ã -  qpu.
    _cut_fg_wips: set = {
        n for n in visited
        if (ni.get(n, {}).get('type') == 'WIP_WO'
            and not ni.get(n, {}).get('is_wip_oh')
            and ni.get(n, {}).get('wo_num') != 'OH'
            and not n.startswith('WIPOH_'))
    }

    # Step 4: add each beneficiary FG + its full supply chain (up) + FG_STOCK/SO (down)
    for fg in sibling_fgs:
        visited.add(fg)
        visited |= walk_up([fg], 3)   # RAW/WIP supply nodes so full BOM appears in tooltips
        visited |= walk_dn([fg], 2)   # FG_STOCK (1 hop) + SO nodes (2 hops)

    chain_fgs  = [n for n in visited if ni.get(n,{}).get("type") == "FG_WO"]
    # Exclude WIP OH nodes  -  already-produced physical inventory cannot be backflushed.
    # Only scheduled WIP WOs (future production) can have their demand reduced.
    chain_wips = [n for n in visited
                  if ni.get(n,{}).get("type") == "WIP_WO"
                  and not ni.get(n,{}).get("is_wip_oh")
                  and ni.get(n,{}).get("wo_num") != "OH"
                  and not n.startswith("WIPOH_")]
    chain_raws = [n for n in visited if ni.get(n,{}).get("type") == "RAW"]

    # â"€â"€ Guard: if ALL cut WOs are infeasible (feas_pct=0), cutting them
    # frees no physical supply  -  they were already producing 0. The simulation
    # would incorrectly recompute SO fills from scratch and turn green FGâ†’SO
    # edges red. Return the graph unchanged with an explanatory message.
    all_cut_red = all(
        float(ni.get(nid, {}).get("feas_pct", 0) or 0) < 1.0
        for nid in changes if nid in ni
    )
    if all_cut_red and changes:
        # Build a minimal response  -  nodes/edges unchanged, just annotate cut nodes
        updated_nodes = []
        for nid in changes:
            if nid not in ni: continue
            n = dict(ni[nid])
            n["_cut"]          = True
            n["_reduced"]      = True
            n["_before_qty"]   = float(n.get("qty_planned") or n.get("qty") or 0)
            n["_after_qty"]    = float(list(changes.values())[0])
            n["_before_feas"]  = float(n.get("feas_pct", 0) or 0)
            n["_after_feas"]   = float(n.get("feas_pct", 0) or 0)
            n["_delta_feas"]   = 0.0
            n["_delta_cs"]     = 0.0
            n["_delta_short"]  = 0.0
            n["_note"]         = ("This WO is already infeasible (0% feasible). "
                                  "Cutting it frees no physical supply  -  "
                                  "components were never consumed.")
            updated_nodes.append(n)
        return jsonify({
            "nodes":         updated_nodes,
            "edges":         [],
            "redirect_type": {},
            "note":          ("Cut WO is infeasible  -  no supply freed. "
                              "Cutting a RED WO reduces demand on paper "
                              "but releases no physical ingredients."),
        })

    # â"€â"€ Fixed RAW pools â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    raw_pool = {}
    for nid in chain_raws:
        n = ni[nid]
        raw_pool[nid] = float(n.get("oh", 0) or 0) + float(n.get("po_qty", 0) or 0)

    # Original WO qtys
    orig_qty = {}
    for nid in chain_fgs + chain_wips:
        n = ni[nid]
        orig_qty[nid] = float(n.get("qty_planned") or n.get("qty") or 0)

    # Applied cuts
    new_qty = dict(orig_qty)
    for nid, qty in changes.items():
        if nid in new_qty:
            new_qty[nid] = qty

    # â"€â"€ Build input edge maps â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    fg_in   = {nid: [] for nid in chain_fgs}   # [(src_nid, edge)]
    wip_in  = {nid: [] for nid in chain_wips}
    fg_out  = {nid: [] for nid in chain_fgs}   # FGâ†’SO [(so_nid, edge)]

    for e in G["edges"]:
        if e.get("type") == "UORG_DEMAND":
            continue
        s, t = e["source"], e["target"]
        if t in fg_in  and s in visited: fg_in[t].append((s, e))
        if t in wip_in and s in visited: wip_in[t].append((s, e))
        if s in fg_out and t in visited and e.get("type") == "FG_TO_STOCK":
            fg_out[s].append((t, e))

    # FG_STOCK â†’ SO edges: filled in ship_dt order from the pooled FG production
    stock_so_map: dict = {}   # {stock_nid: [(so_nid, edge)]}
    for e in G["edges"]:
        if e.get("type") != "STOCK_TO_SO":
            continue
        s, t = e["source"], e["target"]
        if s in visited and t in visited:
            stock_so_map.setdefault(s, []).append((t, e))

    # â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•
    # SIMULATION  -  Two redirect types, mirroring OP NF logic exactly
    #
    # TYPE 1  -  Passive redirect (cut only, no DIAL_UP):
    #   Cut WO UORG â†’ its Î»-weighted demand on shared ingredients drops.
    #   The ingredient pool is FIXED. Other FGs claiming the same ingredient
    #   now get a larger share because the total pressure dropped.
    #   Formula: new_alloc[fg] = pool Ã -  Î»[fg] / Î£Î»  (after removing cut WO demand)
    #
    # TYPE 2  -  Active redirect (cut + paired DIAL_UP_RELEASED):
    #   Same as Type 1, PLUS the beneficiary WO UORG increases.
    #   Higher UORG = stronger demand sink = supply explicitly routed there.
    #   Planner must verify line capacity before executing in JDE.
    # â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•â•

    # â"€â"€ Step 2: Build Î»-weighted demand per FG per RAW ingredient â"€â"€â"€â"€â"€â"€â"€â"€
    # Î»[fg] = lambda + pressure (from OP's Lagrangian solution)
    # demand_lbs[fg][raw] = UORG Ã -  qpu[fg,raw] Ã -  Î»[fg]
    # where qpu = lbs of this RAW per case of FG (from edge weight Ã -  pool size)

    # Fractional weight applied to remaining forecast demand when computing
    # effective Lagrangian pressure.  Must match FORECAST_LAMBDA_BOOST in OP-GUI.
    # Forecast is a probabilistic signal  -  real SO demand still wins in allocation.
    FORECAST_LAMBDA_BOOST = 0.20

    fg_lam = {}   # {fg_nid: effective_lambda}
    for fg_nid in chain_fgs:
        lam      = float(ni[fg_nid].get("lambda",      0) or 0)
        prs      = float(ni[fg_nid].get("pressure",    0) or 0)
        fcst_dem = float(ni[fg_nid].get("fcst_demand", 0) or 0)
        # Forecast contributes a fractional boost on top of SO-driven pressure.
        # This makes the allocator slightly prefer FGs with remaining forecast
        # over equally-constrained FGs with no forecast, without overriding real shortage.
        fg_lam[fg_nid] = max(lam + prs + FORECAST_LAMBDA_BOOST * fcst_dem, 0.001)

    # Map each FG â†’ which RAW nodes it consumes (via direct or WIP edges)
    # and how many lbs per case (derived from edge weight Ã -  pool)
    fg_raw_qpu    = {}   # {fg_nid: {raw_nid: lbs_per_case}}   -  used for Î»-demand & allocation
    fg_raw_direct = {}   # {fg_nid: {raw_nid: qpu}}            -  direct FGâ†’RAW only (freed computation)
    # WIP source map: {fg_nid: [(wip_nid, fg_wip_need_lbs, {raw_nid: qpu_raw_per_wip_unit})]}
    # Used for batch-floor freed computation: freed RAW only from complete WIP batches.
    fg_wip_src_map: dict = {}
    # Accumulator keyed by (fg_nid, wip_item) so multiple WOs for the same item
    # don't multiply the freed demand by the WO count.
    _wip_item_accum: dict = {}  # {fg_nid: {wip_item: [(wip_nid, w, fg_wip_need, raw_qpus)]}}
    for fg_nid in chain_fgs:
        fg_raw_qpu[fg_nid]    = {}
        fg_raw_direct[fg_nid] = {}
        qty = orig_qty.get(fg_nid, 1)
        for src_nid, e in fg_in.get(fg_nid, []):
            w = float(e.get("weight", 0) or 0)
            if src_nid in chain_raws and qty > 0:
                # lbs_per_case = need_lbs / qty: the edge's need_lbs is the total
                # lbs this FG requires from this RAW at full UORG, so dividing by
                # qty gives lbs per case.  Do NOT use (weight Ã -  pool) / qty  -  for
                # FGâ†’RAW edges weight is typically ~1.0 (not a fraction of the pool),
                # so that formula inflates lbs_per_case by ~pool/need_lbs.
                need = float(e.get('need_lbs', 0) or 0)
                if need > 0:
                    lbs_per_case = need / qty
                else:
                    # Fallback: use _fg_bom lookup (keyed by component label or item).
                    # Do NOT fall back to (w Ã -  pool) / qty  -  for FGâ†’RAW edges w â‰ˆ 1.0,
                    # which returns the entire raw pool / qty (absurdly large qpu).
                    _fg_item_k  = ni.get(fg_nid, {}).get('fg') or ni.get(fg_nid, {}).get('item', '')
                    _raw_item_k = ni.get(src_nid, {}).get('item', '')
                    _raw_label  = ni.get(src_nid, {}).get('label', '') or _raw_item_k
                    lbs_per_case = (G.get('_fg_bom', {}).get(_fg_item_k, {}).get(_raw_item_k, 0.0)
                                    or G.get('_fg_bom', {}).get(_fg_item_k, {}).get(_raw_label, 0.0))
                fg_raw_qpu[fg_nid][src_nid]    = lbs_per_case
                fg_raw_direct[fg_nid][src_nid] = lbs_per_case
            elif src_nid in chain_wips:
                # WIP feeding FG  -  accumulate per WIP item (not per WIP WO).
                # Multiple WOs for the same WIP item all share the same need_lbs
                # (the FG's total demand for that item). Counting each WO separately
                # would multiply the freed demand by the WO count.
                _wip_item = ni.get(src_nid, {}).get('item', src_nid)
                _fg_wip_need = float(e.get("need_lbs", 0) or 0)
                if _fg_wip_need <= 0:
                    continue
                _wip_uorg_src = float(ni.get(src_nid, {}).get("qty", 1) or 1)
                _raw_qpus_wip: dict = {}
                for raw_nid, e2 in wip_in.get(src_nid, []):
                    if raw_nid in chain_raws:
                        need2 = float(e2.get("need_lbs", 0) or 0)
                        if need2 > 0 and _wip_uorg_src > 0:
                            _raw_qpus_wip[raw_nid] = need2 / _wip_uorg_src  # RAW lbs per WIP unit
                # Store per WO for batch-floor distribution; dedup key is (fg_nid, wip_item)
                _wip_wo_entry = (src_nid, w, _fg_wip_need, _raw_qpus_wip)
                _wip_item_accum.setdefault(fg_nid, {}).setdefault(
                    _wip_item, []).append(_wip_wo_entry)

    # â"€â"€ Collapse per-item WIP accumulators â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # For each (FG, WIP item): add ONE lpc to fg_raw_qpu (the item-level demand),
    # then distribute freed WIP across WOs proportionally by weight for fg_wip_src_map.
    for fg_nid, item_dict in _wip_item_accum.items():
        qty = orig_qty.get(fg_nid, 1)
        for wip_item, wo_entries in item_dict.items():
            if not wo_entries or qty <= 0:
                continue
            # All WOs for the same item have the same need_lbs  -  use the first.
            fg_wip_need = wo_entries[0][2]
            if fg_wip_need <= 0:
                continue
            # Average RAW qpu per WIP unit across all WOs (same BOM â†’ same value).
            all_raw_nids = set()
            for _, _, _, rq in wo_entries:
                all_raw_nids |= rq.keys()
            for raw_nid in all_raw_nids:
                qpu_vals = [rq[raw_nid] for _, _, _, rq in wo_entries if raw_nid in rq]
                avg_qpu  = sum(qpu_vals) / len(qpu_vals) if qpu_vals else 0.0
                lpc = avg_qpu * (fg_wip_need / qty)
                if lpc > 0:
                    fg_raw_qpu[fg_nid][raw_nid] = (
                        fg_raw_qpu[fg_nid].get(raw_nid, 0) + lpc)
            # Distribute freed WIP among WOs by weight (allocation share).
            # WOs with w=0 get no freed WIP (nothing was allocated from them).
            total_w = sum(w for _, w, _, _ in wo_entries) or 0.0
            for wip_nid, w, _, raw_qpus in wo_entries:
                if not raw_qpus:
                    continue
                # This WO's share of the item's freed WIP demand.
                wo_share = (w / total_w) if total_w > 0 else (1.0 / len(wo_entries))
                wo_wip_need = fg_wip_need * wo_share
                if wo_wip_need > 0:
                    fg_wip_src_map.setdefault(fg_nid, []).append(
                        (wip_nid, wo_wip_need, raw_qpus))

    def compute_demand(qty_map):
        """Î»-weighted demand: demand[fg][raw] = qty Ã -  qpu Ã -  Î»"""
        d = {}
        for fg_nid in chain_fgs:
            d[fg_nid] = {}
            qty = qty_map.get(fg_nid, 0)
            lam = fg_lam[fg_nid]
            for raw_nid, qpu in fg_raw_qpu.get(fg_nid, {}).items():
                d[fg_nid][raw_nid] = qty * qpu * lam
        return d

    # Baseline demand (before any changes)
    orig_demand = compute_demand(orig_qty)

    # New UORG after cuts (and any Type 2 dial-ups passed in changes)
    new_demand = compute_demand(new_qty)

    # â"€â"€ Step 3: Re-allocate RAW supply by new Î»-weighted demand â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # For each RAW: each FG's share = its_demand / total_demand Ã -  pool
    # Pool is FIXED  -  only fractions change.
    fg_feas_new  = {}
    new_edge_w   = {}

    # â"€â"€ Step 3: Priority-queue allocation of freed demand â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # The cut WO reduces its Î»-weighted demand on shared RAW ingredients.
    # The freed demand capacity is awarded to SHORT FGs in PRESSURE ORDER  - 
    # highest pressure first, filled to capacity, then overflow to next.
    #
    # This matches NF Lagrangian behavior: the highest-Î» FG acts as the
    # strongest demand sink and pulls supply preferentially.
    # Only FGs that are SHORT (feas_pct < 100% and have SOs) are beneficiaries.
    # Non-short FGs keep their original allocation  -  they don't gain.
    #
    # Algorithm per RAW ingredient:
    #   1. Cut WOs give back their demand reduction as "freed_lbs"
    #   2. Sort short FGs by pressure descending
    #   3. Each short FG claims min(need_gap, remaining_freed)
    #   4. Non-short FGs are unchanged

    fg_feas_new = {}
    new_edge_w  = {}

    # Identify which FGs are being cut (demand decreases)
    cut_fgs = {nid for nid in changes if nid in chain_fgs
               and new_qty.get(nid, 0) < orig_qty.get(nid, 1)}

    # Helper functions used in WIP absorption AND beneficiary sorting  -  must be
    # defined before Stage B (WIP cascade) which calls _effective_demand at line ~2749.
    def _so_short(fg):
        """SO-based demand gap: so_shortage field, then _so_demand_windowed as fallback."""
        v = float(ni[fg].get("so_shortage", 0) or 0)
        if v > 0:
            return v
        return float(ni[fg].get("_so_demand_windowed", ni[fg].get("shortage", 0)) or 0)

    def _effective_demand(fg):
        """SO demand + weak forecast contribution.  Used for beneficiary prioritisation."""
        return _so_short(fg) + FORECAST_LAMBDA_BOOST * float(ni[fg].get("fcst_demand", 0) or 0)

    # â"€â"€ WIP cascade pre-computation â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # When a FG WO is cut, any WIP WO feeding it now has excess production.
    # That excess no longer needs its raw materials  -  they're freed for short FGs.
    # â"€â"€ Freed supply: BOM explosion of physically freed feasible production â"€â"€â"€â"€â"€â"€
    # Model: freed_cases = max(0, feas_qty - cut_to)
    # Only feasible production consumes components; infeasible demand was never
    # drawing ingredients so cutting it releases nothing physically.
    # Break freed_cases into all base-level components using fg_raw_qpu, which
    # already includes both direct FGâ†’RAW connections and through-WIP BOM paths.
    # No WIP cascade: demand changes do NOT propagate up through WIP nodes.
    # The cut WO's lambda is effectively zeroed  -  it no longer competes  -  and the
    # freed component supply is redistributed via the existing Î»-weighted model.

    wip_fg_coverage: dict = {}   # minimal build  -  needed for WIP node annotation only
    for fg_nid in chain_fgs:
        for src_nid, e in fg_in.get(fg_nid, []):
            if src_nid in set(chain_wips):
                w = float(e.get("weight", 0) or 0)
                if w > 0:
                    wip_fg_coverage.setdefault(src_nid, []).append((fg_nid, w))

    direct_freed: dict = {}
    direct_freed_source: dict = {}
    wip_freed: dict = {}
    wip_freed_source: dict = {}
    wip_cascade_details: dict = {}
    wip_excess_units: dict = {}
    _wip_nid_to_raw_freed: dict = {}

    for cut_fg in cut_fgs:
        feas_pct    = float(ni.get(cut_fg, {}).get("feas_pct", 100) or 100)
        actual_prod = orig_qty.get(cut_fg, 0) * (feas_pct / 100.0)
        new_q       = new_qty.get(cut_fg, orig_qty.get(cut_fg, 0))
        freed_cases = max(0.0, actual_prod - new_q)
        if freed_cases < 0.01:
            continue
        qty_fg     = orig_qty.get(cut_fg, 0)
        wo_label   = str(ni.get(cut_fg, {}).get('wo_num', '')).replace('.0', '')
        desc_label = (ni.get(cut_fg, {}).get('desc', '') or '')[:24]

        # â"€â"€ Freed supply: re-derive from cut FG's own edges only â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
        # Use edges in fg_in[cut_fg] directly rather than pre-built fg_raw_direct /
        # fg_wip_src_map, which are contaminated by sibling-chain WIP WOs pulled
        # into chain_wips when visited was expanded.  Scope rules:
        #   â€¢ Direct FGâ†’RAW: need_lbs > 0 only (no _fg_bom fallback  -  fallback
        #     values are derived from pool-level data and are wildly inflated).
        #   â€¢ WIP cascade: only WIP WOs in _cut_fg_wips (snapshotted before sibling
        #     expansion)  -  excludes shared-pool WIP WOs from other FG chains.

        # Direct FGâ†’RAW (need_lbs > 0 only)
        for src_nid, e in fg_in.get(cut_fg, []):
            if src_nid not in set(chain_raws):
                continue
            need = float(e.get('need_lbs', 0) or 0)
            if need <= 0 or qty_fg <= 0:
                continue
            qpu       = need / qty_fg
            freed_amt = freed_cases * qpu
            direct_freed[src_nid] = direct_freed.get(src_nid, 0.0) + freed_amt
            if freed_amt >= 0.5:
                direct_freed_source.setdefault(src_nid, []).append({
                    'wo_num': wo_label, 'desc': desc_label,
                    'lbs':    round(freed_amt, 1),
                })

        # WIP cascade  -  only this cut FG's own WIP WOs (pre-sibling snapshot)
        for src_nid, e in fg_in.get(cut_fg, []):
            if src_nid not in _cut_fg_wips:
                continue
            wip_need = float(e.get('need_lbs', 0) or 0)
            if wip_need <= 0 or qty_fg <= 0:
                continue
            wip_uorg = float(ni.get(src_nid, {}).get('qty', 0) or 0)
            if wip_uorg <= 0:
                continue
            freed_wip_lbs = freed_cases * (wip_need / qty_fg)
            batch_mult    = float(ni.get(src_nid, {}).get('batch_multiple', 0) or 0)
            if batch_mult > 0:
                complete_batches    = math.floor(freed_wip_lbs / batch_mult)
                effective_freed_wip = complete_batches * batch_mult
            else:
                effective_freed_wip = freed_wip_lbs

            if effective_freed_wip < 0.01:
                continue

            wip_wo_label = str(ni.get(src_nid, {}).get('wo_num', '')).replace('.0', '')
            wip_desc     = (ni.get(src_nid, {}).get('desc', '') or '')[:20]
            for raw_nid, e2 in wip_in.get(src_nid, []):
                if raw_nid not in set(chain_raws):
                    continue
                raw_need = float(e2.get('need_lbs', 0) or 0)
                if raw_need <= 0:
                    continue
                freed_raw = effective_freed_wip * (raw_need / wip_uorg)
                if freed_raw < 0.01:
                    continue
                wip_freed[raw_nid] = wip_freed.get(raw_nid, 0.0) + freed_raw
                if freed_raw >= 0.5:
                    wip_freed_source.setdefault(raw_nid, []).append({
                        'wo_num': wip_wo_label, 'desc': wip_desc,
                        'lbs':    round(freed_raw, 1),
                    })
                _wip_nid_to_raw_freed.setdefault(src_nid, {})[raw_nid] = (
                    _wip_nid_to_raw_freed.get(src_nid, {}).get(raw_nid, 0.0) + freed_raw)

    # Track exactly where freed supply lands: {beneficiary_fg_nid: {cs, comps}}
    claims_per_fg: dict = {}
    comp_redistribution: dict = {}  # {raw_nid: {label, freed_lbs, freed_from, allocations, unclaimed_lbs}}
    cut_fg_eids: set = set()        # edge IDs belonging to cut FGs -- suppress _freed flag in annotation

    # Identify short FGs  -  only FGs with unfilled SO demand are beneficiaries.
    # Sort priority:
    #   1. SO shortage qty descending  -  the more SOs are unfilled, the higher priority
    #   2. Lagrangian pressure descending  -  tie-break by OP's computed pressure
    #   3. Feasibility ascending  -  least feasible gets first shot
    # (_so_short and _effective_demand are defined earlier, before Stage B.)

    short_fgs_sorted = sorted(
        [fg for fg in chain_fgs
         if fg not in cut_fgs
         and float(ni[fg].get("feas_pct", 0) or 0) < 99.5
         and _effective_demand(fg) > 0.5],
        key=lambda fg: (
            # Primary: effective demand (SO shortage + weak forecast)  -  most unfilled first
            -_effective_demand(fg),
            # Secondary: Lagrangian pressure (already includes forecast boost)
            -float(fg_lam.get(fg, 0)),
            # Tertiary: feasibility  -  least feasible first
             float(ni[fg].get("feas_pct", 100) or 100),
        )
    )

    for raw_nid in chain_raws:
        pool = raw_pool.get(raw_nid, 0)
        if pool <= 0:
            continue

        # Freed supply = direct FGâ†’RAW freed (Stage A) + WIP cascade freed (Stage B).
        # Stage A uses DIRECT connections only (no through-WIP).
        # Stage B uses WIP excess Ã -  qpu[WIPâ†’RAW] computed above.
        # The split prevents double-counting the through-WIP path.
        # Cap at pool size: when a WO was infeasible (feas < 100%), demand > actual pool
        # allocation, so demand-delta can exceed the total pool.  Can't free more than exists.
        freed_lbs = min(
            direct_freed.get(raw_nid, 0.0) + wip_freed.get(raw_nid, 0.0),
            pool   # hard cap  -  never display more freed than what is in the pool
        )

        if freed_lbs < 0.01:
            # Nothing freed  -  FG cuts were on paper only, or no WIP excess
            continue

        # Build per-component redistribution entry
        _raw_uom = (ni.get(raw_nid, {}).get('uom') or 'LB').strip().upper()
        _rf = [{'type': 'cut', **_s} for _s in direct_freed_source.get(raw_nid, [])]
        _rf += [{'type': 'wip', **_s} for _s in wip_freed_source.get(raw_nid, [])]
        comp_redistribution[raw_nid] = {
            'item':        ni.get(raw_nid, {}).get('item') or raw_nid,
            'label':       (ni.get(raw_nid, {}).get('label') or
                            raw_nid.replace('RAW_', '').replace('_', ' ')),
            'freed_lbs':   round(freed_lbs, 1),
            'uom':         _raw_uom,
            'freed_from':  _rf,
            'allocations': [],
        }

        # Award freed supply to short FGs in pressure order.
        # Any component can be reallocated if another FG's BOM uses it (qpu > 0).
        # If no short FG needs it (qpu = 0 for all), it stays in the pool as orphaned supply.
        remaining_freed = freed_lbs
        for fg_nid in short_fgs_sorted:
            if remaining_freed < 0.01:
                break
            qpu      = fg_raw_qpu.get(fg_nid, {}).get(raw_nid, 0)
            if qpu <= 0:
                continue
            qty_fg   = new_qty.get(fg_nid, orig_qty.get(fg_nid, 0))
            need_lbs = qty_fg * qpu

            # How much of this RAW does this FG currently get?
            orig_feas_fg = float(ni[fg_nid].get("feas_pct", 0) or 0) / 100
            cur_alloc    = need_lbs * orig_feas_fg   # lbs currently allocated
            gap_lbs      = max(0.0, need_lbs - cur_alloc)   # lbs still short

            if gap_lbs < 0.01:
                continue  # already fully covered  -  skip

            # Claim as much of the freed pool as needed to close the gap
            claim = min(gap_lbs, remaining_freed)
            remaining_freed -= claim

            # Record what this beneficiary claimed and from which component
            if claim > 0.01:
                raw_label = (ni.get(raw_nid, {}).get("label") or
                             raw_nid.replace("RAW_", "").replace("_", " "))
                rec = claims_per_fg.setdefault(fg_nid, {"cs": 0.0, "comps": {}})
                rec["cs"] += claim / qpu if qpu > 0 else 0
                rec["comps"][raw_label] = rec["comps"].get(raw_label, 0.0) + claim
                # Per-component redistribution tracking
                if raw_nid in comp_redistribution:
                    _fn = ni.get(fg_nid, {})
                    _feas_before_alloc = round(orig_feas_fg * 100, 1)
                    _feas_after_alloc  = round(
                        min(1.0, (cur_alloc + claim) / need_lbs) * 100 if need_lbs > 0
                        else orig_feas_fg * 100, 1)
                    comp_redistribution[raw_nid]['allocations'].append({
                        'fg_nid':      fg_nid,
                        'wo_num':      str(_fn.get('wo_num', '')).replace('.0', ''),
                        'fg':          _fn.get('fg', ''),
                        'desc':        (_fn.get('desc', '') or '')[:28],
                        'lbs':         round(claim, 1),
                        'cs':          round(claim / qpu if qpu > 0 else 0, 1),
                        'feas_before': _feas_before_alloc,
                        'feas_after':  _feas_after_alloc,
                    })

            new_alloc = cur_alloc + claim
            new_feas  = min(1.0, new_alloc / need_lbs) if need_lbs > 0 else orig_feas_fg

            # Record feasibility improvement (take minimum across all binding RAWs)
            if fg_nid not in fg_feas_new:
                fg_feas_new[fg_nid] = new_feas
            else:
                fg_feas_new[fg_nid] = min(fg_feas_new[fg_nid], new_feas)

            # Update edge weights to show the increased allocation.
            # When frac_orig > 0: scale existing weight proportionally.
            # When frac_orig = 0: WO was fully infeasible  -  set directly to frac_new
            # (orig_w is 0.0 from the RED zero-allocation edge, so scaling is meaningless).
            frac_orig = orig_feas_fg
            frac_new  = new_feas
            for src_nid, e in fg_in.get(fg_nid, []):
                eid = e["id"]
                orig_w = float(e.get("weight", 0) or 0)
                if src_nid == raw_nid:
                    if frac_orig > 0:
                        new_edge_w[eid] = round(min(orig_w * frac_new / frac_orig, 1.0), 4)
                    else:
                        new_edge_w[eid] = round(min(frac_new, 1.0), 4)
                elif src_nid in chain_wips:
                    for rn2, e2 in wip_in.get(src_nid, []):
                        if rn2 == raw_nid:
                            orig_w2 = float(e2.get("weight", 0) or 0)
                            if frac_orig > 0:
                                new_edge_w[e2["id"]] = round(
                                    min(orig_w2 * frac_new / frac_orig, 1.0), 4)
                            else:
                                new_edge_w[e2["id"]] = round(min(frac_new, 1.0), 4)

        # Update cut FG edge weights -- preserve 100% fill for valid cuts.
        # A valid cut has new_q <= orig_actual: supply was already covering this level,
        # so the WO runs at 100% feas at its new (lower) UORG.
        for cut_fg in cut_fgs:
            qpu   = fg_raw_qpu.get(cut_fg, {}).get(raw_nid, 0)
            if qpu <= 0: continue
            orig_q        = orig_qty.get(cut_fg, 0)
            new_q         = new_qty.get(cut_fg, orig_q)
            orig_feas_cut = float(ni.get(cut_fg, {}).get("feas_pct", 0) or 0) / 100.0
            orig_actual   = orig_q * orig_feas_cut
            if new_q <= orig_actual + 0.5:
                new_feas_cut = 1.0                     # supply covers new UORG fully
            else:
                new_feas_cut = (orig_actual / new_q) if new_q > 0 else 0.0
            for src_nid, e in fg_in.get(cut_fg, []):
                eid = e["id"]
                cut_fg_eids.add(eid)
                if src_nid == raw_nid:
                    new_edge_w[eid] = round(min(1.0, new_feas_cut), 4)
                elif src_nid in chain_wips:
                    for rn2, e2 in wip_in.get(src_nid, []):
                        if rn2 == raw_nid:
                            cut_fg_eids.add(e2["id"])
                            new_edge_w[e2["id"]] = round(min(1.0, new_feas_cut), 4)

    # Compute unclaimed remainder for each freed component
    for _cr in comp_redistribution.values():
        _alloc_sum = sum(a['lbs'] for a in _cr['allocations'])
        _cr['unclaimed_lbs'] = round(max(0.0, _cr['freed_lbs'] - _alloc_sum), 1)

    # Guarantee correct feasibility for cut FGs (set per-RAW above; needs post-loop final).
    # Valid cut (new_q <= orig_actual): supply already covered it -> 100% feas.
    # Partial cut (new_q > orig_actual): still infeasible -> orig_actual / new_q.
    for _cut_fg in cut_fgs:
        _orig_q_cf  = orig_qty.get(_cut_fg, 0)
        _new_q_cf   = new_qty.get(_cut_fg, _orig_q_cf)
        _feas_cf    = float(ni.get(_cut_fg, {}).get('feas_pct', 0) or 0) / 100.0
        _actual_cf  = _orig_q_cf * _feas_cf
        if _new_q_cf <= _actual_cf + 0.5:
            fg_feas_new[_cut_fg] = 1.0
        elif _new_q_cf > 0:
            fg_feas_new[_cut_fg] = _actual_cf / _new_q_cf

    # Flag when freed supply doesn't reach any short SO  -  still show the cascade
    # so the planner can see the full supply delta; summary will say "no improvement".
    total_claimed = sum(data.get("cs", 0) for data in claims_per_fg.values())
    _no_benefit = (total_claimed < 0.5 and bool(cut_fgs))

    # Fill in unchanged FGs with original feasibility
    for fg_nid in chain_fgs:
        if fg_nid not in fg_feas_new:
            fg_feas_new[fg_nid] = float(ni[fg_nid].get("feas_pct", 0) or 0) / 100

    # â"€â"€ Supply edges to freed FG WOs  -  pre-populate new_edge_w so canvas draws them â"€â"€
    # SUPPLY_TO_FG / WIP_TO_FG edges reaching FG WOs whose feas improved must appear
    # in new_edge_w â†’ freed_edge_ids â†’ drawn as amber in cascade.
    # Use new_feas as the weight (stays 0..1, proportional to actual coverage).
    for fg_nid in chain_fgs:
        orig_f = float(ni[fg_nid].get("feas_pct", 0) or 0) / 100.0
        new_f  = fg_feas_new.get(fg_nid, orig_f)
        if new_f <= orig_f + 0.005:
            continue  # unchanged  -  skip
        for src_nid, e in fg_in.get(fg_nid, []):
            eid = e.get("id", "")
            if eid and eid not in new_edge_w:
                new_edge_w[eid] = round(new_f, 4)

    # â"€â"€ Step 3b: Identify redirect type per beneficiary FG â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # Ghost-blocked WOs have a GHOST_WIP or GHOST_RAW edge with need_lbs > 0,
    # meaning a required ingredient has zero supply anywhere (no OH, no PO, no WO).
    # No cut of any other WO can create that ingredient, so feasibility cannot
    # improve  -  suppress any redirect suggestion for them.
    _whatif_ghost_blocked: set = set()
    for _gfg in chain_fgs:
        for _gsrc, _ge in fg_in.get(_gfg, []):
            if ni.get(_gsrc, {}).get('type') in ('GHOST_WIP', 'GHOST_RAW'):
                if float(_ge.get('need_lbs', 0) or 0) > 0:
                    _whatif_ghost_blocked.add(_gfg)
                    break

    for _gfg in _whatif_ghost_blocked:
        fg_feas_new[_gfg] = 0.0

    # Triage is R1-only: do not suggest any cuts or feasibility increases.
    # Redirect type analysis is suppressed  -  WIP constraints cannot be resolved
    # by freeing RAW from other FG WOs (WIP only comes from its own chain).
    redirect_type = {}

    # â"€â"€ Step 5: SO fill from new feasibility (through FG_STOCK pool) â"€â"€â"€â"€â"€â"€â"€â"€
    # Flow: FG_WO â†’ FG_STOCK (pool) â†’ SO (FIFO by ship_dt).
    # fg_out now contains FG_TO_STOCK edges; stock_so_map has STOCK_TO_SO edges.
    so_fill_orig = {}   # FIFO fill using original (pre-cut) pool  -  for SO-loss guard
    so_fill_new  = {}   # FIFO fill using post-cut pool  -  for delta annotation

    # Invert fg_out to get stock_nid â†’ [(fg_nid, FG_TO_STOCK_edge)]
    fg_stock_feeders: dict = {}
    for fg_nid, stock_pairs in fg_out.items():
        for stock_nid, ft_edge in stock_pairs:
            fg_stock_feeders.setdefault(stock_nid, []).append((fg_nid, ft_edge))

    for stock_nid, feeders in fg_stock_feeders.items():
        stock_n   = ni.get(stock_nid, {})
        oh_init   = float(stock_n.get('oh_initial', 0) or 0)
        orig_pool = oh_init
        new_pool  = oh_init
        for fg_nid, ft_edge in feeders:
            adj_q    = new_qty.get(fg_nid, 0)
            new_f    = fg_feas_new.get(fg_nid, 0)
            orig_q   = orig_qty.get(fg_nid, adj_q)
            orig_f   = float(ni[fg_nid].get('feas_pct', 0) or 0) / 100.0
            orig_pool += orig_q * orig_f
            new_pool  += adj_q  * new_f
            orig_prod  = orig_q * orig_f
            new_prod   = adj_q  * new_f
            # Weight = ratio of new to orig production  -  cap at 3.0 to prevent splotch
            new_edge_w[ft_edge['id']] = round(min(3.0, new_prod / max(orig_prod, 0.1)), 4)

        so_order = sorted(stock_so_map.get(stock_nid, []),
                          key=lambda x: ni.get(x[0], {}).get('ship_dt', '9999'))

        # Fill SOs from original pool (needed to detect if any SO loses fill)
        avail_orig = orig_pool
        for so_nid, _ in so_order:
            need = float(ni.get(so_nid, {}).get('qty', 0) or 0)
            give = min(avail_orig, need)
            so_fill_orig[so_nid] = give
            avail_orig -= give

        # Fill SOs from post-cut pool (for delta annotation and edge weights)
        avail_new = new_pool
        for so_nid, e in so_order:
            need = float(ni.get(so_nid, {}).get('qty', 0) or 0)
            give = min(avail_new, need)
            so_fill_new[so_nid] = give
            avail_new -= give
            new_edge_w[e['id']] = round(give / need, 4) if need > 0 else 0.0

    # â"€â"€ SO-loss guard â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # A cut is INVALID if any SO in the chain loses fill  -  even one case.
    # This catches the case where a "surplus" WO is actually the sole supplier
    # of a SO: cutting it would zero out that SO's fill.
    # Uses so_fill_new from the FG_STOCK pool computation above.
    _so_turned_red = []
    for _stock_nid, _so_pairs in stock_so_map.items():
        for _so_nid, _e_so in _so_pairs:
            _so_n      = ni.get(_so_nid, {})
            _need      = float(_so_n.get('qty', 0) or 0)
            # Use pool-computed original fill (not filled_qty from node, which may be 0/stale)
            _orig_fill = so_fill_orig.get(_so_nid, float(_so_n.get('filled_qty', 0) or 0))
            _new_fill  = so_fill_new.get(_so_nid, _orig_fill)
            if _new_fill < _orig_fill - 0.5:   # any fill reduction = invalid
                _so_turned_red.append({
                    'so_num':   _so_n.get('so_num', _so_nid),
                    'item':     _so_n.get('item', ''),
                    'desc':     (_so_n.get('desc', '') or '')[:30],
                    'need':     round(_need, 1),
                    'was_fill': round(_orig_fill, 1),
                    'now_fill': round(_new_fill, 1),
                })
    if _so_turned_red:
        return jsonify({
            'nodes': [], 'edges': [], 'changes': changes, 'focus': focus, 'total': 0,
            'bad_cut': True,
            'so_turned_red': _so_turned_red,
            'note': 'Cut rejected  -  one or more SOs would lose fill. No SO may lose supply from a valid cut.',
            'summary': {
                'fgs_gain': 0, 'fgs_lose': 0, 'so_gain': 0, 'so_lose': 0,
                'short_resolved': 0, 'wo_gains': [], 'dial_up_suggestions': [],
                'cut_wos': list(changes.keys()), 'flow_trace': [], 'freed_cs': {},
                'wip_cascade_cuts': [], 'comp_redistribution': [], 'wip_cascade': [],
            },
        })

    # â"€â"€ Safety stock guard â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # After a cut, remaining FG supply = FG OH + new_feasible_production.
    # That remainder must cover safety stock after SO demand is met.
    # If a proposed cut would eat into safety stock, reject it and return the
    # safe floor so the UI can snap the input to the allowed minimum.
    _ss_violations = []
    for _cut_nid in cut_fgs:
        _cn        = ni.get(_cut_nid, {})
        _safe_stk  = float(_cn.get('safe_stock', 0) or 0)
        if _safe_stk <= 0:
            continue
        _fg_oh_v   = float(_cn.get('fg_oh', 0) or 0)
        _win_dem_v = float(_cn.get('_so_demand_windowed', 0) or 0)
        _new_q_v   = new_qty.get(_cut_nid, 0)
        _new_feas  = fg_feas_new.get(_cut_nid, float(_cn.get('feas_pct', 100) or 100) / 100.0)
        _new_prod  = _new_q_v * _new_feas
        # Remaining after SO fill = OH + new production - SO demand (floored at 0)
        _remaining = _fg_oh_v + _new_prod - _win_dem_v
        if _remaining < _safe_stk - 0.5:
            # Compute the minimum UORG that keeps remaining >= safe_stock
            # new_prod_needed = safe_stock + win_dem - fg_oh
            # new_uorg_floor  = new_prod_needed / new_feas  (at current feas)
            _prod_needed = max(0.0, _safe_stk + _win_dem_v - _fg_oh_v)
            _uorg_floor  = (_prod_needed / _new_feas) if _new_feas > 0 else _prod_needed
            _ss_violations.append({
                'nid':         _cut_nid,
                'wo_num':      str(_cn.get('wo_num', '')).replace('.0', ''),
                'fg':          _cn.get('fg', ''),
                'desc':        (_cn.get('desc', '') or '')[:30],
                'safe_stock':  round(_safe_stk, 1),
                'fg_oh':       round(_fg_oh_v, 1),
                'new_prod':    round(_new_prod, 1),
                'remaining':   round(_remaining, 1),
                'uorg_floor':  round(_uorg_floor, 1),
            })
    if _ss_violations:
        return jsonify({
            'nodes': [], 'edges': [], 'changes': changes, 'focus': focus, 'total': 0,
            'bad_cut': True,
            'ss_violations': _ss_violations,
            'note': 'Cut rejected -- would drop FG inventory below safety stock.',
            'summary': {
                'fgs_gain': 0, 'fgs_lose': 0, 'so_gain': 0, 'so_lose': 0,
                'short_resolved': 0, 'wo_gains': [], 'dial_up_suggestions': [],
                'cut_wos': list(changes.keys()), 'flow_trace': [], 'freed_cs': {},
                'wip_cascade_cuts': [], 'comp_redistribution': [], 'wip_cascade': [],
            },
        })

    # â"€â"€ Step 5b: build inverse-lookup tables for cascade-trace tooltips â"€â"€â"€â"€â"€â"€
    # fg_freed_gains[fg_nid] = list of {comp, lbs, cs, feas_before, feas_after}
    # from comp_redistribution  -  what each beneficiary FG received from freed RAW.
    fg_freed_gains: dict = {}
    for _cr_raw_nid, _cr in comp_redistribution.items():
        _cr_label = (ni.get(_cr_raw_nid, {}).get('desc') or
                     ni.get(_cr_raw_nid, {}).get('item', ''))[:22]
        _cr_item  = ni.get(_cr_raw_nid, {}).get('item', '')
        for _al in _cr.get('allocations', []):
            _al_fg = _al.get('fg_nid')
            if _al_fg is None:
                continue
            fg_freed_gains.setdefault(_al_fg, []).append({
                'comp':       _cr_label,
                'item':       _cr_item,
                'uom':        _cr.get('uom', 'LB'),
                'lbs':        round(_al.get('lbs', 0) or 0, 1),
                'cs':         round(_al.get('cs', 0) or 0, 1),
                'feas_before': round(_al.get('feas_before', 0) or 0, 1),
                'feas_after':  round(_al.get('feas_after', 0) or 0, 1),
            })

    # fg_wip_gains[fg_nid] = list of {wip_label, wip_units, delta_cases, feas_before, feas_after}
    # from wip_cascade_details absorbed_by  -  FGs that absorbed freed WIP units.
    fg_wip_gains: dict = {}
    for _wg_wip_nid, _wcd in wip_cascade_details.items():
        _wg_label = (ni.get(_wg_wip_nid, {}).get('desc') or
                     ni.get(_wg_wip_nid, {}).get('item', ''))[:22]
        _wg_wo    = str(ni.get(_wg_wip_nid, {}).get('wo_num', '')).replace('.0', '')
        for _ab in _wcd.get('absorbed_by', []):
            _ab_fg = _ab.get('fg')
            if _ab_fg is None:
                continue
            fg_wip_gains.setdefault(_ab_fg, []).append({
                'wip':         _wg_label,
                'wo_num':      _wg_wo,
                'wip_units':   round(_ab.get('wip_units', 0) or 0, 1),
                'delta_cases': round(_ab.get('delta_cases', 0) or 0, 1),
                'feas_before': round(_ab.get('feas_before', 0) or 0, 1),
                'feas_after':  round(_ab.get('feas_after', 0) or 0, 1),
            })

    # â"€â"€ Step 6: annotate nodes and edges with before/after/delta â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    updated_nodes = []
    for nid in visited:
        if nid not in ni: continue
        n = dict(ni[nid])
        ntype = n.get("type","")

        if ntype == "FG_WO":
            orig_feas  = float(n.get("feas_pct", 0) or 0) / 100
            new_feas   = fg_feas_new.get(nid, orig_feas)
            adj_qty    = new_qty.get(nid, orig_qty.get(nid, 0))
            orig_q     = orig_qty.get(nid, adj_qty)
            orig_short = float(n.get("so_shortage", n.get("shortage", 0)) or 0)
            # Estimate total SO demand: shortage already open + what was being produced
            so_demand  = float(n.get("so_shortage", 0) or 0) + orig_feas * orig_q
            # Two-pressure rule: a deliberate cut resets the target to adj_qty.
            # The cut WO fills adj_qty / adj_qty = 100% of its new target  -  not short.
            # Without this cap, cutting a green WO from 1000 â†’ 200 would falsely
            # show 800 cs of shortage even though it's fully filling its new ask.
            if nid in cut_fgs:
                so_demand = min(so_demand, adj_qty)
            new_fill   = new_feas * adj_qty
            new_short  = max(0.0, so_demand - new_fill)
            n["_before_qty"]    = orig_q
            n["_after_qty"]     = adj_qty
            n["_before_feas"]   = round(orig_feas * 100, 1)
            n["_after_feas"]    = round(new_feas  * 100, 1)
            n["_delta_feas"]    = round((new_feas - orig_feas) * 100, 1)
            n["_before_short"]  = round(orig_short, 1)
            n["_after_short"]   = round(new_short, 1)
            n["_delta_short"]   = round(new_short - orig_short, 1)
            n["_delta_cs"]      = round(new_fill - orig_feas * orig_q, 1)
            n["_cut"]           = nid in changes and adj_qty < orig_q
            n["_freed"]         = nid not in changes and n["_delta_feas"] > 0.5
            n["_reduced"]       = nid in changes

            # Batch-aware cut target: windowed SO demand rounded UP to the nearest
            # valid batch (don't underfill committed SOs; excess rounds to safety stock).
            # Defaults to batch_multiple=1 / batch_min=0 if OP-GUI doesn't write those fields.
            fg_batch_mult = float(n.get("batch_multiple", 1) or 1)
            fg_batch_min  = float(n.get("batch_min",      0) or 0)
            win_dem = float(n.get("_so_demand_windowed", 0) or 0)
            if win_dem > 0 and orig_q > win_dem + 0.5:
                n["_batch_cut_target"] = _batch_ceil(win_dem, fg_batch_mult, fg_batch_min)

            # Dial-up suggestions and redirect-type claims removed.
            # WIP constraints can only be resolved via their own WIP WO chain  - 
            # freeing RAW from another FG WO cannot create the missing WIP.

            # â"€â"€ Cascade-trace tooltips â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
            if nid in cut_fgs:
                # BOM-level demand freed by this cut: show per-component lbs/units.
                # Direct RAW: use edge need_lbs directly (not fg_raw_qpu which uses
                #   allocation-weights and can give misleadingly small numbers).
                # WIP: compute freed WIP units, then cascade down to RAW ingredients
                #   using physical BOM (need_lbs/wip_uorg)  -  guarantees correct units.
                _bom_delta = []
                _delta_cases_cut = round(orig_q - adj_qty, 1)
                _bd_shown_raws: set = set()   # avoid duplicating a raw across direct+cascade
                _bd_wip_seen: dict = {}       # {wip_item: {need, wo_nums, desc, batch_multiple}}

                for _bd_src, _bd_e in fg_in.get(nid, []):
                    if _bd_src in chain_raws:
                        # Direct SUPPLY_TO_FG edge  -  use edge's own need_lbs
                        _bd_need_direct = float(_bd_e.get("need_lbs", 0) or 0)
                        if _bd_need_direct > 0 and orig_q > 0:
                            _bd_lbs = round(_delta_cases_cut * _bd_need_direct / orig_q, 1)
                            if _bd_lbs >= 0.5:   # only show if at least half a unit
                                _bd_shown_raws.add(_bd_src)
                                _bom_delta.append({
                                    'label': (ni.get(_bd_src, {}).get('desc') or
                                              ni.get(_bd_src, {}).get('item', ''))[:24],
                                    'item':  ni.get(_bd_src, {}).get('item', ''),
                                    'lbs':   _bd_lbs,
                                    'uom':   (ni.get(_bd_src, {}).get('uom') or 'LB').strip().upper(),
                                    'type':  'RAW',
                                })
                    elif _bd_src in chain_wips:
                        # Group by WIP item so 8 WOs for the same item don't each
                        # claim the full freed amount.  need_lbs on a WIPâ†’FG edge is
                        # the FG's TOTAL demand for that WIP item  -  not per-WO.
                        _bd_item = ni.get(_bd_src, {}).get('item', _bd_src)
                        _bd_need_lbs = float(_bd_e.get("need_lbs", 0) or 0)
                        if _bd_item not in _bd_wip_seen:
                            _bd_wip_seen[_bd_item] = {
                                'need': _bd_need_lbs,
                                'wo_nums': [],
                                'desc': (ni.get(_bd_src, {}).get('desc') or
                                         ni.get(_bd_src, {}).get('item', ''))[:24],
                                'batch_multiple': float(ni.get(_bd_src, {}).get('batch_multiple', 0) or 0),
                            }
                        _bd_wo = str(ni.get(_bd_src, {}).get('wo_num', '')).replace('.0', '')
                        if _bd_wo and _bd_wo not in _bd_wip_seen[_bd_item]['wo_nums']:
                            _bd_wip_seen[_bd_item]['wo_nums'].append(_bd_wo)

                # Emit one _bom_delta entry per WIP item (not one per WIP WO)
                for _bd_item, _bd_item_data in _bd_wip_seen.items():
                    _bd_need_i    = _bd_item_data['need']
                    _bd_desc_i    = _bd_item_data['desc']
                    _bd_wo_nums   = _bd_item_data['wo_nums']
                    _bd_batch_i   = _bd_item_data['batch_multiple']
                    if _bd_need_i > 0 and orig_q > 0:
                        _bd_wip_freed = round(_bd_need_i * _delta_cases_cut / orig_q, 1)
                    else:
                        _bd_wip_freed = 0.0
                    if _bd_wip_freed < 0.5:
                        continue
                    _bd_complete = (math.floor(_bd_wip_freed / _bd_batch_i)
                                    if _bd_batch_i > 0 else None)
                    _bom_delta.append({
                        'label':            _bd_desc_i,
                        'item':             _bd_item,
                        'wo_nums':          _bd_wo_nums,        # all contributing WOs
                        'wo_num':           _bd_wo_nums[0] if len(_bd_wo_nums) == 1 else '',
                        'units':            _bd_wip_freed,
                        'type':             'WIP',
                        'on_hand_note':     True,
                        'batch_multiple':   _bd_batch_i if _bd_batch_i > 0 else None,
                        'complete_batches': _bd_complete,
                        'partial_only':     (_bd_complete == 0) if _bd_complete is not None else False,
                    })

                if _bom_delta:
                    n['_bom_delta'] = _bom_delta

            # Beneficiary FG: what freed supply it received (RAW + WIP)
            if fg_freed_gains.get(nid):
                n['_freed_gains'] = [g for g in fg_freed_gains[nid] if (g.get('lbs') or 0) >= 0.5]
            if fg_wip_gains.get(nid):
                n['_freed_wip_gains'] = fg_wip_gains[nid]
            # Full BOM coverage for beneficiary FGs  -  shows ALL components, not just freed ones.
            # Lets planners verify that non-binding components (flour, pasta) have enough supply.
            if n.get('_freed') and not n.get('_cut'):
                _bom_status = []
                _bs_adj_qty = adj_qty or 1
                for _bs_raw, _bs_qpu in fg_raw_qpu.get(nid, {}).items():
                    if _bs_qpu <= 0:
                        continue
                    _bs_need  = _bs_adj_qty * _bs_qpu
                    _bs_pool  = raw_pool.get(_bs_raw, 0.0)
                    _bs_cov   = round(min(100.0, _bs_pool / _bs_need * 100) if _bs_need > 0 else 100.0, 1)
                    _bs_uom   = (ni.get(_bs_raw, {}).get('uom') or 'LB').strip().upper()
                    _bs_label = (ni.get(_bs_raw, {}).get('desc') or
                                 ni.get(_bs_raw, {}).get('item', ''))[:24]
                    _bom_status.append({
                        'label': _bs_label,
                        'item':  ni.get(_bs_raw, {}).get('item', ''),
                        'uom':   _bs_uom,
                        'need':  round(_bs_need, 1),
                        'avail': round(_bs_pool, 1),
                        'cov':   _bs_cov,
                    })
                if _bom_status:
                    n['_bom_status'] = sorted(_bom_status, key=lambda x: x['cov'])

        elif ntype == "WIP_WO":
            orig_feas = float(n.get("feas_pct", 0) or 0) / 100
            wip_uorg  = float(n.get("qty", 0) or 0)
            wip_actual = wip_uorg * orig_feas
            # No WIP cascade: WIP demand does not change when a downstream FG is cut.
            # The freed supply was already computed at the base-component level via BOM
            # explosion of the FG's feasible production delta.
            n["_before_demand"]   = round(wip_actual, 1)
            n["_after_demand"]    = round(wip_actual, 1)
            n["_delta_demand"]    = 0.0
            n["_before_feas"]     = round(orig_feas * 100, 1)
            n["_after_feas"]      = round(orig_feas * 100, 1)
            n["_delta_feas"]      = 0.0
            n["_wip_excess"]      = 0.0
            n["_wip_cascade_cut"] = False
            n["_reduced"]         = False

            if False:   # dead branch  -  removed cascade detail
                _raw_bk = sorted(
                    [{'label': '', 'item': '', 'lbs': 0.0}],
                    key=lambda x: -x['lbs']
                )
                if _raw_bk:
                    n['_raw_cascade_breakdown'] = _raw_bk

        elif ntype == "RAW":
            orig_pool = raw_pool.get(nid, 0)
            # Total freed = direct FG freed + WIP cascade freed (same split as freed_lbs above)
            released_lbs = direct_freed.get(nid, 0.0) + wip_freed.get(nid, 0.0)
            # Orphaned supply = freed lbs not claimed by any beneficiary FG â†’ returns to OH.
            # comp_redistribution is already computed by this point.
            _orphaned = float((comp_redistribution.get(nid) or {}).get('unclaimed_lbs', 0) or 0)
            _raw_node_uom = (n.get('uom') or 'LB').strip().upper()
            n["_pool_orig"]       = round(orig_pool, 0)
            n["_pool_remaining"]  = round(orig_pool + _orphaned, 0)
            n["_demand_released"] = round(released_lbs, 0)
            n["_freed_unit"]      = _raw_node_uom
            n["_pool_freed"]      = round(released_lbs, 0)
            n["_freed"]           = released_lbs > 0.5

            # Cascade-trace: where freed lbs were allocated
            _cr2 = comp_redistribution.get(nid)
            if _cr2 and released_lbs > 0.5:
                n['_freed_to']        = _cr2.get('allocations', [])
                n['_freed_unclaimed'] = round(_cr2.get('unclaimed_lbs', 0) or 0, 1)
                # Sources: direct FG cut vs WIP cascade (for tooltip breakdown)
                _dir_lbs = round(direct_freed.get(nid, 0.0), 1)
                _wip_lbs = round(wip_freed.get(nid, 0.0), 1)
                _freed_sources = []
                if _dir_lbs > 0.05:
                    _freed_sources.append({'label': 'direct FG cut', 'lbs': _dir_lbs})
                # Per-WIP source breakdown
                for _wip_src_nid, _wip_src_lbs in _wip_nid_to_raw_freed.items():
                    _wsl = _wip_src_lbs.get(nid, 0.0)
                    if _wsl > 0.05:
                        _wip_src_label = (
                            (ni.get(_wip_src_nid, {}).get('desc') or
                             ni.get(_wip_src_nid, {}).get('item', ''))[:20])
                        _freed_sources.append({'label': f'WIP {_wip_src_label}', 'lbs': round(_wsl, 1)})
                if _freed_sources:
                    n['_freed_sources'] = sorted(_freed_sources, key=lambda x: -x['lbs'])

        elif ntype == "FG_STOCK":
            # Pool delta = sum of delta_cs from FG_WOs feeding this stock node.
            # Deduplicate on src_nid  -  a FG WO can only contribute once even if
            # multiple edge records exist between it and this stock node.
            orig_pool = float(n.get("total_pool", 0) or 0)
            delta_pool = 0.0
            _seen_wo_nids: set = set()
            _pool_contrib: list = []
            for _fe in G["edges"]:
                if _fe["target"] != nid:
                    continue
                src = ni.get(_fe["source"], {})
                if src.get("type") != "FG_WO":
                    continue
                src_nid = _fe["source"]
                if src_nid in _seen_wo_nids:
                    continue
                _seen_wo_nids.add(src_nid)
                old_feas  = float(src.get("feas_pct", 0) or 0) / 100
                new_feas  = fg_feas_new.get(src_nid, old_feas)
                old_q     = orig_qty.get(src_nid, float(src.get("qty_planned", 0) or 0))
                new_q     = new_qty.get(src_nid, old_q)
                _d = new_feas * new_q - old_feas * old_q
                delta_pool += _d
                if abs(_d) > 0.5:
                    _pool_contrib.append({
                        'wo_num': str(src.get('wo_num', '')).replace('.0', ''),
                        'desc':   (src.get('desc') or src.get('item', ''))[:24],
                        'before': round(old_feas * old_q, 1),
                        'after':  round(new_feas * new_q, 1),
                        'delta':  round(_d, 1),
                    })
            _ss    = float(n.get("safe_stock", 0) or 0)
            _orig_rem = float(n.get("remaining", 0) or 0)
            # Net available after cut = original remaining + pool delta
            # (remaining = total_pool - SO demand, so new_remaining = remaining + delta_pool)
            _net_after = _orig_rem + delta_pool
            n["_before_pool"]    = round(orig_pool, 1)
            n["_after_pool"]     = round(orig_pool + delta_pool, 1)
            n["_delta_pool"]     = round(delta_pool, 1)
            n["_safe_stock"]     = round(_ss, 1)
            n["_net_avail_after"]= round(_net_after, 1)
            n["_net_vs_ss"]      = round(_net_after - _ss, 1)
            n["_freed"]          = delta_pool >  0.5
            n["_reduced"]        = delta_pool < -0.5
            if _pool_contrib:
                n["_pool_contributors"] = sorted(_pool_contrib, key=lambda x: -abs(x["delta"]))

        elif ntype == "SO":
            orig_fill = float(n.get("filled_qty", 0) or 0)
            new_fill  = so_fill_new.get(nid, orig_fill)
            need      = float(n.get("qty", 0) or 0)
            n["_before_fill"] = round(orig_fill, 1)
            n["_after_fill"]  = round(new_fill, 1)
            n["_delta_fill"]  = round(new_fill - orig_fill, 1)
            n["_freed"]       = new_fill > orig_fill + 0.5
            n["_reduced"]     = new_fill < orig_fill - 0.5
            n["status"] = ("GREEN" if new_fill >= need - 0.5
                           else "YELLOW" if new_fill > 0 else "RED")

        updated_nodes.append(n)

    updated_edges = []
    for e in G["edges"]:
        if e["source"] not in visited or e["target"] not in visited:
            continue
        ec = dict(e)
        orig_w = float(e.get("weight", 0) or 0)
        new_w  = new_edge_w.get(e["id"], orig_w)
        avail  = float(e.get("avail_lbs", 0) or 0)
        # If avail_lbs not on edge, estimate from RAW need or WIP capacity.
        # For SUPPLY_TO_FG/WIP edges from RAW, use need_lbs (what this FG/WIP needs)
        # NOT the full raw pool  -  using the pool Ã -  delta_weight gives delta_feas Ã -  pool
        # which is massively inflated for large pools (e.g. 237k cartons Ã -  0.066 = 15k).
        if avail <= 0:
            src_n = ni.get(e["source"],{})
            if src_n.get("type") == "RAW":
                _need_lbs = float(e.get("need_lbs", 0) or 0)
                avail = _need_lbs if _need_lbs > 0 else raw_pool.get(e["source"], 0)
            elif src_n.get("type") == "WIP_WO":
                avail = float(src_n.get("qty_planned", src_n.get("qty", 0)) or 0)
        delta_w   = new_w - orig_w
        delta_lbs = round(delta_w * avail, 1) if avail > 0 else 0.0
        # cs-level delta for FG_WOâ†’FG_STOCK, FG_STOCKâ†’SO edges
        _src_n    = ni.get(e["source"], {})
        _src_type = _src_n.get("type", "")
        _etype    = e.get("type", "")
        _delta_cs_edge = 0.0
        if _src_type == "FG_WO":
            # FG_TO_STOCK: delta = change in cases produced by this FG WO
            _src_orig_q  = orig_qty.get(e["source"], float(_src_n.get("qty_planned", _src_n.get("qty", 0)) or 0))
            _src_orig_f  = float(_src_n.get("feas_pct", 0) or 0) / 100.0
            _src_new_q   = new_qty.get(e["source"], _src_orig_q)
            _src_new_f   = fg_feas_new.get(e["source"], _src_orig_f)
            _delta_cs_edge = round(_src_new_q * _src_new_f - _src_orig_q * _src_orig_f, 1)
        elif _src_type == "FG_STOCK" and _etype == "STOCK_TO_SO":
            # STOCK_TO_SO: delta = change in SO fill quantity.
            # Use pool-simulation orig fill (so_fill_orig) not stale filled_qty from node.
            _tgt_nid     = e.get("target", "")
            _orig_fill   = so_fill_orig.get(_tgt_nid,
                           float(ni.get(_tgt_nid, {}).get("filled_qty", 0) or 0))
            _new_fill    = so_fill_new.get(_tgt_nid, _orig_fill)
            _delta_cs_edge = round(_new_fill - _orig_fill, 1)
        ec["_before_w"]   = round(orig_w, 4)
        ec["_after_w"]    = round(new_w, 4)
        ec["_delta_w"]    = round(delta_w, 4)
        ec["_delta_lbs"]  = delta_lbs          # actual lbs change on this edge
        ec["_delta_cs"]   = _delta_cs_edge     # cs change for FG-level edges
        ec["_avail_lbs"]  = round(avail, 1)
        _is_cut_fg_edge    = e["id"] in cut_fg_eids
        _src_is_cut_fg     = e["source"] in cut_fgs
        _tgt_type          = ni.get(e["target"], {}).get("type", "")
        # FG_WOâ†’FG_STOCK from a cut FG: pool shrinks  -  mark reduced
        _is_cut_to_stock   = _src_is_cut_fg and _tgt_type == "FG_STOCK"
        # STOCK_TO_SO where fill drops: mark as cut_so (dim, no purple cascade)
        _is_cut_so = (_etype == "STOCK_TO_SO" and _delta_cs_edge < -0.1)
        # FG_TO_STOCK: use production delta for freed/reduced since edge weight is always ~1
        # STOCK_TO_SO: use fill delta for freed/reduced
        _is_fg_to_stock  = (_etype == "FG_TO_STOCK")
        _is_stock_to_so  = (_etype == "STOCK_TO_SO")
        _freed_by_delta = (
            (_is_fg_to_stock  and _delta_cs_edge >  0.1 and not _is_cut_fg_edge) or
            (_is_stock_to_so  and _delta_cs_edge >  0.1)
        )
        _reduced_by_delta = (
            (_is_fg_to_stock  and (_delta_cs_edge < -0.1 or _is_cut_to_stock)) or
            (_is_stock_to_so  and _delta_cs_edge < -0.1)
        )
        ec["_reduced"]    = (delta_w < -0.005) or _is_cut_fg_edge or _is_cut_to_stock or _reduced_by_delta
        ec["_freed"]      = ((delta_w > 0.005) and not _is_cut_fg_edge and not _is_cut_to_stock) or _freed_by_delta
        ec["_cut_so"]     = _is_cut_so
        ec["wNow"]        = new_w
        updated_edges.append(ec)

    # â"€â"€ Enrich FG_STOCK nodes with SO attribution â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # Build stockâ†’SO edge map so we can tell which SOs gain from a pool increase.
    _stock_to_so_edges: dict = {}
    for e in G.get("edges", []):
        if e.get("type") == "STOCK_TO_SO":
            _stock_to_so_edges.setdefault(e["source"], []).append(e["target"])
    for _fsn in updated_nodes:
        if _fsn.get("type") != "FG_STOCK":
            continue
        if not (_fsn.get("_delta_pool") or 0):
            continue
        _so_bens = []
        for _so_nid in _stock_to_so_edges.get(_fsn["id"], []):
            _orig_f = so_fill_orig.get(_so_nid, float(ni.get(_so_nid, {}).get("filled_qty", 0) or 0))
            _new_f  = so_fill_new.get(_so_nid, _orig_f)
            _dlt    = round(_new_f - _orig_f, 1)
            if abs(_dlt) < 0.5:
                continue
            _son = ni.get(_so_nid, {})
            _so_bens.append({
                "so_id":    _so_nid,
                "so_num":   str(_son.get("so_num") or _son.get("order_num") or _so_nid).replace(".0",""),
                "so_desc":  (_son.get("desc") or _son.get("label") or "")[:30],
                "qty_need": round(float(_son.get("qty", 0) or 0), 1),
                "before":   round(_orig_f, 1),
                "after":    round(_new_f, 1),
                "delta":    _dlt,
            })
        if _so_bens:
            _fsn["_so_benefits"] = sorted(_so_bens, key=lambda x: -x["delta"])

    # Build SO-centric summary  -  the end game is filling SOs
    fgs_gain = [n for n in updated_nodes
                if n.get("type")=="FG_WO" and (n.get("_delta_cs") or 0) > 0.5]
    fgs_lose = [n for n in updated_nodes
                if n.get("type")=="FG_WO" and (n.get("_delta_feas") or 0) < -0.5]
    so_gain  = [n for n in updated_nodes
                if n.get("type")=="SO" and (n.get("_delta_fill") or 0) > 0.5]
    so_lose  = [n for n in updated_nodes
                if n.get("type")=="SO" and (n.get("_delta_fill") or 0) < -0.5]
    dial_up_wos = []   # dial-up suggestions removed from triage

    # How many total cases of SO shortage are resolved?
    total_short_before = sum(float(n.get("_before_short", 0) or 0) for n in updated_nodes
                             if n.get("type") == "FG_WO")
    total_short_after  = sum(float(n.get("_after_short",  0) or 0) for n in updated_nodes
                             if n.get("type") == "FG_WO")
    short_resolved = round(total_short_before - total_short_after, 1)

    # Flow trace  -  where did the freed supply land, and via which component?
    flow_trace = sorted(
        [
            {
                "wo_num": str(ni.get(fg_nid, {}).get("wo_num", "")).replace(".0", ""),
                "fg":     ni.get(fg_nid, {}).get("fg", ""),
                "desc":   (ni.get(fg_nid, {}).get("desc", "") or "")[:30],
                "cs":     round(data["cs"], 1),
                "comps":  [
                    {"name": comp, "lbs": round(lbs, 1)}
                    for comp, lbs in sorted(data["comps"].items(), key=lambda x: -x[1])
                ],
            }
            for fg_nid, data in claims_per_fg.items()
            if data["cs"] > 0.5
        ],
        key=lambda x: -x["cs"],
    )

    # How many cs were actually freed by each cut WO.
    # Only the feasible portion was consuming supply; cutting below that frees nothing.
    freed_cs = {}
    for nid in cut_fgs:
        orig_q      = orig_qty.get(nid, 0)
        new_q       = new_qty.get(nid, orig_q)
        feas_pct    = float(ni.get(nid, {}).get("feas_pct", 100) or 100)
        actual_prod = orig_q * (feas_pct / 100.0)
        actually_freed = max(0.0, actual_prod - new_q)
        wo_label = str(ni.get(nid, {}).get("wo_num", nid)).replace(".0", "")
        freed_cs[wo_label] = round(actually_freed, 1)

    # ── Net cost / savings of the cut ────────────────────────────────────────
    # Manual cuts have a real financial trade-off:
    #   + sales value gained: newly-filled SOs × FG sale price/case
    #   − sales value lost:   any SO that loses fill × FG sale price/case
    #   + orphan ingredient value RECOVERED (user 2026-07-31): freed supply no WO can use is NOT a loss -
    #     it stays as excess ON-HAND inventory (material you keep, not consumed), valued at its ingredient
    #     cost.  By NOT producing the FG you avoid that COGS, so it OFFSETS the lost sale: "$10 sale lost
    #     but $2 of parts kept = only $8 lost", not $12.  (The old code SUBTRACTED it, double-counting the
    #     kept parts as a loss on TOP of the lost sale.)
    # net_savings = sales_gained − sales_lost + orphan_value.
    # cost_per_unit / sale_value are stamped on nodes by OP (step 6e); if a node
    # has no cost/price the term is simply 0 — never fabricated here.
    def _fg_price(fg_item):
        for _n in G["nodes"]:
            if _n.get("type") == "FG_WO" and str(_n.get("fg") or _n.get("item") or "").strip() == str(fg_item).strip():
                return float(_n.get("sale_value", 0) or 0)
        return 0.0

    _sales_gained = 0.0
    for _son in so_gain:
        _df = float(_son.get("_delta_fill", 0) or 0)
        _sales_gained += max(0.0, _df) * _fg_price(_son.get("fg", ""))
    _sales_lost = 0.0
    for _son in so_lose:
        _df = float(_son.get("_delta_fill", 0) or 0)
        _sales_lost += abs(min(0.0, _df)) * _fg_price(_son.get("fg", ""))

    _orphan_value = 0.0
    _orphan_detail = []
    for _rnid, _cr in comp_redistribution.items():
        _uncl = float(_cr.get("unclaimed_lbs", 0) or 0)
        if _uncl <= 0.01:
            continue
        _rn = ni.get(_rnid, {})
        # ingredient_cost_per_unit preferred (raw-material value); fall back to fully-loaded
        _cpu = float(_rn.get("ingredient_cost_per_unit",
                     _rn.get("cost_per_unit", 0)) or 0)
        _val = _uncl * _cpu
        _orphan_value += _val
        if _val > 0.01:
            _orphan_detail.append({
                "comp":  _cr.get("label", _rnid),
                "qty":   round(_uncl, 1),
                "uom":   _cr.get("uom", "LB"),
                "cost_per_unit": round(_cpu, 4),
                "value": round(_val, 2),
            })
    _orphan_detail.sort(key=lambda x: -x["value"])

    _net_savings = _sales_gained - _sales_lost + _orphan_value   # orphan = kept inventory, RECOVERED not lost
    cut_economics = {
        "sales_gained":  round(_sales_gained, 2),
        "sales_lost":    round(_sales_lost, 2),
        "orphan_value":  round(_orphan_value, 2),
        "net_savings":   round(_net_savings, 2),
        "orphan_detail": _orphan_detail[:10],
        "priced":        _sales_gained > 0 or _sales_lost > 0,  # false → no FG price data
    }

    # WIP cascade cuts  -  WIP WOs whose demand dropped after FG cuts.
    # Show as a separate list so the planner knows which WIP WOs to also cut in JDE.
    wip_cascade_cuts = []
    for un in updated_nodes:
        if un.get("type") == "WIP_WO" and un.get("_wip_cascade_cut"):
            wip_cascade_cuts.append({
                "wo_num":         str(un.get("wo_num", "")).replace(".0", ""),
                "item":           un.get("item", ""),
                "desc":           un.get("desc", ""),
                "current_uorg":   float(un.get("qty", 0) or 0),
                "suggested_uorg": un.get("_wip_suggested_uorg", 0),
                "excess_units":   un.get("_wip_excess", 0),
                "id":             un.get("id", ""),
            })

    # Per-WO gain summary for the impact bar
    wo_gains = [
        {"wo": n.get("wo_num",""), "fg": n.get("fg",""),
         "desc": n.get("desc",""),
         "cs_gained": round(float(n.get("_delta_cs", 0) or 0), 1),
         "short_before": round(float(n.get("_before_short", 0) or 0), 1),
         "short_after":  round(float(n.get("_after_short",  0) or 0), 1)}
        for n in fgs_gain
    ]
    wo_gains.sort(key=lambda x: -x["cs_gained"])

    dial_up_suggestions = []   # removed  -  triage is R1 display only

    # â"€â"€ Flow path edges for canvas trace â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # Edges whose weight INCREASED in this simulation = freed supply is flowing
    # through them. The canvas renders these in amber to trace the liberation path.
    # Edges whose weight DECREASED = the cut side (already visible as dimmer).
    edge_orig_w = {e["id"]: float(e.get("weight", 0) or 0) for e in G["edges"]}
    freed_edge_ids = [
        eid for eid, new_w in new_edge_w.items()
        if new_w > edge_orig_w.get(eid, 0) + 0.02
        and eid not in cut_fg_eids   # cut FG edges show as _reduced not freed
    ]

    # â"€â"€ Terminal trace  -  print net effect so the planner can see what happened â"€â"€
    _sep = '=' * 62
    _cut_summary = '  '.join(
        f"WO {str(ni.get(nid,{}).get('wo_num','?')).replace('.0',''):12s}"
        f"  {orig_qty.get(nid,0):.0f} â†’ {new_qty.get(nid,0):.0f} cs"
        f"  (âˆ’{orig_qty.get(nid,0)-new_qty.get(nid,0):.0f})"
        for nid in cut_fgs
    )
    _freed_rows = [
        f"  {(ni.get(r,{}).get('label') or r.replace('RAW_','').replace('_',' '))[:22]:22s}"
        f"  âˆ’{(direct_freed.get(r,0)+wip_freed.get(r,0)):,.0f} lbs freed"
        for r in chain_raws
        if direct_freed.get(r,0) + wip_freed.get(r,0) > 0.5
    ]
    print(f"\n{_sep}")
    print(f"[whatif] CUT:    {_cut_summary or '(none)'}")
    for _row in _freed_rows:
        print(f"[whatif] SUPPLY:{_row}")
    if flow_trace:
        print(f"[whatif] GAINS:")
        for _t in flow_trace[:8]:
            _cs   = _t.get('cs', 0)
            _desc = (_t.get('desc') or _t.get('fg') or '?')[:28]
            _cstr = ', '.join(
                f"{_c['name'][:16]} {_c['lbs']:.0f} lbs"
                for _c in _t.get('comps', [])[:3]
            )
            print(f"[whatif]   â†’ {_desc:28s}  WO {str(_t.get('wo_num','?')):12s}"
                  f"  +{_cs:.1f} cs  via {_cstr}")
    if short_resolved > 0.5:
        print(f"[whatif] NET:    SO shortage reduced by {short_resolved:.1f} cs"
              f"  ({len(so_gain)} SO{'' if len(so_gain)==1 else 's'} improved)")
    else:
        print(f"[whatif] NET:    No SO shortage improvement")
    _absorbed_wips = [v for v in wip_cascade_details.values() if v['absorbed_by']]
    if _absorbed_wips:
        print(f"[whatif] WIP ABSORPTION  -  cascade stopped at WIP level:")
        for _av in _absorbed_wips[:4]:
            _tag = '[OK] fully absorbed' if _av['fully_absorbed'] else f"{_av['cascaded_units']:.0f} u cascaded"
            print(f"[whatif]   [x] {(_av.get('desc') or _av.get('item') or '?')[:22]:22s}"
                  f"  WO {_av.get('wo_num','?'):12s}  excess {_av['excess_whole']:.0f} u  {_tag}")
    if wip_cascade_cuts:
        print(f"[whatif] WIP CASCADE  -  also cut in JDE:")
        for _w in wip_cascade_cuts[:6]:
            _wdesc = (_w.get('desc') or _w.get('item') or '?')[:22]
            print(f"[whatif]   [x] {_wdesc:22s}  WO {str(_w.get('wo_num','?')):12s}"
                  f"  excess {_w.get('excess_units',0):.0f} u â†’ UORG {_w.get('suggested_uorg',0):.0f}")
    print(_sep)

    return jsonify({
        "nodes":          updated_nodes,
        "edges":          updated_edges,
        "changes":        changes,
        "focus":          focus,
        "total":          len(updated_nodes),
        "freed_edge_ids": freed_edge_ids,
        "summary": {
            "fgs_gain":           len(fgs_gain),
            "fgs_lose":           len(fgs_lose),
            "so_gain":            len(so_gain),
            "so_lose":            len(so_lose),
            "short_resolved":     short_resolved,
            "wo_gains":            wo_gains[:5],
            "dial_up_suggestions": [],
            "cut_wos":             list(changes.keys()),
            "flow_trace":          flow_trace,
            "freed_cs":            freed_cs,
            "wip_cascade_cuts":    wip_cascade_cuts,
            "comp_redistribution": list(comp_redistribution.values()),
            "wip_cascade":         list(wip_cascade_details.values()),
            "cut_economics":       cut_economics,
        },
        "no_benefit": _no_benefit,
    })



def _run_daily_sim(qty_overrides=None):
    """
    Single-pass time-phased daily inventory simulation.
    Replaces the R1-R4 multi-pass NF batch optimizer.

    Inventory pools: RAW_OH (+ PO arrivals) â†’ WIP_OH (via WIP WOs) â†’ FG_OH (via FG WOs) â†’ SO fill
    Lambda = per-FG demand floor pressure, decreases as SOs are filled
    Restoration ledger: accounting memory for orphaned released supply
    """
    from datetime import timedelta
    if qty_overrides is None:
        qty_overrides = {}
    global _sim_daily
    _daily_snap: list = []   # end-of-day inventory snapshots for the Run-Out report

    ni = G['_node_index']
    _today = _dt_date.today()

    # â"€â"€â"€ Node sets â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    raw_nids = {n['id'] for n in G['nodes'] if n.get('type') == 'RAW'}
    wip_wo_nids = {n['id'] for n in G['nodes']
                   if n.get('type') == 'WIP_WO'
                   and not n.get('is_wip_oh')
                   and n.get('wo_num') != 'OH'
                   and not n['id'].startswith('WIPOH_')}
    fg_wo_nids = {n['id'] for n in G['nodes'] if n.get('type') == 'FG_WO'}

    # â"€â"€â"€ BOM edge maps â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    fg_in  = {}   # {fg_nid:  [(src_nid, edge)]}
    wip_in = {}   # {wip_nid: [(src_nid, edge)]}
    for e in G['edges']:
        if e.get('type') == 'UORG_DEMAND':
            continue
        s, t = e.get('source', ''), e.get('target', '')
        if t in fg_wo_nids:
            fg_in.setdefault(t, []).append((s, e))
        if t in wip_wo_nids:
            wip_in.setdefault(t, []).append((s, e))

    # â"€â"€â"€ Ghost-blocked FG WOs â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    ghost_blocked: set = set()
    for fg_nid in fg_wo_nids:
        for src, e in fg_in.get(fg_nid, []):
            need = float(e.get('need_lbs', 0) or 0)
            if need <= 0:
                continue
            src_type = ni.get(src, {}).get('type', '')
            if src_type in ('GHOST_WIP', 'GHOST_RAW'):
                ghost_blocked.add(fg_nid)
                break
            if src in wip_wo_nids:
                wip_qty_chk = float(ni.get(src, {}).get('qty', 0) or 0)
                if wip_qty_chk <= 0:
                    ghost_blocked.add(fg_nid)
                    break
                for wsrc, we in wip_in.get(src, []):
                    if float(we.get('need_lbs', 0) or 0) <= 0:
                        continue
                    if ni.get(wsrc, {}).get('type') in ('GHOST_WIP', 'GHOST_RAW'):
                        ghost_blocked.add(fg_nid)
                        break
                if fg_nid in ghost_blocked:
                    break

    # â"€â"€â"€ lbs-per-unit rates â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    fg_raw_rate:  dict = {}   # {fg_nid: {raw_nid: lbs/cs}}
    fg_wip_rate:  dict = {}   # {fg_nid: {wip_item: lbs/cs}}
    wip_raw_rate: dict = {}   # {wip_nid: {raw_nid: lbs/unit}}

    for fg_nid in fg_wo_nids:
        n        = ni.get(fg_nid, {})
        orig_qty = float(n.get('qty_planned') or n.get('qty') or 1)
        fr: dict = {}; fw: dict = {}
        if fg_nid not in ghost_blocked:
            for src, e in fg_in.get(fg_nid, []):
                need = float(e.get('need_lbs', 0) or 0)
                if need <= 0:
                    continue
                if src in raw_nids:
                    fr[src] = fr.get(src, 0.0) + need / orig_qty
                elif src in wip_wo_nids:
                    wip_item = ni.get(src, {}).get('item', '')
                    if wip_item and orig_qty > 0:
                        fw[wip_item] = fw.get(wip_item, 0.0) + need / orig_qty
        fg_raw_rate[fg_nid] = fr
        fg_wip_rate[fg_nid] = fw

    for wip_nid in wip_wo_nids:
        n       = ni.get(wip_nid, {})
        wip_qty = float(n.get('qty', n.get('wip_planned', 0)) or 1)
        wr: dict = {}
        for src, e in wip_in.get(wip_nid, []):
            if src not in raw_nids:
                continue
            need = float(e.get('need_lbs', 0) or 0)
            if need > 0 and wip_qty > 0:
                wr[src] = wr.get(src, 0.0) + need / wip_qty
        wip_raw_rate[wip_nid] = wr

    # â"€â"€â"€ Inventory pools â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    inv_raw: dict = {}          # {raw_nid: lbs}
    po_schedule: dict = {}      # {date: {raw_nid: lbs}}  -  timed PO arrivals

    for n in G['nodes']:
        if n.get('type') != 'RAW':
            continue
        nid = n['id']
        inv_raw[nid] = float(n.get('oh', 0) or 0)
        for pl in (n.get('po_lines') or []):
            lbs = float(pl.get('qty_lbs', 0) or 0)
            if lbs <= 0:
                continue
            arrival = _parse_dt(pl.get('arrive_dt') or pl.get('due_dt') or pl.get('receipt_dt') or '')
            if arrival:
                po_schedule.setdefault(arrival, {})
                po_schedule[arrival][nid] = po_schedule[arrival].get(nid, 0.0) + lbs
            else:
                inv_raw[nid] += lbs   # no date â†’ treat as immediately available

    inv_wip: dict = {}   # {item: lbs}
    for n in G['nodes']:
        if n.get('is_wip_oh') or n.get('wo_num') == 'OH' or n['id'].startswith('WIPOH_'):
            item   = n.get('item') or n.get('label') or n['id'].replace('WIPOH_', '')
            oh_lbs = float(n.get('oh', 0) or n.get('wip_oh', 0) or 0)
            if item and oh_lbs > 0:
                inv_wip[item] = inv_wip.get(item, 0.0) + oh_lbs

    # FG OH: shared per item (take max across WOs for the same item)
    fg_oh_by_item: dict = {}
    for n in G['nodes']:
        if n.get('type') != 'FG_WO':
            continue
        item = n.get('fg') or n.get('item', '')
        oh   = float(n.get('fg_oh', 0) or 0)
        if item and oh > 0:
            fg_oh_by_item[item] = max(fg_oh_by_item.get(item, 0.0), oh)
    inv_fg: dict = dict(fg_oh_by_item)   # {item: cases}

    # â"€â"€â"€ Pre-simulation snapshots (for inventory balance report) â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    inv_raw_start    = dict(inv_raw)   # RAW OH before any PO arrivals process
    inv_wip_oh_start = dict(inv_wip)   # WIP OH only  -  WIP WOs haven't run yet
    po_arrivals_total: dict = {}
    for _d_snap, _arr_snap in po_schedule.items():
        for _nid_snap, _lbs_snap in _arr_snap.items():
            po_arrivals_total[_nid_snap] = po_arrivals_total.get(_nid_snap, 0.0) + _lbs_snap
    raw_consumed:    dict = {}   # {raw_nid: lbs}   -  running total across WIP+FG+restore
    wip_wo_produced: dict = {}   # {item: lbs}     -  produced by WIP WOs
    wip_fg_consumed: dict = {}   # {item: lbs}     -  consumed by FG WOs + restore
    wo_consumption:    dict = {}  # {fg_nid:  {'raw':{raw_nid:lbs}, 'wip':{item:lbs}, 'produced':cs}}
    wipwo_consumption: dict = {}  # {wip_nid: {'raw':{raw_nid:lbs}, 'produced':lbs, 'item':str}}

    # â"€â"€â"€ WO state â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    wo_st: dict = {}   # {nid: {...}}

    for n in G['nodes']:
        nid = n['id']
        if n.get('type') == 'FG_WO':
            # Baseline run-out reports the OP: produce the optimizer's committed
            # qty_feasible (not qty_planned).  A what-if UORG override still wins.
            orig_qty = float(n.get('qty_feasible', n.get('qty_planned', n.get('qty', 0))) or 0)
            uorg     = qty_overrides.get(nid, orig_qty)
            so_dem   = float(n.get('_so_demand_windowed', 0) or 0)
            fcst     = float(n.get('fcst_demand', 0) or 0)
            fg_oh    = float(n.get('fg_oh', 0) or 0)
            ss       = float(n.get('safe_stock', 0) or 0)
            rem_oh   = max(0.0, fg_oh - so_dem - fcst)
            ss_gap   = max(0.0, ss - rem_oh)
            demand_floor = max(so_dem + fcst + ss_gap, 0.001)
            start    = _parse_dt(n.get('start_dt'))
            due      = _parse_dt(n.get('due_dt'))
            wo_st[nid] = {
                'type':         'FG_WO',
                'uorg':         uorg if nid not in ghost_blocked else 0.0,
                'produced':     0.0,
                'demand_floor': demand_floor,
                'so_filled':    0.0,
                'start_dt':     start or _today,
                'due_dt':       due   or _today,
                'item':         n.get('fg') or n.get('item', ''),
                'batch_mult':   float(n.get('batch_multiple', 1) or 1),
                'batch_min':    float(n.get('batch_min', 0) or 0),
                'ghost':        nid in ghost_blocked,
            }
        elif nid in wip_wo_nids:
            wip_qty = float(n.get('qty_feasible', n.get('qty', n.get('wip_planned', 0))) or 0)
            start   = _parse_dt(n.get('start_dt'))
            due     = _parse_dt(n.get('due_dt'))
            wo_st[nid] = {
                'type':       'WIP_WO',
                'uorg':       wip_qty,
                'produced':   0.0,
                'start_dt':   start or _today,
                'due_dt':     due   or _today,
                'item':       n.get('item', ''),
                'batch_mult': float(n.get('batch_multiple', 1) or 1),
                'batch_min':  float(n.get('batch_min', 0) or 0),
            }

    # â"€â"€â"€ SO schedule with time-windowed WO attribution â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # Pre-sort FG WOs per item by start_dt for windowed attribution
    item_wos: dict = {}   # {item: [(nid, start_dt)] sorted by start_dt}
    for nid, ws in wo_st.items():
        if ws.get('type') != 'FG_WO' or ws.get('ghost'):
            continue
        item = ws['item']
        if item:
            item_wos.setdefault(item, []).append((nid, ws['start_dt']))
    for item in item_wos:
        item_wos[item].sort(key=lambda x: x[1])

    def _wo_for_so(item: str, ship_dt) -> 'str | None':
        wos = item_wos.get(item, [])
        if not wos:
            return None
        best = wos[0][0]
        if ship_dt:
            for nid2, sdt in wos:
                if sdt and sdt <= ship_dt:
                    best = nid2
                else:
                    break
        return best

    so_st: dict = {}
    so_by_date: dict = {}
    for n in G['nodes']:
        if n.get('type') != 'SO':
            continue
        item    = n.get('fg') or n.get('item', '')
        ship_dt = _parse_dt(n.get('ship_dt'))
        wo_nid  = _wo_for_so(item, ship_dt)
        so_st[n['id']] = {
            'item': item, 'qty': float(n.get('qty', 0) or 0),
            'ship_dt': ship_dt, 'filled': 0.0, 'wo_nid': wo_nid,
        }
        if ship_dt:
            so_by_date.setdefault(ship_dt, []).append(n['id'])

    # â"€â"€â"€ Simulation horizon â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    all_dates: list = []
    for ws in wo_st.values():
        all_dates.append(ws['start_dt'])
        all_dates.append(ws['due_dt'])
    for ss in so_st.values():
        if ss['ship_dt']:
            all_dates.append(ss['ship_dt'])
    for d in po_schedule:
        all_dates.append(d)

    if all_dates:
        sim_start = min(all_dates)
        sim_end   = max(all_dates)
    else:
        from datetime import timedelta as _td
        sim_start = _today
        sim_end   = _today + _td(days=90)

    from datetime import timedelta as _td2
    if (sim_end - sim_start).days > 180:
        sim_end = sim_start + _td2(days=180)
    horizon = (sim_end - sim_start).days

    # â"€â"€â"€ Daily simulation loop â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    for day_n in range(horizon + 1):
        day = sim_start + timedelta(days=day_n)

        # a) PO arrivals
        for raw_nid, lbs in (po_schedule.get(day) or {}).items():
            inv_raw[raw_nid] = inv_raw.get(raw_nid, 0.0) + lbs

        # b) WIP WO production  -  must complete before FG WOs consume
        for wip_nid, ws in wo_st.items():
            if ws.get('type') != 'WIP_WO':
                continue
            if day < ws['start_dt'] or day > ws['due_dt']:
                continue
            rem = ws['uorg'] - ws['produced']
            if rem < 0.5:
                continue
            days_left = max(1, (ws['due_dt'] - day).days + 1)
            daily_tgt = rem / days_left

            feas = 1.0
            for raw_nid, rate in wip_raw_rate.get(wip_nid, {}).items():
                need = daily_tgt * rate
                if need > 0:
                    avail = inv_raw.get(raw_nid, 0.0)
                    feas  = min(feas, avail / need)
            feas = max(0.0, min(1.0, feas))

            # No batch-floor: the OP allocates continuously, so the run-out must too
            # (flooring here is what made WIP22 collapse to 0 vs the OP's commit).
            actual = daily_tgt * feas
            if actual < 0.5:
                continue

            if wip_nid not in wipwo_consumption:
                wipwo_consumption[wip_nid] = {'raw': {}, 'produced': 0.0, 'item': ws['item']}
            for raw_nid, rate in wip_raw_rate.get(wip_nid, {}).items():
                consumed_lbs = actual * rate
                inv_raw[raw_nid] = max(0.0, inv_raw.get(raw_nid, 0.0) - consumed_lbs)
                raw_consumed[raw_nid] = raw_consumed.get(raw_nid, 0.0) + consumed_lbs
                wipwo_consumption[wip_nid]['raw'][raw_nid] = (
                    wipwo_consumption[wip_nid]['raw'].get(raw_nid, 0.0) + consumed_lbs)
            inv_wip[ws['item']] = inv_wip.get(ws['item'], 0.0) + actual
            wip_wo_produced[ws['item']] = wip_wo_produced.get(ws['item'], 0.0) + actual
            wipwo_consumption[wip_nid]['produced'] += actual
            ws['produced'] += actual

        # c) FG WO production  -  sorted by lambda desc (highest demand pressure first)
        def _lam(nid):
            ws2 = wo_st[nid]
            return max(0.0, ws2['demand_floor'] - ws2['so_filled'])

        fg_today = [
            nid for nid, ws in wo_st.items()
            if ws.get('type') == 'FG_WO'
            and not ws.get('ghost')
            and ws['uorg'] > 0
            and ws['start_dt'] <= day <= ws['due_dt']
        ]
        fg_today.sort(key=_lam, reverse=True)

        for fg_nid in fg_today:
            ws  = wo_st[fg_nid]
            rem = ws['uorg'] - ws['produced']
            if rem < 0.5:
                continue
            days_left = max(1, (ws['due_dt'] - day).days + 1)
            daily_tgt = rem / days_left

            feas = 1.0
            for raw_nid, rate in fg_raw_rate.get(fg_nid, {}).items():
                need = daily_tgt * rate
                if need > 0:
                    feas = min(feas, inv_raw.get(raw_nid, 0.0) / need)
            for wip_item, rate in fg_wip_rate.get(fg_nid, {}).items():
                need = daily_tgt * rate
                if need > 0:
                    feas = min(feas, inv_wip.get(wip_item, 0.0) / need)
            feas = max(0.0, min(1.0, feas))

            # No batch-floor: report the OP's continuous allocation (see WIP step).
            actual = daily_tgt * feas
            if actual < 0.5:
                continue

            if fg_nid not in wo_consumption:
                wo_consumption[fg_nid] = {'raw': {}, 'wip': {}, 'produced': 0.0}
            for raw_nid, rate in fg_raw_rate.get(fg_nid, {}).items():
                consumed_lbs = actual * rate
                inv_raw[raw_nid] = max(0.0, inv_raw.get(raw_nid, 0.0) - consumed_lbs)
                raw_consumed[raw_nid] = raw_consumed.get(raw_nid, 0.0) + consumed_lbs
                wo_consumption[fg_nid]['raw'][raw_nid] = (
                    wo_consumption[fg_nid]['raw'].get(raw_nid, 0.0) + consumed_lbs)
            for wip_item, rate in fg_wip_rate.get(fg_nid, {}).items():
                consumed_lbs = actual * rate
                inv_wip[wip_item] = max(0.0, inv_wip.get(wip_item, 0.0) - consumed_lbs)
                wip_fg_consumed[wip_item] = wip_fg_consumed.get(wip_item, 0.0) + consumed_lbs
                wo_consumption[fg_nid]['wip'][wip_item] = (
                    wo_consumption[fg_nid]['wip'].get(wip_item, 0.0) + consumed_lbs)
            inv_fg[ws['item']] = inv_fg.get(ws['item'], 0.0) + actual
            wo_consumption[fg_nid]['produced'] += actual
            ws['produced'] += actual

        # d) Ship SOs on ship_dt  -  update lambda for attributed FG WO
        for so_nid in (so_by_date.get(day) or []):
            ss   = so_st[so_nid]
            need = ss['qty'] - ss['filled']
            if need <= 0:
                continue
            avail   = inv_fg.get(ss['item'], 0.0)
            shipped = min(need, avail)
            if shipped < 0.5:
                continue
            inv_fg[ss['item']] = max(0.0, avail - shipped)
            ss['filled'] += shipped
            wn = ss['wo_nid']
            if wn and wn in wo_st:
                wo_st[wn]['so_filled'] = wo_st[wn].get('so_filled', 0.0) + shipped

        # e) End-of-day snapshot for the Run-Out report
        _so_short_today: dict = {}
        for _so_nid2 in (so_by_date.get(day) or []):
            _ssx = so_st.get(_so_nid2, {})
            _shx = max(0.0, float(_ssx.get('qty', 0)) - float(_ssx.get('filled', 0)))
            if _shx > 0.01:
                _ixx = _ssx.get('item', '')
                _so_short_today[_ixx] = _so_short_today.get(_ixx, 0.0) + _shx
        _daily_snap.append({
            'day_n':    day_n,
            'date':     day.isoformat(),
            'raw':      {rn: round(v, 1) for rn, v in inv_raw.items()},
            'wip':      {it: round(v, 1) for it, v in inv_wip.items()},
            'fg':       {it: round(v, 1) for it, v in inv_fg.items()},
            'so_short': _so_short_today,
        })

    _sim_daily = _daily_snap

    # â"€â"€â"€ Post-sim: build restoration ledger â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # Track which WOs under-produced and what components they implicitly freed.
    # This is accounting memory (NOT inventory)  -  components are in the pool already.
    ledger: dict = {}
    for fg_nid, ws in wo_st.items():
        if ws.get('type') != 'FG_WO' or ws.get('ghost'):
            continue
        rem = ws['uorg'] - ws['produced']
        if rem < 0.5:
            continue
        ledger[fg_nid] = {
            'orig_cut_qty':      rem,
            'remaining_cut_qty': rem,
            'raw_released': {r: rem * rate for r, rate in fg_raw_rate.get(fg_nid, {}).items()},
            'wip_released': {w: rem * rate for w, rate in fg_wip_rate.get(fg_nid, {}).items()},
        }

    # â"€â"€â"€ Restoration pass â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # Only WOs that DONATED supply (are in ledger) may reclaim their own components.
    # No other WO gets a second chance here  -  they had their turn in the daily loop.
    # Components reclaimed via full Liebig + batch_floor only; if insufficient for
    # one full batch the material stays in the pool as an orphan.
    # Sorted by lambda descending so demand-critical WOs reclaim first.
    # WIP OH cannot backflow to WIP WOs  -  WIP WOs only consume RAW (guaranteed by
    # wip_raw_rate structure). WIP OH here flows only forward: WIP â†’ FG production.
    restore_order = sorted(
        [(nid, ledger[nid], wo_st[nid]) for nid in ledger
         if not wo_st[nid].get('ghost')
         and (wo_st[nid]['uorg'] - wo_st[nid]['produced']) >= 0.5],
        key=lambda x: -max(0.0, x[2]['demand_floor'] - x[2]['so_filled'])
    )
    for fg_nid, le, ws in restore_order:
        rem = ws['uorg'] - ws['produced']
        feas = 1.0
        for raw_nid, rate in fg_raw_rate.get(fg_nid, {}).items():
            need = rem * rate
            if need > 0:
                feas = min(feas, inv_raw.get(raw_nid, 0.0) / need)
        for wip_item, rate in fg_wip_rate.get(fg_nid, {}).items():
            need = rem * rate
            if need > 0:
                feas = min(feas, inv_wip.get(wip_item, 0.0) / need)
        feas = max(0.0, min(1.0, feas))

        # batch_floor: if insufficient for one full batch, skip  -  stays as raw materials
        actual = _batch_floor(rem * feas, ws['batch_mult'], ws['batch_min'])
        if actual < 0.5:
            continue

        if fg_nid not in wo_consumption:
            wo_consumption[fg_nid] = {'raw': {}, 'wip': {}, 'produced': 0.0}
        for raw_nid, rate in fg_raw_rate.get(fg_nid, {}).items():
            consumed_lbs = actual * rate
            inv_raw[raw_nid] = max(0.0, inv_raw.get(raw_nid, 0.0) - consumed_lbs)
            raw_consumed[raw_nid] = raw_consumed.get(raw_nid, 0.0) + consumed_lbs
            wo_consumption[fg_nid]['raw'][raw_nid] = (
                wo_consumption[fg_nid]['raw'].get(raw_nid, 0.0) + consumed_lbs)
        for wip_item, rate in fg_wip_rate.get(fg_nid, {}).items():
            consumed_lbs = actual * rate
            inv_wip[wip_item] = max(0.0, inv_wip.get(wip_item, 0.0) - consumed_lbs)
            wip_fg_consumed[wip_item] = wip_fg_consumed.get(wip_item, 0.0) + consumed_lbs
            wo_consumption[fg_nid]['wip'][wip_item] = (
                wo_consumption[fg_nid]['wip'].get(wip_item, 0.0) + consumed_lbs)
        inv_fg[ws['item']] = inv_fg.get(ws['item'], 0.0) + actual
        wo_consumption[fg_nid]['produced'] += actual
        ws['produced'] += actual

        # Update ledger: reduce the cut qty by what was restored
        restore_qty = min(actual, le['remaining_cut_qty'])
        le['remaining_cut_qty'] = max(0.0, le['remaining_cut_qty'] - restore_qty)
        for raw_nid in list(le['raw_released']):
            rate = fg_raw_rate.get(fg_nid, {}).get(raw_nid, 0.0)
            le['raw_released'][raw_nid] = max(
                0.0, le['raw_released'][raw_nid] - restore_qty * rate)

    # â"€â"€â"€ Compile results â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    results: dict = {}
    for fg_nid, ws in wo_st.items():
        if ws.get('type') != 'FG_WO':
            continue
        n        = ni.get(fg_nid, {})
        uorg     = ws['uorg']
        produced = ws['produced']
        jde_cs   = float(n.get('qty_feasible', 0) or 0)

        if ws.get('ghost') or uorg <= 0:
            results[fg_nid] = {
                'feas_pct': 0.0, 'qty_planned': uorg, 'qty_feasible': 0.0,
                'status': 'RED', 'color': '#e83c3c',
                'demand_floor': ws.get('demand_floor', 0.0), 'lambda': 0.0, 'action': '',
            }
            continue

        feas_pct = min(100.0, produced / uorg * 100.0) if uorg > 0 else 0.0
        lam      = max(0.0, ws['demand_floor'] - ws['so_filled'])

        if feas_pct >= 99.5:
            status = 'GREEN';  color = '#1fcc7a'
        elif feas_pct > 0.5:
            status = 'YELLOW'; color = '#e8a020'
        else:
            status = 'RED';    color = '#e83c3c'

        if produced > jde_cs + 0.5:
            action = 'IMPROVED'
        elif produced < jde_cs - 0.5:
            action = 'REDUCED'
        else:
            action = ''

        results[fg_nid] = {
            'feas_pct':     round(feas_pct, 1),
            'qty_planned':  round(uorg, 1),
            'qty_feasible': round(produced, 1),
            'status':       status,
            'color':        color,
            'demand_floor': round(ws['demand_floor'], 1),
            'lambda':       round(lam, 1),
            'action':       action,
        }

    # â"€â"€â"€ Inventory balance (for Excel report) â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    # WIP item metadata: desc + gl_type from WIPOH_ or WIP_WO nodes
    wip_meta: dict = {}
    for _n in G['nodes']:
        _it = _n.get('item', '')
        if not _it:
            continue
        if _n.get('is_wip_oh') or _n['id'].startswith('WIPOH_'):
            wip_meta[_it] = {'desc': _n.get('desc', ''), 'gl_type': _n.get('gl_type', 'WIP_OH')}
        elif _n.get('type') == 'WIP_WO' and _it not in wip_meta:
            wip_meta[_it] = {'desc': _n.get('desc', ''), 'gl_type': 'WIP'}

    inv_balance: dict = {}

    # RAW nodes
    for raw_nid in raw_nids:
        _n = ni.get(raw_nid, {})
        if _n.get('is_wip_oh'):
            continue   # handled in WIP section
        start_oh  = inv_raw_start.get(raw_nid, 0.0)
        po_arr    = po_arrivals_total.get(raw_nid, 0.0)
        consumed  = raw_consumed.get(raw_nid, 0.0)
        end_oh    = inv_raw.get(raw_nid, 0.0)
        total_av  = start_oh + po_arr
        if total_av < 0.01 and consumed < 0.01:
            continue
        inv_balance[raw_nid] = {
            'kind':        'RAW',
            'label':       _n.get('label', raw_nid),
            'desc':        _n.get('desc', ''),
            'gl_type':     _n.get('gl_type', ''),
            'start_oh':    round(start_oh, 2),
            'po_arrivals': round(po_arr, 2),
            'wip_produced': 0.0,
            'total_avail': round(total_av, 2),
            'consumed':    round(consumed, 2),
            'end_oh':      round(end_oh, 2),
            'orphan':      end_oh > 0.5,
        }

    # WIP items (OH + WIP WO production pool)
    all_wip_items = (set(inv_wip_oh_start) | set(wip_wo_produced) | set(wip_fg_consumed))
    for item in all_wip_items:
        start_oh  = inv_wip_oh_start.get(item, 0.0)
        produced  = wip_wo_produced.get(item, 0.0)
        consumed  = wip_fg_consumed.get(item, 0.0)
        end_oh    = inv_wip.get(item, 0.0)
        total_av  = start_oh + produced
        if total_av < 0.01 and consumed < 0.01:
            continue
        meta = wip_meta.get(item, {})
        inv_balance[f'WIP_{item}'] = {
            'kind':         'WIP',
            'label':        item,
            'desc':         meta.get('desc', ''),
            'gl_type':      meta.get('gl_type', 'WIP'),
            'start_oh':     round(start_oh, 2),
            'po_arrivals':  0.0,
            'wip_produced': round(produced, 2),
            'total_avail':  round(total_av, 2),
            'consumed':     round(consumed, 2),
            'end_oh':       round(end_oh, 2),
            'orphan':       end_oh > 0.5,
        }

    return results, ledger, inv_balance, wo_consumption, wipwo_consumption, so_st

@app.route('/api/run_scenario', methods=['POST'])
def run_scenario():
    """
    Single-pass time-phased scenario simulation (replaces R1-R4 batch optimizer).

    POST body: {"changes": [{"node_id": "...", "new_qty": 123}, ...]}

    Runs _run_daily_sim with optional UORG overrides.
    Returns cuts (REDUCED) and gains (IMPROVED) vs JDE baseline.
    """
    global _sim_state, _sim_ledger, _sim_actions, _sim_inv_balance
    global _sim_wo_consumption, _sim_wipwo_consumption, _sim_so_st, _sim_overrides
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500

    body = request.get_json(force=True) or {}
    qty_overrides = {
        c['node_id']: float(c['new_qty'])
        for c in body.get('changes', [])
        if 'node_id' in c
    }
    # Remember the accepted changes so the Excel export can show the cumulative
    # before/after (baseline = the OP, what-if = these changes applied together).
    _sim_overrides = dict(qty_overrides)

    (_sim_state, _sim_ledger, _sim_inv_balance,
     _sim_wo_consumption, _sim_wipwo_consumption, _sim_so_st) = _run_daily_sim(qty_overrides or None)

    ni = G['_node_index']
    cuts = []; gains = []
    for fg_nid, sd in _sim_state.items():
        n      = ni.get(fg_nid, {})
        jde_cs = float(n.get('qty_feasible', 0) or 0)
        sim_cs = sd['qty_feasible']
        delta  = sim_cs - jde_cs
        action = sd['action']
        rec = {
            'node_id':      fg_nid,
            'wo_num':       str(n.get('wo_num', '')).replace('.0', '').strip(),
            'fg':           n.get('fg', '') or n.get('item', ''),
            'desc':         (n.get('desc', '') or n.get('label', '') or n.get('item', ''))[:40],
            'due_dt':       n.get('due_dt', ''),
            'jde_cs':       round(jde_cs, 1),
            'sim_cs':       round(sim_cs, 1),
            'delta_cs':     round(delta, 1),
            'feas_pct':     sd['feas_pct'],
            'demand_floor': sd['demand_floor'],
            'lambda':       sd['lambda'],
            'action':       action,
        }
        if action == 'REDUCED' and delta < -0.5:
            cuts.append(rec)
        elif action == 'IMPROVED' and delta > 0.5:
            gains.append(rec)

    cuts.sort(key=lambda x: x['delta_cs'])
    gains.sort(key=lambda x: -x['delta_cs'])

    n_cuts        = len(cuts)
    n_gains       = len(gains)
    total_cut_cs  = round(sum(abs(c['delta_cs']) for c in cuts), 1)
    total_gain_cs = round(sum(g['delta_cs'] for g in gains), 1)
    n_ledger      = len(_sim_ledger)

    print(f'[sim] {n_cuts} reduced (-{total_cut_cs} cs) | '
          f'{n_gains} improved (+{total_gain_cs} cs) | '
          f'{n_ledger} WOs in restoration ledger')

    return jsonify({
        'cuts':          cuts,
        'gains':         gains,
        'ledger_count':  n_ledger,
        'summary': {
            'n_cuts':        n_cuts,
            'total_cut_cs':  total_cut_cs,
            'n_gains':       n_gains,
            'total_gain_cs': total_gain_cs,
            'n_ledger':      n_ledger,
        },
    })


@app.route('/api/po/<path:po_number>', methods=['GET'])
def po_lines(po_number):
    """Every line on a purchase order (user 2026-10-10): scan the WHOLE graph's RAW nodes (not just the
    focused view) for po_lines carrying this po_number, aggregated per item.  The PO-view panel calls
    this when a PO is expanded so a date change shows its FULL blast radius - every item on the PO, not
    only the ones currently on screen."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    _pon = str(po_number).strip()
    _agg = {}
    for n in G.get('nodes', []):
        if n.get('type') != 'RAW':
            continue
        _it = str(n.get('item') or n.get('label') or '').replace('RAW_', '').strip()
        for pl in (n.get('po_lines') or []):
            if str(pl.get('po_num') or pl.get('po') or '').strip() != _pon:
                continue
            _t = str(pl.get('timing', '') or '').lower()
            _late = ('late' in _t) or ('future' in _t)
            _dt = str(pl.get('arrive_dt') or pl.get('date') or '')[:10]
            _a = _agg.setdefault(_it, {'item': _it, 'qty_lbs': 0.0, 'arrive_dt': '', 'late': False, 'latest_wo': ''})
            _a['qty_lbs'] += float(pl.get('qty_lbs') or pl.get('qty') or 0)
            _a['late'] = _a['late'] or _late
            _lw = str(pl.get('latest_wo') or pl.get('earliest_wo') or '')[:10]   # consuming-WO window end
            if _lw and _lw > _a['latest_wo']:
                _a['latest_wo'] = _lw
            if _dt:
                _a['arrive_dt'] = _dt
    _out = sorted(_agg.values(), key=lambda x: x['item'])
    for _a in _out:
        _a['qty_lbs'] = round(_a['qty_lbs'], 1)
    # Reflect an ACCEPTED (committed) PO date/qty what-if so the modal re-opens on the CHANGED values,
    # consistent with the re-solved feasibility (user 2026-10-10).
    _revised = False
    if _graph_committed and _whatif_po_changes:
        _nd = None; _iq = {}
        for _pc in _whatif_po_changes:
            if str(_pc.get('po_number', '') or '').strip() != _pon:
                continue
            if _pc.get('new_date'):
                _nd = str(_pc['new_date'])[:10]
            if _pc.get('new_qty') is not None and _pc.get('item'):
                _iq[str(_pc['item']).strip()] = round(float(_pc['new_qty'] or 0), 1)
        if _nd or _iq:
            _revised = True
            for _a in _out:
                if _nd:
                    _a['arrive_dt'] = _nd
                    if _a.get('latest_wo'):                 # a PO moved on-time is no longer late (user 2026-10-11)
                        _a['late'] = _nd > _a['latest_wo']
                if _a['item'] in _iq:
                    _a['qty_lbs'] = _iq[_a['item']]
    return jsonify({'po_number': _pon, 'lines': _out,
                    'date': (_out[0]['arrive_dt'] if _out else ''),
                    'total_lbs': round(sum(x['qty_lbs'] for x in _out), 1),
                    'n_items': len(_out), 'revised': _revised})


@app.route('/api/whatif_op', methods=['POST'])
def whatif_op():
    """Full-OP what-if. Runs the REAL optimizer with a WO UORG override (the OP in
    --scenario mode, as a subprocess) and returns per-node before/after deltas so the
    browser can paint the cascade on the tooltip + side panel. Override also persisted
    for the Excel export. POST {"changes":[{"node_id":"FGWO_FG006_600007","new_qty":100}]}.
    """
    import subprocess, tempfile, shutil, json as _json, sys as _sys
    global _sim_overrides, _whatif_overrides, _whatif_node_overrides, _whatif_delta
    global _whatif_force_avail, _whatif_cut_deltas, _graph_committed, _committed_vals
    global _whatif_create_wo, _whatif_fa_by_wo
    global _whatif_po_changes, _whatif_wip_dates, _whatif_transfers
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    body = request.get_json(force=True) or {}
    ni = G['_node_index']
    # REQUIRES PKL (user 2026-09-14): mark-available / fire-ghost re-solve the plan forward, which has
    # no honest graph-only estimate - so on a dataset with no solver snapshot, STOP such a request with
    # a clear "Requires PKL" BEFORE mutating any accumulated what-if state (otherwise a blocked add would
    # leak stale force/create baggage into the next cut).  Only ADDs are gated; removes/cuts pass through.
    _state_pkl = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')
    if not os.path.exists(_state_pkl):
        _wants_force  = bool(body.get('force_available_add'))
        _wants_create = bool(body.get('create_wo_add'))
        _wants_tp     = bool(body.get('po_changes') or body.get('wip_wo_dates') or body.get('transfers'))
        if _wants_force or _wants_create or _wants_tp:
            _acts = []
            if _wants_force:  _acts.append('Mark-available')
            if _wants_create: _acts.append('Fire-ghost')
            if _wants_tp:     _acts.append('PO / WIP-date / transfer what-if')
            return jsonify({
                'error': 'Requires PKL',
                'requires_pkl': True,
                'error_detail': (' + '.join(_acts) + ' re-solves the plan, which needs the solver '
                                 'snapshot (optimizer_state.pkl). This dataset has none, so it cannot '
                                 'be simulated here. Open a dataset that includes the snapshot (the '
                                 'offline optimizer output, or live data). Cuts still work as an estimate.'),
            }), 409
    # A new/changed what-if un-bakes any committed graph so the fresh cascade paints on the original
    # baseline (user 2026-06-24); the running-total/Excel deltas are unaffected either way.
    # First capture the committed values (they are about to be cleared) so a what-if made ON TOP of a
    # bake can measure its effect from what the graph ALREADY shows, not the untouched plan (user
    # 2026-09-16 - "cut a forced-green WO -> nothing to cut" because before was read from 0%).
    _prev_committed = dict(_committed_vals) if _graph_committed else {}
    # The PREVIOUSLY-committed force-available / fires (captured before this request adds any) are the
    # baseline the OP measures a cut against - NOT the post-request set, or a force/fire request would
    # show itself with zero effect (in both baseline and scenario) (user 2026-09-16).
    _baseline_force = sorted(_whatif_force_avail)
    _baseline_create = [{'item': _it, 'qty': _v.get('qty', 0), 'plant': _v.get('plant', ''),
                         'date': _v.get('date', '')} for _it, _v in _whatif_create_wo.items()]
    if _graph_committed:
        _uncommit_graph()
    # ACCUMULATE: each dial adds to the running set so the graph and the Excel show
    # all the recomputes applied AT ONCE. reset:true starts a fresh scenario.
    if body.get('reset'):
        _whatif_overrides = {}; _whatif_node_overrides = {}; _whatif_force_avail = set()
        _whatif_cut_deltas = {}; _whatif_create_wo = {}; _whatif_fa_by_wo = {}
        _whatif_po_changes = []; _whatif_wip_dates = []; _whatif_transfers = []
    _req_cuts = {}   # WO cut(s) in THIS request only - used for the ISOLATED graph run
    _req_nodes = {}  # same cut(s) keyed by NODE id - for the no-pkl estimate fallback
    # WO-number -> canonical FG/WIP node id over the FULL plan (not the focused view), so a cut requested
    # by WO number resolves even when that WO isn't on the client's current canvas (user 2026-09-22: the
    # "what can I cut" buttons punted to "focus it first" because they looked the donor up in the browser
    # view only; the cut is a WO-level op the server can always apply against G).
    _wo2nid_full = {str(_n.get('wo_num')).replace('.0', '').strip(): _id
                    for _id, _n in ni.items()
                    if _n.get('type') in ('FG_WO', 'WIP_WO') and _n.get('wo_num')}
    for c in body.get('changes', []):
        nid = str(c.get('node_id', '')).strip()
        nd  = ni.get(nid, {})
        wo  = str(nd.get('wo_num', '')).replace('.0', '').strip()
        if not wo:
            wo = str(c.get('wo', '')).replace('.0', '').strip()   # cut requested by WO number (off-view donor)
        if not wo and nid.startswith('FGWO_'):
            wo = nid.split('_')[-1]
        try:
            q = float(c.get('new_qty'))
        except (TypeError, ValueError):
            continue
        if wo:
            if not nid or nid not in ni:      # resolve the canonical node id for the node-keyed maps
                nid = _wo2nid_full.get(wo) or nid or ('FGWO_' + wo)
            _whatif_overrides[wo] = q
            _whatif_node_overrides[nid] = q
            _req_cuts[wo] = q
            _req_nodes[nid] = q
    # FORCE-AVAILABLE toggles (user 2026-06-22): mark/unmark a component (by RAW node id or raw
    # item number) as PRESUMED always-available, so the recompute shows what fills if it were not
    # the constraint.  The component-delta -> node mapping below paints the cascade automatically.
    def _nid_to_item(_x):
        _x = str(_x).strip()
        _nd = ni.get(_x, {})
        _it = str(_nd.get('item') or _nd.get('label') or '').strip()
        if not _it and _x.startswith('RAW_'):
            _it = _x[4:]
        return _it
    for _fx in (body.get('force_available_add') or []):
        _it = _nid_to_item(_fx)
        if _it:
            _whatif_force_avail.add(_it)
    for _fx in (body.get('force_available_remove') or []):
        _whatif_force_avail.discard(_nid_to_item(_fx))
    # FIRE-GHOST toggles (user 2026-07-05): a planner "turned on" a 0% ghost WIP by setting a planned
    # qty and firing it. We send create_wo:[{item,qty,plant}] to the OP --scenario; the OP injects a
    # real WO (FIRE_<item>) and recomputes its feasibility from actual supply. The FIRE_<item> WO
    # delta is mapped back onto the ghost node below so it renders as a ghost-that-is-now-on.
    def _nid_to_ghost_item(_x):
        """ghost nodes are RAW_<item> / GHOST_<item> placeholders; recover the produced item."""
        _x = str(_x).strip()
        _nd = ni.get(_x, {})
        _it = str(_nd.get('ghost_item') or _nd.get('item') or _nd.get('label') or '').strip()
        for _pfx in ('RAW_', 'GHOST_', 'GHOSTWIP_'):
            if not _it and _x.startswith(_pfx):
                _it = _x[len(_pfx):]
        return _it
    for _cx in (body.get('create_wo_add') or []):
        if not isinstance(_cx, dict):
            continue
        _it = _nid_to_ghost_item(_cx.get('node_id', '')) or str(_cx.get('item', '')).strip()
        try:
            _cq = float(_cx.get('qty', 0) or 0)
        except (TypeError, ValueError):
            _cq = 0.0
        if _it and _cq > 0:
            _whatif_create_wo[_it] = {'qty': _cq, 'plant': str(_cx.get('plant', '') or '').strip(),
                                      'date': str(_cx.get('date', '') or '').strip(),
                                      'node_id': str(_cx.get('node_id', '') or '').strip()}
    for _cx in (body.get('create_wo_remove') or []):
        _it = (_nid_to_ghost_item(_cx.get('node_id', '')) or str(_cx.get('item', '')).strip()) \
              if isinstance(_cx, dict) else _nid_to_ghost_item(_cx)
        _whatif_create_wo.pop(_it, None)
    # TIME-&-PLACE what-ifs (user 2026-10-10): accumulate PO date/qty changes, WIP-WO date changes, and
    # inter-plant transfers.  Each is re-keyed so re-applying REPLACES the prior entry for the same
    # target (one PO#, one WO#, one item+plant pair), like the cut set; a *_remove clears it.
    for _px in (body.get('po_changes') or []):
        if not isinstance(_px, dict):
            continue
        _pon = str(_px.get('po_number', '') or '').strip()
        if not _pon:
            continue
        _pit = str(_px.get('item', '') or '').strip()
        _whatif_po_changes = [x for x in _whatif_po_changes
                              if not (str(x.get('po_number', '')).strip() == _pon
                                      and str(x.get('item', '')).strip() == _pit)]
        _whatif_po_changes.append({'po_number': _pon, 'item': _pit,
                                   'new_date': _px.get('new_date'), 'new_qty': _px.get('new_qty')})
    for _px in (body.get('po_changes_remove') or []):
        _pon = str((_px or {}).get('po_number', '')).strip() if isinstance(_px, dict) else str(_px).strip()
        _whatif_po_changes = [x for x in _whatif_po_changes if str(x.get('po_number', '')).strip() != _pon]
    for _wx in (body.get('wip_wo_dates') or []):
        if not isinstance(_wx, dict):
            continue
        _wn = str(_wx.get('wo_num', '') or '').replace('.0', '').strip()
        _nd = _wx.get('new_date')
        if not _wn or _nd in (None, ''):
            continue
        _whatif_wip_dates = [x for x in _whatif_wip_dates
                             if str(x.get('wo_num', '')).replace('.0', '').strip() != _wn]
        _whatif_wip_dates.append({'wo_num': _wn, 'new_date': _nd})
    for _wx in (body.get('wip_wo_dates_remove') or []):
        _wn = str((_wx or {}).get('wo_num', '')).replace('.0', '').strip() if isinstance(_wx, dict) \
              else str(_wx).replace('.0', '').strip()
        _whatif_wip_dates = [x for x in _whatif_wip_dates
                             if str(x.get('wo_num', '')).replace('.0', '').strip() != _wn]
    for _tx in (body.get('transfers') or []):
        if not isinstance(_tx, dict):
            continue
        _tit = str(_tx.get('item', '') or '').strip()
        _tfp = str(_tx.get('from_plant', '') or '').strip()
        _ttp = str(_tx.get('to_plant', '') or '').strip()
        _tq  = float(_tx.get('qty', 0) or 0)
        if not _tit or not _ttp or _tq <= 1e-9:
            continue
        _xdt = _tx.get('effective_date'); _xld = _tx.get('lead_days', 0)
        # CAP at what's actually PRESENT at the origin plant (user 2026-10-12: can't transfer more than is
        # there).  Read base per-plant on-hand from the graph (G is never mutated by a commit, so it's the
        # true original availability regardless of prior accepted transfers).
        _avail_fp = None
        if _tfp:
            for _n in (G.get('nodes') or []):
                if _n.get('type') == 'RAW' and str(_n.get('item') or _n.get('label') or '').replace('RAW_', '').strip() == _tit:
                    _avail_fp = float((_n.get('_oh_by_plant') or {}).get(_tfp, 0) or 0)
                    break
        _same = next((x for x in _whatif_transfers
                      if (str(x.get('item', '')).strip(), str(x.get('from_plant', '')).strip(),
                          str(x.get('to_plant', '')).strip()) == (_tit, _tfp, _ttp)), None)
        _opp = next((x for x in _whatif_transfers
                     if (str(x.get('item', '')).strip(), str(x.get('from_plant', '')).strip(),
                         str(x.get('to_plant', '')).strip()) == (_tit, _ttp, _tfp)), None)
        if _same is not None:
            # SAME direction ACCUMULATES (user 2026-10-12: move 500 then 1500 => 2000 total moved, NOT replace)
            _newq = float(_same.get('qty', 0) or 0) + _tq
            if _avail_fp is not None:
                _newq = min(_newq, _avail_fp)
            _same['qty'] = round(_newq, 2); _same['effective_date'] = _xdt; _same['lead_days'] = _xld
        elif _opp is not None:
            # OPPOSITE direction NETS against the prior move (a "move it back" undoes it); any excess flips
            # direction, capped at what's present at the new origin (user 2026-10-11/12).
            _oq = float(_opp.get('qty', 0) or 0)
            if _tq <= _oq - 1e-9:
                _opp['qty'] = round(_oq - _tq, 2)
            else:
                _whatif_transfers = [x for x in _whatif_transfers if x is not _opp]
                _rem = _tq - _oq
                if _avail_fp is not None:
                    _rem = min(_rem, _avail_fp)
                if _rem > 1e-9:
                    _whatif_transfers.append({'item': _tit, 'from_plant': _tfp, 'to_plant': _ttp,
                                              'qty': round(_rem, 2), 'effective_date': _xdt, 'lead_days': _xld})
        else:
            _q0 = min(_tq, _avail_fp) if _avail_fp is not None else _tq
            if _q0 > 1e-9:
                _whatif_transfers.append({'item': _tit, 'from_plant': _tfp, 'to_plant': _ttp,
                                          'qty': round(_q0, 2), 'effective_date': _xdt, 'lead_days': _xld})
        _whatif_transfers = [x for x in _whatif_transfers if float(x.get('qty', 0) or 0) > 1e-9]
    for _tx in (body.get('transfers_remove') or []):
        if not isinstance(_tx, dict):
            continue
        _tkey = (str(_tx.get('item', '')).strip(), str(_tx.get('from_plant', '')).strip(),
                 str(_tx.get('to_plant', '')).strip())
        _whatif_transfers = [x for x in _whatif_transfers
                             if (str(x.get('item', '')).strip(), str(x.get('from_plant', '')).strip(),
                                 str(x.get('to_plant', '')).strip()) != _tkey]
    # REMOVE a single accepted cut by its WO number (user 2026-09-09): undo ONE cut from the shared
    # set without wiping the rest, then re-solve the COMBINED remaining set (never isolate) so the
    # graph + running total + Excel reflect the cuts that are still active.
    for _rw in (body.get('remove_wo') or []):
        _rw = str(_rw).replace('.0', '').strip()
        _whatif_overrides.pop(_rw, None)
        _whatif_cut_deltas.pop(_rw, None)
        for _k in [k for k in list(_whatif_node_overrides.keys())
                   if str(ni.get(k, {}).get('wo_num', '')).replace('.0', '').strip() == _rw or k.endswith('_' + _rw)]:
            _whatif_node_overrides.pop(_k, None)
    wo_uorg = dict(_whatif_overrides)
    node_overrides = dict(_whatif_node_overrides)
    force_avail_list = sorted(_whatif_force_avail)
    create_wo_list = [{'item': _it, 'qty': _v['qty'], 'plant': _v.get('plant', ''),
                       'date': _v.get('date', '')}
                      for _it, _v in _whatif_create_wo.items()]
    if (not wo_uorg and not force_avail_list and not create_wo_list
            and not _whatif_po_changes and not _whatif_wip_dates and not _whatif_transfers):
        _sim_overrides = {}
        _whatif_delta  = {}
        _whatif_cut_deltas = {}
        _whatif_fa_by_wo = {}
        return jsonify({'nodes': [], 'overrides': {}, 'wo_deltas': [], 'comp_deltas': [],
                        'so_deltas': [], 'stock_deltas': [], 'force_available': [],
                        'create_wo': [], 'change_count': 0})
    # GRAPH-ISOLATION (user 2026-06-23): when isolate:true and this request carries cut(s), RUN the
    # OP with ONLY this request's cut(s) (not the cumulative set) so the cascade the graph paints is
    # THIS cut's trace alone.  The cumulative set (_whatif_overrides) still drives the running total
    # (summed below) + the Excel.  Without isolate (force-available, multi-change), run cumulative.
    # The standing force-available / fires are CONTEXT, not cuts - keep them in the run even when
    # isolating a single cut's trace, so a cut on a WO that is green ONLY via a forced/fired input
    # re-solves from the forced baseline and the cut frees REAL supply (a cut-to-200 reads 400->200,
    # not 400->0) (user 2026-09-16).  `baseline_force_available` (below) applies the same force to the
    # BEFORE solve, so the delta is measured from the committed state, not the untouched plan.
    _isolate = bool(body.get('isolate')) and bool(_req_cuts)
    _run_uorg  = dict(_req_cuts) if _isolate else wo_uorg
    _run_force = force_avail_list
    _run_create = create_wo_list
    # A cut is applied PLAIN — never with priority_fg (user 2026-09-28): the freed material must flow to
    # every consumer by LAMBDA weight (this WO's FG edge + its phantom + rivals), not be pinned to one WO.
    # steal_for's proof is unpinned too, so its predicted gain already reflects this natural flow.
    # CUMULATIVE BAKE for force-available / fire toggles (user 2026-09-26: "when I set a second one
    # always-available, the second one turns off the first").  ROOT CAUSE: `_baseline_force` was the
    # PREVIOUSLY-forced set, so the --scenario delta for a NEW force was measured ON TOP of the earlier
    # ones (incremental).  That is right for a CUT (measure it from the forced-green state), but the
    # graph BAKE and the running total both show the CUMULATIVE state (every what-if applied at once);
    # baking that incremental delta re-based the graph onto only the newest force and dropped the prior
    # ones' fills.  When THIS request carries no cut, re-base against the TRUE untouched baseline so
    # `_whatif_delta` is the full cumulative effect of the WHOLE current force/fire set.
    if not _req_cuts:
        _baseline_force = []
        _baseline_create = []

    op_script = os.path.join(HERE, 'Frobozz OP 1.py')
    state_pkl = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')
    if not os.path.exists(op_script):
        return jsonify({'error': 'OP script missing - re-run the OP', 'op_script': op_script}), 500

    proc = None
    if not os.path.exists(state_pkl):
        # No solver snapshot.  Mark-available / fire-ghost were already stopped up-front with
        # "Requires PKL" (they re-solve the plan and have no honest graph estimate), so only a CUT
        # reaches here -> graph ESTIMATE, so the 2D cut still works (e.g. on the anonymized dataset)
        # instead of erroring, matching the 3D cut's fallback (user 2026-09-09).  Labeled estimated:True.
        delta = _estimate_whatif_delta(_req_nodes if _isolate else node_overrides)
        if not delta:
            return jsonify({'error': 'no solver snapshot (optimizer_state.pkl) and the estimate could not run'}), 500
    else:
        tmpd = tempfile.mkdtemp(prefix='whatif_')
        try:
            ov_path    = os.path.join(tmpd, 'ov.json')
            delta_path = os.path.join(tmpd, 'delta.json')
            scn_pkl    = os.path.join(tmpd, 'scn.pkl')
            with open(ov_path, 'w', encoding='utf-8') as f:
                _json.dump({'wo_uorg': _run_uorg, 'force_available': _run_force,
                            'create_wo': _run_create,
                            # apply the PREVIOUSLY-committed force + fires to the BEFORE solve too, so a
                            # cut is measured from the committed (forced/fired-green) baseline, not the
                            # untouched plan - but a force/fire request (which adds new ones) still shows
                            # its own effect, since the new ones are not in the baseline (user 2026-09-16).
                            'baseline_force_available': _baseline_force,
                            'baseline_create_wo': _baseline_create,
                            # TIME-&-PLACE what-ifs (user 2026-10-10): the full accumulated set re-solves
                            # cumulatively (no per-cut isolate), like force-available / fires.
                            'po_changes':   _whatif_po_changes,
                            'wip_wo_dates': _whatif_wip_dates,
                            'transfers':    _whatif_transfers}, f)
            _env = dict(os.environ); _env['OFFLINE'] = '1'
            proc = subprocess.run(
                [_sys.executable, op_script, '--scenario', state_pkl,
                 '--snapshot', scn_pkl, '--overrides', ov_path, '--out', delta_path],
                capture_output=True, text=True, timeout=180, env=_env)
            if not os.path.exists(delta_path):
                return jsonify({'error': 'recompute produced no delta',
                                'stderr': (proc.stderr or '')[-1500:]}), 500
            with open(delta_path, 'r', encoding='utf-8') as f:
                delta = _json.load(f)
            # RETAIN the re-solve's per-WO NEW comp_shortage/binders (user 2026-09-27) so the panel can show
            # the CURRENT post-force bottleneck + explain idle edges - the snapshot was written then thrown
            # away.  Only for a CUMULATIVE run (an isolated single-cut trace's per-WO feas is the cut-alone
            # view, not the live state), so cuts don't poison the force/fire diagnostic.
            if not _isolate:
                try:
                    import pickle as _pk_wf
                    _whatif_fa_by_wo = ((_pk_wf.load(open(scn_pkl, 'rb')) or {}).get('field_a_feas_by_wo', {})
                                        or {}) if os.path.exists(scn_pkl) else {}
                except Exception:
                    _whatif_fa_by_wo = {}
        except subprocess.TimeoutExpired:
            return jsonify({'error': 'recompute timed out'}), 504
        finally:
            shutil.rmtree(tmpd, ignore_errors=True)

    # INCREMENTAL-FROM-COMMITTED (user 2026-09-16): the --scenario delta measures 'before' against the
    # ORIGINAL plan, but a what-if made ON TOP of a committed bake should read its effect relative to
    # what the graph ALREADY shows.  Re-base each WO delta's 'before' on the committed value captured
    # before the un-bake, so cutting a forced/fired-green WO reads its true effect (FG004 400 -> 0)
    # instead of 0 -> 0 ("nothing to cut").  Only fires when a bake was in place; a fresh what-if is
    # unchanged.  Mirrors the 3D flow_cut overlay.
    if _prev_committed and _req_cuts and isinstance(delta, dict) and not delta.get('error'):
        _wo2nid = {str(_nd.get('wo_num', '')).replace('.0', '').strip(): _id
                   for _id, _nd in ni.items()
                   if _nd.get('type') in ('FG_WO', 'WIP_WO') and _nd.get('wo_num')}
        for _wd in (delta.get('wo_deltas') or []):
            _nid = _wo2nid.get(str(_wd.get('wo', '')).replace('.0', '').strip())
            _cvb = _prev_committed.get(_nid) if _nid else None
            if _cvb is not None and _cvb.get('qty_feasible') is not None:
                _bf = float(_cvb.get('qty_feasible') or 0)
                _wd['before'] = round(_bf, 2)
                _wd['delta'] = round(float(_wd.get('after', 0) or 0) - _bf, 2)
                _wd['changed'] = abs(_wd['delta']) > 0.01

    _sim_overrides = dict(node_overrides)   # for the Excel export
    _whatif_delta  = delta                  # the delta the GRAPH paints (THIS cut alone, when isolate)
    # Store THIS cut's isolated delta so the RUNNING TOTAL can sum every cut (cumulative) while the
    # graph shows just one (user 2026-06-23).  Keyed by cut WO; re-dialing a WO replaces its entry.
    if _isolate:
        for _cw in _req_cuts:
            _whatif_cut_deltas[_cw] = delta

    # DIAGNOSTIC (user 2026-06-23): the --scenario recompute runs as a SUBPROCESS so its output is
    # captured, not shown - meaning the delta that ACTUALLY paints the graph was invisible.  Print a
    # readable summary (+ the subprocess's own [SCENARIO MODE] tail) to THIS terminal so the planner
    # can copy it (like the [whatif] block).  This is the missing half: compare it to /api/whatif.
    try:
        _wdl=delta.get('wo_deltas',[]); _cdl=delta.get('comp_deltas',[])
        _sdl=delta.get('so_deltas',[]); _stl=delta.get('stock_deltas',[])
        print("\n" + "="*62)
        print(f"[whatif_op] --SCENARIO delta that PAINTS THE GRAPH: "
              f"{len(_wdl)} WO, {len(_cdl)} comp, {len(_sdl)} SO, {len(_stl)} stock")
        print(f"[whatif_op] overrides sent: wo_uorg={wo_uorg} force_available={force_avail_list} "
              f"create_wo={create_wo_list}")
        for _x in sorted(_wdl, key=lambda d: abs(float(d.get('delta',0) or 0)), reverse=True)[:12]:
            print(f"[whatif_op]   WO {_x.get('wo')}  {_x.get('before')}->{_x.get('after')} "
                  f"(d {_x.get('delta')}) changed={_x.get('changed')}")
        for _x in sorted(_cdl, key=lambda d: float(d.get('freed',0) or 0), reverse=True)[:15]:
            print(f"[whatif_op]   comp {_x.get('comp')}  kind={_x.get('kind')} "
                  f"freed={_x.get('freed')} reconsumed={_x.get('reconsumed')} net={_x.get('delta')}")
        for _x in _sdl[:10]:
            print(f"[whatif_op]   SO {_x.get('so')}/{_x.get('fg')}  "
                  f"{_x.get('before')}->{_x.get('after')} (d {_x.get('delta')})")
        for _x in _stl[:10]:
            print(f"[whatif_op]   STOCK {_x.get('fg')}  {_x.get('before')}->{_x.get('after')} (d {_x.get('delta')})")
        for _wln in (delta.get('_fa_why') or []):
            print(f"[whatif_op] FORCE-AVAIL WHY: {_wln}")
        _tail = "\n".join((proc.stdout or "").strip().splitlines()[-8:]) if proc else "(graph estimate - no solver snapshot)"
        if _tail:
            print(f"[whatif_op] --scenario subprocess tail:\n{_tail}")
        print("="*62 + "\n")
    except Exception as _diag_exc:
        print(f"[whatif_op] delta-print diag failed: {_diag_exc}")

    # Map WO + component deltas onto graph node ids.
    # FG_WO AND WIP_WO: a cut changes phantom/WIP WO feasibility too, so the affected-only map
    # paints their before->after delta (not just FG WOs).
    _wo_to_nid = {str(nd.get('wo_num', '')).replace('.0', '').strip(): nid
                  for nid, nd in ni.items()
                  if nd.get('type') in ('FG_WO', 'WIP_WO') and nd.get('wo_num')}
    # WIP item -> its WIP_WO node ids, for the fallback below.  The --scenario re-run numbers WIP/
    # comp WOs from comp_wo (e.g. 700006) while the graph renders synthetic WIP WOs (e.g. 600019/
    # 600020) for the SAME item - so a WIP-terminal effect (force-available a raw that only lifts a
    # WIP's output) never maps by wo_num and the graph stays dark.  Map those by ITEM instead so the
    # WIP nodes light up (user 2026-07-02).
    import re as _re_map
    _item_to_wip_nids = {}
    for _idw, _ndw in ni.items():
        if _ndw.get('type') == 'WIP_WO' and _ndw.get('item'):
            _item_to_wip_nids.setdefault(str(_ndw.get('item')).strip(), []).append(_idw)
    # NORMALISED wo# -> node id (strip non-alnum), so a scenario wo like `PHANT_2821426_MCF240221`
    # still matches the graph node whose wo_num/id carries the same number - avoids the smear fallback.
    def _norm_wo(_s):
        return _re_map.sub(r'[^0-9a-z]', '', str(_s or '').lower())
    _norm_to_nid = {}
    for _idw, _ndw in ni.items():
        if _ndw.get('type') in ('FG_WO', 'WIP_WO'):
            for _key in (_ndw.get('wo_num'), _idw):
                _nk = _norm_wo(_key)
                if _nk:
                    _norm_to_nid.setdefault(_nk, _idw)
    def _resolve_wo_nid(_wd):
        _wo_raw = str(_wd.get('wo', '')).strip()
        _nid = _wo_to_nid.get(_wo_raw) or _norm_to_nid.get(_norm_wo(_wo_raw))
        if _nid:
            return _nid
        # A phantom delta is keyed `PHANT_<fgnum>_<item>` (or similar); match the SPECIFIC node whose
        # id/wo# carries the same 4+-digit number, so one cut lands on its OWN phantom - NOT smeared
        # across every sibling of that item (user 2026-07-07: cutting one FG WO reddened an unrelated one).
        _wit = str(_wd.get('item', '')).strip()
        _cands = _item_to_wip_nids.get(_wit, [])
        for _dg in _re_map.findall(r'\d{4,}', _wo_raw):
            for _cx in _cands:
                if _dg in _cx or _dg in _norm_wo(ni.get(_cx, {}).get('wo_num', '')):
                    return _cx
        return None
    nodes_out = []
    _wip_item_delta = {}          # item -> summed delta of WO deltas that STILL could not map to one node
    for wd in delta.get('wo_deltas', []):
        _nid = _resolve_wo_nid(wd)
        if not _nid:
            _wit = str(wd.get('item', '')).strip()
            if _wit and _wit in _item_to_wip_nids:
                _wip_item_delta[_wit] = _wip_item_delta.get(_wit, 0.0) + float(wd.get('delta', 0) or 0)
            continue
        nodes_out.append({
            'id': _nid, '_before_qty': wd['before'], '_after_qty': wd['after'],
            '_delta_cs': wd['delta'], '_changed': bool(wd.get('changed')),
            '_cut': wd['delta'] < -0.5, '_freed': wd['delta'] > 0.5,
        })
    # LAST-RESORT smear: only when a WIP delta matched NEITHER a wo# NOR an embedded number.  This is
    # deliberately narrow now - the specific-match above should catch the phantom-per-FG case that was
    # wrongly reddening siblings.  Keep it so a truly unmappable delta still lights *something*.
    for _wit, _wdlt in _wip_item_delta.items():
        if abs(_wdlt) <= 0.5:
            continue
        _wnids = _item_to_wip_nids[_wit]
        _share = _wdlt / len(_wnids)
        for _wnid in _wnids:
            nodes_out.append({
                'id': _wnid, '_delta_cs': round(_share, 2), '_changed': False,
                '_cut': _share < -0.5, '_freed': _share > 0.5, '_wip_item_agg': True,
            })
    for cd in delta.get('comp_deltas', []):
        _comp = str(cd.get('comp', '')).strip()
        _nid  = ('RAW_' + _comp) if ('RAW_' + _comp) in ni else None
        if not _nid:
            for _id2, _nd2 in ni.items():
                if _nd2.get('item') == _comp and _nd2.get('type') in ('RAW', 'WIP_WO', 'GHOST_WIP'):
                    _nid = _id2; break
        if not _nid:
            continue
        _kind = cd.get('kind', 'reallocated')
        nodes_out.append({
            'id': _nid, '_before_used': cd['before'], '_after_used': cd['after'],
            '_delta_used': cd['delta'], '_kind': _kind,
            '_orphan': cd.get('orphan', 0), '_reallocated': cd.get('reconsumed', 0),
            '_freed_qty': cd.get('freed', 0),
            '_to_fgs': cd.get('to_fgs', []), '_from_fgs': cd.get('from_fgs', []),
            # orphan = released & idle (blue); increased = more raw pulled in (purple)
            '_freed': cd.get('orphan', 0) > 0.5, '_cut': _kind == 'increased',
        })
    # Demand-side: SO fill (under-fill when production is cut) + FG stock level.
    _so_nid = {}; _stock_nid = {}
    for _id3, _nd3 in ni.items():
        if _nd3.get('type') == 'SO':
            _so_nid[(str(_nd3.get('so_num', '')).replace('.0', '').strip(),
                     str(_nd3.get('fg', '')).strip())] = _id3
        elif _nd3.get('type') == 'FG_STOCK':
            _stock_nid[str(_nd3.get('fg', '')).strip()] = _id3
    for sd in delta.get('so_deltas', []):
        _so = str(sd.get('so', '')).replace('.0', '').strip()
        _fg = str(sd.get('fg', '')).strip()
        _nid = _so_nid.get((_so, _fg)) or next(
            (v for (s, f), v in _so_nid.items() if s == _so), None)
        if not _nid:
            continue
        nodes_out.append({
            'id': _nid, '_so_before': sd['before'], '_so_after': sd['after'],
            '_so_delta': sd['delta'], '_so_qty': sd.get('qty', 0),
            '_cut': sd['delta'] < -0.5, '_freed': sd['delta'] > 0.5,
        })
    for st in delta.get('stock_deltas', []):
        _nid = _stock_nid.get(str(st.get('fg', '')).strip())
        if not _nid:
            continue
        nodes_out.append({
            'id': _nid, '_stock_before': st['before'], '_stock_after': st['after'],
            '_stock_delta': st['delta'],
            # aliases so the existing FG_STOCK canvas render (pool before->after) lights up
            '_before_pool': st['before'], '_after_pool': st['after'], '_delta_pool': st['delta'],
            '_cut': st['delta'] < -0.5, '_freed': st['delta'] > 0.5,
        })

    # FIRE-GHOST mapping (user 2026-07-05): the OP recomputed each turned-on ghost as a FIRE_<item> WO.
    # That synthetic WO has NO baseline graph node, so map its delta back onto the ghost node the planner
    # clicked (the node_id we stashed) - flagged _fired_ghost so the viewer renders it as a ghost that is
    # now ON, carrying the OP-COMPUTED feasibility (produced / planned).  It stays marked a ghost; turning
    # the create_wo off (create_wo_remove) drops it from the run and it reverts to 0%.
    _fired_out = []
    if _whatif_create_wo:
        # Key the FIRE_ deltas by BOTH the item field AND the WO-name suffix ('FIRE_W59821' -> 'W59821').
        # The item field can come back blank for a deep multi-level WIP, but the WO name is deterministic
        # ('FIRE_' + item), so the suffix always matches the fired ghost (user 2026-07-09: a fired WIP that
        # the engine actually produced 510 of was showing 0% because the item-keyed lookup missed).
        _fire_deltas = {}
        for wd in delta.get('wo_deltas', []):
            _wn = str(wd.get('wo', ''))
            if _wn.startswith('FIRE_'):
                _fire_deltas[_wn[len('FIRE_'):].strip()] = wd          # by WO-name suffix (never blank)
                _fi = str(wd.get('item', '')).strip()
                if _fi:
                    _fire_deltas.setdefault(_fi, wd)                    # by item too (belt-and-suspenders)
        for _git, _gmeta in _whatif_create_wo.items():
            _fd     = _fire_deltas.get(str(_git).strip())
            _gnid   = _gmeta.get('node_id') or ('RAW_' + _git)
            if _gnid not in ni:
                _gnid = next((i for i, nd in ni.items()
                              if str(nd.get('item') or nd.get('label') or '').strip() == _git
                              and nd.get('type') in ('GHOST_WIP', 'RAW')), _gnid)
            _planned = float(_gmeta.get('qty', 0) or 0)
            _after   = float(_fd.get('after', 0) or 0) if _fd else 0.0
            _feas    = (100.0 * _after / _planned) if _planned > 0 else 0.0
            _gdate = str(_gmeta.get('date', '') or '')
            # PERSIST the recomputed result on the accumulator so /api/chain can PROMOTE this ghost into a
            # real WIP_WO on every serve (fire splice, user 2026-07-06) - not just paint it once here.
            _gmeta['feas'] = round(_feas, 1); _gmeta['produced'] = round(_after, 1)
            _gmeta['item'] = _git
            nodes_out.append({
                'id': _gnid, '_fired_ghost': True, '_fired_qty': round(_after, 1),
                '_fired_planned': round(_planned, 1), '_fired_feas': round(_feas, 1),
                '_fired_date': _gdate,
                '_before_qty': 0.0, '_after_qty': round(_after, 1),
                '_delta_cs': round(_after, 1), '_changed': True, '_freed': _after > 0.5,
            })
            _fired_out.append({'item': _git, 'node_id': _gnid, 'planned': round(_planned, 1),
                               'produced': round(_after, 1), 'feas_pct': round(_feas, 1),
                               'date': _gdate})
    # FORCED-AVAILABLE nodes themselves (user 2026-07-02): the RAW node the planner marked keeps
    # showing its real (often 0) on-hand, so it looks like "nothing happened / still 0 supply".  Return
    # it flagged so the panel/canvas show it as PRESUMED UNLIMITED - the override visibly took, even
    # when the downstream effect is a Liebig no-op or lands on a WIP that can't map by wo_num.
    _fa_items = set(force_avail_list)
    if _fa_items:
        _seen_fa = set()
        for _idf, _ndf in ni.items():
            if _ndf.get('type') not in ('RAW', 'WIP_WO', 'GHOST_WIP'):
                continue
            _itf = str(_ndf.get('item') or _ndf.get('label') or '').strip()
            if _itf in _fa_items and _idf not in _seen_fa:
                _seen_fa.add(_idf)
                nodes_out.append({'id': _idf, '_forced_available': True, '_presume_supply': True})
    return jsonify({
        'nodes':        nodes_out,
        'overrides':    delta.get('overrides', {}),
        'wo_deltas':    delta.get('wo_deltas', []),
        'comp_deltas':  delta.get('comp_deltas', []),
        'so_deltas':    delta.get('so_deltas', []),
        'stock_deltas': delta.get('stock_deltas', []),
        'force_available': force_avail_list,
        'fa_why': delta.get('_fa_why') or [],
        'create_wo': _fired_out,
        'change_count': len(wo_uorg) + len(force_avail_list) + len(create_wo_list),
        'estimated': bool(delta.get('estimated')),   # True = graph estimate (no solver snapshot)
    })


@app.route('/api/export_whatif_excel')
def export_whatif_excel():
    """Download a before/after workbook for the CUMULATIVE what-if: runs the real OP
    recompute with ALL accepted UORG changes applied at once (the same engine as the
    graph cascade) so the planner can compare 'keep the recomputes' vs the OP default.
    """
    import subprocess, tempfile, shutil, json as _json, sys as _sys
    from flask import send_file
    # The before/after workbook now covers ALL what-if types (user 2026-07-05): UORG cuts,
    # force-availables, AND fired ghosts - so it's produced whenever ANY of them is active, and its
    # "What-If Actions" tab logs every change with before->after.
    _create_wo_xl = [{'item': _it, 'qty': _v['qty'], 'plant': _v.get('plant', '')}
                     for _it, _v in _whatif_create_wo.items()]
    if not (_whatif_overrides or _whatif_force_avail or _whatif_create_wo):
        return jsonify({'error': 'No what-if changes yet - dial a WO, force a component available, '
                                 'or fire a ghost first.'}), 400
    op_script = os.path.join(HERE, 'Frobozz OP 1.py')
    state_pkl = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')
    if not os.path.exists(op_script) or not os.path.exists(state_pkl):
        return jsonify({'error': 'OP script or state snapshot missing'}), 500
    xlsx_out = os.path.join(os.path.dirname(DATA_FILE), 'whatif_before_after.xlsx')
    tmpd = tempfile.mkdtemp(prefix='whatifxl_')
    try:
        ov_path = os.path.join(tmpd, 'ov.json'); scn_pkl = os.path.join(tmpd, 'scn.pkl')
        with open(ov_path, 'w', encoding='utf-8') as f:
            _json.dump({'wo_uorg': _whatif_overrides,
                        'force_available': sorted(_whatif_force_avail),
                        'create_wo': _create_wo_xl}, f)
        _env = dict(os.environ); _env['OFFLINE'] = '1'
        proc = subprocess.run(
            [_sys.executable, op_script, '--scenario', state_pkl,
             '--snapshot', scn_pkl, '--overrides', ov_path, '--xlsx', xlsx_out],
            capture_output=True, text=True, timeout=180, env=_env)
    except subprocess.TimeoutExpired:
        shutil.rmtree(tmpd, ignore_errors=True)
        return jsonify({'error': 'recompute timed out'}), 504
    finally:
        shutil.rmtree(tmpd, ignore_errors=True)
    if not os.path.exists(xlsx_out):
        return jsonify({'error': 'workbook not produced',
                        'stderr': (proc.stderr or '')[-1500:]}), 500
    return send_file(xlsx_out, as_attachment=True, download_name='whatif_before_after.xlsx')


@app.route('/api/scenario_summary')
def scenario_summary():
    """Cross-sim delta table for every FG WO + aggregate short-resolution stats."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    if _sim_state is None:
        return jsonify({'error': 'No simulation data yet  -  run the scenario first.'}), 400

    ni = G.get('_node_index', {n['id']: n for n in G['nodes']})

    rows = []
    for n in G['nodes']:
        if n.get('type') != 'FG_WO':
            continue
        nid = n['id']
        jde_qty  = float(n.get('qty_planned') or n.get('qty') or 0)
        jde_feas = float(n.get('feas_pct', 0) or 0)
        jde_cs   = float(n.get('qty_feasible', 0) or 0)
        sd       = _sim_state.get(nid, {})
        sim_feas = float(sd.get('feas_pct', jde_feas))
        sim_qty  = float(sd.get('qty_planned', jde_qty))
        sim_cs   = float(sd.get('qty_feasible', jde_cs))

        delta_feas = round(sim_feas - jde_feas, 1)
        delta_fill = round(sim_cs   - jde_cs,   1)
        action     = sd.get('action', '')

        rows.append({
            'node_id':      nid,
            'wo_num':       str(n.get('wo_num', '')).replace('.0', '').strip(),
            'fg':           n.get('fg', '') or n.get('item', ''),
            'desc':         (n.get('desc', '') or n.get('label', '') or '')[:40],
            'due_dt':       n.get('due_dt', ''),
            'jde_feas':     round(jde_feas, 1),  'jde_qty':  round(jde_qty, 1),
            'sim_feas':     round(sim_feas, 1),  'sim_qty':  round(sim_qty, 1),
            'jde_feas_cs':  round(jde_cs, 1),
            'sim_feas_cs':  round(sim_cs, 1),
            'delta_feas':   delta_feas,
            'delta_fill':   delta_fill,
            'demand_floor': sd.get('demand_floor', 0.0),
            'lambda':       sd.get('lambda', 0.0),
            'action':       action,
            # Legacy aliases so front-end r4_feas_cs / r1_feas_cs references still work
            'r1_feas_cs':   round(jde_cs, 1),
            'r2_feas_cs':   round(sim_cs, 1),
            'r3_feas_cs':   round(sim_cs, 1),
            'r4_feas_cs':   round(sim_cs, 1),
            'r1_feas':      round(jde_feas, 1),
            'r2_feas':      round(sim_feas, 1),
            'r4_feas':      round(sim_feas, 1),
            'r1_qty':       round(jde_qty, 1),
            'r4_qty':       round(sim_qty, 1),
        })

    rows.sort(key=lambda x: (-abs(x['delta_feas']), x['desc']))

    short_jde = [r for r in rows if r['jde_feas'] < 99.5]
    resolved  = [r for r in rows if r['jde_feas'] < 99.5 and r['sim_feas'] >= 99.5]
    improved  = [r for r in rows if r['jde_feas'] < 99.5 and 0 < r['delta_feas'] < 99.5 - r['jde_feas']]
    cut_worse = [r for r in rows if r['delta_feas'] < -0.1]

    # â"€â"€ SO-based gain calculation â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    stk_to_fgwos_ss: dict = {}
    for e in G['edges']:
        if e.get('type') == 'FG_TO_STOCK':
            stk_to_fgwos_ss.setdefault(e.get('target', ''), []).append(e.get('source', ''))
    for _stk in stk_to_fgwos_ss:
        stk_to_fgwos_ss[_stk].sort(key=lambda _n: ni.get(_n, {}).get('start_dt', '') or '9999')

    def _wo_for_ship_ss(stk_nid, ship_dt):
        wos = stk_to_fgwos_ss.get(stk_nid, [])
        if not wos: return None
        best = wos[0]
        for _n in wos:
            if (ni.get(_n, {}).get('start_dt', '') or '') <= ship_dt: best = _n
            else: break
        return best

    fg_fill_jde: dict = {}; fg_fill_sim: dict = {}
    for n2 in G['nodes']:
        if n2.get('type') != 'FG_WO': continue
        nid2    = n2['id']
        jde_cs2 = float(n2.get('qty_feasible', 0) or 0)
        fg_oh2  = float(n2.get('fg_oh', 0) or 0)
        sd2     = _sim_state.get(nid2, {})
        sim_cs2 = float(sd2.get('qty_feasible', jde_cs2))
        fg_fill_jde[nid2] = jde_cs2 + fg_oh2
        fg_fill_sim[nid2] = max(sim_cs2 + fg_oh2, fg_fill_jde[nid2])

    spoken_jde: dict = {}; spoken_sim: dict = {}
    total_so_gain = 0.0; total_so_lost = 0.0; seen_so: set = set()

    def _so_delta(fg_nid, so_nid):
        nonlocal total_so_gain, total_so_lost
        if so_nid in seen_so: return
        seen_so.add(so_nid)
        so_qty = float(ni.get(so_nid, {}).get('qty', 0) or 0)
        if so_qty <= 0: return
        r1_avail = max(0.0, fg_fill_jde.get(fg_nid, 0) - spoken_jde.get(fg_nid, 0))
        r4_avail = max(0.0, fg_fill_sim.get(fg_nid, 0) - spoken_sim.get(fg_nid, 0))
        r1_f = min(so_qty, r1_avail); r4_f = min(so_qty, r4_avail)
        spoken_jde[fg_nid] = spoken_jde.get(fg_nid, 0) + r1_f
        spoken_sim[fg_nid] = spoken_sim.get(fg_nid, 0) + r4_f
        if r1_f < so_qty - 0.5:
            delta = r4_f - r1_f
            if delta > 0: total_so_gain += delta
            else:         total_so_lost += delta

    for e in G['edges']:
        etype = e.get('type', '')
        if etype == 'FG_TO_SO':
            _so_delta(e.get('source', ''), e.get('target', ''))
        elif etype == 'STOCK_TO_SO':
            _ship = ni.get(e.get('target', ''), {}).get('ship_dt', '') or ''
            fg_n2 = _wo_for_ship_ss(e.get('source', ''), _ship)
            if fg_n2: _so_delta(fg_n2, e.get('target', ''))

    return jsonify({
        'runs_avail': 1,
        'rows':       rows,
        'summary': {
            'n_short_r1':    len(short_jde),
            'n_resolved':    len(resolved),
            'n_improved':    len(improved),
            'n_cut_worse':   len(cut_worse),
            'total_gain_cs': round(total_so_gain, 1),
            'total_lost_cs': round(total_so_lost, 1),
        },
    })


def _compute_node_deltas(ni=None):
    """Compute per-node R1->R4 deltas from the loaded graph and _sim_state.

    Returns node_deltas dict keyed by node_id.  Shared by delta_bom and
    export_scenario_excel so both see the same numbers.
    """
    if ni is None:
        ni = G.get('_node_index', {n['id']: n for n in G['nodes']})

    raw_nids = {n['id'] for n in G['nodes'] if n.get('type') == 'RAW'}
    wip_nids = {n['id'] for n in G['nodes']
                if n.get('type') == 'WIP_WO'
                and not n.get('is_wip_oh')
                and n.get('wo_num') != 'OH'
                and not n['id'].startswith('WIPOH_')}

    fg_in  = {}; wip_in = {}
    for e in G['edges']:
        if e.get('type') == 'UORG_DEMAND': continue
        s, t = e.get('source', ''), e.get('target', '')
        if ni.get(t, {}).get('type') == 'FG_WO': fg_in.setdefault(t, []).append((s, e))
        if t in wip_nids: wip_in.setdefault(t, []).append((s, e))

    node_deltas: dict = {}
    for n in G['nodes']:
        if n.get('type') != 'FG_WO': continue
        nid      = n['id']
        jde_qty  = float(n.get('qty_planned') or n.get('qty') or 0)
        jde_feas = float(n.get('feas_pct', 0) or 0)
        fg_oh    = float(n.get('fg_oh', 0) or 0)
        sd       = _sim_state.get(nid, {})
        sim_qty  = float(sd.get('qty_planned', jde_qty))
        sim_feas = float(sd.get('feas_pct',   jde_feas))
        jde_cs   = float(n.get('qty_feasible', 0) or 0)
        sim_cs   = float(sd.get('qty_feasible', jde_cs))
        r1_fill  = jde_cs + fg_oh
        r4_fill  = max(sim_cs + fg_oh, r1_fill)
        node_deltas[nid] = {
            'node_type':   'FG_WO',
            'r1_qty':      round(jde_qty, 1),  'r4_qty':  round(sim_qty, 1),
            'r1_feas':     round(jde_feas, 1), 'r4_feas': round(sim_feas, 1),
            'r1_fill':     round(r1_fill, 1),  'r4_fill': round(r4_fill, 1),
            'delta_fill':  round(r4_fill - r1_fill, 1),
            'delta_qty':   round(sim_qty - jde_qty, 1),
            'delta_feas':  round(sim_feas - jde_feas, 1),
        }

    stk_to_fgwos_db: dict = {}
    for e in G['edges']:
        if e.get('type') == 'FG_TO_STOCK':
            stk_to_fgwos_db.setdefault(e.get('target', ''), []).append(e.get('source', ''))
    for _stk in stk_to_fgwos_db:
        stk_to_fgwos_db[_stk].sort(key=lambda _n: ni.get(_n, {}).get('start_dt', '') or '9999')

    def _wo_for_ship_db(stk_nid, ship_dt):
        wos = stk_to_fgwos_db.get(stk_nid, [])
        if not wos: return None
        best = wos[0]
        for _n in wos:
            if (ni.get(_n, {}).get('start_dt', '') or '') <= ship_dt: best = _n
            else: break
        return best

    fg_fill_spoken_jde: dict = {}; fg_fill_spoken_sim: dict = {}
    so_rows = []; seen_so: set = set()

    def _add_so_delta(fg_nid, so_nid):
        if so_nid in seen_so: return
        fd = node_deltas.get(fg_nid)
        if not fd: return
        so_n   = ni.get(so_nid, {})
        so_qty = float(so_n.get('qty', 0) or 0)
        if so_qty <= 0: return
        r1_avail = max(0.0, fd['r1_fill'] - fg_fill_spoken_jde.get(fg_nid, 0.0))
        r4_avail = max(0.0, fd['r4_fill'] - fg_fill_spoken_sim.get(fg_nid, 0.0))
        r1_f = min(so_qty, r1_avail); r4_f = min(so_qty, r4_avail)
        fg_fill_spoken_jde[fg_nid] = fg_fill_spoken_jde.get(fg_nid, 0.0) + r1_f
        fg_fill_spoken_sim[fg_nid] = fg_fill_spoken_sim.get(fg_nid, 0.0) + r4_f
        rec = {
            'node_type':   'SO',
            'so_qty':      round(so_qty, 1),
            'r1_fill':     round(r1_f, 1),  'r4_fill': round(r4_f, 1),
            'delta_fill':  round(r4_f - r1_f, 1),
            'still_short': r4_f < so_qty - 0.5,
            'was_short':   r1_f < so_qty - 0.5,
            'desc':        so_n.get('desc', '') or so_n.get('label', ''),
            'ship_dt':     so_n.get('ship_dt', ''),
            'fg_nid':      fg_nid,
        }
        node_deltas[so_nid] = rec; so_rows.append(rec); seen_so.add(so_nid)

    for e in G['edges']:
        etype = e.get('type', '')
        if etype == 'FG_TO_SO':
            _add_so_delta(e.get('source', ''), e.get('target', ''))
        elif etype == 'STOCK_TO_SO':
            _stk  = e.get('source', '')
            _so   = e.get('target', '')
            _ship = (ni.get(_so, {}).get('ship_dt', '') or '')
            _fg   = _wo_for_ship_db(_stk, _ship)
            if _fg: _add_so_delta(_fg, _so)

    demand_delta:    dict = {}
    demand_freed:    dict = {}
    demand_absorbed: dict = {}
    # R1 physical consumption per raw node: total lbs actually committed in R1.
    # Freed demand cannot exceed what was physically allocated in R1.
    r1_phys_consumed: dict = {}

    for nid, fd in node_deltas.items():
        if fd.get('node_type') != 'FG_WO': continue
        r1_qty = fd['r1_qty']
        if r1_qty <= 0: continue
        fg_n    = ni.get(nid, {})
        jde_cs2 = float(fg_n.get('qty_feasible', 0) or 0)
        sim_cs2 = float(_sim_state.get(nid, {}).get('qty_feasible', jde_cs2))
        delta_cs = sim_cs2 - jde_cs2
        r1_frac  = min(1.0, jde_cs2 / r1_qty) if r1_qty > 0 else 0.0

        for src, e in fg_in.get(nid, []):
            need = float(e.get('need_lbs', 0) or 0)
            if need <= 0: continue
            if src in raw_nids:
                r1_phys_consumed[src] = r1_phys_consumed.get(src, 0.0) + need * r1_frac
                if abs(delta_cs) >= 0.5:
                    lbs = need * abs(delta_cs) / r1_qty
                    if delta_cs < 0: demand_freed[src]    = demand_freed.get(src, 0.0)    + lbs
                    else:            demand_absorbed[src]  = demand_absorbed.get(src, 0.0) + lbs
                    demand_delta[src] = demand_delta.get(src, 0.0) + need * delta_cs / r1_qty
            elif src in wip_nids:
                if abs(delta_cs) >= 0.5:
                    wip_need = need
                    wip_lbs  = wip_need * abs(delta_cs) / r1_qty
                    if delta_cs < 0: demand_freed[src]    = demand_freed.get(src, 0.0)    + wip_lbs
                    else:            demand_absorbed[src]  = demand_absorbed.get(src, 0.0) + wip_lbs
                    demand_delta[src] = demand_delta.get(src, 0.0) + wip_need * delta_cs / r1_qty
                wip_uorg = float(ni.get(src, {}).get('qty', 0) or 0)
                if wip_uorg <= 0: continue
                for raw2, e2 in wip_in.get(src, []):
                    if raw2 not in raw_nids: continue
                    need2 = float(e2.get('need_lbs', 0) or 0)
                    if need2 <= 0: continue
                    r1_phys_consumed[raw2] = r1_phys_consumed.get(raw2, 0.0) + (need2 / wip_uorg) * need * r1_frac
                    if abs(delta_cs) >= 0.5:
                        raw_lbs = (need2 / wip_uorg) * need * abs(delta_cs) / r1_qty
                        if delta_cs < 0: demand_freed[raw2]    = demand_freed.get(raw2, 0.0)    + raw_lbs
                        else:            demand_absorbed[raw2]  = demand_absorbed.get(raw2, 0.0) + raw_lbs
                        demand_delta[raw2] = demand_delta.get(raw2, 0.0) + (need2/wip_uorg)*need*delta_cs/r1_qty

    for nid2, delta_lbs in demand_delta.items():
        if abs(delta_lbs) < 0.5: continue
        n2       = ni.get(nid2, {})
        # Cap freed at R1 physical consumption: cannot release more demand than was
        # actually committed in R1 (prevents freed > on-hand when algorithm changes).
        r1_cap   = r1_phys_consumed.get(nid2, float('inf'))
        freed    = round(min(demand_freed.get(nid2, 0.0), r1_cap), 1)
        absorbed = round(demand_absorbed.get(nid2, 0.0), 1)
        orphaned = round(max(0.0, freed - absorbed), 1)
        node_deltas[nid2] = {
            'node_type':        n2.get('type', ''),
            'delta_demand_lbs': round(delta_lbs, 1),
            'freed_lbs':        freed,
            'absorbed_lbs':     absorbed,
            'orphaned_lbs':     orphaned,
        }

    return node_deltas, so_rows


@app.route('/api/delta_bom')
def delta_bom():
    """Net delta at every graph node from JDE baseline to simulation result.

    Returns {node_id: delta_record} where each record carries before/after values.
    FG_WO   -  qty and feas%
    SO      -  fill (cases covered vs demand)
    WIP_WO  -  demand change (lbs)
    RAW     -  demand change (lbs) across all consumers
    """
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    if _sim_state is None:
        return jsonify({'error': 'No simulation data yet  -  run the scenario first.'}), 400

    ni = G.get('_node_index', {n['id']: n for n in G['nodes']})
    node_deltas, so_rows = _compute_node_deltas(ni)

    so_resolved    = sum(1 for s in so_rows if s['was_short'] and not s['still_short'])
    so_still_short = sum(1 for s in so_rows if s['still_short'])
    so_improved    = sum(1 for s in so_rows if s['was_short'] and s['delta_fill'] > 0.5 and s['still_short'])

    return jsonify({
        'node_deltas': node_deltas,
        'runs_avail':  1,
        'so_summary': {
            'n_sos':         len(so_rows),
            'n_resolved':    so_resolved,
            'n_improved':    so_improved,
            'n_still_short': so_still_short,
        },
        'so_rows': sorted(so_rows, key=lambda s: -(s['delta_fill'])),
    })

@app.route('/api/export_scenario_excel')
def export_scenario_excel():
    """Export optimizer results: Tab 1 Component Supply, Tab 2 WO & SO Pegging."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    if not _HAS_OPENPYXL:
        return jsonify({'error': 'openpyxl not installed'}), 500
    if _sim_state is None:
        return jsonify({'error': 'No simulation data  -  run the scenario first.'}), 400

    import io
    ni = G.get('_node_index', {n['id']: n for n in G['nodes']})

    # ── What-If overlay source = the OP --scenario delta (the SAME faithful recompute
    #    the graph cascade uses), NOT the daily sim.  Baseline columns stay = the OP;
    #    untouched rows default to that baseline and only what the cascade actually
    #    changed differs.  Active only when the last cascade carried changes. ──────────
    _wf = bool(_sim_overrides) or bool(_whatif_force_avail)   # force-available is a what-if too
    _wd = (_whatif_delta or {}) if _wf else {}
    # SO fill CHANGE per (order, FG) from the what-if.  Keyed by (so, fg) because ONE order number
    # can have a row per FG (SO_{son}_{fg} nodes) - keying by `so` alone collided.  Applied below as
    # OP-baseline-fill + this delta, so the What-If column = the OP fill plus exactly what the
    # cascade changed (untouched SOs -> delta 0 -> mirror the baseline, which is correct).
    # (Was keyed by `so` only and read the engine's absolute `after` on a DIFFERENT fill basis than
    # the baseline column, so even changed rows could look unchanged - user 2026-06-22.)
    _aft_delta: dict = {}
    for _sd in _wd.get('so_deltas', []):
        _kso = str(_sd.get('so', '')).replace('.0', '').strip()
        _kfg = str(_sd.get('fg', '')).strip()
        _dv  = float(_sd.get('delta', 0) or 0)
        _aft_delta[(_kso, _kfg)] = _dv
        _aft_delta.setdefault((_kso, ''), _dv)   # fg-agnostic fallback
    # per-WO qty ratio (after/before) scales that WO's component pegs; 1.0 = unchanged.
    _wo_ratio: dict = {}
    for _wdz in _wd.get('wo_deltas', []):
        _bq = float(_wdz.get('before', 0) or 0); _aq = float(_wdz.get('after', 0) or 0)
        _wo_ratio[str(_wdz.get('wo', '')).replace('.0', '').strip()] = (_aq / _bq) if _bq > 0.001 else 1.0
    # genuine stranded fragments: the OP's own orphan/freed/absorbed per component (NOT
    # "any leftover on-hand", which produced the false-orphan flood from the daily sim).
    _comp_orphan: dict = {}
    for _cdz in _wd.get('comp_deltas', []):
        _comp_orphan[str(_cdz.get('comp', '')).strip()] = {
            'orphan':   float(_cdz.get('orphan', 0) or 0),
            'freed':    float(_cdz.get('freed', 0) or 0),
            'absorbed': float(_cdz.get('reconsumed', 0) or 0),
        }

    # â"€â"€ Shared style helpers â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    HDR   = Font(bold=True, color='FFFFFF')
    BG_BLU  = PatternFill('solid', fgColor='1A2035')
    BG_CUT  = PatternFill('solid', fgColor='2D1040')
    BG_UP   = PatternFill('solid', fgColor='0A2018')
    BG_FREE = PatternFill('solid', fgColor='0A1A28')
    GRN_F   = Font(bold=True, color='1FCC7A')
    PUR_F   = Font(bold=True, color='818CF8')
    AMB_F   = Font(bold=True, color='E8A020')
    RED_F   = Font(bold=True, color='E83C3C')
    CTR     = Alignment(horizontal='center')

    def pct_font(v):
        if v >= 99:  return GRN_F
        if v > 0:    return AMB_F
        return RED_F

    def set_hdr(ws, cols):
        for ci, title in enumerate(cols, 1):
            c = ws.cell(1, ci, title)
            c.font = HDR; c.fill = BG_BLU; c.alignment = CTR
        ws.row_dimensions[1].height = 16

    def col_w(ws, widths):
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

    wb = openpyxl.Workbook()

    # â"€â"€ Additional styles â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    BG_PUR  = PatternFill('solid', fgColor='100820')   # WIP rows
    BG_BLU2 = PatternFill('solid', fgColor='060E1A')   # RAW rows
    BG_OR   = PatternFill('solid', fgColor='1A0800')   # orphan highlight
    BG_SEC  = PatternFill('solid', fgColor='050A14')   # section header
    BG_WO   = PatternFill('solid', fgColor='0A1020')   # WO header row
    GRN_F   = Font(bold=True, color='1FCC7A')
    AMB_F   = Font(bold=True, color='E8A020')
    RED_F   = Font(bold=True, color='E83C3C')
    CTR     = Alignment(horizontal='center')

    def pct_font(v):
        if v >= 99:  return GRN_F
        if v > 0:    return AMB_F
        return RED_F

    # Tab 1 - Stranded Components
    # Section A: RAW supply that had a restoration tag (freed by a cut WO) but could NOT
    #            be re-placed into any WO. Pre-existing OH surplus is excluded.
    #            stranded_lbs = min(total_tagged_by_cuts, end_oh)
    # Section B: WIP over-produced this run and not consumed  -  pre-existing WIP OH is excluded.
    ws1 = wb.active; ws1.title = 'Stranded Components'
    hdr1 = ['Kind', 'Item', 'Description',
            'Orphaned (lbs)', 'Freed by Cuts (lbs)', 'Absorbed by Others (lbs)', 'Detail']
    for ci, title in enumerate(hdr1, 1):
        c = ws1.cell(1, ci, title)
        c.font = Font(bold=True, color='FFFFFF'); c.fill = BG_BLU; c.alignment = CTR
    ws1.row_dimensions[1].height = 16
    row1 = 2

    N_HDR = len(hdr1)

    def _sec_banner(label, color='E8A020'):
        nonlocal row1
        c = ws1.cell(row1, 1, label)
        c.fill = PatternFill('solid', fgColor='0D0D0D')
        c.font = Font(bold=True, color=color)
        ws1.merge_cells(start_row=row1, start_column=1,
                        end_row=row1, end_column=N_HDR)
        row1 += 1

    def _data_row(kind, item, desc, stranded, tagged_or_oh, consumed, source,
                  stranded_col=4):
        nonlocal row1
        vals = [kind, item, (desc or '')[:45],
                round(stranded, 1),
                round(tagged_or_oh, 1) if tagged_or_oh is not None else ' - ',
                round(consumed, 1),
                (source or '')[:65]]
        for ci, v in enumerate(vals, 1):
            c = ws1.cell(row1, ci, v)
            c.fill = BG_OR
            if ci == stranded_col:
                c.font = Font(bold=True, color='FFA040')
            elif ci == N_HDR:
                c.font = Font(color='886644', italic=True)
            else:
                c.font = Font(color='DDDDDD')
        row1 += 1

    if _wf and _comp_orphan:
        # ── Stranded = components the OP's --scenario recompute freed by the cut WOs
        #    but NO other WO could absorb.  orphan / freed / absorbed come STRAIGHT from
        #    the OP delta (comp_deltas), so this is the optimizer's own accounting - it
        #    can no longer flag every component that merely has leftover on-hand (the
        #    daily-sim "end_oh > 0.5" test was the false-orphan flood). ────────────────
        _stranded_rows = []
        for _comp, _od in _comp_orphan.items():
            _orphaned = round(_od.get('orphan', 0.0), 1)
            if _orphaned < 0.5:
                continue
            _freed = round(_od.get('freed', 0.0), 1)
            _abs   = round(_od.get('absorbed', 0.0), 1)
            _gn = next((x for x in G['nodes']
                        if (x.get('item') == _comp or x.get('label') == _comp)
                        and x.get('type') in ('RAW', 'WIP_WO', 'WIP', 'GHOST_WIP')), {})
            _kind  = 'WIP' if 'WIP' in str(_gn.get('type', '')) else 'RAW'
            _desc  = _gn.get('desc', '')
            _source = f'Freed {_freed:,.0f} lbs by cuts; {_abs:,.0f} lbs absorbed by other WOs'
            _stranded_rows.append((_orphaned, _kind, _comp, _desc, _freed, _abs, _source))
        _stranded_rows.sort(key=lambda x: -x[0])

        if _stranded_rows:
            _sec_banner(
                f'ORPHANED FRAGMENTS   -   {len(_stranded_rows)} components freed by cut WOs'
                f' that no other WO could absorb',
                'FFA040'
            )
            for _orphaned, _kind, _label, _desc, _freed, _abs, _source in _stranded_rows:
                _data_row(_kind, _label, _desc, _orphaned, _freed, _abs, _source)
        else:
            _sec_banner(
                'ORPHANED FRAGMENTS   -   none (all freed supply was absorbed by other WOs)',
                '1FCC7A'
            )
    elif _wf:
        _sec_banner(
            'ORPHANED FRAGMENTS   -   none (all freed supply was absorbed by other WOs)',
            '1FCC7A'
        )
    else:
        ws1.cell(row1, 1, 'No what-if active  -  cut a WO in the viewer, then export.')

    for i, w in enumerate([8, 22, 40, 16, 18, 14, 55], 1):
        ws1.column_dimensions[get_column_letter(i)].width = w


    # ══════════════════════════════════════════════════════════════════════════════
    # Tab 2  -  WO Component Pegging  (flat, one row per WO × Component)
    # Matches the shape of JDE F3111 Work Order Parts List for easy comparison.
    # ══════════════════════════════════════════════════════════════════════════════
    ws2 = wb.create_sheet('WO Component Pegging')
    hdr2 = ['WO Type', 'WO Number', 'Parent Item', 'Description', 'Due Date',
            'Planned (cs)', 'Produced (cs)', 'Feas %',
            'Component Item', 'Component Description', 'Lbs Consumed']
    for ci, title in enumerate(hdr2, 1):
        c = ws2.cell(1, ci, title)
        c.font = Font(bold=True, color='FFFFFF'); c.fill = BG_BLU; c.alignment = CTR
    ws2.row_dimensions[1].height = 16
    row2 = 2

    def _r2_row(wo_type, wo_num, parent_item, desc, due_dt,
                planned, produced, feas_pct,
                comp_item, comp_desc, lbs_consumed):
        nonlocal row2
        _pf = pct_font(feas_pct)
        vals = [wo_type, wo_num, parent_item, (desc or '')[:40],
                due_dt or '',
                round(planned, 1), round(produced, 1), round(feas_pct, 1),
                comp_item, (comp_desc or '')[:35], round(lbs_consumed, 1)]
        _bg = BG_PUR if wo_type == 'WIP WO' else BG_WO
        for ci, v in enumerate(vals, 1):
            c = ws2.cell(row2, ci, v)
            c.fill = _bg
            if ci == 8:
                c.font = _pf
            elif ci >= 9:
                c.font = Font(color='C8D0DF')
            else:
                c.font = Font(color='E8EDF7')
        row2 += 1

    # FG Work Orders
    for n in sorted(G['nodes'], key=lambda x: (x.get('due_dt') or '', x.get('wo_num') or '')):
        if n.get('type') != 'FG_WO':
            continue
        nid     = n['id']
        sd      = _sim_state.get(nid, {})
        planned = float(n.get('qty_planned') or n.get('qty') or sd.get('qty_planned', 0))
        produced= sd.get('qty_feasible', 0.0)
        feas_p  = sd.get('feas_pct', 0.0)
        wc      = _sim_wo_consumption.get(nid, {})
        parent_item = n.get('fg') or n.get('item', '')
        desc        = n.get('desc', '')
        wo_num      = n.get('wo_num', nid)
        due_dt      = n.get('due_dt', '')
        _comps = []
        for raw_nid, lbs in wc.get('raw', {}).items():
            rn = ni.get(raw_nid, {})
            _comps.append((rn.get('item') or rn.get('label') or raw_nid,
                           rn.get('desc', ''), lbs))
        for wip_item, lbs in wc.get('wip', {}).items():
            _wn = next((n2 for n2 in G['nodes']
                        if n2.get('item') == wip_item and n2.get('is_wip_oh')), None)
            _comps.append((wip_item, (_wn or {}).get('desc', ''), lbs))
        if _comps:
            for ci, cd, cl in sorted(_comps, key=lambda x: x[0]):
                _r2_row('FG WO', wo_num, parent_item, desc, due_dt,
                        planned, produced, feas_p, ci, cd, cl)
        else:
            # WO with no component consumption recorded  -  still show the WO row
            _r2_row('FG WO', wo_num, parent_item, desc, due_dt,
                    planned, produced, feas_p, ' - ', '', 0)

    # WIP Work Orders
    for n in sorted(G['nodes'], key=lambda x: (x.get('due_dt') or '', x.get('wo_num') or '')):
        if n.get('type') != 'WIP_WO' or n.get('is_wip_oh') or n.get('wo_num') == 'OH':
            continue
        nid      = n['id']
        wc       = _sim_wipwo_consumption.get(nid, {})
        produced = wc.get('produced', 0.0)
        planned  = float(n.get('qty') or n.get('wip_planned', 0) or 0)
        feas_p   = (produced / planned * 100.0) if planned > 0 else 0.0
        parent_item = wc.get('item') or n.get('item') or n.get('fg', '')
        desc     = n.get('desc', '')
        wo_num   = n.get('wo_num', nid)
        due_dt   = n.get('due_dt', '')
        _comps   = [(ni.get(r, {}).get('item') or ni.get(r, {}).get('label') or r,
                     ni.get(r, {}).get('desc', ''), lbs)
                    for r, lbs in wc.get('raw', {}).items()]
        if _comps:
            for ci, cd, cl in sorted(_comps, key=lambda x: x[0]):
                _r2_row('WIP WO', wo_num, parent_item, desc, due_dt,
                        planned, produced, feas_p, ci, cd, cl)
        else:
            _r2_row('WIP WO', wo_num, parent_item, desc, due_dt,
                    planned, produced, feas_p, ' - ', '', 0)

    for i, w in enumerate([10, 14, 22, 38, 12, 14, 14, 9, 22, 36, 14], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    # What-If overlay maps (_wf, _aft_delta, _wo_ratio, _comp_orphan) are built up-front
    # from the OP --scenario delta at the top of this function - the faithful source,
    # NOT the daily sim.  (The Run-Out tabs below still read _sim_daily; that time-phased
    # series is the next piece to move onto the OP.)

    # ==========================================================================
    # Tab 3  -  WO Pegging (lot-level, to replicate by hand in JDE)
    #   For each WO that CAN run: one row per component x SOURCE LOT giving the
    #   qty the planner should peg and WHEN/WHERE it enters the pool, e.g.
    #     WO 600013 / RAW03 :  On-Hand 270 lbs ;  PO 8004 270 lbs (arrives 6-20)
    #     WO 600004 / WIP22 :  WIP WO 600013 450 lbs (ready 6-12)
    #   FIFO over due-date order: On-Hand and earliest POs are claimed first,
    #   and a PO is never pegged to a WO that is due before the PO arrives.
    #   A WO that CAN'T run (0% feasible - missing a component) pegs NOTHING:
    #   one "CANNOT RUN - peg nothing" line, so its components stay in On-Hand
    #   for WOs that can run. Shortfalls live in the Shorted SO / Run-Out tabs.
    # ==========================================================================
    ws3 = wb.create_sheet('WO Pegging')
    _peg_cols = ['WO Type', 'WO Number', 'Parent Item', 'Due Date',
                 'Component', 'Description', 'Source', 'Enters Pool', 'Qty to Peg (lbs)']
    _peg_w    = [9, 14, 12, 12, 11, 30, 22, 13, 15]
    if _wf:
        _peg_cols += ['What-If Qty', 'Δ Qty']   # per (WO, component); on first lot row
        _peg_w    += [12, 11]
    set_hdr(ws3, _peg_cols)
    col_w(ws3, _peg_w)

    # Each raw's available lots: On-Hand first, then each PO (by arrival date).
    _raw_lots = {}   # raw_nid -> [[src, date_or_'', remaining], ...]
    for _n in G['nodes']:
        if _n.get('type') != 'RAW':
            continue
        _lots = []
        # Always-available raws (stocking type 0/F/N) are never inventoried; the
        # planner rule is to assume them available and fill each WO's need. Show a
        # single unlimited "Always available" lot instead of a real On-Hand draw.
        if _n.get('_always_available'):
            _stk = str(_n.get('_stk_type', '') or '').strip()
            _raw_lots[_n['id']] = [['Always available (stk ' + _stk + ')' if _stk
                                    else 'Always available', '', 1e15]]
            continue
        _oh = float(_n.get('oh', 0) or 0)
        # Per-(plant, lot, expiration) On-Hand rows when the plant/lot/expiration model
        # supplied them (FEFO order: soonest-to-expire first).  Only USABLE lots (at this
        # node's sourcing plant) are drawable; stock stranded at another plant is omitted.
        _oh_lots = _n.get('_oh_lots')
        if _oh_lots:
            for _L in _oh_lots:
                if not _L.get('usable', True):
                    continue
                _q = float(_L.get('qty', 0) or 0)
                if _q <= 0:
                    continue
                _pl_lbl = '/'.join(x for x in (str(_L.get('plant', '') or ''),
                                                str(_L.get('lot', '') or '')) if x)
                _lots.append(['On-Hand ' + _pl_lbl if _pl_lbl else 'On-Hand',
                              str(_L.get('expiration', '') or ''), _q])
        elif _oh > 0:
            _lots.append(['On-Hand', '', _oh])
        for _pl in (_n.get('po_lines') or []):
            _q = float(_pl.get('qty_lbs', 0) or 0)
            if _q > 0:
                _lots.append(['PO ' + str(_pl.get('po_num', '?')),
                              str(_pl.get('arrive_dt', '')), _q])
        # On-Hand lots first (grouped, FEFO by expiration), then POs by arrival date.
        _lots.sort(key=lambda L: (0, L[1] or '9999') if str(L[0]).startswith('On-Hand')
                   else (1, L[1] or ''))
        _raw_lots[_n['id']] = _lots

    # Each WIP item's available lots: WIP On-Hand, then each producing WIP WO.
    # Sourced straight from the OP graph (qty_feasible is the OP's committed make).
    _wip_lots = {}   # item -> [[src, date, remaining], ...]
    _wip_oh: dict = {}   # item -> on-hand (deduped, max across WO nodes)
    _wip_oh_lots: dict = {}   # item -> per-(plant,lot,expiration) OH detail (plant/lot model)
    for _n in G['nodes']:
        if _n.get('type') == 'WIP_WO':
            _it = _n.get('item', ''); _w = float(_n.get('wip_oh', 0) or 0)
            if _it and _w > 0:
                _wip_oh[_it] = max(_wip_oh.get(_it, 0.0), _w)
        if _n.get('is_wip_oh'):
            _it = _n.get('item') or _n.get('label', '')
            _w  = float(_n.get('oh', 0) or _n.get('wip_oh', 0) or 0)
            if _it and _w > 0:
                _wip_oh[_it] = max(_wip_oh.get(_it, 0.0), _w)
        # Capture the per-lot OH detail the OP attached (RAW-WIP twin or WIP_WO node).
        _it2 = _n.get('item') or _n.get('label', '')
        if _it2 and _n.get('_oh_lots') and _it2 not in _wip_oh_lots:
            _wip_oh_lots[_it2] = _n.get('_oh_lots')
    for _it, _w in _wip_oh.items():
        _lots_d = _wip_oh_lots.get(_it)
        if _lots_d:
            for _L in _lots_d:                       # per (plant, lot, expiration), FEFO, usable
                if not _L.get('usable', True):
                    continue
                _q = float(_L.get('qty', 0) or 0)
                if _q <= 0:
                    continue
                _pl_lbl = '/'.join(x for x in (str(_L.get('plant', '') or ''),
                                                str(_L.get('lot', '') or '')) if x)
                _wip_lots.setdefault(_it, []).append(
                    ['On-Hand (WIP) ' + _pl_lbl if _pl_lbl else 'On-Hand (WIP)',
                     str(_L.get('expiration', '') or ''), _q])
        else:
            _wip_lots.setdefault(_it, []).append(['On-Hand (WIP)', '', _w])
    for _n in G['nodes']:
        if _n.get('type') != 'WIP_WO':
            continue
        _it = _n.get('item', ''); _qf = float(_n.get('qty_feasible', 0) or 0)
        if _it and _qf > 0:
            _wip_lots.setdefault(_it, []).append(
                ['WIP WO ' + str(_n.get('wo_num', _n['id'])).replace('.0', ''),
                 str(_n.get('due_dt', '')), _qf])
    for _it in _wip_lots:
        # On-Hand lots first (FEFO by expiration), then producing WIP WOs by due date.
        _wip_lots[_it].sort(key=lambda L: (0, L[1] or '9999') if str(L[0]).startswith('On-Hand')
                            else (1, L[1] or ''))

    def _draw_lots(lots, qty):
        """Draw qty FIFO (On-Hand first, then POs by arrival). Returns [(src, date, qty)].
        Late POs are NOT skipped - their arrival date is shown so timing is visible."""
        out = []; need = float(qty or 0)
        for lot in lots:
            if need <= 0.01:
                break
            if lot[2] <= 0.01:
                continue
            take = min(need, lot[2]); lot[2] -= take
            out.append((lot[0], lot[1], take)); need -= take
        if need > 0.01:
            out.append(('(no lot - check supply)', '', need))
        return out

    # Pull the complete per-WO BOM + the OP's allocation straight from the BOM EDGES
    # (comp_diag on the nodes is only a partial diagnostic - it can omit covered or
    # non-binding components, e.g. the phantom WIP24 on FG002).  Each BOM edge is one
    # (WO, component) carrying _got_lbs (the OP allocated) and need_lbs, so per-WO /
    # component totals match the OP exactly.
    _raw_nids_p = {n['id'] for n in G['nodes'] if n.get('type') == 'RAW'}
    _wip_nids_p = {n['id'] for n in G['nodes'] if n.get('type') == 'WIP_WO'}
    _wo_nids_p  = _wip_nids_p | {n['id'] for n in G['nodes'] if n.get('type') == 'FG_WO'}
    _wo_edges: dict = {}   # wo_nid -> [bom edge, ...]
    for _e in G['edges']:
        if _e.get('type') == 'UORG_DEMAND':
            continue
        _t, _s = _e.get('target', ''), _e.get('source', '')
        if _t in _wo_nids_p and (_s in _raw_nids_p or _s in _wip_nids_p):
            _wo_edges.setdefault(_t, []).append(_e)

    _all_wos = [n for n in G['nodes']
                if n['id'] in _wo_nids_p and not n.get('is_wip_oh') and n.get('wo_num') != 'OH']
    _all_wos.sort(key=lambda n: (n.get('due_dt') or '', str(n.get('wo_num', ''))))
    _peg_r = 2

    def _peg_emit(wtype, n, comp_lbl, comp_desc, src, sdate, qty, wf_new=None, wf_chg=None):
        nonlocal _peg_r
        bg = BG_PUR if wtype == 'WIP WO' else BG_WO
        vals = [wtype, str(n.get('wo_num', '')).replace('.0', ''),
                n.get('fg') or n.get('item', ''), n.get('due_dt', ''),
                comp_lbl, (comp_desc or '')[:38], src, sdate, round(qty, 1)]
        if _wf:
            vals += ['' if wf_new is None else round(wf_new, 1),
                     '' if wf_chg is None else round(wf_chg, 1)]
        _flag = src.startswith('(short') or src.startswith('(no lot') or src.startswith('CANNOT RUN')
        for ci, v in enumerate(vals, 1):
            c = ws3.cell(_peg_r, ci, v); c.fill = bg
            if _flag and ci == 7:
                c.font = RED_F
            elif _wf and ci == 11 and isinstance(v, (int, float)) and abs(v) > 0.05:
                c.font = GRN_F if v > 0 else RED_F   # Δ: more pegged = green, less = red
            else:
                c.font = Font(color='E8EDF7')
        _peg_r += 1

    _roll_base: dict = {}   # component -> total baseline pegged across all WOs
    _roll_wf:   dict = {}   # component -> total what-if pegged across all WOs
    for _n in _all_wos:
        _wtype  = 'WIP WO' if _n.get('type') == 'WIP_WO' else 'FG WO'
        _wo_num = str(_n.get('wo_num', '')).replace('.0', '')
        # The WO consumes feas_pct of every component (Liebig min-law), so peg that -
        # the realized pull - not the edge's gross supply allocation (which can exceed
        # what a feas-limited WO uses, e.g. a 0%-feasible WO would otherwise look pegged).
        _fp      = _n.get('feas_pct')
        _wo_feas = (float(_fp) / 100.0) if _fp is not None else 1.0
        # A WO that can't run (0% feasible - a required component is missing) pegs
        # NOTHING: pegging would strand good components that must stay in On-Hand for
        # WOs that CAN run. Show one "CANNOT RUN - peg nothing" line and move on.
        if _wo_feas <= 0.001:
            _bind = (_n.get('limiting_comp') or _n.get('nf_binding_comp')
                     or _n.get('hopeless_comp') or _n.get('binding_comp') or '?')
            _peg_emit(_wtype, _n, '-', '', f'CANNOT RUN (missing {_bind}) - peg nothing', '', 0)
            continue
        # WIP-sourced components first, then raws; each alphabetical for a stable layout.
        _edges = sorted(_wo_edges.get(_n['id'], []),
                        key=lambda e: (0 if e.get('source', '') in _wip_nids_p else 1,
                                       str(e.get('component', ''))))
        for _e in _edges:
            _src_nid  = _e.get('source', '')
            _src_n    = ni.get(_src_nid, {})
            _is_wip   = _src_nid in _wip_nids_p or _e.get('source_type') == 'wip'
            _ci       = _e.get('component') or _src_n.get('item') or _src_n.get('label', '')
            _cdesc    = _src_n.get('desc', '')
            _edge_got = float(_e.get('_got_lbs', _e.get('nf_got_lbs', 0)) or 0)
            _need     = float(_e.get('need_lbs', _e.get('_need_qty', 0)) or 0)
            _got      = min(_edge_got, _wo_feas * _need) if _need > 0.01 else _edge_got
            _lots     = _wip_lots.get(_ci, []) if _is_wip else _raw_lots.get(_src_nid, [])
            # what-if component peg = baseline peg scaled by the OP's WO qty change
            # (after/before); an unchanged WO keeps the baseline peg (Δ = 0).
            _wf_new   = max(0.0, _got * _wo_ratio.get(_wo_num, 1.0)) if _wf else None
            _wf_chg   = (_wf_new - _got) if _wf else None
            _roll_base[_ci] = _roll_base.get(_ci, 0.0) + _got
            if _wf:
                _roll_wf[_ci] = _roll_wf.get(_ci, 0.0) + _wf_new
            _first = True
            if _got > 0.01:
                for _src, _sd, _q in _draw_lots(_lots, _got):
                    _peg_emit(_wtype, _n, _ci, _cdesc, _src, _sd, _q,
                              _wf_new if _first else None, _wf_chg if _first else None)
                    _first = False
            # No "short / not allocated" rows: the planner only wants what TO peg.
            # The shortfall lives in the Shorted Sales Orders / Run-Out reports.

    # ==========================================================================
    # Tab  -  Component Rollup: total pegged per component across ALL WOs.
    # Moved out of the WO Pegging tab into its OWN tab (user 2026-06-22).  The baseline
    # total always shows ("total pegged per component, all WOs"); the What-If Total / Δ
    # columns appear only when a what-if is active.
    # ==========================================================================
    if _roll_base:
        ws_roll = wb.create_sheet('Component Rollup')
        _roll_cols = ['Component', 'Description', 'Total Pegged (all WOs)']
        _roll_w    = [16, 38, 22]
        if _wf:
            _roll_cols += ['What-If Total', 'Δ']
            _roll_w    += [15, 11]
        set_hdr(ws_roll, _roll_cols)
        col_w(ws_roll, _roll_w)
        _comp_desc: dict = {}   # component item -> description (RAW or WIP)
        for _nn in G['nodes']:
            _k = _nn.get('item') or _nn.get('label')
            if _k and _nn.get('desc') and _k not in _comp_desc:
                _comp_desc[_k] = _nn['desc']
        _roll_r = 2
        for _comp in sorted(_roll_base):
            _b2 = _roll_base[_comp]
            _w2 = _roll_wf.get(_comp, _b2) if _wf else _b2
            _d2 = _w2 - _b2
            _cn = _comp_desc.get(_comp, '')
            _rv = [_comp, (_cn or '')[:38], round(_b2, 1)]
            if _wf:
                _rv += [round(_w2, 1), round(_d2, 1)]
            for _ci2, _v in enumerate(_rv, 1):
                c = ws_roll.cell(_roll_r, _ci2, _v); c.fill = BG_BLU2
                if _wf and _ci2 == 5 and abs(_d2) > 0.05:
                    c.font = GRN_F if _d2 > 0 else RED_F
                else:
                    c.font = Font(color='E8EDF7')
            _roll_r += 1

    # ==========================================================================
    # Tab 4  -  Shorted Sales Orders (every SO, including 0% short)
    # ==========================================================================
    ws4 = wb.create_sheet('Shorted Sales Orders')
    _so_cols = ['SO Number', 'Item', 'Description', 'Ship Date',
                'Order Qty (cs)', 'Expected Fill (cs)', 'Short (cs)', '% Short']
    _so_w    = [16, 10, 32, 12, 14, 16, 11, 9]
    if _wf:
        _so_cols += ['What-If Fill', 'What-If Short', 'Δ Short']
        _so_w    += [13, 14, 11]
    set_hdr(ws4, _so_cols)
    col_w(ws4, _so_w)
    _so_r = 2
    # Baseline per-SO fill comes straight from the OP's SO nodes (filled_qty vs qty) -
    # the optimizer's realistic, timing-aware fill.  What-If columns = the same SOs
    # after all accepted WO changes (sim after-scenario fill).
    for n in sorted([x for x in G['nodes'] if x.get('type') == 'SO'],
                    key=lambda x: (x.get('ship_dt') or '', str(x.get('so_num', '')))):
        _q  = float(n.get('qty', 0) or 0)
        if _q <= 0:
            continue
        _fl   = float(n.get('filled_qty', 0) or 0)
        _shrt = max(0.0, _q - _fl)
        _psh  = round(_shrt / _q * 100, 1) if _q > 0 else 0.0
        _son  = str(n.get('so_num', n['id'])).replace('.0', '')
        vals = [_son, n.get('item') or n.get('fg', ''), (n.get('desc') or '')[:40],
                n.get('ship_dt', ''), round(_q, 1), round(_fl, 1), round(_shrt, 1), _psh]
        _dsh = None
        if _wf:
            _fg_key = str(n.get('fg', '') or n.get('item', '')).strip()
            _chg = _aft_delta.get((_son, _fg_key), _aft_delta.get((_son, ''), 0.0))
            _wff = max(0.0, min(_q, _fl + _chg))   # OP baseline fill + the what-if's change
            _wfs = max(0.0, _q - _wff)
            _dsh = _wfs - _shrt    # negative = less short (better), positive = worse
            vals += [round(_wff, 1), round(_wfs, 1), round(_dsh, 1)]
        for ci, v in enumerate(vals, 1):
            c = ws4.cell(_so_r, ci, v); c.fill = BG_BLU2
            if ci == 8:
                c.font = RED_F if _psh >= 50 else (AMB_F if _psh > 0 else GRN_F)
            elif _wf and ci == 11 and _dsh is not None and abs(_dsh) > 0.05:
                c.font = GRN_F if _dsh < 0 else RED_F   # less short = better = green
            else:
                c.font = Font(color='E8EDF7')
        _so_r += 1

    # ==========================================================================
    # Run-Out reports  -  per-item on-hand BY DAY from the OP's faithful time-phased
    # inventory_timeline (raws + WIP, lbs) + an FG-stock series computed from the graph
    # (FG stock OH + FG-WO production - SO shipments, cases).  NOT the daily sim, which
    # is degenerate on live data (the "constant every day/week" bug).
    # ==========================================================================
    from datetime import datetime as _dtm, timedelta as _td
    _tl       = G.get('inventory_timeline') or {}
    _tl_oh    = _tl.get('on_hand') or {}
    _max_days = int(_tl.get('max_days') or 90)
    try:
        _base_dt = _dtm.strptime(str(_tl.get('base_date') or '')[:10], '%Y-%m-%d')
    except ValueError:
        _base_dt = _dtm.now()
    _ndays = _max_days + 1
    _DAILY = [{'day_n': _d, 'date': (_base_dt + _td(days=_d)).strftime('%Y-%m-%d')}
              for _d in range(_ndays)]
    _always = set(G.get('always_available') or [])

    # one representative node per item (kind + label/desc), built once
    _kind_by_item: dict = {}; _node_by_item: dict = {}
    for _n in G['nodes']:
        _it = _n.get('item')
        if not _it:
            continue
        _t = _n.get('type')
        if _t in ('WIP_WO', 'GHOST_WIP') or _n.get('is_wip_oh'):
            _kind_by_item.setdefault(_it, 'WIP'); _node_by_item.setdefault(_it, _n)
        elif _t == 'RAW':
            _kind_by_item.setdefault(_it, 'RAW'); _node_by_item.setdefault(_it, _n)
        else:
            _node_by_item.setdefault(_it, _n)

    _items: dict = {}   # key -> {kind,label,desc,series[],short[]}

    def _reg(key, kind, label, desc=''):
        if key not in _items:
            _items[key] = {'kind': kind, 'label': label, 'desc': desc,
                           'series': [None] * _ndays, 'short': [0.0] * _ndays}
        return _items[key]

    # RAW + WIP rows straight from the OP timeline (lbs).  Always-available items
    # (stocking type 0/F/N) never deplete - omit them from a run-out report.
    for _it, _vec in _tl_oh.items():
        if _it in _always:
            continue
        _kind = _kind_by_item.get(_it, 'RAW')
        _gn   = _node_by_item.get(_it, {})
        _ent  = _reg(('W:' if _kind == 'WIP' else 'R:') + _it, _kind,
                     _gn.get('label') or _it, _gn.get('desc', ''))
        for _d in range(min(_ndays, len(_vec))):
            _ent['series'][_d] = _vec[_d]

    # FG-stock series (cases): starting on-hand (FG_STOCK 'oh_initial', or the FG_WO's
    # 'fg_oh' as fallback) + each FG WO's production SPREAD across its [start_dt..due_dt]
    # build window - so the FG ramps up day-by-day in step with the daily pool, exactly
    # like the raw/WIP timeline - minus SO shipments on their ship day.
    def _day_of(_iso, _default=0):
        try:
            return max(0, min((_dtm.strptime(str(_iso)[:10], '%Y-%m-%d') - _base_dt).days, _max_days))
        except (ValueError, TypeError):
            return _default
    _fg_oh: dict = {}; _fg_oh_wo: dict = {}
    _fg_prod: dict = {}; _fg_ship: dict = {}; _fg_short: dict = {}
    for _n in G['nodes']:
        _t = _n.get('type')
        if _t == 'FG_STOCK':
            _fg = str(_n.get('fg') or _n.get('item', '')).strip()
            if _fg:                                      # FG starting inventory = oh_initial
                _fg_oh[_fg] = _fg_oh.get(_fg, 0.0) + float(
                    _n.get('oh_initial', _n.get('oh', 0)) or 0)
        elif _t == 'FG_WO':
            _fg = str(_n.get('fg') or _n.get('item', '')).strip()
            if not _fg:
                continue
            # the on-hand is also carried on each WO node (same value on every WO of the
            # FG) - remember the max as a fallback when there's no FG_STOCK node
            _wooh = float(_n.get('fg_oh', 0) or 0)
            if _wooh > _fg_oh_wo.get(_fg, 0.0):
                _fg_oh_wo[_fg] = _wooh
            _qf = float(_n.get('qty_feasible', 0) or 0)
            if _qf <= 0:
                continue
            _dd = _day_of(_n.get('due_dt'))
            _sd = _day_of(_n.get('start_dt'), _default=_dd)
            if _dd < _sd:
                _sd = _dd
            _win  = max(1, _dd - _sd + 1)                # spread production over the window
            _rate = _qf / _win
            _pm = _fg_prod.setdefault(_fg, {})
            for _d in range(_sd, _dd + 1):
                _pm[_d] = _pm.get(_d, 0.0) + _rate
        elif _t == 'SO':
            _fg = str(_n.get('fg') or _n.get('item', '')).strip()
            if _fg:
                _dd = _day_of(_n.get('ship_dt'))
                _fl = float(_n.get('filled_qty', 0) or 0); _q = float(_n.get('qty', 0) or 0)
                _fg_ship.setdefault(_fg, {});  _fg_short.setdefault(_fg, {})
                _fg_ship[_fg][_dd]  = _fg_ship[_fg].get(_dd, 0.0) + _fl
                _fg_short[_fg][_dd] = _fg_short[_fg].get(_dd, 0.0) + max(0.0, _q - _fl)
    for _fg in (set(_fg_oh) | set(_fg_oh_wo) | set(_fg_prod) | set(_fg_ship)):
        _gn  = _node_by_item.get(_fg, {})
        _ent = _reg('F:' + _fg, 'FG', _fg, _gn.get('desc', ''))
        _oh = _fg_oh.get(_fg, _fg_oh_wo.get(_fg, 0.0)); _pcum = _scum = 0.0
        _pm = _fg_prod.get(_fg, {}); _sm = _fg_ship.get(_fg, {}); _shm = _fg_short.get(_fg, {})
        for _d in range(_ndays):
            _pcum += _pm.get(_d, 0.0); _scum += _sm.get(_d, 0.0)
            _ent['series'][_d] = round(max(0.0, _oh + _pcum - _scum), 1)
            _ent['short'][_d]  = round(_shm.get(_d, 0.0), 1)

    # how many consumer WOs draw each component (for the global-impact warning)
    _users: dict = {}
    for _e in G['edges']:
        _comp = _e.get('component')
        if not _comp:
            continue
        _ck = ('W:' if _kind_by_item.get(_comp) == 'WIP' else 'R:') + _comp
        for _endp in (_e.get('source'), _e.get('target')):
            _en = ni.get(_endp, {})
            if _en.get('type') in ('WIP_WO', 'FG_WO') and _en.get('item') != _comp:
                _users.setdefault(_ck, set()).add(_endp)

    # The OP already diagnoses each short FG WO (limiting component + recommended
    # action) - surface that instead of guessing.  Keep the most-short WO per item.
    _fg_op: dict = {}   # fg item -> {'bind','why','short','competed'}
    for _n in G['nodes']:
        if _n.get('type') != 'FG_WO':
            continue
        _it = _n.get('fg') or _n.get('item', '')
        if not _it:
            continue
        _bind  = _n.get('limiting_comp') or _n.get('nf_binding_comp') or ''
        _why   = ((_n.get('nf_zero_reason') or '').strip()
                  or (_n.get('nf_reason') or '').strip())
        _short = float(_n.get('so_shortage', 0) or _n.get('shortage', 0) or 0)
        _prev  = _fg_op.get(_it)
        if _bind and (_prev is None or _short > _prev['short']):
            _lw = _why.lower()
            _fg_op[_it] = {'bind': _bind, 'why': _why, 'short': _short,
                           'competed': ('competed' in _lw or 'cut a higher' in _lw)}

    def _action_for(key, ent, flagged):
        if not flagged and sum(ent['short']) <= 0.01:
            return '', ''
        k = ent['kind']; lbl = ent['label']
        warn = ''
        if k == 'WIP':
            act = f'Create / increase a WIP WO for {lbl}'
        elif k == 'RAW':
            act = f'Raise / expedite a PO for {lbl}'
        else:  # FG - report the OP's own binding component + recommendation
            op = _fg_op.get(lbl)
            if op and op.get('bind'):
                if op['competed']:
                    act  = f"Limiting {op['bind']}: cut a higher-priority overage WO to free it"
                    warn = (f"{op['bind']} was competed away - cutting another WO to free it "
                            f"lowers that WO's fill")
                else:
                    act = f"Limiting {op['bind']}: raise/expedite its supply (or increase the {lbl} WO)"
            else:
                act = f'Increase UORG on the {lbl} FG WO (or cut overage feeding it)'
        nu = len(_users.get(key, set()))
        if not warn and nu > 1 and k in ('RAW', 'WIP'):
            warn = f'Shared by {nu} WOs - reallocating may lower fill on the others'
        return act, warn

    GRN_FILL = PatternFill('solid', fgColor='0A2018')
    RED_FILL = PatternFill('solid', fgColor='2A0A0A')

    # ==========================================================================
    # Tab  -  SO Fill Source: each store order's fill split into EXISTING FG ON-HAND
    # vs NEW PRODUCTION, plus a by-month rollup of the same split (user 2026-06-23).
    # Source = the SO nodes' from_pqoh (OH) / from_wo (production) the OP attributes.
    # ==========================================================================
    ws_fs = wb.create_sheet('SO Fill Source')
    set_hdr(ws_fs, ['SO Number', 'Item', 'Description', 'Ship Date', 'Ship Month',
                    'Order Qty (cs)', 'Fill from OH (cs)', 'Fill from Production (cs)',
                    'Total Fill (cs)', 'Short (cs)'])
    col_w(ws_fs, [16, 11, 30, 12, 11, 13, 15, 19, 12, 10])
    _fs_r = 2
    _fs_month = {}   # 'YYYY-MM' -> [order, oh, prod, short]
    _fs_tot   = [0.0, 0.0, 0.0, 0.0]
    for n in sorted([x for x in G['nodes'] if x.get('type') == 'SO'],
                    key=lambda x: (x.get('ship_dt') or '', str(x.get('so_num', '')))):
        _q = float(n.get('qty', 0) or 0)
        if _q <= 0:
            continue
        _oh   = float(n.get('from_pqoh', 0) or 0)
        _prod = float(n.get('from_wo', 0) or 0)
        _fill = _oh + _prod
        _short = max(0.0, _q - _fill)
        _sd  = str(n.get('ship_dt', '') or '')[:10]
        _mo  = _sd[:7] if len(_sd) >= 7 else 'undated'
        _son = str(n.get('so_num', n['id'])).replace('.0', '')
        vals = [_son, n.get('item') or n.get('fg', ''), (n.get('desc') or '')[:40],
                _sd, _mo, round(_q, 1), round(_oh, 1), round(_prod, 1),
                round(_fill, 1), round(_short, 1)]
        for ci, v in enumerate(vals, 1):
            c = ws_fs.cell(_fs_r, ci, v); c.fill = BG_BLU2
            c.font = GRN_F if (ci == 8 and _prod > 0.5) else (RED_F if (ci == 10 and _short > 0.5) else Font(color='E8EDF7'))
        _fs_r += 1
        _m = _fs_month.setdefault(_mo, [0.0, 0.0, 0.0, 0.0])
        _m[0] += _q; _m[1] += _oh; _m[2] += _prod; _m[3] += _short
        _fs_tot[0] += _q; _fs_tot[1] += _oh; _fs_tot[2] += _prod; _fs_tot[3] += _short
    # By-month rollup + grand total
    _fs_r += 1
    _sec = ws_fs.cell(_fs_r, 1, 'BY MONTH - SO fill from existing OH vs new production')
    _sec.font = Font(bold=True, color='FFFFFF'); _sec.fill = BG_SEC
    _fs_r += 1
    for _ci, _h in enumerate(['Ship Month', '', '', '', '', 'Order Qty', 'From OH',
                              'From Production', 'Total Fill', 'Short'], 1):
        c = ws_fs.cell(_fs_r, _ci, _h); c.font = HDR; c.fill = BG_BLU
    _fs_r += 1
    for _mo in sorted(_fs_month):
        _m = _fs_month[_mo]
        _rv = ['', '', '', '', _mo, round(_m[0], 1), round(_m[1], 1), round(_m[2], 1),
               round(_m[1] + _m[2], 1), round(_m[3], 1)]
        for _ci, _v in enumerate(_rv, 1):
            c = ws_fs.cell(_fs_r, _ci, _v); c.fill = BG_SEC; c.font = Font(color='E8EDF7')
        _fs_r += 1
    _gt = ['', '', '', '', 'ALL MONTHS', round(_fs_tot[0], 1), round(_fs_tot[1], 1),
           round(_fs_tot[2], 1), round(_fs_tot[1] + _fs_tot[2], 1), round(_fs_tot[3], 1)]
    for _ci, _v in enumerate(_gt, 1):
        c = ws_fs.cell(_fs_r, _ci, _v); c.fill = BG_BLU
        c.font = Font(bold=True, color='FFFFFF')

    # Tab 5  -  Run-Out (Daily, long: one row per item-day)
    ws5 = wb.create_sheet('Run-Out (Daily)')
    set_hdr(ws5, ['Item', 'Type', 'Day', 'Date', 'End Inv', 'Flag',
                  'SO Short (cs)', 'Action', 'Global Warning'])
    col_w(ws5, [12, 6, 5, 12, 11, 7, 12, 36, 42])
    _r5 = 2
    for _key, _ent in sorted(_items.items(), key=lambda kv: (kv[1]['kind'], kv[1]['label'])):
        _ser = _ent['series']; _prev = None
        for _di, _snap in enumerate(_DAILY):
            _inv = _ser[_di]
            if _inv is None:
                _inv = _prev if _prev is not None else 0.0
            # Only emit a row when an event actually moved the on-hand vs the prior day.
            # The item's FIRST day always shows (anchors its starting level); every flat
            # day after that is dropped - the sheet shows just the days inventory changed.
            if _prev is not None and abs(_inv - _prev) <= 0.01:
                _prev = _inv
                continue
            _hit0 = (_prev is not None and _prev > 0.01 and _inv <= 0.01)
            _rec  = (_prev is not None and _prev <= 0.01 and _inv > 0.01)
            _flag = 'RED' if _hit0 else ('GREEN' if _rec else '')
            _short = _ent['short'][_di]
            _act, _warn = _action_for(_key, _ent, _hit0)
            _vals = [_ent['label'], _ent['kind'], 'D' + str(_snap['day_n']), _snap['date'],
                     round(_inv, 1), _flag, round(_short, 1), _act, _warn]
            for _ci, _v in enumerate(_vals, 1):
                c = ws5.cell(_r5, _ci, _v); c.fill = BG_BLU2   # dark body fill (was unfilled white -> low contrast)
                if _ci == 6 and _flag == 'RED':
                    c.fill = RED_FILL; c.font = RED_F
                elif _ci == 6 and _flag == 'GREEN':
                    c.fill = GRN_FILL; c.font = GRN_F
                else:
                    c.font = Font(color='C8D0DF' if _ci >= 7 else 'E8EDF7')
            _r5 += 1
            _prev = _inv

    # Tab 6  -  Run-Out (Weekly summary, matrix: item rows x week columns)
    ws6 = wb.create_sheet('Run-Out (Weekly)')
    _ndays  = len(_DAILY)
    _nweeks = (_ndays + 6) // 7 if _ndays else 0
    _wk_idx = [min(w * 7 + 6, _ndays - 1) for w in range(_nweeks)]
    set_hdr(ws6, ['Item', 'Type'] + [f'Wk{w}' for w in range(_nweeks)])
    col_w(ws6, [12, 6] + [9] * _nweeks)
    _r6 = 2
    for _key, _ent in sorted(_items.items(), key=lambda kv: (kv[1]['kind'], kv[1]['label'])):
        _ser = _ent['series']
        _c1 = ws6.cell(_r6, 1, _ent['label']); _c1.fill = BG_BLU2; _c1.font = Font(color='E8EDF7')
        _c2 = ws6.cell(_r6, 2, _ent['kind']);  _c2.fill = BG_BLU2; _c2.font = Font(color='C8D0DF')
        _pw = None
        for _wi, _di in enumerate(_wk_idx):
            _inv = _ser[_di]
            if _inv is None:
                _inv = next((_ser[_j] for _j in range(_di, -1, -1) if _ser[_j] is not None), 0.0)
            _rec = (_pw is not None and _pw <= 0.01 and _inv > 0.01)
            c = ws6.cell(_r6, 3 + _wi, round(_inv, 1)); c.fill = BG_BLU2   # dark body fill
            if _inv <= 0.01:
                c.fill = RED_FILL; c.font = RED_F
            elif _rec:
                c.fill = GRN_FILL; c.font = GRN_F
            else:
                c.font = Font(color='E8EDF7')
            _pw = _inv
        _r6 += 1

    # Tab 7  -  On Hand by Plant (plant / lot / expiration model, user 2026-06-16)
    # One row per (component, plant, lot): qty + expiration + whether it is USABLE (stocked at
    # the component's BOM sourcing plant) or STRANDED at another plant.  Sourced from the RAW
    # node _oh_lots the OP attached.  Absent on pre-plant graphs -> the tab is just empty.
    ws7 = wb.create_sheet('On Hand by Plant')
    set_hdr(ws7, ['Component', 'Plant', 'Lot', 'Qty', 'Expiration', 'Status'])
    col_w(ws7, [16, 9, 16, 13, 13, 22])
    _ohp_nodes = sorted((n for n in G['nodes'] if n.get('_oh_lots')),
                        key=lambda n: str(n.get('item') or n.get('label') or ''))
    _r7 = 2
    _ohp_seen = set()    # one component once (a WIP can appear as both a RAW twin + WIP_WO node)
    for _n in _ohp_nodes:
        _comp = str(_n.get('item') or _n.get('label') or '').strip()
        if _comp in _ohp_seen:
            continue
        _ohp_seen.add(_comp)
        for _L in _n.get('_oh_lots', []):
            _usable = bool(_L.get('usable', True))
            ws7.cell(_r7, 1, _comp)
            ws7.cell(_r7, 2, str(_L.get('plant', '')))
            ws7.cell(_r7, 3, str(_L.get('lot', '')))
            ws7.cell(_r7, 4, round(float(_L.get('qty', 0) or 0), 1))
            ws7.cell(_r7, 5, str(_L.get('expiration', '') or '(never)'))
            _stc = ws7.cell(_r7, 6, 'Usable' if _usable else 'STRANDED (wrong plant)')
            if not _usable:
                _stc.fill = RED_FILL; _stc.font = RED_F
            _r7 += 1

    # Tab 8  -  Running Total (sales vs short, fill %, production cost, profit margin) -
    # BEFORE the OP plan vs AFTER manual adjustments (the active what-if cascade).  Margin =
    # filled value - production cost.  Same numbers as the graph's running-total panel.
    ws8 = wb.create_sheet('Running Total')
    _rt   = _running_total_data()
    _rb   = _rt.get('before', {}) or {}
    _ra   = _rt.get('after', {}) or {}
    _rchg = bool(_rt.get('changed'))
    set_hdr(ws8, ['Metric', 'Before', 'After', 'Change'])
    col_w(ws8, [24, 16, 16, 14, 14, 12, 14])   # cols 5-7 are the unused-WIP detail block below
    _rt_rows = [
        ('Sales (qty)',          'sales_qty',       'n'),
        ('Filled (qty)',         'filled_qty',      'n'),
        ('Short (qty)',          'short_qty',       'n'),
        ('Fill % (qty)',         'fill_pct_qty',    'p'),
        ('Sales ($)',            'sales_value',     'n'),
        ('Filled ($)',           'filled_value',    'n'),
        ('Short ($)',            'short_value',     'n'),
        ('Fill % ($)',           'fill_pct_value',  'p'),
        ('Production cost ($)',  'production_cost', 'n'),
        ('Profit margin ($)',    'margin',          'n'),
        ('Unused WIP (qty)',     'wip_orphan_qty',  'n'),
        ('Unused WIP ($)',       'wip_orphan_value','n'),
    ]
    _r8 = 2
    for _lbl, _k, _ty in _rt_rows:
        _bv = _rb.get(_k)
        _av = _ra.get(_k)
        ws8.cell(_r8, 1, _lbl)
        ws8.cell(_r8, 2, round(_bv, 1) if isinstance(_bv, (int, float)) else None)
        if _rchg:
            ws8.cell(_r8, 3, round(_av, 1) if isinstance(_av, (int, float)) else None)
            if isinstance(_bv, (int, float)) and isinstance(_av, (int, float)):
                ws8.cell(_r8, 4, round(_av - _bv, 1))
        _r8 += 1
    if not _rchg:
        ws8.cell(_r8 + 1, 1, 'No manual adjustments active - Before = the OP plan.')
        _r8 += 1

    # WIP ORPHAN DETAIL (user 2026-07-10): every WO that MAKES WIP nothing consumes - it goes to
    # on-hand unused.  Listed under the totals so the planner can see WHICH WO to cut / re-time.
    _wod = _rt.get('wip_orphan_detail') or []
    if _wod:
        _r8 += 2
        ws8.cell(_r8, 1, 'Unused WIP detail  (produced but never consumed -> sits in on-hand)')
        _r8 += 1
        for _ci, _t in enumerate(['WO', 'WIP item', 'UOM', 'Produced', 'Consumed',
                                  'Unused', 'Value ($)'], 1):
            _hc = ws8.cell(_r8, _ci, _t)
            _hc.font = HDR; _hc.fill = BG_BLU; _hc.alignment = CTR
        _r8 += 1
        for _d in _wod:
            ws8.cell(_r8, 1, _d.get('wo', ''))
            ws8.cell(_r8, 2, _d.get('item', ''))
            ws8.cell(_r8, 3, _d.get('uom', ''))
            ws8.cell(_r8, 4, _d.get('produced', 0))
            ws8.cell(_r8, 5, _d.get('consumed', 0))
            ws8.cell(_r8, 6, _d.get('orphan', 0))
            ws8.cell(_r8, 7, _d.get('value', 0))
            _r8 += 1

    # Tab 9  -  Shortage Reasons: the TOTAL short split into addressable vs unaddressable,
    # broken down by WHY each unaddressable chunk can't be filled (timing / no component supply
    # / insufficient material).  Per-FG SO short classified from its FG_WO reason fields.
    ws9 = wb.create_sheet('Shortage Reasons')
    set_hdr(ws9, ['Reason', 'Addressable?', 'FGs', 'Short qty', 'Short $'])
    col_w(ws9, [46, 13, 7, 13, 14])
    _rsn = _rt.get('reasons', []) if isinstance(_rt, dict) else []
    _r9 = 2
    _ad_q = _ad_v = _un_q = _un_v = 0.0
    for _row in _rsn:
        _ad = bool(_row.get('addressable'))
        ws9.cell(_r9, 1, _row.get('label', ''))
        _cc = ws9.cell(_r9, 2, 'Yes' if _ad else 'No')
        ws9.cell(_r9, 3, _row.get('fg_count', 0))
        ws9.cell(_r9, 4, _row.get('short_qty', 0))
        ws9.cell(_r9, 5, _row.get('short_value', 0))
        if not _ad:
            _cc.fill = RED_FILL; _cc.font = RED_F
            _un_q += float(_row.get('short_qty', 0) or 0); _un_v += float(_row.get('short_value', 0) or 0)
        else:
            _ad_q += float(_row.get('short_qty', 0) or 0); _ad_v += float(_row.get('short_value', 0) or 0)
        _r9 += 1
    _r9 += 1
    for _lbl, _q, _v in (('TOTAL addressable', _ad_q, _ad_v),
                         ('TOTAL unaddressable', _un_q, _un_v),
                         ('TOTAL short', _ad_q + _un_q, _ad_v + _un_v)):
        _tc = ws9.cell(_r9, 1, _lbl); _tc.font = Font(bold=True, color='E8EDF7')
        ws9.cell(_r9, 4, round(_q, 1)); ws9.cell(_r9, 5, round(_v, 2))
        _r9 += 1

    # â"€â"€ Stream to browser â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€â"€
    from datetime import datetime as _dt
    _ts = _dt.now().strftime('%Y%m%d_%H%M%S')
    buf = io.BytesIO()
    _wz_save(wb, buf); buf.seek(0)
    resp = send_file(buf, as_attachment=True,
                     download_name=f'scenario_analysis_{_ts}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    resp.headers['Pragma'] = 'no-cache'
    return resp


@app.route('/api/export_bottleneck_excel')
def export_bottleneck_excel():
    """REPORT 2 (user 2026-06-23): every BOTTLENECK raw (a procurable item whose total BOM need >
    available) and, for each, how many MORE of each FG it would enable if that raw were unlimited -
    DIRECT consumers AND indirect ones reached through WIP intermediates (more strawberry -> more
    strawberry-filling WIP -> more FG).  Multi-level marginal explosion along the BOM in topological
    order: each WO grows only as far as its OTHER inputs' leftover slack allows (raws' on-hand slack +
    any extra WIP its boosted upstream now yields), shared slack consumed greedily (biggest-gap WO
    first).  Whatever caps an FG is its Next Binding (a second short raw, or a WIP whose own production
    ran out); the Link column flags direct vs via-WIP.  Run from the viewer button.
    MONEY (user 2026-07-02): each FG row carries Potential Lost Revenue ($) = additional cs x FG unit
    selling price (fg_econ); each bottleneck section rolls that up to Unlocked Revenue ($) and prices
    the fix as Shortfall Cost ($) = shortfall x Bottleneck Unit Cost (comp_cost, F30026 fully-loaded),
    giving Revenue per $ on Bottleneck = unlocked sales $ per $1 spent buying the missing qty (e.g.
    71x).  A TOTAL row sums the spend vs the sales it unlocks.  Unit cost/leverage need a fresh graph
    (comp_cost is added by the engine); on an older graph those show 0/blank, lost revenue still works."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    ni = G['_node_index']
    # Honor a COMMITTED bake (user 2026-07-22): recompute against the baked feas/fill so that fixing the
    # #1 bottleneck (e.g. forcing its raw available) and re-running surfaces the NEXT one - the report
    # agrees with the baked graph, not the pre-what-if baseline.  Not committed -> reads the base graph.
    _bnodes = G['nodes']; _forced = set()
    if _graph_committed and _committed_vals:
        _bnodes = [dict(n, **_committed_vals[n['id']]) if n['id'] in _committed_vals else n
                   for n in G['nodes']]
        ni = {n['id']: n for n in _bnodes}
        _forced = set(str(x).strip() for x in (_whatif_force_avail or set()))  # baked force = unlimited
    import heapq
    # ---- BOM graph: per-WO inputs + output item; per-component supply/slack. ----
    # "Consumed" = qty the CURRENT plan draws (need x feasibility fraction); slack = leftover on hand.
    _comp = {}        # item -> {node, need, consumed, avail, slack, is_raw}
    _wo = {}          # wo_id -> {node, out, comps:{item:need}, uorg, feas, gap, is_fg}
    for e in G['edges']:
        if e.get('type') == 'UORG_DEMAND':
            continue
        _s = ni.get(e.get('source'), {}); _t = ni.get(e.get('target'), {})
        if _s.get('type') not in ('RAW', 'WIP_WO') or _t.get('type') not in ('FG_WO', 'WIP_WO'):
            continue
        _ci = str(_s.get('item') or _s.get('label') or '').strip()
        if not _ci:
            continue
        _need = float(e.get('need_lbs', 0) or 0)
        _uorg = float(_t.get('qty_planned', 0) or 0)
        _feas = float(_t.get('qty_feasible', 0) or 0)
        _frac = (_feas / _uorg) if _uorg > 0.5 else 1.0
        _d = _comp.setdefault(_ci, {'node': _s, 'need': 0.0, 'consumed': 0.0})
        _d['need'] += _need
        _d['consumed'] += _need * _frac
        _wid = e.get('target')
        _wr = _wo.get(_wid)
        if _wr is None:
            _outi = str((_t.get('item') if _t.get('type') == 'WIP_WO'
                         else (_t.get('fg') or _t.get('item'))) or '').strip()
            _wr = _wo[_wid] = {'node': _t, 'out': _outi, 'comps': {}, 'uorg': _uorg, 'feas': _feas,
                               'gap': max(0.0, _uorg - _feas), 'is_fg': _t.get('type') == 'FG_WO'}
        _wr['comps'][_ci] = _wr['comps'].get(_ci, 0.0) + _need
    for _ci, _d in _comp.items():
        _nd = _d['node']
        if _nd.get('type') == 'WIP_WO':      # a made intermediate - its stock is wip_oh/wip_po
            _d['avail'] = float(_nd.get('wip_oh', 0) or 0) + float(_nd.get('wip_po', 0) or 0)
            _d['is_raw'] = False
        else:                                 # a purchased raw - the procurable lever
            _d['avail'] = float(_nd.get('oh', 0) or 0) + float(_nd.get('po_qty', _nd.get('po_ontime', 0)) or 0)
            _d['is_raw'] = True
        if _ci in _forced:                    # baked force-available: unlimited -> not a bottleneck
            _d['avail'] = _d['consumed'] + _d['need'] + 1e9
        _d['slack'] = max(0.0, _d['avail'] - _d['consumed'])
    # producers (item -> WOs that make it) and consumers (item -> WOs that use it)
    _producers = {}; _consumers = {}
    for _wid, _wr in _wo.items():
        if _wr['out']:
            _producers.setdefault(_wr['out'], set()).add(_wid)
        for _ci in _wr['comps']:
            _consumers.setdefault(_ci, set()).add(_wid)
    # ONE-TIME topological order: a WO after every WO producing its inputs (so a WIP is boosted before
    # the FG that eats it); ties broken biggest-gap-first so shared slack goes to the neediest first.
    _indeg = {}; _dependents = {}
    for _wid, _wr in _wo.items():
        _deps = set()
        for _ci in _wr['comps']:
            _deps |= _producers.get(_ci, set())
        _deps.discard(_wid)
        _indeg[_wid] = len(_deps)
        for _dw in _deps:
            _dependents.setdefault(_dw, set()).add(_wid)
    _heap = [(-_wo[w]['gap'], w) for w, dd in _indeg.items() if dd == 0]
    heapq.heapify(_heap)
    _topo = []; _done = set()
    while _heap:
        _, _w = heapq.heappop(_heap)
        if _w in _done:
            continue
        _done.add(_w); _topo.append(_w)
        for _dw in _dependents.get(_w, ()):
            _indeg[_dw] -= 1
            if _indeg[_dw] == 0:
                heapq.heappush(_heap, (-_wo[_dw]['gap'], _dw))
    for _w in _wo:                            # any cyclic leftovers still propagate once
        if _w not in _done:
            _topo.append(_w)
    # bottlenecks = procurable RAW items short of total need (a WIP isn't something you "get more of")
    rows = []
    for _ci, _d in _comp.items():
        if _d.get('is_raw') and _d['need'] > _d['avail'] + 0.5:
            rows.append((_d['need'] - _d['avail'], _ci, _d))
    rows.sort(key=lambda x: -x[0])   # biggest shortfall first
    wb = Workbook(); ws = wb.active; ws.title = 'Bottlenecks'
    HDR = Font(bold=True, color='FFFFFF'); BG = PatternFill('solid', fgColor='1A2035')
    SECF = Font(bold=True, color='FFD27A'); BGS = PatternFill('solid', fgColor='2A1A05')
    econ = G.get('fg_econ') or {}     # {fg_item: {price, cost}} - FG unit selling price for lost-revenue
    comp_cost = G.get('comp_cost') or {}   # {component_item: unit_cost} - bottleneck raw purchase cost (F30026)
    def _fg_price(_fgi):
        return float((econ.get(str(_fgi).strip()) or {}).get('price', 0.0) or 0.0)
    def _comp_unit_cost(_it):
        return float(comp_cost.get(str(_it).strip(), 0.0) or 0.0)
    MONEY = '"$"#,##0.00'; RATIO = '#,##0.0"x"'

    # ---- SUGGESTED CUTS support (user 2026-07-13) --------------------------------------------
    # Real SO demand per FG: what is still SHORT (the prize) and how much of the plan's production is
    # actually PEGGED to an order (so cutting output that was only heading for stock costs no sales).
    _so_short_by_fg = {}; _so_fromwo_by_fg = {}
    for _n in _bnodes:
        if _n.get('type') != 'SO':
            continue
        _fgk = str(_n.get('fg', '')).strip()
        _so_short_by_fg[_fgk] = _so_short_by_fg.get(_fgk, 0.0) + max(
            0.0, float(_n.get('qty', 0) or 0) - float(_n.get('filled_qty', 0) or 0))
        _so_fromwo_by_fg[_fgk] = _so_fromwo_by_fg.get(_fgk, 0.0) + float(_n.get('from_wo', 0) or 0)
    _feas_by_fg = {}
    for _wid2, _wr2 in _wo.items():
        if _wr2['is_fg'] and _wr2['out']:
            _feas_by_fg[_wr2['out']] = _feas_by_fg.get(_wr2['out'], 0.0) + _wr2['feas']

    def _c_per_unit(_C):
        """{wo -> qty of bottleneck C consumed per 1 unit of that WO's output}, DIRECT + through its
        WIP inputs (more sauce WO -> more tomato).  Needed both to size what a donor is really holding
        and to convert freed material into cases for the beneficiary."""
        _mw = {}; _mi = {}

        def _item_q(_it, _stk):
            if _it in _mi:
                return _mi[_it]
            _b = 0.0
            for _pw in _producers.get(_it, ()):
                _b = max(_b, _wo_q(_pw, _stk))
            _mi[_it] = _b
            return _b

        def _wo_q(_w, _stk=frozenset()):
            if _w in _mw:
                return _mw[_w]
            if _w in _stk:                       # cyclic BOM - stop, do not spin
                return 0.0
            _wr = _wo[_w]; _u = _wr['uorg']
            if _u <= 0.5:
                return 0.0
            _stk2 = _stk | {_w}
            _tot = 0.0
            for _k, _nk in _wr['comps'].items():
                _qpu = _nk / _u
                _tot += _qpu if _k == _C else _qpu * _item_q(_k, _stk2)
            _mw[_w] = _tot
            return _tot

        return {_w: _wo_q(_w) for _w in _wo}

    _sug = []          # every scored cut candidate, across all bottlenecks
    # -------------------------------------------------------------------------------------------

    # Bottleneck-level cols (1-9) on the amber section row;  FG-detail cols (10-19) on the rows below.
    cols = ['Bottleneck Component', 'Description', 'Available', 'Total Need', 'Shortfall',
            'Bottleneck Unit Cost ($)', 'Shortfall Cost ($)', 'Unlocked Revenue ($)',
            'Revenue per $ on Bottleneck',
            'FG Item', 'FG WO', 'FG Desc', 'Current Feasible (cs)', 'UORG (cs)',
            'Could Produce if Freed (cs)', 'Additional (cs)', 'Next Binding Component', 'Link to Bottleneck',
            'Potential Lost Revenue ($)']
    widths = [22, 26, 12, 14, 12, 18, 16, 18, 22,
              11, 13, 26, 19, 11, 24, 14, 22, 16, 24]
    for _i, (_h, _w) in enumerate(zip(cols, widths), 1):
        c = ws.cell(1, _i, _h); c.font = HDR; c.fill = BG
        ws.column_dimensions[c.column_letter].width = _w
    _r = 2
    _grand_rev = 0.0; _grand_scost = 0.0    # workbook totals: unlocked revenue vs bottleneck spend
    for _short, _ci, _d in rows:
        _u_cost = _comp_unit_cost(_ci)
        _s_cost = _u_cost * max(0.0, _short)     # $ to procure the missing bottleneck qty
        _hdr_row = _r; _bn_rev = 0.0             # this bottleneck's row + running unlocked-revenue tally
        ws.cell(_r, 1, _ci).font = SECF
        for _cc in range(1, 10):
            ws.cell(_r, _cc).fill = BGS
        ws.cell(_r, 2, (_d['node'].get('desc') or '')[:30])
        ws.cell(_r, 3, round(_d['avail'], 0)); ws.cell(_r, 4, round(_d['need'], 0)); ws.cell(_r, 5, round(_short, 0))
        ws.cell(_r, 6, round(_u_cost, 4)).number_format = MONEY
        ws.cell(_r, 7, round(_s_cost, 2)).number_format = MONEY
        _grand_scost += _s_cost
        _r += 1
        # --- multi-level marginal explosion: "if THIS raw were unlimited" ---
        # 1) reachability: every WO that consumes C directly OR through a WIP chain.
        _reach = set(); _seen = {_ci}; _frontier = [_ci]
        while _frontier:
            _it = _frontier.pop()
            for _w in _consumers.get(_it, ()):
                if _w not in _reach:
                    _reach.add(_w)
                    _ow = _wo[_w]['out']
                    if _ow and _ow not in _seen:
                        _seen.add(_ow); _frontier.append(_ow)
        # 2) propagate along topo order: each reachable WO grows up to its gap, limited by its OTHER
        #    inputs' leftover slack PLUS any extra of a WIP input its boosted upstream now yields; the
        #    extra it makes becomes available to its own consumers.  Shared slack is consumed greedily.
        _slack = {k: v['slack'] for k, v in _comp.items()}
        _extra = {}                       # item -> additional units now available from boosted production
        _add_by = {}; _bind_by = {}
        for _w in _topo:
            if _w not in _reach:
                continue
            _wr = _wo[_w]; _uorg = _wr['uorg']; _cap = _wr['gap']
            if _cap < 0.5 or _uorg <= 0.5:
                _add_by[_w] = 0.0; _bind_by[_w] = ''
                continue
            _add = _cap; _binder = ''
            for _k, _nk in _wr['comps'].items():
                if _k == _ci:
                    continue                # C is unlimited
                _qpu = _nk / _uorg
                if _qpu <= 0:
                    continue
                _lim = (_slack.get(_k, 0.0) + _extra.get(_k, 0.0)) / _qpu
                if _lim < _add:
                    _add = _lim; _binder = _k
            _add = max(0.0, _add)
            for _k, _nk in _wr['comps'].items():   # consume extra first, then on-hand slack
                if _k == _ci:
                    continue
                _want = _add * (_nk / _uorg)
                _te = min(_want, _extra.get(_k, 0.0))
                if _te > 0:
                    _extra[_k] -= _te; _want -= _te
                if _want > 0:
                    _slack[_k] = max(0.0, _slack.get(_k, 0.0) - _want)
            if _add > 0 and _wr['out']:           # boosted output flows to this WO's consumers
                _extra[_wr['out']] = _extra.get(_wr['out'], 0.0) + _add
            _add_by[_w] = _add; _bind_by[_w] = _binder
        # 2b) SUGGESTED CUTS - the OTHER lever on this same shortfall.  Instead of BUYING the missing
        #     qty, REALLOCATE it: cut an FG WO that is holding this bottleneck and hand the freed
        #     material to a shorted SO.  Scored here with the model the report already publishes, then
        #     the best candidates are VERIFIED by a REAL --scenario recompute below.  SUGGESTION ONLY -
        #     the OP never cuts on its own (autocut was removed deliberately); the planner applies it.
        _cq = _c_per_unit(_ci)          # {wo -> C consumed per 1 unit of its output}
        # WHO BENEFITS: FGs this bottleneck holds back that have REAL shorted SO demand.  Absorbable =
        # what the FG could actually make if C were free (its OWN next binding caps it - Liebig), never
        # more than the SO short: producing stock nobody ordered is not a benefit.
        _bens = []
        for _w in _reach:
            _wr = _wo[_w]
            if not _wr['is_fg']:
                continue
            _abs_cs = min(float(_add_by.get(_w, 0.0) or 0.0),
                          float(_so_short_by_fg.get(_wr['out'], 0.0) or 0.0))
            _cpc = float(_cq.get(_w, 0.0) or 0.0)
            if _abs_cs > 0.5 and _cpc > 0:
                _bens.append({'fg': _wr['out'], 'cases': _abs_cs, 'cpc': _cpc,
                              'price': _fg_price(_wr['out']), 'bind': _bind_by.get(_w, '')})
        if _bens:
            _bens.sort(key=lambda b: -b['price'])          # fill the most valuable short order first
            _absorb_c = sum(_b['cases'] * _b['cpc'] for _b in _bens)
            _ben_fgs  = {_b['fg'] for _b in _bens}
            for _w, _wr in _wo.items():
                # A donor must be an FG WO that is really CONSUMING C and is not itself a beneficiary
                # (robbing an FG to feed the same FG is theatre).
                if not _wr['is_fg'] or _wr['out'] in _ben_fgs:
                    continue
                _dq    = float(_cq.get(_w, 0.0) or 0.0)
                _dfeas = float(_wr['feas'] or 0.0)
                if _dq <= 0 or _dfeas <= 0.5:
                    continue
                # ONLY THE FEASIBLE PORTION HOLDS MATERIAL.  A 300-case WO running at 50% is holding
                # 150 cases' worth of C, not 300 - cutting below what it really produces frees NOTHING.
                _held_c = _dq * _dfeas
                _free_c = min(_held_c, _absorb_c)   # freeing more than the shorts can absorb is waste
                if _free_c <= 0.5:
                    continue
                _cut_cs   = min(_dfeas, _free_c / _dq)
                _new_uorg = max(0.0, _dfeas - _cut_cs)
                # WHOLE BATCHES: a WO produces in discrete batches, so the cut must land on one.
                _bm = float(_wr['node'].get('batch_multiple', 0) or 0)
                if _bm > 0:
                    _new_uorg = float(int(_new_uorg / _bm)) * _bm    # cut DOWN to a whole batch
                    _cut_cs   = _dfeas - _new_uorg
                    _free_c   = _cut_cs * _dq
                if _cut_cs <= 0.5:
                    continue
                # GAIN: hand the freed C to the shorted SOs, most valuable first.
                _pool = _free_c; _gain = 0.0; _gain_cs = 0.0; _helps = []
                for _b in _bens:
                    if _pool <= 0.5:
                        break
                    _cs = min(_b['cases'], _pool / _b['cpc'])
                    if _cs <= 0.5:
                        continue
                    _pool -= _cs * _b['cpc']
                    _gain += _cs * _b['price']; _gain_cs += _cs
                    _helps.append(f"{_b['fg']} +{_cs:,.0f}cs")
                if _gain_cs <= 0.5:
                    continue
                # LOSS: only the part of the cut WO's output actually PEGGED TO AN SO is a lost sale.
                # Output that was heading for stock nobody ordered costs no revenue - those are the
                # best cuts there are, and a flat "cut cs x price" would hide them.
                _fgo    = _wr['out']
                _tfeas  = float(_feas_by_fg.get(_fgo, 0.0) or 0.0)
                _pegged = (min(1.0, float(_so_fromwo_by_fg.get(_fgo, 0.0) or 0.0) / _tfeas)
                           if _tfeas > 0.5 else 0.0)
                _loss = _cut_cs * _pegged * _fg_price(_fgo)
                if _gain - _loss <= 0.5:
                    continue                       # never suggest a cut that does not pay for itself
                _dn = _wr['node']
                _sug.append({
                    'bn': _ci, 'wo_num': str(_dn.get('wo_num', '')).replace('.0', ''),
                    'fg': _fgo, 'desc': (_dn.get('desc') or '')[:30],
                    'plant': str(_dn.get('plant', '') or ''),
                    'feas': _dfeas, 'new_uorg': _new_uorg, 'cut_cs': _cut_cs, 'freed': _free_c,
                    'helps': ', '.join(_helps[:3]), 'gain_cs': _gain_cs,
                    'gain': _gain, 'loss': _loss, 'wip_orphan': 0.0, 'raw_orphan': 0.0,
                    'net': _gain - _loss, 'verified': False,
                    'bind': ', '.join(sorted({_b['bind'] for _b in _bens if _b['bind']}))[:40],
                })
        # 3) list the FGs C enables: improved (additional > 0) first, then reachable-but-held.
        _fg_ws = [w for w in _reach if _wo[w]['is_fg'] and _wo[w]['gap'] >= 0.5]
        _imp  = sorted([w for w in _fg_ws if _add_by.get(w, 0.0) > 0.5], key=lambda w: -_add_by[w])
        _held = sorted([w for w in _fg_ws if _add_by.get(w, 0.0) <= 0.5], key=lambda w: -_wo[w]['gap'])
        for _w in _imp + _held:
            _wr = _wo[_w]; t = _wr['node']
            _add = _add_by.get(_w, 0.0); _feas = _wr['feas']; _uorg = _wr['uorg']
            _binder = _bind_by.get(_w, '')
            _fgi = t.get('fg') or t.get('item', '')
            _rev = round(_add * _fg_price(_fgi), 2)   # potential lost sales $ = held-back cs x FG price
            _bn_rev += _rev
            ws.cell(_r, 10, _fgi)
            ws.cell(_r, 11, str(t.get('wo_num', '')).replace('.0', ''))
            ws.cell(_r, 12, (t.get('desc') or '')[:30])
            ws.cell(_r, 13, round(_feas, 1)); ws.cell(_r, 14, round(_uorg, 1))
            ws.cell(_r, 15, round(_feas + _add, 1)); ws.cell(_r, 16, round(_add, 1))
            ws.cell(_r, 17, _binder if _binder else ('(reaches UORG)' if _add > 0.5 else ''))
            ws.cell(_r, 18, 'direct' if _ci in _wr['comps'] else 'via WIP')
            ws.cell(_r, 19, _rev).number_format = MONEY
            _r += 1
        if not _fg_ws:
            ws.cell(_r, 10, '(no FG below UORG consumes this raw, directly or via WIP)')
            _r += 1
        # bottleneck-level rollup on the amber header row: total sales $ unlocked if this raw were
        # freed, and the leverage - $ of sales unlocked per $1 spent buying the shortfall qty.
        ws.cell(_hdr_row, 8, round(_bn_rev, 2)).number_format = MONEY
        ws.cell(_hdr_row, 8).font = SECF
        if _s_cost > 0.5:
            _lev = ws.cell(_hdr_row, 9, round(_bn_rev / _s_cost, 1)); _lev.number_format = RATIO
            _lev.font = SECF
        _grand_rev += _bn_rev
        _r += 1
    if rows:
        _tr = _r + 1
        ws.cell(_tr, 1, 'TOTAL').font = HDR
        ws.cell(_tr, 7, round(_grand_scost, 2)).number_format = MONEY
        ws.cell(_tr, 8, round(_grand_rev, 2)).number_format = MONEY
        if _grand_scost > 0.5:
            ws.cell(_tr, 9, round(_grand_rev / _grand_scost, 1)).number_format = RATIO
        for _cc in range(1, 10):
            ws.cell(_tr, _cc).fill = BG; ws.cell(_tr, _cc).font = HDR
    if not rows:
        ws.cell(2, 1, 'No bottleneck components - every component has enough supply for total demand.')

    # ---- Tab 2: SUGGESTED CUTS -------------------------------------------------------------------
    # Dedupe (the same donor can surface under several bottlenecks - keep its best) and rank by NET $.
    _best = {}
    for _s in _sug:
        _k = (_s['wo_num'], _s['bn'])
        if _s['net'] > _best.get(_k, {}).get('net', -1e18):
            _best[_k] = _s
    _sug = sorted(_best.values(), key=lambda s: -s['net'])

    # VERIFY the top N for real: re-run the OP with the cut applied and read the TRUE numbers - which
    # SOs actually move, and what the cut STRANDS (unused WIP + orphaned raw).  An estimate can miss a
    # cascade; this cannot.  The rest stay clearly labelled 'estimate' - never dressed up as truth.
    # Each verification is a real OP re-run, so this is BUDGETED in wall-clock time as well as count:
    # on live data a handful of recomputes could otherwise leave the download hanging for minutes.
    # When the budget runs out the remaining rows simply stay labelled 'estimate' - never a hang.
    # Tune with ?verify=N (0 disables, max 12) and ?budget=SECONDS.
    import time as _time
    try:
        _vn = max(0, min(int(request.args.get('verify', 6) or 6), 12))
    except (TypeError, ValueError):
        _vn = 6
    try:
        _vbudget = max(10.0, float(request.args.get('budget', 90) or 90))
    except (TypeError, ValueError):
        _vbudget = 90.0
    _vt0 = _time.time()
    _vdone = 0
    for _s in _sug[:_vn]:
        if _time.time() - _vt0 > _vbudget:
            print(f"  [SUGGESTED CUTS] verify budget {_vbudget:.0f}s spent after {_vdone} row(s) - "
                  f"the rest stay as estimates")
            break
        _dl = _scenario_delta(wo_uorg={_s['wo_num']: _s['new_uorg']})
        if not _dl:
            continue
        _vdone += 1
        _g = _l = _gcs = 0.0
        for _sd in _dl.get('so_deltas', []):
            _dv = float(_sd.get('delta', 0) or 0)
            _pr = _fg_price(_sd.get('fg', ''))
            if _dv > 0:
                _g += _dv * _pr; _gcs += _dv
            else:
                _l += -_dv * _pr
        _wv = sum(float(_x.get('orphan_value', 0) or 0) for _x in _dl.get('wip_orphans', []))
        _rv = 0.0
        for _cd in _dl.get('comp_deltas', []):     # raw orphans only - the WIP ones are counted above
            _cm = str(_cd.get('comp', '')).strip()
            if _comp.get(_cm, {}).get('is_raw'):
                _rv += float(_cd.get('orphan', 0) or 0) * _comp_unit_cost(_cm)
        _rhelp = {}
        for _sd in _dl.get('so_deltas', []):
            _dv = float(_sd.get('delta', 0) or 0)
            if _dv > 0:
                _fk = str(_sd.get('fg', '')).strip()
                _rhelp[_fk] = _rhelp.get(_fk, 0.0) + _dv
        _s.update({'gain': _g, 'loss': _l, 'gain_cs': _gcs, 'wip_orphan': _wv, 'raw_orphan': _rv,
                   'net': _g - _l - _wv - _rv, 'verified': True,
                   'helps': (', '.join(f'{k} +{v:,.0f}cs' for k, v in
                                       sorted(_rhelp.items(), key=lambda x: -x[1])[:3])
                             or '(nothing - no SO moved)')})
    # ONLY A VERIFIED CUT MAY BE CALLED A SUGGESTION (user 2026-07-13: "let's fix the cuts to be
    # honest").  The analytic score shares the marginal model's blind spot - it does not know WHEN
    # freed material comes free - so an unverified estimate can be pure fantasy (offline, the old cut
    # cascade "found" +567 cs on a cut a real forward re-solve prices at -200).  So:
    #   SUGGESTED  = verified by a real forward re-solve AND net positive.
    #   UNVERIFIED = scored but never proven - listed apart, and NOT presented as advice.
    #   REJECTED   = proven not to pay.  Kept on purpose: "this looks obvious and does not work, and
    #                here is what really caps the beneficiary" saves the planner from trying it.
    _rej   = sorted([s for s in _sug if s['verified'] and s['net'] <= 0.5], key=lambda s: -s['net'])
    _unver = sorted([s for s in _sug if not s['verified']], key=lambda s: -s['net'])
    _sug   = sorted([s for s in _sug if s['verified'] and s['net'] > 0.5], key=lambda s: -s['net'])

    ws2 = wb.create_sheet('Suggested Cuts')
    cols2 = ['Bottleneck', 'Cut WO', 'Cut FG', 'Description', 'Plant', 'Producing now (cs)',
             'Cut to (cs)', 'Cases cut', 'Bottleneck freed', 'Helps (shorted FG)', 'Cases gained',
             '$ Gained', '$ Lost', 'Unused WIP ($)', 'Orphaned raw ($)', 'NET $', 'Basis',
             "Beneficiary's next binding"]
    w2 = [20, 12, 10, 26, 8, 16, 12, 11, 16, 26, 13, 13, 12, 15, 16, 13, 22, 24]
    for _i, (_h, _wd) in enumerate(zip(cols2, w2), 1):
        _c2 = ws2.cell(1, _i, _h); _c2.font = HDR; _c2.fill = BG
        ws2.column_dimensions[_c2.column_letter].width = _wd
    def _write_sug(_row, _s):
        ws2.cell(_row, 1, _s['bn']); ws2.cell(_row, 2, _s['wo_num']); ws2.cell(_row, 3, _s['fg'])
        ws2.cell(_row, 4, _s['desc']); ws2.cell(_row, 5, _s['plant'])
        ws2.cell(_row, 6, round(_s['feas'], 1)); ws2.cell(_row, 7, round(_s['new_uorg'], 1))
        ws2.cell(_row, 8, round(_s['cut_cs'], 1)); ws2.cell(_row, 9, round(_s['freed'], 1))
        ws2.cell(_row, 10, _s['helps']); ws2.cell(_row, 11, round(_s['gain_cs'], 1))
        ws2.cell(_row, 12, round(_s['gain'], 2)).number_format = MONEY
        ws2.cell(_row, 13, round(_s['loss'], 2)).number_format = MONEY
        ws2.cell(_row, 14, round(_s['wip_orphan'], 2)).number_format = MONEY
        ws2.cell(_row, 15, round(_s['raw_orphan'], 2)).number_format = MONEY
        _nc = ws2.cell(_row, 16, round(_s['net'], 2)); _nc.number_format = MONEY; _nc.font = SECF
        ws2.cell(_row, 17, 'VERIFIED (real recompute)' if _s['verified'] else 'estimate')
        ws2.cell(_row, 18, _s['bind'])
        if _s['verified']:
            for _cc in range(1, 19):
                ws2.cell(_row, _cc).fill = BGS

    _r2 = 2
    if _sug:
        for _s in _sug:
            _write_sug(_r2, _s); _r2 += 1
    else:
        ws2.cell(_r2, 1, 'No cut pays for itself.  Every candidate was either rejected by the '
                         'recompute (see below) or costs more than it gains - the plan is already '
                         'making the best use of the scarce components.')
        _r2 += 1
    _r2 += 1
    ws2.cell(_r2, 1, 'SUGGESTION ONLY - the OP never cuts on its own.  Apply one with the WO dial in '
                     'the viewer, which recomputes the whole plan.'); _r2 += 1
    ws2.cell(_r2, 1, f'Every row above was PROVEN: the optimizer was re-run with the cut applied and '
                     f'field_a re-solved forward, so freed material is only credited to a WO that can '
                     f'actually use it, on a day it is actually available.  {_vdone} candidate(s) '
                     f'verified (?verify=N raises the count, ?budget=SECONDS the time).'); _r2 += 1
    ws2.cell(_r2, 1, 'NET $ = sales unlocked on the shorted SO  -  sales given up on the cut WO  -  '
                     'value of the WIP and raw the cut strands.'); _r2 += 1

    # REJECTED: candidates the recompute proved do NOT pay.  Kept visible on purpose - "this looks
    # obvious and does not work, and here is what really caps the beneficiary" is worth knowing.
    if _rej:
        _r2 += 2
        _hc = ws2.cell(_r2, 1, 'CHECKED AND REJECTED - the recompute proves these do NOT pay.  The '
                               'bottleneck looks shared, but freeing it does not actually move the '
                               'shorted SO (the beneficiary is really capped by the component in the '
                               'last column, or needed the material EARLIER than the cut frees it).')
        _hc.font = SECF
        _r2 += 1
        for _s in _rej:
            _write_sug(_r2, _s); _r2 += 1

    # UNVERIFIED: scored but never proven.  NOT advice - the estimate cannot see timing, and offline
    # the timing-blind model "found" +567 cs on a cut a real re-solve prices at -200.  Shown so the
    # planner can raise ?verify= and have them proven, never so they can be acted on as-is.
    if _unver:
        _r2 += 2
        _hc = ws2.cell(_r2, 1, 'NOT VERIFIED - scored, but NOT proven by a recompute.  The estimate '
                               'cannot see WHEN material comes free, so these may not survive.  Do '
                               'NOT act on them: re-run with ?verify=12 to have them proven first.')
        _hc.font = SECF
        _r2 += 1
        for _s in _unver:
            _write_sug(_r2, _s); _r2 += 1
    # ----------------------------------------------------------------------------------------------

    buf = io.BytesIO(); _wz_save(wb, buf); buf.seek(0)
    from datetime import datetime as _dt
    resp = send_file(buf, as_attachment=True,
                     download_name=f'bottleneck_report_{_dt.now().strftime("%Y%m%d_%H%M%S")}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp.headers['Cache-Control'] = 'no-store'
    return resp


@app.route('/api/export_runout_excel', methods=['POST'])
def export_runout_excel():
    """REPORT 3 (user 2026-06-23): for a USER-SUPPLIED list of FG items, report each FG's run-out
    date (cumulative SO demand by ship date vs FG OH + production), its binding component, and how
    much of every component UNIQUE to that FG is left on hand after it runs out.  Uniqueness is
    TRANSITIVE through the BOM (user 2026-06-24): a component is unique to the FG if the WHOLE set
    of FGs that consume it - directly OR through a WIP chain - is just that one FG (so a raw unique
    to a WIP unique to the FG counts).  Leftover = comp supply (OH+PO) - what the chain consumes.
    POST {"fgs":["item",...]}."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    body = request.get_json(force=True) or {}
    _fgs_in = [str(x).strip() for x in (body.get('fgs') or []) if str(x).strip()]
    ni = G['_node_index']
    # Honor a COMMITTED bake (user 2026-07-22): read baked production/fill so a baked fix flows into the
    # run-out dates + leftovers; not committed -> reads the base graph.
    _rnodes = G['nodes']
    if _graph_committed and _committed_vals:
        _rnodes = [dict(n, **_committed_vals[n['id']]) if n['id'] in _committed_vals else n
                   for n in G['nodes']]
        ni = {n['id']: n for n in _rnodes}
    # ---- BOM maps over the WHOLE chain so uniqueness is TRANSITIVE, not just direct FG edges ----
    # (a raw unique to a WIP that is itself unique to the FG is unique to that FG too).
    _comp = {}        # item -> {node, consumed, avail}
    _wo = {}          # wo_id -> {out, is_fg, fg, comps:{item:need}, uorg, feas}
    _consumers = {}   # item -> set(wo_id) that consume it
    for e in G['edges']:
        if e.get('type') == 'UORG_DEMAND':
            continue
        _s = ni.get(e.get('source'), {}); _t = ni.get(e.get('target'), {})
        if _s.get('type') not in ('RAW', 'WIP_WO') or _t.get('type') not in ('FG_WO', 'WIP_WO'):
            continue
        _ci = str(_s.get('item') or _s.get('label') or '').strip()
        if not _ci:
            continue
        _need = float(e.get('need_lbs', 0) or 0)
        _uorg = float(_t.get('qty_planned', 0) or 0)
        _feas = float(_t.get('qty_feasible', 0) or 0)
        _frac = (_feas / _uorg) if _uorg > 0.5 else 1.0
        _d = _comp.setdefault(_ci, {'node': _s, 'consumed': 0.0})
        _d['consumed'] += _need * _frac
        _wid = e.get('target')
        _wr = _wo.get(_wid)
        if _wr is None:
            _isfg = _t.get('type') == 'FG_WO'
            _fgi = str(_t.get('fg') or _t.get('item') or '').strip()
            _wr = _wo[_wid] = {'out': (_fgi if _isfg else str(_t.get('item') or '').strip()),
                               'is_fg': _isfg, 'fg': (_fgi if _isfg else ''),
                               'comps': {}, 'uorg': _uorg, 'feas': _feas}
        _wr['comps'][_ci] = _wr['comps'].get(_ci, 0.0) + _need
        _consumers.setdefault(_ci, set()).add(_wid)
    for _ci, _d in _comp.items():
        _nd = _d['node']
        if _nd.get('type') == 'WIP_WO':
            _d['avail'] = float(_nd.get('wip_oh', 0) or 0) + float(_nd.get('wip_po', 0) or 0)
        else:
            _d['avail'] = float(_nd.get('oh', 0) or 0) + float(_nd.get('po_qty', _nd.get('po_ontime', 0)) or 0)
    # transitive downstream set of FG items for every component (walks through WIP intermediates)
    _ds_memo = {}
    def _downstream(_item, _stack):
        if _item in _ds_memo:
            return _ds_memo[_item]
        if _item in _stack:                 # cycle guard (BOM should be a DAG)
            return set()
        _ns = _stack | {_item}; _out = set()
        for _w in _consumers.get(_item, ()):
            _wr = _wo[_w]
            if _wr['is_fg']:
                if _wr['fg']:
                    _out.add(_wr['fg'])
            elif _wr['out']:
                _out |= _downstream(_wr['out'], _ns)
        _ds_memo[_item] = _out
        return _out
    # Report the unique PURCHASED RAWS (real on-hand that gets stranded); WIP intermediates are the
    # path, not the stranded ingredient, and a made-to-order WIP has no meaningful "left on hand".
    # The closure above still walks THROUGH WIPs, so a raw unique only via a WIP is still caught.
    _unique_by_fg = {}                      # fg -> [raws consumed ONLY by that FG's chain]
    for _ci, _cd in _comp.items():
        if _cd['node'].get('type') != 'RAW':
            continue
        _dsfgs = _downstream(_ci, frozenset())
        if len(_dsfgs) == 1:
            _unique_by_fg.setdefault(next(iter(_dsfgs)), []).append(_ci)
    _fg_direct = {}                         # fg -> set of components the FG WO consumes DIRECTLY
    for _wr in _wo.values():
        if _wr['is_fg'] and _wr['fg']:
            _fg_direct.setdefault(_wr['fg'], set()).update(_wr['comps'].keys())
    _fg_oh = {}; _fg_prod = {}; _fg_uorg = {}; _fg_bind = {}; _fg_sos = {}; _fg_desc = {}
    for n in _rnodes:
        _t = n.get('type'); _fg = str(n.get('fg') or n.get('item') or '').strip()
        if not _fg:
            continue
        if n.get('desc') and _fg not in _fg_desc:
            _fg_desc[_fg] = n['desc']
        if _t == 'FG_STOCK':
            _fg_oh[_fg] = _fg_oh.get(_fg, 0.0) + float(n.get('oh', n.get('remaining', 0)) or 0)
        elif _t == 'FG_WO':
            _fg_prod[_fg] = _fg_prod.get(_fg, 0.0) + float(n.get('qty_feasible', 0) or 0)
            _fg_uorg[_fg] = _fg_uorg.get(_fg, 0.0) + float(n.get('qty_planned', 0) or 0)
            _b = n.get('limiting_comp') or n.get('nf_binding_comp') or n.get('binding_comp')
            if _b and not _fg_bind.get(_fg):
                _fg_bind[_fg] = _b
        elif _t == 'SO':
            _fg_sos.setdefault(_fg, []).append((str(n.get('ship_dt', '') or '')[:10], float(n.get('qty', 0) or 0)))
    # -- Obsolete flag + exploded per-FG BOM ratios (user 2026-07-08) -----------
    # Obsolete = IBSTKT 'O'/'U' at any plant (engine-serialized G['obsolete_items']).
    # _explode_qpu(fg) = {item: qty consumed per 1 FG unit} over the whole chain, derived
    # from the graph edges (need_lbs / producing-WO qty_planned), recursing through WIP WOs.
    _obsolete_set = set(str(x).strip() for x in (G.get('obsolete_items') or []))
    _wo_by_out = {}
    for _wid, _wr in _wo.items():
        _o = str(_wr.get('out') or '').strip()
        if _o and _o not in _wo_by_out:
            _wo_by_out[_o] = _wid
    _qpu_cache = {}
    def _explode_qpu(_fgi):
        if _fgi in _qpu_cache:
            return _qpu_cache[_fgi]
        _fgwid = next((_w for _w, _r in _wo.items() if _r['is_fg'] and _r['fg'] == _fgi), None)
        _acc = {}
        if _fgwid is not None:
            def _walk(_wid, _mult, _seen, _depth):
                if _depth > _depth_cap(8):
                    return
                _wr = _wo.get(_wid)
                _u = float(_wr.get('uorg', 0) or 0) if _wr else 0.0
                if not _wr or _u <= 0:
                    return
                for _it, _need in _wr['comps'].items():
                    _tot = _mult * (float(_need) / _u)
                    _acc[_it] = _acc.get(_it, 0.0) + _tot
                    _sub = _wo_by_out.get(_it)
                    if _sub is not None and _sub not in _seen:
                        _walk(_sub, _tot, _seen | {_sub}, _depth + 1)
            _walk(_fgwid, 1.0, {_fgwid}, 0)
        _qpu_cache[_fgi] = _acc
        return _acc

    wb = Workbook(); ws = wb.active; ws.title = 'FG Run-Out'
    HDR = Font(bold=True, color='FFFFFF'); BG = PatternFill('solid', fgColor='1A2035')
    cols = ['FG Item', 'FG Desc', 'Obsolete', 'OH (cs)', 'Production (cs)', 'Planned WO Qty',
            'Total Avail (cs)', 'SO Demand (cs)', 'Run-Out Date', 'Binding Component',
            'Bottleneck Qty For Planned', 'FG Per Bottleneck Unit',
            'Unique Component', 'Via', 'Comp Supply (OH+PO)', 'Comp Consumed',
            'Reduced If Completed', 'Comp Left After Run-Out', 'Reduction Per Bottleneck Unit']
    widths = [12, 26, 9, 10, 14, 14, 14, 13, 13, 20, 24, 20, 18, 9, 18, 14, 20, 22, 26]
    for _i, (_h, _w) in enumerate(zip(cols, widths), 1):
        c = ws.cell(1, _i, _h); c.font = HDR; c.fill = BG
        ws.column_dimensions[c.column_letter].width = _w
    _r = 2
    for _fg in _fgs_in:
        _oh = _fg_oh.get(_fg, 0.0); _prod = _fg_prod.get(_fg, 0.0); _avail = _oh + _prod
        _uorg = _fg_uorg.get(_fg, 0.0)
        _sos = sorted(_fg_sos.get(_fg, []))
        _dem = sum(q for (_, q) in _sos)
        _runout = 'does not run out (avail covers all SO)'
        _cum = 0.0
        for (_d, _q) in _sos:
            _cum += _q
            if _cum > _avail + 0.5:
                _runout = _d or 'undated'
                break
        _bind = str(_fg_bind.get(_fg, '-') or '-').strip()
        _fdesc = (_fg_desc.get(_fg, '') or '')[:30]
        _obs = 'Y' if _fg in _obsolete_set else 'N'
        _qpu_map = _explode_qpu(_fg)
        _bn_qpu = float(_qpu_map.get(_bind, 0) or 0)          # bottleneck qty per 1 FG unit
        _bn_for_planned = round(_bn_qpu * _uorg, 2) if _bn_qpu > 0 else ''
        _fg_per_bn      = round(1.0 / _bn_qpu, 4) if _bn_qpu > 0 else ''
        _uniq = _unique_by_fg.get(_fg, [])
        _direct = _fg_direct.get(_fg, set())
        # 12 per-FG scalar columns (filled only on the FG's first row):
        _base = [_fg, _fdesc, _obs, round(_oh, 1), round(_prod, 1), round(_uorg, 1),
                 round(_avail, 1), round(_dem, 1), _runout, _bind, _bn_for_planned, _fg_per_bn]
        _blank = [''] * len(_base)
        if not _uniq:
            for _ci2, _v in enumerate(_base + ['(no unique component)', '', '', '', '', '', ''], 1):
                ws.cell(_r, _ci2, _v)
            _r += 1
        else:
            # most-stranded first; consumed = the component's whole-chain consumption (it is globally
            # unique to this FG, so every consumer of it is inside this FG's chain).
            _ur = sorted(((_comp[_ci]['avail'] - _comp[_ci]['consumed'], _ci) for _ci in _uniq),
                         key=lambda x: -x[0])
            _first = True
            for (_left, _ci) in _ur:
                _sup = _comp[_ci]['avail']; _con = _comp[_ci]['consumed']
                _via = 'direct' if _ci in _direct else 'via WIP'
                _cqpu = float(_qpu_map.get(_ci, 0) or 0)          # this comp's qty per 1 FG unit
                # OH reduced if the WOs COMPLETE (full planned qty, not just the feasible part):
                _reduced_if_done = round(_cqpu * _uorg, 1)
                # this comp consumed per 1 unit of the bottleneck consumed:
                _red_per_bn = round(_cqpu / _bn_qpu, 4) if _bn_qpu > 0 else ''
                _row = (_base if _first else _blank) + \
                       [_ci, _via, round(_sup, 0), round(_con, 0), _reduced_if_done,
                        round(_left, 0), _red_per_bn]
                for _ci2, _v in enumerate(_row, 1):
                    ws.cell(_r, _ci2, _v)
                _first = False; _r += 1
        _r += 1
    if not _fgs_in:
        ws.cell(2, 1, 'No FG items supplied - enter a comma-separated list of FG item numbers.')
    buf = io.BytesIO(); _wz_save(wb, buf); buf.seek(0)
    from datetime import datetime as _dt
    resp = send_file(buf, as_attachment=True,
                     download_name=f'fg_runout_report_{_dt.now().strftime("%Y%m%d_%H%M%S")}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp.headers['Cache-Control'] = 'no-store'
    return resp


def _delta_econ(_deltas, _econ, _wo2fg):
    """Summarize a delta (or list of deltas) into (d_fill_qty, d_fill_value, d_prod_cost) exactly as
    the running total does: changed SO fills x FG price, changed production x FG cost."""
    if isinstance(_deltas, dict):
        _deltas = [_deltas]
    _dfq = _dfv = _dpc = 0.0
    for _wd in _deltas:
        _wd = _wd or {}
        for _sd in _wd.get('so_deltas', []):
            _pr = float((_econ.get(str(_sd.get('fg', '')).strip()) or {}).get('price', 0.0))
            _d  = float(_sd.get('delta', float(_sd.get('after', 0) or 0) - float(_sd.get('before', 0) or 0)) or 0)
            _dfq += _d; _dfv += _d * _pr
        for _wz in _wd.get('wo_deltas', []):
            _fg = _wo2fg.get(str(_wz.get('wo', '')).replace('.0', '').strip(), '')
            _ct = float((_econ.get(_fg) or {}).get('cost', 0.0))
            _d  = float(_wz.get('delta', float(_wz.get('after', 0) or 0) - float(_wz.get('before', 0) or 0)) or 0)
            _dpc += _d * _ct
    return _dfq, _dfv, _dpc


def _run_scenario_delta(_wo_uorg, _force_avail):
    """Run the OP --scenario with the given overrides and return its delta dict, or None on failure.
    Used to compute the TRUE cumulative (all cuts re-optimized together) for the Cut Effects report."""
    import subprocess, tempfile, shutil, json as _json, sys as _sys   # not module-level; match the
    op_script = os.path.join(HERE, 'Frobozz OP 1.py')                  # other --scenario helpers
    state_pkl = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')
    if not (os.path.exists(op_script) and os.path.exists(state_pkl)):
        return None
    tmpd = tempfile.mkdtemp(prefix='cuteff_')
    try:
        ov_path    = os.path.join(tmpd, 'ov.json')
        delta_path = os.path.join(tmpd, 'delta.json')
        scn_pkl    = os.path.join(tmpd, 'scn.pkl')
        with open(ov_path, 'w', encoding='utf-8') as f:
            _json.dump({'wo_uorg': _wo_uorg, 'force_available': _force_avail}, f)
        _env = dict(os.environ); _env['OFFLINE'] = '1'
        subprocess.run([_sys.executable, op_script, '--scenario', state_pkl,
                        '--snapshot', scn_pkl, '--overrides', ov_path, '--out', delta_path],
                       capture_output=True, text=True, timeout=180, env=_env)
        if not os.path.exists(delta_path):
            return None
        with open(delta_path, 'r', encoding='utf-8') as f:
            return _json.load(f)
    except Exception:
        return None
    finally:
        shutil.rmtree(tmpd, ignore_errors=True)


@app.route('/api/export_cut_effects_excel')
def export_cut_effects_excel():
    """REPORT 4 (user 2026-06-24): every accepted what-if CUT scored in ISOLATION (Tab 1) plus the
    TRUE cumulative = all cuts re-optimized TOGETHER in one recompute (Tab 2).  The cumulative is NOT
    the linear sum of the isolated cuts - freeing one cut's supply changes what another cut can
    reabsorb - so Tab 2 shows sum-of-individuals vs true-cumulative vs the non-linear interaction.
    Run from the viewer after accepting one or more cuts."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    if not _whatif_cut_deltas:
        return jsonify({'error': 'no isolated cut deltas - run one or more WO cuts (Run Cuts) first'}), 400
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    econ = G.get('fg_econ') or {}
    _wo2fg = {}; _wo_node = {}
    for n in G['nodes']:
        if n.get('type') in ('FG_WO', 'WIP_WO') and n.get('wo_num'):
            _k = str(n.get('wo_num', '')).replace('.0', '').strip()
            _wo_node[_k] = n
            _wo2fg[_k] = str(n.get('fg', '') or n.get('item', '')).strip()
    HDR = Font(bold=True, color='FFFFFF'); BG = PatternFill('solid', fgColor='1A2035')
    TOT = Font(bold=True, color='0F2742'); BGT = PatternFill('solid', fgColor='E8EEF6')
    wb = Workbook()

    # =====================================================================================
    # TAB 1 - INVENTORY CASCADE (user 2026-07-13): "a spreadsheet that details the full
    # cascade for each actually-made cut, clearly showing every RAW, WIP and FG that changes
    # QTY ON HAND due to the cut qty."
    #
    # For EACH accepted cut (its ISOLATED delta), every item whose on-hand moves:
    #     D on-hand = D produced  -  D consumed
    #   RAW  : never produced, so cutting = consume less = MORE on hand (freed material).
    #   WIP  : made less AND used less - the two can cancel, or leave it ORPHANED (still
    #          made, no longer consumed) which is the expensive case.
    #   FG   : made less, shipped less - the FG_STOCK delta is the truth.
    # Priced at the item's own unit cost, so the sheet totals the real inventory swing.
    # =====================================================================================
    _n_by_item = {}
    for n in G['nodes']:
        _it = str(n.get('item') or n.get('fg') or n.get('label') or '').strip()
        if not _it:
            continue
        _ty = n.get('type')
        if _ty == 'RAW' and _it not in _n_by_item:
            _n_by_item[_it] = ('RAW', n)
        elif _ty == 'WIP_WO' and _n_by_item.get(_it, ('', None))[0] != 'RAW':
            _n_by_item[_it] = ('WIP', n)
        elif _ty == 'FG_STOCK':
            _n_by_item[_it] = ('FG', n)
    _ccost = G.get('comp_cost') or {}

    def _unit_cost(_it, _kind):
        if _kind == 'FG':
            return float((econ.get(str(_it).strip()) or {}).get('cost', 0.0) or 0.0)
        return float(_ccost.get(str(_it).strip(), 0) or 0)

    def _oh_before(_it, _kind, _node):
        if _kind == 'RAW':
            return float(_node.get('oh', 0) or 0)
        if _kind == 'WIP':
            return float(_node.get('wip_oh', 0) or 0)
        return float(_node.get('remaining', _node.get('qty', 0)) or 0)

    # THE MATRIX (user 2026-07-13): "for each ITEM, a ROW listing the FGs that use it, the delta for
    # each, and the FINAL delta - how much is on hand once it settles."  So: one row per item, one
    # COLUMN per consuming FG.  A cell is that FG's change in usage of that item (negative = it let
    # the part go, positive = it grabbed the part).  The row then settles left-to-right into the
    # final on-hand.  Every FG column in a row SUMS to "Δ Used", which is the whole point: you can
    # see WHERE each part went.
    wsc = wb.active; wsc.title = 'Inventory Cascade'
    UP = Font(color='7ED321'); DOWN = Font(color='FF8A80'); ORPH = Font(bold=True, color='FFB020')
    MONEY2 = '"$"#,##0.00'
    BGFG = PatternFill('solid', fgColor='101828')

    # Which FGs move ANY part, across every applied cut -> those become the columns.
    # CAPPED (user 2026-07-14: "there are thousands of FGs, we can't have 6,000 columns").  A cut's
    # blast radius is normally small, but nothing GUARANTEES that - a cut on a widely-shared packaging
    # item could touch hundreds of FGs.  So: the biggest movers get a column, and the rest spill into
    # a single text column at the end.  Nothing is lost, and the sheet can never explode.
    _MAXFG = 30
    _fgmove = {}
    for _cd0 in (_whatif_cut_deltas or {}).values():
        for _cmd0 in ((_cd0 or {}).get('comp_deltas') or []):
            for _e0 in (_cmd0.get('from_fgs') or []) + (_cmd0.get('to_fgs') or []):
                _f0 = str(_e0.get('fg', '')).strip()
                if _f0:
                    _fgmove[_f0] = _fgmove.get(_f0, 0.0) + abs(float(_e0.get('qty', 0) or 0))
    _fgcols = sorted(sorted(_fgmove, key=lambda f: -_fgmove[f])[:_MAXFG])
    _fgspill = len(_fgmove) - len(_fgcols)

    ccols = (['Cut WO', 'Cut FG', 'Cut (cs)', 'ITEM', 'Type', 'Description', 'UOM',
              'On hand BEFORE']
             + [f'{f}  Δ used' for f in _fgcols]
             + ['OTHER FGs (not columned)',
                'Δ Produced', 'Δ Used (total)', 'Δ ON HAND', 'ON HAND AFTER',
                'Unit cost', 'Δ Value ($)', 'What happened'])
    cwid = ([12, 9, 10, 14, 7, 24, 7, 15] + [12] * len(_fgcols)
            + [34, 12, 14, 13, 15, 11, 13, 50])
    for _i, (_h, _w) in enumerate(zip(ccols, cwid), 1):
        _c = wsc.cell(1, _i, _h); _c.font = HDR
        _c.fill = BGFG if 8 < _i <= 8 + len(_fgcols) else BG
        wsc.column_dimensions[_c.column_letter].width = _w
    wsc.freeze_panes = 'I2'          # lock the item + on-hand-before columns while scrolling the FGs
    _NFG = len(_fgcols)
    _cr = 2

    for _cut_wo, _cd in (_whatif_cut_deltas or {}).items():
        _cd = _cd or {}
        _cn  = _wo_node.get(str(_cut_wo).replace('.0', ''), {})
        _cfg = _wo2fg.get(str(_cut_wo).replace('.0', ''), '')
        _ov  = (_cd.get('overrides') or {}).get(str(_cut_wo).replace('.0', ''))
        _cut_cs = (float(_ov[0]) - float(_ov[1])) if (isinstance(_ov, (list, tuple)) and len(_ov) == 2) \
            else float(_cn.get('qty_planned', 0) or 0)

        # D produced per ITEM (from the WO deltas) and D consumed per ITEM (from the comp deltas)
        _prod, _cons = {}, {}
        for _wd in (_cd.get('wo_deltas') or []):
            _it = str(_wd.get('item', '') or '').strip()
            if _it:
                _prod[_it] = _prod.get(_it, 0.0) + (float(_wd.get('after', 0) or 0)
                                                    - float(_wd.get('before', 0) or 0))
        _kindmap = {}
        _percell = {}                   # {item: {fg: D usage by that FG}}  <- the matrix cells
        for _cmd in (_cd.get('comp_deltas') or []):
            _it = str(_cmd.get('comp', '') or '').strip()
            if not _it:
                continue
            _cons[_it] = _cons.get(_it, 0.0) + float(_cmd.get('delta', 0) or 0)
            _kindmap[_it] = _cmd
            _cell = _percell.setdefault(_it, {})
            for _e in (_cmd.get('from_fgs') or []):      # this FG LET GO of the part
                _f = str(_e.get('fg', '')).strip()
                _cell[_f] = _cell.get(_f, 0.0) - float(_e.get('qty', 0) or 0)
            for _e in (_cmd.get('to_fgs') or []):        # this FG GRABBED the part
                _f = str(_e.get('fg', '')).strip()
                _cell[_f] = _cell.get(_f, 0.0) + float(_e.get('qty', 0) or 0)
        _fg_stock = {str(_sd.get('fg', '')).strip():
                     (float(_sd.get('before', 0) or 0), float(_sd.get('after', 0) or 0))
                     for _sd in (_cd.get('stock_deltas') or [])}

        _items = set(_prod) | set(_cons) | set(_fg_stock)
        _rows_c = []
        for _it in _items:
            _kind, _node = _n_by_item.get(_it, ('?', {}))
            _dp = round(_prod.get(_it, 0.0), 2)
            _dc = round(_cons.get(_it, 0.0), 2)
            if _it in _fg_stock:
                _b, _a = _fg_stock[_it]
                _doh = round(_a - _b, 2)
                _ohb = _b
                _kind = _kind if _kind != '?' else 'FG'
            else:
                _doh = round(_dp - _dc, 2)
                _ohb = _oh_before(_it, _kind, _node)
            if abs(_doh) < 0.5 and abs(_dp) < 0.5 and abs(_dc) < 0.5:
                continue                                    # nothing actually moved
            _md = _kindmap.get(_it) or {}
            _orph = float(_md.get('orphan', 0) or 0)
            if _orph > 0.5:
                _why = (f"ORPHANED - {_orph:,.0f} freed that NO other WO can use.  Dead stock.")
            elif _kind == 'WIP' and _dp < -0.5 and _dc < -0.5:
                _why = "made less AND used less - the chain shrank with the cut"
            elif _kind == 'WIP' and _dp > -0.5 and _dc < -0.5:
                _why = "STILL MADE but no longer consumed - it piles up as WIP on hand"
            elif _kind == 'RAW' and _dc < -0.5:
                _why = (f"FREED by the cut - {abs(_dc):,.0f} stays in the warehouse"
                        + (f" ({float(_md.get('reconsumed', 0) or 0):,.0f} reabsorbed by another WO)"
                           if float(_md.get('reconsumed', 0) or 0) > 0.5 else ""))
            elif _dc > 0.5:
                _why = "consumed MORE - another WO grew into the freed supply"
            elif _kind == 'FG' and _doh < -0.5:
                _why = "less finished goods produced - this is the fill you gave up"
            else:
                _why = "-"
            _uc = _unit_cost(_it, _kind)
            _rows_c.append({'item': _it, 'kind': _kind,
                            'desc': (_node.get('desc') or _node.get('label') or '')[:30],
                            'uom': str(_node.get('uom', '') or ''),
                            'ohb': _ohb, 'dp': _dp, 'dc': _dc, 'doh': _doh,
                            'oha': _ohb + _doh, 'uc': _uc, 'val': _doh * _uc,
                            'why': _why, 'orph': _orph,
                            'cells': _percell.get(_it, {})})
        # ORPHANS first (the expensive surprise), then biggest on-hand swing.
        _order = {'FG': 0, 'WIP': 1, 'RAW': 2, '?': 3}
        _rows_c.sort(key=lambda x: (0 if x['orph'] > 0.5 else 1,
                                    _order.get(x['kind'], 9), -abs(x['doh'])))
        for _x in _rows_c:
            wsc.cell(_cr, 1, str(_cut_wo)); wsc.cell(_cr, 2, _cfg)
            wsc.cell(_cr, 3, round(_cut_cs, 1))
            wsc.cell(_cr, 4, _x['item']); wsc.cell(_cr, 5, _x['kind'])
            wsc.cell(_cr, 6, _x['desc']); wsc.cell(_cr, 7, _x['uom'])
            wsc.cell(_cr, 8, round(_x['ohb'], 1))
            # --- THE MATRIX: one column per FG - what did IT do with this part? ------------------
            _colset = set(_fgcols)
            for _j, _f in enumerate(_fgcols):
                _v = float(_x['cells'].get(_f, 0.0))
                if abs(_v) < 0.005:
                    continue
                _cc2 = wsc.cell(_cr, 9 + _j, round(_v, 1))
                _cc2.font = DOWN if _v < 0 else UP     # let the part GO / GRABBED the part
                _cc2.fill = BGFG
            # Anything beyond the column cap still gets SAID - just as text, so nothing is lost.
            _rest = sorted(((f, v) for f, v in _x['cells'].items()
                            if f not in _colset and abs(v) > 0.005),
                           key=lambda t: -abs(t[1]))
            wsc.cell(_cr, 9 + _NFG,
                     ', '.join(f'{f} {v:+,.0f}' for f, v in _rest[:12]) or ('-' if not _rest else ''))
            _o = 10 + _NFG
            wsc.cell(_cr, _o, _x['dp'] if abs(_x['dp']) > 0.005 else None)
            wsc.cell(_cr, _o + 1, _x['dc'] if abs(_x['dc']) > 0.005 else None)
            _dohc = wsc.cell(_cr, _o + 2, _x['doh'])
            _dohc.font = ORPH if _x['orph'] > 0.5 else (UP if _x['doh'] > 0 else DOWN)
            _oha = wsc.cell(_cr, _o + 3, round(_x['oha'], 1))
            _oha.font = TOT; _oha.fill = BGT           # the settled figure - what you WILL hold
            wsc.cell(_cr, _o + 4, round(_x['uc'], 4)).number_format = MONEY2
            wsc.cell(_cr, _o + 5, round(_x['val'], 2)).number_format = MONEY2
            _wc = wsc.cell(_cr, _o + 6, _x['why'])
            if _x['orph'] > 0.5:
                _wc.font = ORPH
            _cr += 1
        _cr += 1                                            # blank line between cuts

    if _cr == 2:
        wsc.cell(2, 1, 'No cuts applied yet - dial a WO down and Run Cuts, then re-run this report.')
    else:
        for _t in (
            'ONE ROW PER ITEM, ONE COLUMN PER FG.  Read a row left to right: what the item had on '
            'hand, what EACH FG did with it, and where it settles.',
            (f'FG COLUMNS ARE CAPPED AT {_MAXFG} (the biggest movers).  {_fgspill} further FG(s) '
             f'appear in the "OTHER FGs" text column instead - nothing is lost, but the sheet cannot '
             f'explode into thousands of columns on live data.' if _fgspill > 0 else
             f'FG columns are capped at {_MAXFG} (the biggest movers); this cut touched fewer than '
             f'that, so every one of them has its own column.'),
            'A CELL = that FG\'s change in usage of that item.  RED (negative) = that FG LET THE PART '
            'GO.  GREEN (positive) = that FG GRABBED the part the cut released.  The FG cells in a '
            'row add up to "D Used (total)" - so you can see exactly WHERE each part went.',
            'D ON HAND = D Produced - D Used.  RAW is never produced, so using less = MORE on hand.  '
            'WIP can shrink with the chain, or keep being MADE while nothing uses it (it piles up).  '
            '"ON HAND AFTER" is the SETTLED figure - what you will actually be holding.',
            'AMBER = ORPHANED: freed material NO other FG grabbed (its FG cells are all negative or '
            'empty).  Dead stock - the real cost of a cut, and it never shows up in the sales numbers.',
        ):
            wsc.cell(_cr + 1, 1, _t); _cr += 1

    ws = wb.create_sheet('Individual Cuts')
    cols = ['Cut WO', 'FG Item', 'Description', 'Orig Qty', 'New Qty', 'Cut (cs)',
            'SO Fill Δ (cs)', 'SO Fill Δ ($)', 'Prod Cost Δ ($)', 'Margin Δ ($)',
            'WOs Moved', 'Top Gain FG']
    widths = [13, 12, 26, 10, 10, 9, 13, 14, 15, 13, 11, 16]
    for _i, (_h, _w) in enumerate(zip(cols, widths), 1):
        c = ws.cell(1, _i, _h); c.font = HDR; c.fill = BG
        ws.column_dimensions[c.column_letter].width = _w
    _r = 2
    _sum_fq = _sum_fv = _sum_pc = 0.0
    for _wo_k, _delta in _whatif_cut_deltas.items():
        _delta = _delta or {}
        _dfq, _dfv, _dpc = _delta_econ(_delta, econ, _wo2fg)
        _sum_fq += _dfq; _sum_fv += _dfv; _sum_pc += _dpc
        _nd = _wo_node.get(_wo_k, {})
        _orig = float(_nd.get('qty_planned', 0) or 0)
        _new  = float(_whatif_overrides.get(_wo_k, _orig))
        _topfg = ''; _topv = 0.0
        for _sd in _delta.get('so_deltas', []):
            _d = float(_sd.get('delta', float(_sd.get('after', 0) or 0) - float(_sd.get('before', 0) or 0)) or 0)
            if _d > _topv:
                _topv = _d; _topfg = str(_sd.get('fg', '')).strip()
        _moved = sum(1 for _wz in _delta.get('wo_deltas', [])
                     if abs(float(_wz.get('delta', float(_wz.get('after', 0) or 0) - float(_wz.get('before', 0) or 0)) or 0)) > 0.5)
        ws.cell(_r, 1, _wo_k); ws.cell(_r, 2, _wo2fg.get(_wo_k, ''))
        ws.cell(_r, 3, (_nd.get('desc') or '')[:30])
        ws.cell(_r, 4, round(_orig, 1)); ws.cell(_r, 5, round(_new, 1)); ws.cell(_r, 6, round(_new - _orig, 1))
        ws.cell(_r, 7, round(_dfq, 1)); ws.cell(_r, 8, round(_dfv, 2))
        ws.cell(_r, 9, round(_dpc, 2)); ws.cell(_r, 10, round(_dfv - _dpc, 2))
        ws.cell(_r, 11, _moved); ws.cell(_r, 12, (_topfg + (f' +{_topv:.0f}' if _topv > 0.5 else '')))
        _r += 1
    for _cc in range(1, 13):
        ws.cell(_r, _cc).fill = BGT; ws.cell(_r, _cc).font = TOT
    ws.cell(_r, 1, 'SUM (individual, linear)')
    ws.cell(_r, 7, round(_sum_fq, 1)); ws.cell(_r, 8, round(_sum_fv, 2))
    ws.cell(_r, 9, round(_sum_pc, 2)); ws.cell(_r, 10, round(_sum_fv - _sum_pc, 2))
    # ---- Tab 2: the non-linear cumulative vs the linear sum ----
    ws2 = wb.create_sheet('Cumulative vs Sum')
    c2 = ['Scenario', 'SO Fill Δ (cs)', 'SO Fill Δ ($)', 'Prod Cost Δ ($)', 'Margin Δ ($)']
    for _i, _h in enumerate(c2, 1):
        c = ws2.cell(1, _i, _h); c.font = HDR; c.fill = BG
        ws2.column_dimensions[c.column_letter].width = [42, 14, 15, 16, 14][_i - 1]
    ws2.cell(2, 1, 'Sum of individual cuts (linear - what the running-total panel shows)')
    ws2.cell(2, 2, round(_sum_fq, 1)); ws2.cell(2, 3, round(_sum_fv, 2))
    ws2.cell(2, 4, round(_sum_pc, 2)); ws2.cell(2, 5, round(_sum_fv - _sum_pc, 2))
    _cum = _run_scenario_delta(dict(_whatif_overrides), sorted(_whatif_force_avail))
    if _cum is not None:
        _cfq, _cfv, _cpc = _delta_econ(_cum, econ, _wo2fg)
        ws2.cell(3, 1, 'True cumulative (all cuts re-optimized together)')
        ws2.cell(3, 2, round(_cfq, 1)); ws2.cell(3, 3, round(_cfv, 2))
        ws2.cell(3, 4, round(_cpc, 2)); ws2.cell(3, 5, round(_cfv - _cpc, 2))
        ws2.cell(4, 1, 'Non-linear interaction (cumulative − sum)')
        ws2.cell(4, 2, round(_cfq - _sum_fq, 1)); ws2.cell(4, 3, round(_cfv - _sum_fv, 2))
        ws2.cell(4, 4, round(_cpc - _sum_pc, 2)); ws2.cell(4, 5, round((_cfv - _cpc) - (_sum_fv - _sum_pc), 2))
        for _cc in range(1, 6):
            ws2.cell(4, _cc).fill = BGT; ws2.cell(4, _cc).font = TOT
    else:
        ws2.cell(3, 1, 'True cumulative: recompute unavailable (OP script / state snapshot missing or timed out)')
    ws2.cell(6, 1, 'The cumulative is ONE re-optimization with ALL cuts applied at once. It differs from the sum')
    ws2.cell(7, 1, "of the isolated cuts because freeing one cut's supply changes what another cut can reabsorb.")
    buf = io.BytesIO(); _wz_save(wb, buf); buf.seek(0)
    from datetime import datetime as _dt
    resp = send_file(buf, as_attachment=True,
                     download_name=f'cut_effects_report_{_dt.now().strftime("%Y%m%d_%H%M%S")}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    resp.headers['Cache-Control'] = 'no-store'
    return resp


def _wo_recolor(n):
    """Stamp a WO node's feasibility + status + colour from its qty_feasible/qty_planned, exactly as
    the OP graph-build does (single source of truth)."""
    qp = float(n.get('qty_planned') or n.get('qty') or 0)
    qf = float(n.get('qty_feasible') or 0)
    if qp <= 0:
        # 0 planned -> the WO produces NOTHING -> 0% / RED.  A cut-to-0 WO can never be "100% /
        # feasible 2600 of 0 planned / green" (the old fallback kept the stale baseline feas_pct).
        qf = 0.0; n['qty_feasible'] = 0.0; fp = 0.0
    else:
        fp = round(qf / qp * 100, 1)
    n['feas_pct'] = fp; n['_individual_feas_pct'] = fp; n['_individual_feas_qty'] = round(qf, 2)
    n['status'] = 'GREEN' if fp >= 99.95 else ('YELLOW' if fp > 0 else 'RED')
    n['color']  = '#1fcc7a' if fp >= 99.95 else ('#e8a020' if fp > 0 else '#e83c3c')


def _so_recolor(n):
    """Stamp an SO node's status/colour from filled vs ordered (matches the OP's SO-status pass)."""
    _q = float(n.get('qty', 0) or 0); _f = float(n.get('filled_qty', 0) or 0)
    _new = 'GREEN' if (_q > 0 and _f >= _q - 0.5) else ('YELLOW' if _f > 0.5 else 'RED')
    n['status'] = _new
    n['color']  = '#27ae60' if _new == 'GREEN' else ('#f39c12' if _new == 'YELLOW' else '#e74c3c')
    n['covered'] = _f > 0.5


def _uncommit_graph():
    """Drop the committed display overlay so the chain serves the plain OP baseline again.  The real
    node dicts were never mutated, so there is nothing to restore."""
    global _graph_committed, _committed_vals, _committed_edge_vals, _commit_version
    _committed_vals = {}
    _committed_edge_vals = {}
    _graph_committed = False
    _commit_version += 1   # invalidate the 3D influence/flow caches so they drop back to the base plan


@app.route('/api/commit_whatif', methods=['POST'])
def commit_whatif():
    """Bake the accepted what-if into the graph as the NEW baseline (user 2026-06-24): re-optimize ALL
    accepted cuts together (the true cumulative state) and compute the after-values for each node -
    feasibility %, feasible/planned qty, SO fill, FG stock, component on-hand - plus the recolour, so
    the VIEWER shows the post-what-if state as if it were original.

    NON-MUTATING: the values go into _committed_vals and the chain OVERLAYS them onto its served node
    COPIES only.  The real G node dicts are untouched, so _whatif_overrides / _whatif_delta /
    running_total AND every Excel tab / report / run_scenario keep reading the ORIGINAL baseline - the
    before/after numbers are never disturbed.  'Clear what-ifs' or a new what-if drops the overlay."""
    global _graph_committed, _committed_vals, _committed_edge_vals, _commit_version
    try:
        if not G:
            return jsonify({'error': 'graph not loaded'}), 500
        # Reuse the SAME deltas the running total + the cascade overlay already use - NO subprocess
        # re-run (so no 500/timeout), and the baked graph AGREES with the running-total panel and the
        # overlay you saw.  Bake = each node's REAL baseline + the summed what-if delta.
        # PREFER the FULL cumulative delta when a force-available / fire-ghost what-if is active: those
        # ran the OP with ALL overrides at once so `_whatif_delta` captures everything, whereas
        # `_whatif_cut_deltas` holds only per-cut ISOLATED traces that never saw the force/fire - baking
        # from the cut deltas alone SILENTLY DROPS the fire/force effects (user 2026-07-31: fired WIP25 to
        # fix FG004, baked, FG004 stayed red because an earlier 600036 dial had left a cut-delta that took
        # precedence).  Only when the what-if is cuts-ONLY do the per-cut deltas drive the bake.
        # TIME-&-PLACE what-ifs (PO date/qty, WIP-WO date, transfer) re-solve cumulatively like
        # force/fire (no per-cut isolate trace), so their full effect lives in `_whatif_delta` - bake
        # from it, not the per-cut deltas, or a stacked cut would drop them (same class as the 07-31 bug).
        if (_whatif_force_avail or _whatif_create_wo
                or _whatif_po_changes or _whatif_wip_dates or _whatif_transfers) and _whatif_delta:
            _all = [_whatif_delta]
        else:
            _all = [d for d in (list(_whatif_cut_deltas.values()) or [_whatif_delta]) if d]
        if not _all:
            return jsonify({'error': 'no what-if to bake - run/accept a cut or force-available first'}), 400
        _wo_d = {}; _so_d = {}; _stk_d = {}; _cmp_d = {}; _wo_after = {}
        for _dl in _all:
            for _wd in (_dl.get('wo_deltas') or []):
                _k = str(_wd.get('wo', '')).replace('.0', '').strip()
                if _k:
                    _wo_d[_k] = _wo_d.get(_k, 0.0) + float(_wd.get('delta', 0) or 0)
                    if _wd.get('after') is not None:
                        _wo_after[_k] = float(_wd.get('after') or 0)   # ABSOLUTE post-resolve feasible qty
            for _sd in (_dl.get('so_deltas') or []):
                _key = (str(_sd.get('so', '')).replace('.0', '').strip(), str(_sd.get('fg', '')).strip())
                _so_d[_key] = _so_d.get(_key, 0.0) + float(_sd.get('delta', 0) or 0)
            for _st in (_dl.get('stock_deltas') or []):
                _f = str(_st.get('fg', '')).strip()
                if _f:
                    _stk_d[_f] = _stk_d.get(_f, 0.0) + float(_st.get('delta', 0) or 0)
            for _cd in (_dl.get('comp_deltas') or []):
                _c = str(_cd.get('comp', '')).strip()
                if _c:
                    _cmp_d[_c] = _cmp_d.get(_c, 0.0) + float(_cd.get('delta', 0) or 0)
        ni = G['_node_index']
        _wo2node = {}; _item2nodes = {}; _fg2stock = {}
        for n in G['nodes']:
            _t = n.get('type')
            if _t in ('FG_WO', 'WIP_WO') and n.get('wo_num'):
                _wo2node[str(n.get('wo_num', '')).replace('.0', '').strip()] = n
            if _t in ('RAW', 'WIP_WO') and n.get('item'):
                _item2nodes.setdefault(str(n.get('item', '')).strip(), []).append(n)
            if _t == 'FG_STOCK' and n.get('fg'):
                _fg2stock[str(n.get('fg', '')).strip()] = n
        _vals = {}                             # nid -> {field: baked display value}; chain overlays it
        _WO_FLDS = ('qty_planned', 'qty_feasible', 'feas_pct', '_individual_feas_pct',
                    '_individual_feas_qty', 'status', 'color')
        _nw = _ns = _nk = _nc = 0
        _seen_wo = set()
        for _k, _dq in _wo_d.items():          # WO feasibility = baseline + summed delta
            n = _wo2node.get(_k)
            if not n:
                continue
            _seen_wo.add(_k)
            _w = dict(n)
            _fb = max(0.0, float(n.get('qty_feasible', 0) or 0) + _dq)
            # FORCE-AVAILABLE / FIRE-GHOST re-solve: the OP re-ran the WHOLE plan, so the wo_delta's
            # 'after' is the ABSOLUTE post-resolve feasible qty (this is what the serve overlay ~3118
            # uses).  baseline+delta misaligns here because the delta was measured against the OP's own
            # baseline, not this node's stored qty_feasible (user 2026-09-20: forced both shared
            # ingredients -> CMFGA baked 75%, CMFGB 141% instead of both 100%).  Use 'after', capped at
            # planned so feasibility can't read >100%.
            if (_whatif_force_avail or _whatif_create_wo) and _k in _wo_after:
                _qp0 = float(_w.get('qty_planned', 0) or 0)
                _fb = min(_wo_after[_k], _qp0) if _qp0 > 0 else _wo_after[_k]
            if _k in _whatif_overrides:
                _np = round(float(_whatif_overrides[_k]), 2)
                _w['qty_planned'] = _np
                _fb = min(_fb, _np)            # a cut WO can't make more than its new planned qty
            _w['qty_feasible'] = round(_fb, 2)
            _wo_recolor(_w)
            _vals[n['id']] = {f: _w.get(f) for f in _WO_FLDS}
            _nw += 1
        for _k, _q in _whatif_overrides.items():   # cut WOs with no wo_delta (planned still changes)
            _kk = str(_k).replace('.0', '').strip()
            if _kk in _seen_wo:
                continue
            n = _wo2node.get(_kk)
            if n is not None:
                _w = dict(n)
                _w['qty_planned'] = round(float(_q), 2)
                _w['qty_feasible'] = min(float(n.get('qty_feasible', 0) or 0), float(_q))
                _wo_recolor(_w)
                _vals[n['id']] = {f: _w.get(f) for f in _WO_FLDS}
                _nw += 1
        # PHANTOM/WIP WOs that exist only to make a cut FG (parent_fg_wo == a cut WO) follow the cut.
        # A phantom is 1:1 PRIVATE to its parent FG, so its PLAN scales lockstep with the cut ratio.
        # Its FEASIBLE qty, though, is NOT a proportional guess: the re-solve already recomputed how
        # much the phantom makes at the smaller plan, and cutting the parent FREES whatever component
        # was binding the phantom, so a phantom that was short at full plan typically becomes 100% at
        # the cut plan.  Use the authoritative re-solve 'after' (captured in _wo_after from the same
        # wo_deltas the running total uses), capped at the new plan; fall back to ratio-scaling only
        # when the re-solve did not report this WO's delta.  (General: keyed on parent_fg_wo + the
        # re-solve result, never on any item name.)
        for n in G['nodes']:
            if n.get('type') != 'WIP_WO':
                continue
            _pfg = str(n.get('parent_fg_wo', '') or '').replace('.0', '').strip()
            if not _pfg or _pfg not in _whatif_overrides:
                continue
            _fgn = _wo2node.get(_pfg)
            _origp = float(_fgn.get('qty_planned', 0) or 0) if _fgn else 0.0
            _ratio = (float(_whatif_overrides[_pfg]) / _origp) if _origp > 0.5 else 0.0
            _w = dict(n)
            _new_plan = round(float(n.get('qty_planned', 0) or 0) * _ratio, 2)
            _w['qty_planned'] = _new_plan
            _wnum = str(n.get('wo_num', '')).replace('.0', '').strip()
            if _wnum in _wo_after:
                _af = max(0.0, float(_wo_after[_wnum]))
                _w['qty_feasible'] = round(min(_af, _new_plan) if _new_plan > 0 else _af, 2)
            else:
                _w['qty_feasible'] = round(float(n.get('qty_feasible', 0) or 0) * _ratio, 2)
            _wo_recolor(_w)
            _vals[n['id']] = {f: _w.get(f) for f in _WO_FLDS}
            _nw += 1
        for (_so, _fg), _df in _so_d.items():  # SO fill = baseline + summed delta (clamped 0..qty)
            n = ni.get(f"SO_{_so}_{_fg}")
            if n is None:
                continue
            _w = dict(n); _q = float(n.get('qty', 0) or 0)
            _w['filled_qty'] = round(max(0.0, min(_q, float(n.get('filled_qty', 0) or 0) + _df)), 2)
            _so_recolor(_w)
            _vals[n['id']] = {f: _w.get(f) for f in ('filled_qty', 'status', 'color', 'covered')}
            _ns += 1
        for _f, _ds in _stk_d.items():         # FG stock pool
            n = _fg2stock.get(_f)
            if n is not None:
                _vals[n['id']] = dict(_vals.get(n['id'], {}),
                                      total_pool=round(float(n.get('total_pool', 0) or 0) + _ds, 2))
                _nk += 1
        # COMPONENT ON-HAND: freed material RETURNS to stock, so the cut RAISES on-hand by the freed
        # amount (user 2026-07-31, same rule as the cascade table).  `_dc` is the Δ-USAGE (negative when
        # the cut consumes less), so on-hand rises by −_dc.  OLD code added `_dc` to a `remaining` field
        # that RAW nodes don't have (→ 0) so a freed comp baked to a NEGATIVE on-hand (CUTPKG → −600).
        for _c, _dc in _cmp_d.items():
            for n in _item2nodes.get(_c, []):
                _base_oh = float(n.get('oh', 0) or 0)
                _new_oh  = round(max(0.0, _base_oh - _dc), 2)   # −Δused: Δused<0 (freed) → on-hand goes UP
                _ov = dict(_vals.get(n['id'], {}), oh=_new_oh)
                _obp = n.get('_oh_by_plant')                     # keep the per-plant sum ("global OH") in step
                if isinstance(_obp, dict) and _obp:
                    _obp2 = dict(_obp); _pk = next(iter(_obp2))
                    _obp2[_pk] = round(max(0.0, float(_obp2.get(_pk, 0) or 0) + (_new_oh - _base_oh)), 2)
                    _ov['_oh_by_plant'] = _obp2
                _vals[n['id']] = _ov
                _nc += 1
        # EXPLICIT cut cascade to FG STOCK + SO fills (user 2026-06-25): the scenario delta can stop
        # at the FG WO, so for any FG whose WO was cut, recompute its stock pool and SO fills from the
        # BAKED production = OH + sum(this FG's WOs' baked feasible).  Cut-to-0 -> pool=OH, SOs fill
        # from OH only -> "0 goes to fill the store orders" reaches every readout.
        _cut_fgs = set()
        for _k in _whatif_overrides:
            _n0 = _wo2node.get(str(_k).replace('.0', '').strip())
            if _n0 is not None and _n0.get('type') == 'FG_WO' and str(_n0.get('fg', '') or '').strip():
                _cut_fgs.add(str(_n0.get('fg', '') or '').strip())
        # ALSO re-cascade any FG whose FG WO feasibility was baked WITHOUT a UORG override - e.g.
        # force-available raised the WO's feasible qty (user 2026-07-01: "force-available raises WO
        # feas but FG stock still says that WO received 0").  Its per-WO breakdown + SO fills must
        # refresh too, not only a cut FG's.
        for _n0 in G['nodes']:
            if (_n0.get('type') == 'FG_WO' and _n0.get('id') in _vals
                    and str(_n0.get('fg', '') or '').strip()):
                _cut_fgs.add(str(_n0.get('fg', '') or '').strip())
        if _cut_fgs:
            _fg_wonodes = {}
            for _n0 in G['nodes']:
                if _n0.get('type') == 'FG_WO':
                    _f0 = str(_n0.get('fg', '') or '').strip()
                    if _f0 in _cut_fgs:
                        _fg_wonodes.setdefault(_f0, []).append(_n0)
            for _f0 in _cut_fgs:
                # Baked per-WO production for this FG + the per-WO contribution list the FG_STOCK
                # panel renders (n.wo_contributions) - so a cut WO shows 0%/0 cs (not its old 100%)
                # and a force-available-boosted WO shows its NEW feasible qty.
                _prod = 0.0; _wo_contribs = []; _pool_src = []
                for _n0 in sorted(_fg_wonodes.get(_f0, []),
                                  key=lambda x: str(x.get('complete_dt',
                                                x.get('due_dt', x.get('completion_date', ''))) or '')):
                    _bv    = _vals.get(_n0['id']) or {}
                    _wfeas = float(_bv['qty_feasible']) if 'qty_feasible' in _bv else float(_n0.get('qty_feasible', 0) or 0)
                    _wplan = float(_bv.get('qty_planned', _n0.get('qty_planned', _n0.get('qty', 0)) or 0) or 0)
                    _wnum  = str(_n0.get('wo_num', '')).replace('.0', '').strip()
                    _prod += _wfeas
                    _wo_contribs.append({'wo_num': _wnum, 'feasible': round(_wfeas, 1),
                                         'planned': round(_wplan, 1),
                                         'feas_pct': round(100.0 * _wfeas / _wplan, 1) if _wplan > 0.5 else 0.0})
                    if _wfeas > 0.001:
                        _pool_src.append([_wnum, _wfeas])
                _stk = _fg2stock.get(_f0)
                _oh  = float(_stk.get('oh_initial', _stk.get('oh', 0)) or 0) if _stk is not None else 0.0
                # FIFO source pool: on-hand first (day 0), then each WO's BAKED production.  Drawing
                # this per SO gives the same total fill as OH+prod, but ATTRIBUTED by source - so the
                # SO panel's "Filled by OH / by WO yield" + packet list re-credit AWAY from a cut WO
                # (was still crediting the cut-to-0 WO).
                _pool_src = [['OH', _oh]] + _pool_src
                for _so in sorted([x for x in G['nodes'] if x.get('type') == 'SO'
                                   and str(x.get('fg', '') or '').strip() == _f0],
                                  key=lambda x: str(x.get('ship_dt', '') or '')):
                    _q = float(_so.get('qty', 0) or 0)
                    _need = _q; _from_oh = 0.0; _from_wo = 0.0; _pkts = []
                    for _ps in _pool_src:
                        if _need <= 0.001:
                            break
                        _take = min(_ps[1], _need)
                        if _take <= 0.001:
                            continue
                        _ps[1] -= _take; _need -= _take
                        if _ps[0] == 'OH':
                            _from_oh += _take
                        else:
                            _from_wo += _take
                        _pkts.append({'src': _ps[0], 'qty': round(_take, 1)})
                    _fil = round(_q - _need, 2)
                    _w = dict(_so); _w['filled_qty'] = _fil; _so_recolor(_w)
                    _vals[_so['id']] = dict({f: _w.get(f) for f in ('filled_qty', 'status', 'color', 'covered')},
                                            from_pqoh=round(_from_oh, 1), from_wo=round(_from_wo, 1),
                                            packet_sources=_pkts)
                    _ns += 1
                if _stk is not None:
                    _pool = round(_oh + _prod, 2)
                    _rem  = round(max(0.0, sum(_p[1] for _p in _pool_src)), 2)
                    _vals[_stk['id']] = dict(_vals.get(_stk['id'], {}), total_pool=_pool, remaining=_rem,
                                             wo_contributions=_wo_contribs,
                                             status=('GREEN' if _pool > 0.5 else 'RED'),
                                             color=('#27ae60' if _pool > 0.5 else '#e74c3c'))
                    _nk += 1
        # EDGE supply: each baked WO's incoming draws follow its baked state, so the edges match the
        # node (no green-node-on-0-edge).  TWO independent ratios, derived from each target WO's OWN
        # before/after - never from a scenario type or item name, so it is fully general:
        #   NEED  scales by the PLAN ratio  (new_plan / base_plan): the smaller plan needs proportionally
        #         less of every ingredient.
        #   GOT   scales by the FEASIBLE ratio - but HOW depends on whether the WO already produced:
        #     * produced in baseline -> scale each supplier's ACTUAL delivery (base got) by
        #       new_feas/base_feas.  A supplier that delivered 0 in the baseline (e.g. an on-hand pool
        #       fully consumed by its real consumer) stays 0 - it never becomes a phantom supplier of a
        #       cut FG (user 2026-10-10: on-hand dough, 100% used by its real WO, must NOT feed the FG).
        #     * made NOTHING in baseline (force-available / fire-ghost woke a 0% WO) -> there is no base
        #       delivery to scale, so fill each incoming edge to need x feasibility so the now-active
        #       draw appears on the edge (the original reason this block existed).
        _pr = {}; _gm = {}
        for _nid2, _fv in _vals.items():
            if 'qty_feasible' not in _fv:
                continue
            _qf_new = max(0.0, float(_fv.get('qty_feasible', 0) or 0))
            _qp_new = float(_fv.get('qty_planned', 0) or 0)
            _bn     = ni.get(_nid2) or {}
            _qf_bse = float(_bn.get('qty_feasible', 0) or 0)
            _qp_bse = float(_bn.get('qty_planned', 0) or 0)
            _pr[_nid2] = (_qp_new / _qp_bse) if _qp_bse > 0.001 else 1.0        # need scale (plan)
            if _qf_bse > 0.001:
                _gm[_nid2] = ('scale', _qf_new / _qf_bse)                       # scale real deliveries
            else:
                _gm[_nid2] = ('fill', (_qf_new / _qp_new) if _qp_new > 0 else 0.0)  # light up woken draws
        _evals = {}; _ne = 0
        if _gm:
            for e in G['edges']:
                _tg = e.get('target')
                if _tg not in _gm or e.get('type') in ('UORG_DEMAND', 'PO_TO_RAW'):
                    continue
                _mode, _mul = _gm[_tg]
                _base_need = float(e.get('need_lbs', 0) or 0)
                if _base_need <= 0:
                    continue
                if _mode == 'scale':
                    _base_got = float(e.get('nf_got_lbs', e.get('_got_lbs', 0) or 0) or 0)
                    _got = round(_base_got * _mul, 2)        # 0 stays 0 -> no phantom supplier
                else:
                    _got = round(_base_need * _pr[_tg] * _mul, 2)
                _new_need = round(_base_need * _pr[_tg], 2)   # plan-scaled need keeps the edge consistent
                _ev = {'nf_got_lbs': _got, '_got_lbs': _got,
                       'need_lbs': _new_need, '_need_qty': _new_need}
                # An edge that now MEETS its need is not competed/short - clear the stale base flags
                # (competed / RED status / lambda_allowed=0) so the viewer doesn't paint a satisfied
                # committed edge as "competing" (user 2026-10-10: GLAZE->STUFFED703 read competed/red at
                # got=100=need because the base state - WIP late, consumer at 0 - left those flags on).
                if _new_need <= 1e-9 or _got >= _new_need * 0.999:
                    _ev['competed'] = False
                    _ev['status'] = 'GREEN'
                    _ev['_competing_nodes'] = 0
                    _ev['lambda_allowed_lbs'] = max(float(e.get('lambda_allowed_lbs', 0) or 0), _new_need, _got)
                _evals[e['id']] = _ev
                _ne += 1
        # PO date/qty + TRANSFER display (user 2026-10-10): the re-solve used the changed PO dates/qtys
        # and moved plant stock, but those are INPUTS - the delta carries only feasibility, so the raw's
        # po_lines + per-plant OH would still SERVE the original values (panel + PO modal look stale).
        # Overlay the accepted PO changes + transfers onto each affected RAW node's display here so the
        # committed graph shows the CHANGED data, consistent with its re-solved feasibility.
        _po_disp = {}
        for _pc in (_whatif_po_changes or []):
            _k = str(_pc.get('po_number', '') or '').strip()
            if not _k:
                continue
            _e = _po_disp.setdefault(_k, {'date': None, 'items': {}})
            if _pc.get('new_date'):
                _e['date'] = str(_pc['new_date'])[:10]
            if _pc.get('new_qty') is not None and _pc.get('item'):
                _e['items'][str(_pc['item']).strip()] = float(_pc['new_qty'] or 0)
        _xf_disp = {}
        for _xf in (_whatif_transfers or []):
            _it = str(_xf.get('item', '') or '').strip()
            if _it:
                _xf_disp.setdefault(_it, []).append(_xf)
        if _po_disp or _xf_disp:
            for n in G['nodes']:
                if n.get('type') != 'RAW':
                    continue
                _it = str(n.get('item') or n.get('label') or '').replace('RAW_', '').strip()
                _chg = {}
                _pls = n.get('po_lines')
                if isinstance(_pls, list) and any(str(pl.get('po_num') or pl.get('po') or '').strip() in _po_disp
                                                  for pl in _pls):
                    _npl = []
                    for pl in _pls:
                        _p2 = dict(pl); _pk = str(pl.get('po_num') or pl.get('po') or '').strip()
                        if _pk in _po_disp:
                            if _po_disp[_pk]['date']:
                                _p2['arrive_dt'] = _po_disp[_pk]['date']
                                # recompute the timing flag off the NEW date vs this line's consuming-WO window
                                # so a PO moved to on-time stops showing TOO_LATE (user 2026-10-11: PO
                                # "reverted to late" after an on-time date change — the flag was stale).
                                _lw = str(_p2.get('latest_wo') or _p2.get('earliest_wo') or '')[:10]
                                _ad = str(_p2.get('arrive_dt') or '')[:10]
                                if _lw and _ad:
                                    _p2['timing'] = 'ON_TIME' if _ad <= _lw else 'TOO_LATE'
                            if _it in _po_disp[_pk]['items']:
                                _p2['qty_lbs'] = round(_po_disp[_pk]['items'][_it], 2)
                        _npl.append(_p2)
                    _chg['po_lines'] = _npl
                    _chg['po_qty'] = round(sum(float(x.get('qty_lbs', 0) or 0) for x in _npl), 2)
                if _it in _xf_disp:
                    _obp = dict(n.get('_oh_by_plant') or {})
                    _src = set(str(p) for p in (n.get('_oh_sourcing_plant') or []))
                    for _xf in _xf_disp[_it]:
                        _q = float(_xf.get('qty', 0) or 0)
                        _fp = str(_xf.get('from_plant', '') or '').strip()
                        _tp = str(_xf.get('to_plant', '') or '').strip()
                        if _fp:
                            _obp[_fp] = round(max(0.0, float(_obp.get(_fp, 0) or 0) - _q), 2)
                        if _tp:
                            _obp[_tp] = round(float(_obp.get(_tp, 0) or 0) + _q, 2)
                            _src.add(_tp)                    # transfer makes the dest plant usable
                    _chg['_oh_by_plant'] = _obp
                    # STRANDED = OH at plants this item still can't source from.  Post-transfer the dest is
                    # sourceable, so recompute the strand off the UPDATED per-plant OH + sourcing set - a
                    # committed transfer drops the strand the item panel AND the triage read (user 2026-11-23:
                    # "item says 0 stranded but triage still says stranded in the wrong plant").
                    _chg['_oh_stranded'] = round(sum(float(v or 0) for p, v in _obp.items()
                                                     if str(p) not in _src and float(v or 0) > 0), 2)
                    if _src:                                 # reachable OH = stock at sourcing plants
                        _chg['_oh_sourcing_plant'] = sorted(_src)
                        _chg['oh'] = round(sum(v for p, v in _obp.items() if str(p) in _src), 2)
                    else:
                        _chg['oh'] = round(sum(_obp.values()), 2)
                if _chg:
                    _vals[n['id']] = dict(_vals.get(n['id'], {}), **_chg)
        # TRIAGE MIRROR (user 2026-11-23): a committed transfer moved the stranded stock to a sourceable
        # plant, but each consuming WO's BAKED binding_sequence still carries the pre-transfer STRANDED
        # verdict - so the 2D root-cause triage kept reading "stranded at plant X" while the item panel
        # above already shows 0 stranded.  Strip the now-resolved STRANDED entry for every transferred
        # component (delivered to THIS WO's plant) from the WO's SERVED binding_sequence so the triage
        # MIRRORS the re-solved state.  Non-mutating: a fresh filtered list goes into the overlay only; the
        # edge-level clear above already drops the leaf when the transfer made the edge whole, and when the
        # WO is still short the triage re-derives the CURRENT cause from the updated comp_shortage / edges.
        if _xf_disp:
            _xf_to = {}                                      # item -> set of dest plants transfers delivered it to
            for _it2, _lst in _xf_disp.items():
                for _xf in _lst:
                    _tp = str(_xf.get('to_plant', '') or '').strip()
                    _xf_to.setdefault(_it2, set()).add(_tp)   # '' == "this plant" (dest unspecified)
            for n in G['nodes']:
                if n.get('type') not in ('FG_WO', 'WIP_WO'):
                    continue
                _bs = n.get('binding_sequence')
                if not isinstance(_bs, list) or not _bs:
                    continue
                _wp = str(n.get('plant', '') or '').strip()
                _nb = []; _dropped = False
                for s in _bs:
                    if isinstance(s, dict) and str(s.get('reason')) == 'STRANDED':
                        _c = str(s.get('comp') or '').strip()
                        _dests = _xf_to.get(_c)
                        if _dests and ('' in _dests or not _wp or _wp in _dests):
                            _dropped = True
                            continue                          # transfer delivered this comp to this WO's plant
                    _nb.append(s)
                if _dropped:
                    _vals[n['id']] = dict(_vals.get(n['id'], {}), binding_sequence=_nb)
        # WIP-WO date display (user 2026-10-11): the re-solve shifted the WIP's completion (its output ramp),
        # but the delta carries only feasibility, so the WIP WO node would still SERVE its original due/complete
        # date (graph + panel look stale - "it didn't change").  Overlay the accepted new date onto the WO node's
        # display, keeping the original for an explicit "was → now" in the panel.  Date-only; start_dt is pulled
        # back by OP only if it lands after the new completion (the engine does the same on the re-solve).
        _wd_disp = {}
        for _wd in (_whatif_wip_dates or []):
            _wn = str(_wd.get('wo_num', '') or '').replace('.0', '').strip()
            _nd = _wd.get('new_date')
            if _wn and _nd:
                _wd_disp[_wn] = str(_nd)[:10]
        if _wd_disp:
            for n in G['nodes']:
                if n.get('type') not in ('WIP_WO', 'FG_WO', 'GHOST_WIP'):
                    continue
                _wn2 = str(n.get('wo_num', '') or '').replace('.0', '').strip()
                if _wn2 and _wn2 in _wd_disp:
                    _newd = _wd_disp[_wn2]
                    _od = str(n.get('due_dt', '') or '')[:10]
                    _os = str(n.get('start_dt', '') or '')[:10]
                    _chg = {'due_dt': _newd, 'complete_dt': _newd,
                            '_date_changed': True, '_orig_due_dt': _od, '_orig_start_dt': _os}
                    # WINDOW-SHIFT display (user 2026-10-11): slide the start by the SAME delta as the
                    # completion so the panel shows the whole relocated window (matches the OP re-solve).
                    try:
                        import datetime as _dtm
                        _delta = _dtm.date.fromisoformat(_newd) - _dtm.date.fromisoformat(_od)
                        if _os:
                            _chg['start_dt'] = (_dtm.date.fromisoformat(_os) + _delta).isoformat()
                    except Exception:
                        pass
                    _vals[n['id']] = dict(_vals.get(n['id'], {}), **_chg)
        _committed_vals = _vals
        _committed_edge_vals = _evals
        _graph_committed = True
        _commit_version += 1   # refresh the 3D influence/flow caches so both graphs show the new cut state
        return jsonify({'ok': True, 'committed': len(_all),
                        'wo': _nw, 'so': _ns, 'stock': _nk, 'comp': _nc, 'edges': _ne})
    except Exception as _e:
        import traceback
        return jsonify({'error': f'bake failed: {_e}', 'trace': traceback.format_exc()[-600:]}), 500


# Shortage-reason taxonomy (ordered: addressable first, then unaddressable by why).
_RT_REASONS = [
    ('addressable',   'Addressable - lost to a higher-priority WO',              True),
    ('chain_blocked', "Unaddressable - a needed component's OWN WO can't run (chain)", False),
    ('timing',        'Unaddressable - supply arrives too late (timing)',        False),
    ('needs_po',      'Unaddressable - purchased component not on hand / no PO',  False),
    ('no_supply',     'Unaddressable - no WO or supply exists (true ghost)',      False),
    ('raw_short',     'Unaddressable - insufficient material',                    False),
    ('other',         'Unaddressable - other / unclassified',                     False),
]

def _classify_fg_short_reason(_fg_wos, _wip_items=frozenset(), _raw_items=frozenset()):
    """Why an FG is short, from its FG_WO reason fields.  A 'hopeless' component is split by
    what it IS: one that has its own producing WO = a CHAIN cascade (that WO can't run); a
    purchased raw = needs a PO; neither = a true ghost.  Precedence: chain/ghost/po (the binding
    component) > this FG's own timing gap > lost to a higher-priority WO (addressable) >
    insufficient material > unclassified."""
    _timing = _lambda = _supply = False
    _hc = ''
    for _w in _fg_wos:
        _h = str(_w.get('hopeless_comp') or '').strip()
        if _h and not _hc:
            _hc = _h
        if _w.get('timing_gap'):
            _timing = True
        _fr = str(_w.get('fill_reason') or '').upper()
        if _fr == 'LAMBDA_LIMITED':
            _lambda = True
        elif _fr == 'SUPPLY_BOUND':
            _supply = True
    if _hc:
        if _hc in _wip_items: return 'chain_blocked'   # has a WO, but that WO can't supply it
        if _hc in _raw_items: return 'needs_po'         # purchased, no on-hand / no PO
        return 'no_supply'                              # truly absent (real ghost)
    if _timing: return 'timing'
    if _lambda: return 'addressable'
    if _supply: return 'raw_short'
    return 'other'


def _shortage_by_reason():
    """Total SO shortage (qty + $) split into addressable vs unaddressable, by REASON.  Per-FG
    SO short (ordered - filled) classified from its FG_WO reason fields.  Baseline (the OP plan)."""
    econ = G.get('fg_econ') or {}
    _short = {}
    for _n in G['nodes']:
        if _n.get('type') == 'SO':
            _fg = str(_n.get('fg', '')).strip()
            _s = float(_n.get('qty', 0) or 0) - float(_n.get('filled_qty', 0) or 0)
            if _s > 0.5:
                _short[_fg] = _short.get(_fg, 0.0) + _s
    _fgwo = {}
    _wip_items = set(); _raw_items = set()
    for _n in G['nodes']:
        _t = _n.get('type')
        if _t == 'FG_WO':
            _fgwo.setdefault(str(_n.get('fg', '')).strip(), []).append(_n)
        elif _t == 'WIP_WO':
            _wip_items.add(str(_n.get('item', '')).strip())
        elif _t == 'RAW':
            _raw_items.add(str(_n.get('item', '')).strip())
    _agg = {}
    for _fg, _sq in _short.items():
        _r  = _classify_fg_short_reason(_fgwo.get(_fg, []), _wip_items, _raw_items)
        _pr = float((econ.get(_fg) or {}).get('price', 0.0))
        _a  = _agg.setdefault(_r, [0.0, 0.0, 0])
        _a[0] += _sq; _a[1] += _sq * _pr; _a[2] += 1
    out = []
    for _k, _lbl, _addr in _RT_REASONS:
        if _k in _agg:
            out.append({'reason': _k, 'label': _lbl, 'addressable': _addr,
                        'short_qty': round(_agg[_k][0], 1),
                        'short_value': round(_agg[_k][1], 2),
                        'fg_count': _agg[_k][2]})
    return out


def _running_total_data():
    """Sales-vs-short running total (qty + $), fill %, production cost, and profit margin -
    BEFORE (the OP plan) and AFTER manual adjustments (the active what-if cascade).  Margin =
    filled value - production cost; orphaned material drops out of BOTH sides (not produced,
    its demand unfilled), so the trade-off shows.  AFTER = baseline adjusted by the what-if
    delta (changed SO fills x FG price; changed production x FG cost).  Shared by the API +
    the Excel tab so both agree."""
    before = dict(G.get('running_total') or {})
    econ   = G.get('fg_econ') or {}
    _active = bool((_sim_overrides or _whatif_force_avail) and _whatif_delta)
    after  = dict(before)
    _wip_detail = list(G.get('wip_orphan_detail') or [])   # baseline unused WIP (may be added to below)
    # SUM every cut's ISOLATED delta so the running total stacks ALL cuts (cumulative), even though
    # the graph paints only the one you focused on (user 2026-06-23).  Fall back to the single
    # _whatif_delta when there are no per-cut deltas (e.g. a force-available-only what-if).
    if (_whatif_cut_deltas or _whatif_delta) and before:
        _active = True
        _all_deltas = list(_whatif_cut_deltas.values()) or [_whatif_delta or {}]
        _wo2fg = {str(n.get('wo_num', '')).replace('.0', '').strip(): str(n.get('fg', '')).strip()
                  for n in G['nodes'] if n.get('type') == 'FG_WO' and n.get('wo_num')}
        _dfq = _dfv = _dpc = 0.0
        for _wd in _all_deltas:
            _wd = _wd or {}
            for _sd in _wd.get('so_deltas', []):
                _pr = float((econ.get(str(_sd.get('fg', '')).strip()) or {}).get('price', 0.0))
                _d  = float(_sd.get('delta', float(_sd.get('after', 0) or 0) - float(_sd.get('before', 0) or 0)) or 0)
                _dfq += _d
                _dfv += _d * _pr
            for _wz in _wd.get('wo_deltas', []):
                _fg = _wo2fg.get(str(_wz.get('wo', '')).replace('.0', '').strip(), '')
                _ct = float((econ.get(_fg) or {}).get('cost', 0.0))
                _d  = float(_wz.get('delta', float(_wz.get('after', 0) or 0) - float(_wz.get('before', 0) or 0)) or 0)
                _dpc += _d * _ct
        # WIP ORPHANS (user 2026-07-10): "WIP produced to OH but not used is an orphan."  The engine
        # reports, per WIP item, D(produced) - D(consumed) - which catches BOTH a fire that
        # over-produces AND a cut that strands its supplier's output.  The CUMULATIVE delta is the
        # right source (it reflects every active override at once); the per-cut isolated deltas are
        # the fallback.  Shown as its own line, NOT folded into margin: the consumed WIP's material is
        # already inside the FG's fully-loaded cost, so subtracting it again would double-count.
        _wq = _wv = 0.0
        _wdet = []
        _wsrc = (_whatif_delta or {}).get('wip_orphans')
        if not _wsrc:
            _wsrc = [_w for _d in _all_deltas for _w in (_d or {}).get('wip_orphans', [])]
        for _w in (_wsrc or []):
            _wq += float(_w.get('orphan', 0) or 0)
            _wv += float(_w.get('orphan_value', 0) or 0)
            _wdet.append({'wo': '(what-if)', 'item': _w.get('item', ''), 'uom': '',
                          'produced': _w.get('produced', 0), 'consumed': _w.get('consumed', 0),
                          'orphan': _w.get('orphan', 0), 'value': _w.get('orphan_value', 0)})
        _wip_detail = _wip_detail + _wdet
        _wip_detail.sort(key=lambda d: -float(d.get('orphan', 0) or 0))

        _sq = float(before.get('sales_qty', 0) or 0);  _sv = float(before.get('sales_value', 0) or 0)
        _fq = float(before.get('filled_qty', 0) or 0) + _dfq
        _fv = float(before.get('filled_value', 0) or 0) + _dfv
        _pc = float(before.get('production_cost', 0) or 0) + _dpc
        after = {
            'sales_qty': _sq, 'sales_value': _sv,
            'filled_qty': round(_fq, 1), 'filled_value': round(_fv, 2),
            'short_qty': round(_sq - _fq, 1), 'short_value': round(_sv - _fv, 2),
            'fill_pct_qty': round(100.0 * _fq / _sq, 1) if _sq > 0 else 0.0,
            'fill_pct_value': round(100.0 * _fv / _sv, 1) if _sv > 0 else 0.0,
            'production_cost': round(_pc, 2),
            'margin': round(_fv - _pc, 2),
            'wip_orphan_qty':   round(float(before.get('wip_orphan_qty', 0) or 0) + _wq, 1),
            'wip_orphan_value': round(float(before.get('wip_orphan_value', 0) or 0) + _wv, 2),
        }
    return {'before': before, 'after': after, 'changed': _active,
            'reasons': _shortage_by_reason(),
            'wip_orphan_detail': _wip_detail[:15]}


@app.route('/api/running_total')
def running_total():
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    return jsonify(_running_total_data())


def _target_cut_plan(fg, verify_n=8, budget=150.0, max_rounds=3):
    """TARGET-DRIVEN CUTS (user 2026-07-13).

    "I have this specific FG that I want to give priority to.  I am willing to sacrifice other FG to
    increase this one.  If I select this one that is short, I want to know what I should CUT in order
    to redirect supply to it."

    This is NOT an optimization - the plan is ALREADY optimal for total SO fill, so by construction no
    cut can raise it; every cut here COSTS more than it returns.  That is the point: the planner is
    making a deliberate business trade (a strategic customer, a penalty clause), and what they need is
    the PRICE of that trade, not a "net gain".  So candidates are ranked by the CHEAPEST SACRIFICE per
    case delivered to the target - never by net $, which is always negative and would rank nothing.

    Every row is PROVEN by a real forward field_a re-solve (never the estimate, and never the old cut
    cascade, which credited a target with material that only arrives AFTER it is due - see
    op-honest-cuts-and-demand-priority).  A donor that merely 'shares the bottleneck' is worthless if
    it frees the material too late; only the re-solve knows.
    """
    import time as _tm          # NOT _t - that name is reused for node dicts below
    ni   = G['_node_index']
    econ = G.get('fg_econ') or {}
    fg   = str(fg).strip()

    def _price(_f):
        return float((econ.get(str(_f).strip()) or {}).get('price', 0.0) or 0.0)

    # -- the target: how short is its FEASIBLE production, and which WOs are starved? -------------
    # Judge a cut on whether it raises FEASIBLE production (planned - feasible), not only SO fill -
    # a cut that lifts a WO's feasible % counts even if its SO is already filled (user 2026-07-20).
    _tgt_wos = [_n for _n in G['nodes']
                if _n.get('type') == 'FG_WO' and str(_n.get('fg', '')).strip() == fg]
    _short = sum(max(0.0, float(_n.get('qty_planned', 0) or 0) - float(_n.get('qty_feasible', 0) or 0))
                 for _n in _tgt_wos)
    if _short <= 0.5:
        return {'fg': fg, 'short': 0, 'binding': [], 'cuts': [], 'plan': [],
                'note': f'{fg} WOs are already 100% feasible - nothing to redirect supply to.'}
    if not _tgt_wos:
        return {'fg': fg, 'short': round(_short, 1), 'binding': [], 'cuts': [], 'plan': [],
                'note': f'{fg} is short {_short:,.0f} cs but has NO work order - a cut cannot help; '
                        f'it needs a WO first.'}

    # -- what is CAPPING the target: its under-supplied input edges (Liebig) ---------------------
    # need vs actually-delivered on every edge INTO the target's WOs.  ALL components below 100% cap
    # it - freeing only one of them buys nothing, so they are all reported.
    _bind = {}                       # comp item -> {'need','got','src','qpu'}
    _tgt_ids = {_n['id'] for _n in _tgt_wos}
    for _e in G['edges']:
        if _e.get('target') not in _tgt_ids:
            continue
        _src = ni.get(_e.get('source'), {})
        _ci  = str(_src.get('item') or _src.get('label') or '').strip()
        if not _ci:
            continue
        _need = float(_e.get('need_lbs') or 0)
        _got  = float(_e.get('nf_got_lbs') or 0)
        if _need <= 1e-9 or _got >= _need - 1e-6:
            continue                                    # fully supplied -> not a cap
        _tw   = ni.get(_e.get('target'), {})
        _plan = float(_tw.get('qty_planned', 0) or 0)
        _d = _bind.setdefault(_ci, {'need': 0.0, 'got': 0.0, 'src': _e.get('source'), 'qpu': 0.0})
        _d['need'] += _need; _d['got'] += _got
        if _plan > 0.5:
            _d['qpu'] = max(_d['qpu'], _need / _plan)   # target's usage per case
    if not _bind:
        return {'fg': fg, 'short': round(_short, 1), 'binding': [], 'cuts': [], 'plan': [],
                'note': f'{fg} is short {_short:,.0f} cs but every component its WO asked for was '
                        f'fully delivered - it is not blocked by material, so no cut can help. '
                        f'(Its WO qty is probably below the order, or it is capped by timing.)'}

    # -- candidate donors: other FG WOs actually HOLDING one of those components -----------------
    _cand = {}
    for _ci, _bd in _bind.items():
        for _e in G['edges']:
            if _e.get('source') != _bd['src'] or _e.get('target') in _tgt_ids:
                continue
            _t = ni.get(_e.get('target'), {})
            if _t.get('type') != 'FG_WO':
                continue
            _got = float(_e.get('nf_got_lbs') or 0)
            _fe  = float(_t.get('qty_feasible', 0) or 0)
            if _got <= 0.5 or _fe <= 0.5:
                continue                                # holds none of it, or produces nothing
            _wo = str(_t.get('wo_num', '')).replace('.0', '')
            _pl = float(_t.get('qty_planned', 0) or 0)
            _c  = _cand.setdefault(_wo, {
                'wo': _wo, 'fg': str(_t.get('fg') or _t.get('item') or ''),
                'desc': (_t.get('desc') or '')[:30], 'feas': _fe, 'planned': _pl,
                'batch': float(_t.get('batch_multiple', 0) or 0), 'holds': {}})
            _c['holds'][_ci] = _got

    def _bind_rows():
        return [{'comp': k, 'need': round(v['need'], 1), 'got': round(v['got'], 1),
                 'cov_pct': round(100.0 * v['got'] / v['need'], 1) if v['need'] > 0 else 100.0}
                for k, v in sorted(_bind.items(),
                                   key=lambda x: x[1]['got'] / max(x[1]['need'], 1e-9))]

    if not _cand:
        return {'fg': fg, 'short': round(_short, 1), 'price': round(_price(fg), 2),
                'binding': _bind_rows(), 'cuts': [], 'target_gain': 0.0, 'target_pct': 0.0,
                'target_value': 0.0, 'sacrifice_cs': 0.0, 'sacrifice_value': 0.0,
                'stranded_value': 0.0, 'paid_by': [], 'seconds': 0.0,
                'diagnosis': f'{fg} is capped by {", ".join(sorted(_bind))}, but NO other FG WO is '
                             f'holding any of it - there is nothing to take it from.  CUTTING CANNOT '
                             f'HELP: this is a purchasing / timing problem.  See the bottleneck '
                             f'report for what to buy.',
                'note': ''}

    # -- size each cut: free enough of the binding comp to close the target's short --------------
    for _c in _cand.values():
        _need_cs = 0.0
        for _ci, _held in _c['holds'].items():
            _qpu_t = float(_bind[_ci]['qpu'] or 0)
            _gap_c = max(0.0, _short * _qpu_t)                  # comp the target still needs
            _qpu_d = (_held / _c['feas']) if _c['feas'] > 0.5 else 0.0   # donor's usage per case
            if _qpu_d > 1e-9 and _gap_c > 0:
                _need_cs = max(_need_cs, min(_c['feas'], _gap_c / _qpu_d))
        _cut = min(_c['feas'], _need_cs) if _need_cs > 0 else _c['feas']
        _new = max(0.0, _c['feas'] - _cut)
        if _c['batch'] > 0:                                      # whole batches only
            _new = float(int(_new / _c['batch'])) * _c['batch']
        _c['new_uorg'] = _new
        _c['cut_cs']   = max(0.0, _c['feas'] - _new)
    _cands = [c for c in _cand.values() if c['cut_cs'] > 0.5]
    _cands.sort(key=lambda c: -sum(c['holds'].values()))          # biggest holder first
    _cands = _cands[:max(1, int(verify_n))]

    # -- PROVE each one: forward re-solve, read what the TARGET actually gains and who pays ------
    def _price_delta(_dl):
        """-> (target FEASIBLE cases gained, sacrificed cases, sacrificed $, who paid, stranded $)"""
        _sac_cs = _sac_v = 0.0
        _paid = {}
        for _sd in (_dl.get('so_deltas') or []):
            _f  = str(_sd.get('fg', '')).strip()
            _dv = float(_sd.get('delta', 0) or 0)
            if _dv < -0.5:                     # donors' lost sales = the cost
                _sac_cs += -_dv
                _sac_v  += -_dv * _price(_f)
                _paid[_f] = _paid.get(_f, 0.0) + -_dv
        # target GAIN = its FEASIBLE production increase (wo_deltas), NOT SO fill (user 2026-07-20)
        _tg = 0.0
        for _wd in (_dl.get('wo_deltas') or []):
            if str(_wd.get('item', '') or '').strip() == fg:
                _tg += float(_wd.get('after', 0) or 0) - float(_wd.get('before', 0) or 0)
        _str = sum(float(w.get('orphan_value', 0) or 0) for w in (_dl.get('wip_orphans') or []))
        return _tg, _sac_cs, _sac_v, _paid, _str

    _t0 = _tm.time()

    # -- PIN THE TARGET and let the OP re-solve: THAT is what redirects supply --------------------
    # Cutting a rival on its own does NOT steer material to the target - the freed component just
    # returns to the pool and the same lambda ranking that starved the target takes it again (offline,
    # cutting EVERY rival holding FG013's PKG01 gave FG013 exactly ZERO extra cases).  So we ask the
    # OP the question the planner is actually asking: "serve THIS FG first - now what happens?"  The
    # WOs that LOSE production in that re-solve are precisely the cuts to make in JDE.
    _pin = _scenario_delta(priority_fg=[fg])
    if not _pin:
        return {'fg': fg, 'short': round(_short, 1), 'binding': [], 'cuts': [], 'plan': [],
                'note': 'could not re-solve the plan (is optimizer_state.pkl present?)'}
    _tg, _sac_cs, _sac_v, _paid, _str = _price_delta(_pin)

    # The cuts = every WO whose production DROPS when the target is served first.
    _cuts = []
    for _wd in (_pin.get('wo_deltas') or []):
        _b = float(_wd.get('before', 0) or 0)
        _a = float(_wd.get('after', 0) or 0)
        if _a >= _b - 0.5:
            continue                                   # unchanged or grew - not a cut
        _wo   = str(_wd.get('wo', '')).replace('.0', '')
        _item = str(_wd.get('item', '') or '')
        _wn   = ni.get(f'FGWO_{_item}_{_wo}', {})
        _bm   = float(_wn.get('batch_multiple', 0) or 0)
        _to   = _a
        if _bm > 0:                                    # a WO can only be cut to a whole batch
            _to = float(int(_a / _bm)) * _bm
        _cuts.append({
            'wo': _wo, 'item': _item,
            'desc': (_wn.get('desc') or '')[:30],
            'was': round(_b, 1), 'cut_to': round(_to, 1), 'cut_cs': round(_b - _to, 1),
            'is_fg': bool(_wn) or _item in econ,
            'lost_sales': round(float(_paid.get(_item, 0.0)) * _price(_item), 2),
            'lost_cs': round(float(_paid.get(_item, 0.0)), 1),
        })
    _cuts.sort(key=lambda c: -c['cut_cs'])

    # WHY did pinning gain nothing?  Almost always Liebig: the target wins the contested component it
    # was "short" of, and is then capped by a DIFFERENT input it cannot get at any price - typically a
    # WIP whose WO does not COMPLETE until after the target is due.  Offline, FG013 pinned wins all
    # 2,400 of its PKG01 at rank 0 and still makes nothing, because WIP41's day-pool is ZERO.  Cutting
    # rivals cannot fix that; only re-timing (or firing) the supplying WO can.  Say so plainly instead
    # of shrugging - "no cut helps" without a reason is useless to a planner.
    # The engine reports what the pinned FG's WOs look like AFTER being served first: what they now
    # make, and what STILL caps them.  That is the real answer when pinning gains nothing.
    _pres = _pin.get('priority_result') or []
    _still = sorted({str(p.get('binding')) for p in _pres if p.get('binding')})
    _diag = ''
    if _tg <= 0.5:
        if _still:
            _diag = (f"Pinning {fg} gains nothing, and CUTTING A RIVAL WILL NOT HELP EITHER.  Served "
                     f"FIRST, it already wins every contested component it can use - and is STILL "
                     f"capped by {', '.join(_still)}.  That is not a competition it can win: the "
                     f"supply does not exist when {fg} needs it.  Fix THAT instead - buy it, re-time "
                     f"the WO that makes it, or fire its ghost.  (A cut only returns material to the "
                     f"pool; it cannot create the component that is actually blocking you.)")
        else:
            _diag = (f"Pinning {fg} gains nothing: it is not losing a competition, so no cut can "
                     f"help.  It is capped by timing, batch size, or plant sourcing.")
    elif not _cuts:
        # It gains, and NOTHING lost production: it is drawing idle supply nobody else could use.
        # Free fill - no trade to make.  (Usually small: a batch remainder the ranking had parked.)
        _diag = (f"Prioritizing {fg} gains {_tg:,.0f} cs and NOTHING has to be cut - it draws idle "
                 f"supply no other WO could use.  Free fill."
                 + (f"  It is then capped by {', '.join(_still)}." if _still else ""))
    elif _still:
        _diag = (f"After the cuts below, {fg} is still capped by {', '.join(_still)} - that is where "
                 f"the NEXT case has to come from.")

    _gain_v = _tg * _price(fg)
    return {
        'diagnosis': _diag,
        'still_capped_by': _still,
        'priority_result': _pres,
        'fg': fg, 'short': round(_short, 1), 'price': round(_price(fg), 2),
        'binding': _bind_rows(),
        'target_gain':  round(_tg, 1),
        'target_pct':   round(100.0 * _tg / _short, 1) if _short > 0 else 0.0,
        'target_value': round(_gain_v, 2),
        'sacrifice_cs':    round(_sac_cs, 1),
        'sacrifice_value': round(_sac_v, 2),
        'stranded_value':  round(_str, 2),   # freed material now excess OH = value RECOVERED (a gain), not a loss
        'net_value':       round(_gain_v - _sac_v + _str, 2),   # stranded material is KEPT (recovered), not a loss
        'cost_per_case':   round((_sac_v - _str) / _tg, 2) if _tg > 0.5 else None,   # NET sacrifice per case (kept material offsets it)
        'paid_by': [{'fg': k, 'cases': round(v, 1), 'value': round(v * _price(k), 2)}
                    for k, v in sorted(_paid.items(), key=lambda x: -x[1])],
        'cuts': _cuts,
        'seconds': round(_tm.time() - _t0, 1),
        'note': (f'The plan is ALREADY optimal for TOTAL SO fill, so favouring {fg} must cost more '
                 f'than it returns - a negative net is EXPECTED and is not an error.  You are buying '
                 f'fill on {fg} with fill somewhere else, and this is the price.  Proven by a forward '
                 f're-solve: {fg} (and its WIP chain) pinned to the top of every contested split.'),
    }


@app.route('/api/target_cuts')
def target_cuts():
    """What should I CUT to redirect supply to THIS shorted FG?  (?fg=FG013)"""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    _fg = str(request.args.get('fg', '') or '').strip()
    if not _fg:
        return jsonify({'error': 'pass ?fg=<FG item>'}), 400
    try:
        _vn = max(1, min(int(request.args.get('verify', 8) or 8), 14))
    except (TypeError, ValueError):
        _vn = 8
    try:
        _bd = max(20.0, float(request.args.get('budget', 150) or 150))
    except (TypeError, ValueError):
        _bd = 150.0
    return jsonify(_target_cut_plan(_fg, verify_n=_vn, budget=_bd))


@app.route('/api/cut_cascade')
def cut_cascade():
    """ON-SCREEN REPORT 1 (user 2026-07-14): "for the selected FG WO, IF I CUT IT, what will its
    cascade show - the delta of every component and every other FG that will be affected."

    ?wo=600001&qty=800   (qty = the NEW UORG; omit to cut it to zero)

    One real forward re-solve, then everything it moved, in two tables:
      components : every RAW/WIP whose consumption or on-hand changes - D used, D on hand, and how
                   much of it is ORPHANED (freed and no other WO can absorb it = dead stock).
      fgs        : every FG whose PRODUCTION or SO FILL moves - not just the one you cut.
    Plus the money: sales lost, raw orphaned, WIP orphaned.
    """
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    ni = G['_node_index']
    econ = G.get('fg_econ') or {}
    _ccost = G.get('comp_cost') or {}

    def _price(_f):
        return float((econ.get(str(_f).strip()) or {}).get('price', 0.0) or 0.0)

    def _cc(_i):
        return float(_ccost.get(str(_i).strip(), 0) or 0)

    _wo = str(request.args.get('wo', '') or '').replace('.0', '').strip()
    if not _wo:
        return jsonify({'error': 'pass ?wo=<work order>'}), 400
    _n = next((n for n in G['nodes']
               if n.get('type') in ('FG_WO', 'WIP_WO')
               and str(n.get('wo_num', '')).replace('.0', '').strip() == _wo), None)
    if not _n:
        return jsonify({'error': f'work order {_wo} is not on the graph'}), 404
    _feas = float(_n.get('qty_feasible', 0) or 0)
    _plan = float(_n.get('qty_planned', 0) or 0)
    try:
        _newq = float(request.args.get('qty', 0) or 0)
    except (TypeError, ValueError):
        _newq = 0.0
    _newq = max(0.0, min(_newq, _plan))

    # Re-solve the cut from the COMMITTED world (user 2026-09-16): force-available goes to the scenario
    # too (`_scenario_delta` auto-applies it as the BEFORE-run baseline), and the committed FIRES are the
    # standing world - `_scenario_delta` puts them in the BASELINE of BOTH runs by default
    # (baseline_create_wo).  So a cut of an FG that is green only via a forced/fired input re-solves from
    # that green baseline and shows the CUT's effect (400->200, inputs freed), not the fire's +production
    # or a fall-back to 0%.
    _cc_force = sorted(_whatif_force_avail)
    _dl = _scenario_delta(wo_uorg={_wo: _newq}, force_available=_cc_force)
    if not _dl:
        return jsonify({'error': 'could not re-solve the plan (is optimizer_state.pkl present?)'}), 500

    # makes_now = the committed baseline production (what the graph shows), so the header reads
    # "makes 400 -> cut to 200", not "makes 0" (the OP already returns the forced-baseline before).
    if _graph_committed and _committed_vals:
        _cvw = _committed_vals.get(_n['id'])
        if _cvw is not None and _cvw.get('qty_feasible') is not None:
            _feas = float(_cvw.get('qty_feasible') or 0)

    # Δ produced per item across the whole re-solve (FG and WIP).  Used to settle on-hand honestly:
    # a WIP consumed MORE but also PRODUCED more must not show a false negative on-hand.
    _prod_by_item = {}
    for _wd in (_dl.get('wo_deltas') or []):
        _pi = str(_wd.get('item', '') or '').strip()
        if _pi:
            _prod_by_item[_pi] = _prod_by_item.get(_pi, 0.0) + (
                float(_wd.get('after', 0) or 0) - float(_wd.get('before', 0) or 0))

    # ---- every FG that moves (production AND sales fill) - not just the one you cut ----
    _fg_rows = {}
    for _wd in (_dl.get('wo_deltas') or []):
        _it = str(_wd.get('item', '') or '').strip()
        if not _it:
            continue
        _r = _fg_rows.setdefault(_it, {'item': _it, 'prod_before': 0.0, 'prod_after': 0.0,
                                       'fill_before': None, 'fill_after': None,
                                       'fill_cs': 0.0, 'fill_value': 0.0, 'wos': []})
        _r['prod_before'] += float(_wd.get('before', 0) or 0)
        _r['prod_after'] += float(_wd.get('after', 0) or 0)
        _r['wos'].append(str(_wd.get('wo', '')).replace('.0', ''))
    _so_ord, _so_fil = {}, {}
    for _sn in G['nodes']:
        if _sn.get('type') != 'SO':
            continue
        _f = str(_sn.get('fg', '')).strip()
        _so_ord[_f] = _so_ord.get(_f, 0.0) + float(_sn.get('qty', 0) or 0)
        _so_fil[_f] = _so_fil.get(_f, 0.0) + float(_sn.get('filled_qty', 0) or 0)
    _sales_lost = _sales_gain = 0.0
    for _sd in (_dl.get('so_deltas') or []):
        _f = str(_sd.get('fg', '')).strip()
        _dv = float(_sd.get('delta', 0) or 0)
        if abs(_dv) < 0.5:
            continue
        _r = _fg_rows.setdefault(_f, {'item': _f, 'prod_before': 0.0, 'prod_after': 0.0,
                                      'fill_before': None, 'fill_after': None,
                                      'fill_cs': 0.0, 'fill_value': 0.0, 'wos': []})
        _r['fill_cs'] += _dv
        _r['fill_value'] += _dv * _price(_f)
        if _dv < 0:
            _sales_lost += -_dv * _price(_f)
        else:
            _sales_gain += _dv * _price(_f)
    for _f, _r in _fg_rows.items():
        _o = _so_ord.get(_f, 0.0)
        if _o > 0.5:
            _b = _so_fil.get(_f, 0.0)
            _r['fill_before'] = round(100.0 * _b / _o, 1)
            _r['fill_after'] = round(100.0 * max(0.0, min(_o, _b + _r['fill_cs'])) / _o, 1)
        _r['prod_delta'] = round(_r['prod_after'] - _r['prod_before'], 1)
        _r['prod_before'] = round(_r['prod_before'], 1)
        _r['prod_after'] = round(_r['prod_after'], 1)
        _r['fill_cs'] = round(_r['fill_cs'], 1)
        _r['fill_value'] = round(_r['fill_value'], 2)
        _r['is_cut'] = (str(_n.get('fg') or _n.get('item') or '').strip() == _f)
        # OVERPRODUCTION (user 2026-07-14): freeing material can let a WO with NO orders top itself off
        # toward its UORG - producing more of something nobody bought.  That is NOT a fill benefit; it
        # is UNUSED WIP (waste).  Flag it so the report never reads as "cutting this fills N cases" when
        # those cases have no home.
        _r['orders'] = round(_o, 1)
        _r['overproduction'] = (_r['prod_delta'] > 0.5 and _o <= 0.5)
    _fgs = sorted(_fg_rows.values(),
                  key=lambda r: (not r['is_cut'], -abs(r['fill_cs']), -abs(r['prod_delta'])))

    # ---- every component that moves, and what is ORPHANED by the cut ----
    _wip_orph = {str(w.get('item', '')).strip(): w for w in (_dl.get('wip_orphans') or [])}
    _comps, _raw_orph_v, _wip_orph_v = [], 0.0, 0.0
    for _cd in (_dl.get('comp_deltas') or []):
        _it = str(_cd.get('comp', '') or '').strip()
        if not _it:
            continue
        _nd = ni.get(f'RAW_{_it}') or {}
        _kind = 'RAW' if _nd.get('type') == 'RAW' else ('WIP' if _it in _wip_orph else '?')
        if _kind == '?':
            _nd2 = next((x for x in G['nodes']
                         if x.get('type') in ('RAW', 'WIP_WO')
                         and str(x.get('item') or x.get('label') or '').strip() == _it), {})
            _kind = 'RAW' if _nd2.get('type') == 'RAW' else 'WIP'
            _nd = _nd2 or _nd
        _dused = float(_cd.get('delta', 0) or 0)
        _orph = float(_cd.get('orphan', 0) or 0)
        _wo_o = _wip_orph.get(_it) or {}
        if _kind == 'WIP' and float(_wo_o.get('orphan', 0) or 0) > _orph:
            _orph = float(_wo_o.get('orphan', 0) or 0)
        _ov = _orph * _cc(_it)
        if _orph > 0.5:
            if _kind == 'RAW':
                _raw_orph_v += _ov
            else:
                _wip_orph_v += _ov
        _ohb = (float(_nd.get('oh', 0) or 0) if _kind == 'RAW'
                else float(_nd.get('wip_oh', 0) or 0))
        # SETTLED on-hand = before + Δproduced − Δconsumed, and it can NEVER go below 0 (user
        # 2026-07-14: a raw showed "0 → −111", which is physically impossible).  Two prior errors:
        # (1) a WIP consumed more was also PRODUCED more - ignoring production forced a false
        # negative; (2) a raw drawn beyond its on-hand must be coming from an incoming PO or is a
        # genuine over-pull - either way it is not stock going negative.  Add production, clamp at 0,
        # and FLAG when the arithmetic would have gone negative so the report is honest, not impossible.
        _dprod = float(_prod_by_item.get(_it, 0.0))
        _oh_raw = _ohb + _dprod - _dused
        _over_drawn = _oh_raw < -0.5
        # FREED MATERIAL RETURNS TO STOCK (user 2026-07-31: "orphans means RETURNED TO STOCK - it's
        # orphaned only in the sense no existing FG can use it").  Not consuming a component RAISES its
        # on-hand by the freed amount: on_hand_after = on_hand_before + freed  (= before − Δused, Δused<0).
        # SUPERSEDES the 2026-07-16 pool-cap that clamped on-hand at the starting pool and HID this rise.
        # Only the floor stays (a real over-pull can't drive stock negative - it's from a PO / over-draw).
        _oh_after = max(0.0, _oh_raw)
        # WHY can nobody use the freed material?  Name the component that ACTUALLY caps each WO that
        # consumes this item - otherwise "-> nobody" reads as a bug ("FG013 needs boxes, why not take
        # them?") when the real answer is "FG013 is starved of WIP41, not boxes" (user 2026-07-16).
        _blockers = []
        if _orph > 0.5 and not (_cd.get('to_fgs') or []):
            _seen_b = set()
            for _e_b in (G.get('edges') or []):
                _sn_b = ni.get(_e_b.get('source')) or {}
                if str(_sn_b.get('item', '')).strip() != _it:
                    continue
                _tn_b = ni.get(_e_b.get('target')) or {}
                if _tn_b.get('type') not in ('FG_WO', 'WIP_WO'):
                    continue
                _bind_b = (_tn_b.get('limiting_comp') or _tn_b.get('binding_comp')
                           or _tn_b.get('hopeless_comp') or '')
                _who_b = str(_tn_b.get('fg') or _tn_b.get('item') or '')
                _bind_b = str(_bind_b).strip()
                # only interesting when something ELSE caps it (so this item can't help it)
                if _bind_b and _bind_b != _it and _who_b and _who_b not in _seen_b:
                    _seen_b.add(_who_b)
                    _blockers.append({'fg': _who_b, 'capped_by': _bind_b})
            _blockers = _blockers[:6]
        _comps.append({
            'item': _it, 'kind': _kind,
            'desc': (_nd.get('desc') or _nd.get('label') or '')[:28],
            'uom': str(_nd.get('uom', '') or ''),
            'used_delta': round(_dused, 1),          # negative = the cut consumes LESS of it
            'oh_before': round(_ohb, 1),
            'oh_after': round(_oh_after, 1),         # rises by the freed material (returned to stock)
            'over_drawn': _over_drawn,               # consumed beyond on-hand+production (PO / over-pull)
            'oh_delta': round(_oh_raw - _ohb, 1),
            'freed': round(float(_cd.get('freed', 0) or 0), 1),
            'reabsorbed': round(float(_cd.get('reconsumed', 0) or 0), 1),
            'orphan': round(_orph, 1),
            'orphan_value': round(_ov, 2),
            'released_by': (_cd.get('from_fgs') or [])[:6],   # which FGs let it go
            'taken_by': (_cd.get('to_fgs') or [])[:6],        # which FGs grabbed it
            'blockers': _blockers,                   # why nobody could take it
        })
    _comps.sort(key=lambda c: (-c['orphan_value'], -abs(c['oh_delta'])))

    return jsonify({
        'wo': _wo, 'item': str(_n.get('fg') or _n.get('item') or ''),
        'desc': (_n.get('desc') or '')[:40],
        'planned': round(_plan, 1), 'makes_now': round(_feas, 1), 'cut_to': round(_newq, 1),
        'cases_not_made': round(max(0.0, _feas - _newq), 1),
        'fgs': _fgs, 'components': _comps,
        'sales_lost_value': round(_sales_lost, 2),
        'sales_gain_value': round(_sales_gain, 2),
        'raw_orphan_value': round(_raw_orph_v, 2),
        'wip_orphan_value': round(_wip_orph_v, 2),
        'recovered_value':  round(_raw_orph_v + _wip_orph_v, 2),   # freed material KEPT in stock = recovered
        # NET cost = sales lost − sales gained elsewhere − material kept in stock (user 2026-07-31: the
        # orphaned parts are RECOVERED value, they REDUCE the loss, not add to it).  e.g. lose $4,000, gain
        # $1,000, keep $90 of parts -> $2,910, not $3,090.
        'total_cost': round(_sales_lost - _sales_gain - _raw_orph_v - _wip_orph_v, 2),
        'note': ('PROVEN by a real forward re-solve.  Freed material NO other WO can absorb is KEPT as '
                 'on-hand inventory (recovered value) - it OFFSETS the lost sales, it is not an extra cost.'),
    })


@app.route('/api/steal_for')
def steal_for():
    """CLICK A SHORT FG WO -> WHO CAN I STEAL FROM? (user 2026-07-13)

    "A list of FG WOs I can steal from - if I cut them, the short can be covered - a list of the excess
    parts this creates, and how much the total loss vs gain would be in qty and dollars."

    For the clicked short WO: every OTHER FG WO holding a component it is starved of.  Each candidate is
    PROVEN by a real forward re-solve of [cut that donor] ALONE — UNPINNED (user 2026-09-28).  We do NOT
    prioritize this FG in the re-solve: the material the cut frees must flow to every consumer by LAMBDA
    weight (this FG's direct edge + its PREMIX phantom + rival WOs), exactly as applying the cut will.  If
    lambda does not route the freed supply to this FG, the cut is NOT useful to it and is dropped; if no
    cut is useful, the panel simply says so.  (Pinning the target produced a false "50%→100%" that did
    nothing on apply — the freed pepper went where lambda sent it, not to the pinned WO.)

    Returns per donor: how much of OUR short it covers (cs + $), what THEY give up (cs + $), the excess
    RAW and already-made WIP the cut STRANDS (item, qty, $), and the NET.
    """
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    import time as _tm4
    ni   = G['_node_index']
    econ = G.get('fg_econ') or {}
    _comp_cost = G.get('comp_cost') or {}

    def _price(_f):
        return float((econ.get(str(_f).strip()) or {}).get('price', 0.0) or 0.0)

    def _cc(_i):
        return float(_comp_cost.get(str(_i).strip(), 0) or 0)

    _wo_q = str(request.args.get('wo', '') or '').replace('.0', '').strip()
    _fg_q = str(request.args.get('fg', '') or '').strip()
    _tn = None
    for _n in G['nodes']:
        if _n.get('type') != 'FG_WO':
            continue
        if (_wo_q and str(_n.get('wo_num', '')).replace('.0', '').strip() == _wo_q) or \
           (not _wo_q and _fg_q and str(_n.get('fg', '')).strip() == _fg_q):
            _tn = _n
            break
    if not _tn:
        return jsonify({'error': f'FG work order not found (wo={_wo_q or "-"} fg={_fg_q or "-"})'}), 404

    _fg   = str(_tn.get('fg') or _tn.get('item') or '').strip()
    _twoq = str(_tn.get('wo_num', '')).replace('.0', '').strip()

    # A steal is judged by whether it raises THIS FG's FEASIBLE production - not only its SO fill (user
    # 2026-07-20: "steal parts to improve feasibility, not specifically or only to fill shorted SO").
    # So gain = the FG's production increase across the re-solve (wo_deltas), NOT the SO-fill delta.
    def _fg_prod_gain(_dl):
        _g = 0.0
        for _wd in (_dl.get('wo_deltas') or []):
            if str(_wd.get('item', '') or '').strip() == _fg:
                _g += float(_wd.get('after', 0) or 0) - float(_wd.get('before', 0) or 0)
        return _g
    # THIS FG's order book, and the PLAN's - so every row can be quoted as a FILL-RATE move, which is
    # what the planner is actually judged on (user 2026-07-14), not just a case count.
    _ord = _fil = 0.0
    _plan_ord = _plan_fil = 0.0
    for _n in G['nodes']:
        if _n.get('type') != 'SO':
            continue
        _q = float(_n.get('qty', 0) or 0)
        _f = float(_n.get('filled_qty', 0) or 0)
        _plan_ord += _q; _plan_fil += _f
        if str(_n.get('fg', '')).strip() == _fg:
            _ord += _q; _fil += _f
    _short = max(0.0, _ord - _fil)              # SO shortfall (kept for the $ / fill-rate framing)
    _tplan = float(_tn.get('qty_planned', 0) or 0)
    _tfeas = float(_tn.get('qty_feasible', 0) or 0)
    _prod_short = max(0.0, _tplan - _tfeas)     # FEASIBILITY shortfall - the REAL target of a steal
    # Gate on FEASIBILITY, not SO fill: a steal is worth showing if it can raise this WO's feasible %
    # even when its SO is already 100% filled (or it has no SO at all). Nothing to improve only when
    # the WO is already fully feasible (user 2026-07-20).
    if _prod_short <= 0.5:
        return jsonify({'wo': _twoq, 'fg': _fg, 'short': round(_short, 1), 'donors': [],
                        'ordered': round(_ord, 1), 'filled': round(_fil, 1),
                        'planned': round(_tplan, 1), 'feasible': round(_tfeas, 1),
                        'feasible_pct': round(100.0 * _tfeas / _tplan, 1) if _tplan > 0.5 else 100.0,
                        'fill_pct': round(100.0 * _fil / _ord, 1) if _ord > 0.5 else 100.0,
                        'note': f'{_fg} WO {_twoq} is already 100% feasible - nothing to improve.'})

    # -- what this WO is OUT-COMPETED for (only the components a cut can actually free) ------------
    # A cut can only help by freeing a COMPETED component — one a rival won its pool of (user 2026-09-28,
    # "see if we can get the components the panel says we need to cut competing to get").  The panel's
    # binding chain already made that call: its `competed`/LAMBDA_LIMITED entries are the contested inputs
    # (a via-phantom entry names the upstream raw, e.g. PEPPER via PREMIX).  A merely-coverable input
    # (la>=need) flows on its own once the real cap clears, and a no-lever input has no rival to cut — so
    # neither is a steal target.  Seeding from ALL short inputs instead shotgunned dozens of irrelevant
    # donors (holders of coverable BOX12/DOUGH_SEM/BEEF) and buried the one component actually contested.
    _tplan = float(_tn.get('qty_planned', 0) or 0)
    _edge_into = {}                                        # direct supply edge into THIS WO, by item
    for _e in G['edges']:
        if _e.get('target') != _tn['id']:
            continue
        _s = ni.get(_e.get('source'), {})
        _ci = str(_s.get('item') or _s.get('label') or '').strip()
        if _ci:
            _edge_into[_ci] = {'need': float(_e.get('need_lbs') or 0),
                               'got': float(_e.get('nf_got_lbs') or 0), 'src': _e.get('source')}
    # competed component names — prefer the baked binding chain (resolves via-phantom to the raw),
    # else the same la<need counterfactual the chain seeds from.
    _target_comps = []
    for _s in (_tn.get('binding_sequence') or []):
        if isinstance(_s, dict) and _s.get('competed') and str(_s.get('comp') or '').strip():
            _cn = str(_s['comp']).strip()
            if _cn not in _target_comps:
                _target_comps.append(_cn)
    if not _target_comps:
        for _cs in (_tn.get('comp_shortage') or []):
            _cn = str(_cs.get('comp') or '').strip()
            _la = _cs.get('lambda_allowed_lbs'); _nd = _cs.get('need_lbs')
            if (_cn and _la is not None and _nd is not None
                    and float(_la) < float(_nd) - max(0.5, 0.005 * float(_nd)) and _cn not in _target_comps):
                _target_comps.append(_cn)
    # THIS WO's own nodes (itself + its phantoms) — we never rob ourselves, and we size the freeing to
    # our TOTAL competed-comp need (direct edge + what our PREMIX phantom needs), not just the direct bit.
    _my_ids = {_tn['id']}
    for _n2 in G['nodes']:
        if _n2.get('is_phantom') and str(_n2.get('parent_fg_wo') or '').replace('.0', '').strip() == _twoq:
            _my_ids.add(_n2['id'])
    _my_need = {}
    for _e in G['edges']:
        if _e.get('target') in _my_ids:
            _s = ni.get(_e.get('source'), {})
            _ci = str(_s.get('item') or _s.get('label') or '').strip()
            if _ci in _target_comps:
                _my_need[_ci] = _my_need.get(_ci, 0.0) + float(_e.get('need_lbs') or 0)
    _bind = {}
    for _c in _target_comps:
        _d = _edge_into.get(_c) or {}
        _nd = _my_need.get(_c, _d.get('need', 0.0))
        _bind[_c] = {'need': _nd, 'got': _d.get('got', 0.0), 'src': _d.get('src'),
                     'qpu': (_nd / _tplan) if _tplan > 0.5 else 0.0}
    if not _bind:
        return jsonify({'wo': _twoq, 'fg': _fg, 'short': round(_short, 1), 'binding': [],
                        'donors': [],
                        'note': f'{_fg} WO {_twoq} has NO out-competed component - nothing a cut could free '
                                f'flows here.  It is capped by supply with no rival to cut (raise a PO / '
                                f'transfer stranded stock), by timing, or its WO qty is below the order.'})

    # -- who is WINNING the competed component(s) — TRAVERSING PHANTOMS (user 2026-09-28) ---------
    # A rival draws a contested raw DIRECTLY (RAW -> its FG) or through ITS OWN phantom (RAW -> phantom
    # -> FG).  The old discovery saw only direct edges, so it missed every FG that draws the raw via its
    # PREMIX (for pepper, most of them).  Map a phantom consumer back to its parent FG WO: cutting that
    # FG shrinks its phantom's draw on the shared pool, freeing the raw.  Pool source = any RAW / WIP-OH
    # / real WIP_WO node producing the item (plus whatever feeds THIS WO's edge).
    _wo_by_num = {}
    for _n2 in G['nodes']:
        if _n2.get('type') == 'FG_WO':
            _wo_by_num[str(_n2.get('wo_num') or '').replace('.0', '').strip()] = _n2
    _srcs = {}
    for _c in _target_comps:
        _ids = set()
        if (_edge_into.get(_c) or {}).get('src'):
            _ids.add(_edge_into[_c]['src'])
        for _nid2, _n2 in ni.items():
            if str(_n2.get('item') or _n2.get('label') or '').strip() == _c and (
                    _n2.get('type') == 'RAW' or _n2.get('is_wip_oh')
                    or (_n2.get('type') == 'WIP_WO' and not _n2.get('is_phantom'))):
                _ids.add(_nid2)
        _srcs[_c] = _ids
    _cands = {}
    for _c, _src_ids in _srcs.items():
        for _e in G['edges']:
            if _e.get('source') not in _src_ids or _e.get('target') in _my_ids:
                continue
            _t = ni.get(_e.get('target'), {})
            if _t.get('is_phantom'):
                _fgw = _wo_by_num.get(str(_t.get('parent_fg_wo') or '').replace('.0', '').strip())
            elif _t.get('type') == 'FG_WO':
                _fgw = _t
            else:
                _fgw = None
            if not _fgw or _fgw['id'] in _my_ids or str(_fgw.get('fg', '')).strip() == _fg:
                continue                                   # never rob ourselves / our own FG
            _got = float(_e.get('nf_got_lbs') or 0)
            _fe  = float(_fgw.get('qty_feasible', 0) or 0)
            if _got <= 0.5 or _fe <= 0.5:
                continue
            _w = str(_fgw.get('wo_num', '')).replace('.0', '')
            _c2 = _cands.setdefault(_w, {
                'wo': _w, 'fg': str(_fgw.get('fg') or _fgw.get('item') or ''),
                'desc': (_fgw.get('desc') or '')[:30], 'feas': _fe, 'nid': _fgw['id'],
                'batch': float(_fgw.get('batch_multiple', 0) or 0), 'holds': {}})
            _c2['holds'][_c] = _c2['holds'].get(_c, 0.0) + _got

    try:
        _budget = max(20.0, float(request.args.get('budget', 240) or 240))
    except (TypeError, ValueError):
        _budget = 240.0

    # -- PROVE each steal: cut the donor AND claim the material (pin), then read the truth ---------
    def _size_cut(_cd):
        """Cut-to qty for a donor: free just enough of the competed comp to close OUR feas short, snapped
        UP to whole batches (fall back to its whole feasible run when the per-comp math is degenerate).
        Shared by the single-cut rows and the all-in combo probe so they cut consistently."""
        _need_cs = 0.0
        for _ci, _held in _cd['holds'].items():
            _gap = max(0.0, _prod_short * float((_bind.get(_ci) or {}).get('qpu') or 0))
            _dq  = (_held / _cd['feas']) if _cd['feas'] > 0.5 else 0.0
            if _dq > 1e-9 and _gap > 0:
                _need_cs = max(_need_cs, min(_cd['feas'], _gap / _dq))
        _cut = min(_cd['feas'], _need_cs) if _need_cs > 0 else _cd['feas']
        _bm = _cd['batch']
        if _bm > 0:
            _cut = min(_cd['feas'], float(math.ceil(_cut / _bm - 1e-9)) * _bm)   # whole batches
        return max(0.0, _cd['feas'] - _cut), _cut

    _t0 = _tm4.time()
    _so_dem = _wo_so_demand_map()     # per-WO windowed SO demand (cases) for the tier-cut floors
    _donors = []
    for _c in sorted(_cands.values(), key=lambda x: -sum(x['holds'].values())):
        # Reserve budget for the all-in COMBO probe (user 2026-09-28): the multi-cut answer is the whole
        # point of this feature ("through one or multiple cuts"), and in the frozen exe each re-solve is
        # ~10s, so testing every single cut first could exhaust the budget before the combo ever runs.
        # Cap the singles at ~55% so the decisive all-in probe + greedy always get a turn.
        if _tm4.time() - _t0 > _budget * 0.55:
            break
        _new, _cut = _size_cut(_c)
        _bm  = _c['batch']
        if _cut <= 0.5:
            continue

        # UNPINNED (user 2026-09-28): re-solve with ONLY the donor cut — do NOT priority_fg the target.
        # The freed material flows to every consumer by LAMBDA weight (this FG's direct edge + its PREMIX
        # phantom + rival WOs), exactly as applying the cut will.  If lambda does not route the freed supply
        # to this FG, the honest gain is ~0 and the donor is correctly dropped (works=False) — "the cut is
        # not useful to it".  Pinning here produced a false 50%→100% that vanished on apply.
        _dl = _scenario_delta(wo_uorg={_c['wo']: _new})
        if not _dl:
            continue
        _gain = _fg_prod_gain(_dl)          # FEASIBILITY the target gains (production), NOT SO fill
        _lost = 0.0
        _paid = {}
        for _sd in (_dl.get('so_deltas') or []):
            _f  = str(_sd.get('fg', '')).strip()
            _dv = float(_sd.get('delta', 0) or 0)
            if _dv < -0.5:                   # donors' LOST sales = the cost of the steal
                _lost += -_dv
                _paid[_f] = _paid.get(_f, 0.0) + (-_dv)
        _oraw, _owip = [], []
        for _cd in (_dl.get('comp_deltas') or []):
            _cm = str(_cd.get('comp', '') or '').strip()
            _oq = float(_cd.get('orphan', 0) or 0)
            _nd = ni.get(f'RAW_{_cm}') or {}
            if _oq > 0.5 and _nd.get('type') == 'RAW':
                _oraw.append({'item': _cm, 'qty': round(_oq, 1), 'value': round(_oq * _cc(_cm), 2)})
        for _w in (_dl.get('wip_orphans') or []):
            if float(_w.get('orphan', 0) or 0) > 0.5:
                _owip.append({'item': str(_w.get('item', '')),
                              'qty': round(float(_w.get('orphan', 0)), 1),
                              'value': round(float(_w.get('orphan_value', 0) or 0), 2)})
        _oraw.sort(key=lambda x: -x['value']); _owip.sort(key=lambda x: -x['value'])
        _gv = _gain * _price(_fg)
        _lv = sum(v * _price(k) for k, v in _paid.items())         # SALES lost
        _rv = sum(x['value'] for x in _oraw)                       # RAW orphaned
        _wv = sum(x['value'] for x in _owip)                       # WIP orphaned (already made)
        _ov = _rv + _wv
        # FILL RATE, which is the number that matters: THIS FG's, and the whole plan's (a steal always
        # costs someone else, so the plan-wide rate normally goes DOWN - say so, do not hide it).
        _fb = (100.0 * _fil / _ord) if _ord > 0.5 else 100.0
        _fa = (100.0 * min(_ord, _fil + _gain) / _ord) if _ord > 0.5 else 100.0
        _pb = (100.0 * _plan_fil / _plan_ord) if _plan_ord > 0.5 else 100.0
        _pa = (100.0 * (_plan_fil + _gain - _lost) / _plan_ord) if _plan_ord > 0.5 else 100.0
        _donors.append({
            'wo': _c['wo'], 'fg': _c['fg'], 'desc': _c['desc'],
            'makes': round(_c['feas'], 1), 'cut_to': round(_new, 1), 'cut_cs': round(_cut, 1),
            'batch': round(_bm, 1),
            'covers_cs': round(_gain, 1),
            'covers_pct': round(100.0 * _gain / _prod_short, 1) if _prod_short > 0 else 0.0,
            'covers_full': _gain >= _prod_short - 0.5,
            'gain_value': round(_gv, 2),
            'fill_before': round(_fb, 1), 'fill_after': round(_fa, 1),
            'fill_gain_pts': round(_fa - _fb, 1),          # THIS FG's fill rate, in points
            'plan_fill_before': round(_pb, 1), 'plan_fill_after': round(_pa, 1),
            'plan_fill_pts': round(_pa - _pb, 1),          # what it does to the WHOLE plan
            'they_lose_cs': round(_lost, 1), 'they_lose_value': round(_lv, 2),
            'net_cs': round(_gain - _lost, 1),             # net CASES across every order
            'paid_by': [{'fg': k, 'cases': round(v, 1)} for k, v in
                        sorted(_paid.items(), key=lambda x: -x[1])[:4]],
            'orphan_raw': _oraw[:6], 'orphan_wip': _owip[:6],
            'orphan_value': round(_ov, 2),
            # THE COST, BROKEN OUT (user 2026-07-14: "how much do I lose overall, in orphans, WIP
            # orphans, sales losses") - a planner cannot judge a trade from one blended number.
            'cost_sales': round(_lv, 2),
            'recovered_raw_orphan': round(_rv, 2),   # freed raw kept as OH = value RECOVERED, not a cost
            'recovered_wip_orphan': round(_wv, 2),   # freed WIP kept as OH = value RECOVERED, not a cost
            'recovered_value': round(_ov, 2),
            'cost_raw_orphan': round(_rv, 2),   # back-compat aliases (same magnitude; now a recovery)
            'cost_wip_orphan': round(_wv, 2),
            'cost_total': round(_lv - _ov, 2),   # NET loss of the trade = sales lost − material kept (user 2026-07-31)
            'net_value': round(_gv - _lv + _ov, 2),   # orphan = kept inventory, RECOVERED not lost (user 2026-07-31)
            'works': _gain > 0.5,
        })
        # TIER-CUT floors (user 2026-11-28): data for the partial-cut slider — reduce this donor's WO
        # order qty down a tier (give up SS / forecast) WITHOUT shorting its own SO.  All in UORG (the
        # qty the override + apply take); production ≈ UORG×feas%, so a floor that keeps X cases produced
        # is X×100/feas% of order qty.  SO floor = windowed SO demand; SS floor adds the safety-stock gap.
        _dn = ni.get(_c['nid'], {})
        _dfeas = float(_dn.get('feas_pct', 0) or 0)
        _dplan = float(_dn.get('qty_planned', 0) or 0)
        _dso   = float(_so_dem.get(_c['nid'], 0.0))
        _dssg  = max(0.0, float(_dn.get('safe_stock', 0) or 0) - float(_dn.get('fg_oh', 0) or 0))
        _so_floor = min(_dplan, (_dso * 100.0 / _dfeas) if _dfeas > 0.5 else _dplan)
        _ss_floor = min(_dplan, ((_dso + _dssg) * 100.0 / _dfeas) if _dfeas > 0.5 else _dplan)
        _donors[-1].update({
            'planned_uorg':  round(_dplan, 1),
            'donor_feas_pct': round(_dfeas, 1),
            'so_total_cs':   round(_dso, 1),
            'ss_gap_cs':     round(_dssg, 1),
            'so_floor_uorg': round(max(0.0, _so_floor), 1),
            'ss_floor_uorg': round(max(0.0, _ss_floor), 1),
            'batch_uorg':    round(float(_dn.get('batch_multiple', 0) or 0), 1),
        })
    # Best steal first: covers the most of our short, then costs the least.
    _donors.sort(key=lambda d: (-d['covers_cs'], d['net_value'] * -1))
    _works = [d for d in _donors if d['works']]

    # ═══════════════════════════════════════════════════════════════════════════════════════════
    #  COMBINATIONS (user 2026-07-14: "combined effects of multiple cuts may be necessary to
    #  liberate PLURAL bottlenecks")
    #
    #  Dead right, and testing cuts ONE AT A TIME systematically under-reports.  Liebig: an FG capped
    #  by BOTH PKG01 and WIP22 gains NOTHING from freeing only PKG01 - so every donor reads "gains
    #  nothing" even when a PAIR of them would work.  Single-cut testing cannot see that.
    #
    #  The decisive probe is cheap: CUT EVERY CANDIDATE AT ONCE.  That is the upper bound of what any
    #  combination could ever achieve, in ONE re-solve.
    #     * ALL-IN gains nothing  -> NO combination can help.  Proven, and we stop.
    #     * ALL-IN gains          -> greedily ADD donors (best individual contribution first) until
    #                                the gain reaches the ALL-IN level, which finds a small set that
    #                                does the job instead of cutting everything.
    # ═══════════════════════════════════════════════════════════════════════════════════════════
    _combo = None

    def _plan_so_delta(_dlx):
        """WHOLE-PLAN SO-fill change from a re-solve: (gain_cs, gain_v, loss_cs, loss_v, paid).
        Sums EVERY FG's SO delta - the beneficiaries that ABSORB the freed material AND the donors
        that lose it - so the net matches the running total (user 2026-10-07).  The old combo tally
        used the TARGET's OWN production gain minus only the losses, discarding every third-party SO
        gain; so a cut that RAISES whole-plan fill (freed material flows to needy FGs) read as a big
        loss (e.g. cut 600056: real +650 cs / +$31k, old tally showed -2,100 cs / -$81k)."""
        _gc = _gv = _lc = _lv = 0.0
        _pd = {}
        for _sdx in (_dlx.get('so_deltas') or []):
            _fx = str(_sdx.get('fg', '')).strip()
            _dvx = float(_sdx.get('delta', 0) or 0)
            if _dvx > 0.5:
                _gc += _dvx; _gv += _dvx * _price(_fx)
            elif _dvx < -0.5:
                _lc += -_dvx; _lv += -_dvx * _price(_fx)
                _pd[_fx] = _pd.get(_fx, 0.0) + (-_dvx)
        return _gc, _gv, _lc, _lv, _pd

    # All-in probe cuts EVERY DISCOVERED candidate (not only the singles the budget let us test), so the
    # "can a combination help + upper bound" answer is complete even when the singles loop stopped early
    # (user 2026-09-28).  The greedy below still ranks by the single-cut gains we did measure.
    _all_ov = {}
    for _w2, _cd2 in _cands.items():
        _n2c, _ct2c = _size_cut(_cd2)
        if _ct2c > 0.5:
            _all_ov[_w2] = _n2c
    _cands_all = [d for d in _donors if d['cut_cs'] > 0.5]
    if len(_all_ov) > 1 and _tm4.time() - _t0 < _budget:
        _dl = _scenario_delta(wo_uorg=_all_ov)   # unpinned: natural lambda flow (user 2026-09-28)
        if _dl:
            _ag = _fg_prod_gain(_dl)        # combined FEASIBILITY gain (production), NOT SO fill
            _al, _apaid = 0.0, {}
            for _sd in (_dl.get('so_deltas') or []):
                _f  = str(_sd.get('fg', '')).strip()
                _dv = float(_sd.get('delta', 0) or 0)
                if _dv < -0.5:
                    _al += -_dv
                    _apaid[_f] = _apaid.get(_f, 0.0) + (-_dv)

            if _ag <= 0.5:
                # PROVEN IMPOSSIBLE.  Not "no single cut helps" - NOTHING helps.
                _combo = {'possible': False, 'tried': len(_all_ov),
                          'note': (f'Cutting ALL {len(_all_ov)} FGs that hold the contested material AT '
                                   f'ONCE still routes {_fg} NOTHING under lambda allocation.  So no '
                                   f'combination of cuts can help: it is not losing a winnable '
                                   f'competition - it is blocked by supply or timing that no cut can '
                                   f'create.')}
            else:
                # It IS possible in combination.  Now find a SMALL set that does most of it: add
                # donors best-individual-first (ties: cheapest), stopping when we reach the all-in
                # gain.  Far better than telling the planner to cut everything.
                _order = sorted(_cands_all, key=lambda d: (-d['covers_cs'], d['net_value']))
                _acc, _best = {}, None
                for _d in _order:
                    if _tm4.time() - _t0 > _budget:
                        break
                    _acc[_d['wo']] = _d['cut_to']
                    _dl2 = _scenario_delta(wo_uorg=dict(_acc))   # unpinned: natural lambda flow (user 2026-09-28)
                    if not _dl2:
                        _acc.pop(_d['wo'], None)
                        continue
                    _g2 = _fg_prod_gain(_dl2)   # combined FEASIBILITY gain (production), NOT SO fill
                    _l2 = 0.0
                    _p2 = {}
                    for _sd in (_dl2.get('so_deltas') or []):
                        _f  = str(_sd.get('fg', '')).strip()
                        _dv = float(_sd.get('delta', 0) or 0)
                        if _dv < -0.5:
                            _l2 += -_dv
                            _p2[_f] = _p2.get(_f, 0.0) + (-_dv)
                    _or2, _ow2 = [], []
                    for _cd in (_dl2.get('comp_deltas') or []):
                        _cm = str(_cd.get('comp', '') or '').strip()
                        _oq = float(_cd.get('orphan', 0) or 0)
                        if _oq > 0.5 and (ni.get(f'RAW_{_cm}') or {}).get('type') == 'RAW':
                            _or2.append({'item': _cm, 'qty': round(_oq, 1),
                                         'value': round(_oq * _cc(_cm), 2)})
                    for _w in (_dl2.get('wip_orphans') or []):
                        if float(_w.get('orphan', 0) or 0) > 0.5:
                            _ow2.append({'item': str(_w.get('item', '')),
                                         'qty': round(float(_w.get('orphan', 0)), 1),
                                         'value': round(float(_w.get('orphan_value', 0) or 0), 2)})
                    _gv2 = _g2 * _price(_fg)
                    _lv2 = sum(v * _price(k) for k, v in _p2.items())
                    _ov2 = sum(x['value'] for x in _or2) + sum(x['value'] for x in _ow2)
                    _fb2 = (100.0 * _fil / _ord) if _ord > 0.5 else 100.0
                    _fa2 = (100.0 * min(_ord, _fil + _g2) / _ord) if _ord > 0.5 else 100.0
                    _pb2 = (100.0 * _plan_fil / _plan_ord) if _plan_ord > 0.5 else 100.0
                    # WHOLE-PLAN net = EVERY FG's SO delta (the gainers that ABSORB the freed material,
                    # not just target-gain minus donor-losses) so plan_fill / net match the running total.
                    _wg2c, _wg2v, _wl2c, _wl2v, _wp2 = _plan_so_delta(_dl2)
                    _pa2 = ((100.0 * (_plan_fil + _wg2c - _wl2c) / _plan_ord)
                            if _plan_ord > 0.5 else 100.0)
                    _best = {
                        'possible': True,
                        'cuts': [{'wo': _w2, 'cut_to': _q2,
                                  'fg': next((x['fg'] for x in _cands_all if x['wo'] == _w2), ''),
                                  'cut_cs': next((x['cut_cs'] for x in _cands_all
                                                  if x['wo'] == _w2), 0)}
                                 for _w2, _q2 in _acc.items()],
                        'covers_cs': round(_g2, 1),
                        'covers_pct': round(100.0 * _g2 / _prod_short, 1) if _prod_short > 0 else 0.0,
                        'covers_full': _g2 >= _prod_short - 0.5,
                        'gain_value': round(_gv2, 2),
                        'fill_before': round(_fb2, 1), 'fill_after': round(_fa2, 1),
                        'fill_gain_pts': round(_fa2 - _fb2, 1),
                        'plan_fill_before': round(_pb2, 1), 'plan_fill_after': round(_pa2, 1),
                        'plan_fill_pts': round(_pa2 - _pb2, 1),
                        'sales_gain_cs': round(_wg2c, 1), 'sales_gain_value': round(_wg2v, 2),
                        'they_lose_cs': round(_wl2c, 1), 'they_lose_value': round(_wl2v, 2),
                        'net_cs': round(_wg2c - _wl2c, 1),
                        'net_value': round(_wg2v - _wl2v, 2),
                        'orphan_raw': sorted(_or2, key=lambda x: -x['value'])[:6],
                        'orphan_wip': sorted(_ow2, key=lambda x: -x['value'])[:6],
                        'orphan_value': round(_ov2, 2),
                        'paid_by': [{'fg': k, 'cases': round(v, 1)}
                                    for k, v in sorted(_p2.items(), key=lambda x: -x[1])[:4]],
                        'max_possible_cs': round(_ag, 1),
                    }
                    if _g2 >= _ag - 0.5:        # we already match the cut-everything result
                        break
                # FALLBACK (user 2026-09-28): the all-in probe proved a combination works, but the greedy
                # minimization couldn't run / finish (budget, or no single-cut rows to rank).  Rather than
                # drop the multi-cut answer, report the full all-in set as the working combination — non-
                # minimal, but honest and actionable ("cut these N together").
                if _best is None and _all_ov:
                    _fbF = (100.0 * _fil / _ord) if _ord > 0.5 else 100.0
                    _faF = (100.0 * min(_ord, _fil + _ag) / _ord) if _ord > 0.5 else 100.0
                    _pbF = (100.0 * _plan_fil / _plan_ord) if _plan_ord > 0.5 else 100.0
                    _wgFc, _wgFv, _wlFc, _wlFv, _wpF = _plan_so_delta(_dl)   # whole-plan SO delta (all FGs)
                    _paF = (100.0 * (_plan_fil + _wgFc - _wlFc) / _plan_ord) if _plan_ord > 0.5 else 100.0
                    _gvF = _ag * _price(_fg); _lvF = sum(v * _price(k) for k, v in _apaid.items())
                    _best = {'possible': True, 'covers_cs': round(_ag, 1),
                             'covers_pct': round(100.0 * _ag / _prod_short, 1) if _prod_short > 0 else 0.0,
                             'covers_full': _ag >= _prod_short - 0.5, 'max_possible_cs': round(_ag, 1),
                             'minimized': False,
                             'gain_value': round(_gvF, 2),
                             'fill_before': round(_fbF, 1), 'fill_after': round(_faF, 1),
                             'fill_gain_pts': round(_faF - _fbF, 1),
                             'plan_fill_before': round(_pbF, 1), 'plan_fill_after': round(_paF, 1),
                             'plan_fill_pts': round(_paF - _pbF, 1),
                             'sales_gain_cs': round(_wgFc, 1), 'sales_gain_value': round(_wgFv, 2),
                             'they_lose_cs': round(_wlFc, 1), 'they_lose_value': round(_wlFv, 2),
                             'net_cs': round(_wgFc - _wlFc, 1), 'net_value': round(_wgFv - _wlFv, 2),
                             'orphan_raw': [], 'orphan_wip': [], 'orphan_value': 0.0,
                             'paid_by': [{'fg': k, 'cases': round(v, 1)}
                                         for k, v in sorted(_apaid.items(), key=lambda x: -x[1])[:4]],
                             'cuts': [{'wo': _w3, 'cut_to': _q3,
                                       'fg': (_cands.get(_w3) or {}).get('fg', ''),
                                       'cut_cs': round((_cands.get(_w3) or {}).get('feas', 0) - _q3, 1)}
                                      for _w3, _q3 in _all_ov.items()],
                             'note': (f'Cutting these {len(_all_ov)} together routes {round(_ag,1)} cs to '
                                      f'{_fg} under lambda; a smaller set may also work (not searched).')}
                _combo = _best

    return jsonify({
        'wo': _twoq, 'fg': _fg, 'short': round(_short, 1), 'price': round(_price(_fg), 2),
        'short_value': round(_short * _price(_fg), 2),
        'ordered': round(_ord, 1), 'filled': round(_fil, 1),
        'fill_pct': round(100.0 * _fil / _ord, 1) if _ord > 0.5 else 100.0,
        'plan_fill_pct': round(100.0 * _plan_fil / _plan_ord, 1) if _plan_ord > 0.5 else 100.0,
        # FEASIBILITY framing (user 2026-07-20): a steal targets the WO's production shortfall, whether
        # or not its SO is filled. 'covers_cs'/'covers_pct' on each donor are now the FEAS gain vs this.
        'planned': round(_tplan, 1), 'feasible': round(_tfeas, 1),
        'feasible_pct': round(100.0 * _tfeas / _tplan, 1) if _tplan > 0.5 else 100.0,
        'prod_short': round(_prod_short, 1),
        'binding': [{'comp': k, 'need': round(v['need'], 1), 'got': round(v['got'], 1),
                     'cov_pct': round(100.0 * v['got'] / v['need'], 1) if v['need'] > 0 else 100.0}
                    for k, v in sorted(_bind.items(),
                                       key=lambda x: x[1]['got'] / max(x[1]['need'], 1e-9))],
        'donors': _donors,
        'any_works': bool(_works),
        'combo': _combo,
        # A single cut failing is NOT proof that cutting fails - an FG capped by TWO components needs
        # BOTH freed (Liebig).  Only the all-in probe can say "nothing helps", and it is the only
        # thing allowed to.
        'note': ('Each row is PROVEN: the optimizer was re-run with ONLY that WO cut - the freed material '
                 'then flows to every consumer (this FG, its phantom sub-assembly, and rivals) by LAMBDA weight, '
                 'never pinned.  These are the cuts whose freed supply lambda actually routes here.'
                 if _works else
                 ((_combo or {}).get('note') if _combo and not _combo.get('possible') else
                  'No cut helps this WO.  Every candidate frees material, but under lambda allocation none '
                  'of it flows to this WO (it goes to higher-priority consumers) - so no cut improves it.')),
    })


def _wo_so_demand_map():
    """Per-FG_WO windowed SO demand (cases) — the SAME attribution /api/meta's triage uses
    (FG_TO_SO in-window edges + a windowed SO-node fallback for PQOH-covered SOs).  It is NOT a
    persisted node field, so recompute from G (cheap, O(edges)).  Drives the tier-cut SO floor."""
    if not G:
        return {}
    ni = G.get('_node_index') or {n['id']: n for n in G['nodes']}
    out = {}
    counted = set()
    for e in G['edges']:
        if e.get('type') == 'FG_TO_SO' and not e.get('_out_of_window'):
            if e.get('target') not in counted:
                counted.add(e.get('target'))
                out[e['source']] = out.get(e['source'], 0.0) + float(ni.get(e.get('target'), {}).get('qty', 0) or 0)
    _item_windows = {}
    for n in G['nodes']:
        if n.get('type') == 'FG_WO' and n.get('fg'):
            _item_windows.setdefault(str(n['fg']), []).append((n.get('_win_start'), n.get('_win_end'), n['id']))
    for wins in _item_windows.values():
        wins.sort(key=lambda t: t[0] or _dt_date.max)
    for n in G['nodes']:
        if n.get('type') != 'SO' or not n.get('fg') or n['id'] in counted:
            continue
        ship = _parse_dt(n.get('ship_dt'))
        for w_start, w_end, wid in _item_windows.get(str(n['fg']), []):
            in_lower = (w_start is None or ship is None or ship >= w_start)
            in_upper = (w_end   is None or ship is None or ship <  w_end)
            if in_lower and in_upper:
                out[wid] = out.get(wid, 0.0) + float(n.get('qty', 0) or 0)
                break
    return out


@app.route('/api/steal_prove')
def steal_prove():
    """READ-ONLY: prove ONE donor cut at an ARBITRARY WO order qty (the tier-cut slider, user 2026-11-28).

    steal_for sizes a single cut and proves it; this proves whatever qty the planner dials in, so they
    can trim a donor down a tier (give up SS / forecast) instead of all-or-nothing.  Re-solves
    [cut donor -> cut_to] UNPINNED (freed material flows by LAMBDA, exactly as apply will) and returns
    the same trade fields as a steal_for row, PLUS the donor's OWN SO impact — the guardrail that says
    whether this depth of cut shorted the donor's SO.  No commit; apply is the existing whatif_op path."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    ni = G['_node_index']; econ = G.get('fg_econ') or {}; _comp_cost = G.get('comp_cost') or {}
    def _price(f): return float((econ.get(str(f).strip()) or {}).get('price', 0.0) or 0.0)
    def _cc(i):    return float(_comp_cost.get(str(i).strip(), 0) or 0)
    _wo_q = str(request.args.get('wo', '') or '').replace('.0', '').strip()        # target to help
    _dn_q = str(request.args.get('donor', '') or '').replace('.0', '').strip()     # donor to cut
    try:
        _cut_to = float(request.args.get('cut_to'))
    except (TypeError, ValueError):
        return jsonify({'error': 'missing/invalid cut_to'}), 400
    if _cut_to < 0:
        _cut_to = 0.0
    _tn = _dnn = None
    for _n in G['nodes']:
        if _n.get('type') != 'FG_WO':
            continue
        _w = str(_n.get('wo_num', '')).replace('.0', '').strip()
        if _w == _wo_q: _tn = _n
        if _w == _dn_q: _dnn = _n
    if not _tn:  return jsonify({'error': f'target WO {_wo_q} not found'}), 404
    if not _dnn: return jsonify({'error': f'donor WO {_dn_q} not found'}), 404
    _fg  = str(_tn.get('fg') or _tn.get('item') or '').strip()
    _dfg = str(_dnn.get('fg') or _dnn.get('item') or '').strip()
    # baselines — mirror steal_for (target order book, donor order book, whole plan)
    _ord = _fil = _plan_ord = _plan_fil = _dord = _dfil = 0.0
    for _n in G['nodes']:
        if _n.get('type') != 'SO':
            continue
        _q = float(_n.get('qty', 0) or 0); _f = float(_n.get('filled_qty', 0) or 0)
        _plan_ord += _q; _plan_fil += _f
        _nf = str(_n.get('fg', '')).strip()
        if _nf == _fg:  _ord  += _q; _fil  += _f
        if _nf == _dfg: _dord += _q; _dfil += _f
    _dl = _scenario_delta(wo_uorg={_dn_q: _cut_to})
    if not _dl:
        return jsonify({'error': 're-solve failed'}), 500
    _gain = 0.0
    for _wd in (_dl.get('wo_deltas') or []):
        if str(_wd.get('item', '') or '').strip() == _fg:
            _gain += float(_wd.get('after', 0) or 0) - float(_wd.get('before', 0) or 0)
    _lost = 0.0; _paid = {}; _donor_so = 0.0
    for _sd in (_dl.get('so_deltas') or []):
        _f = str(_sd.get('fg', '')).strip(); _dv = float(_sd.get('delta', 0) or 0)
        if _dv < -0.5:
            _lost += -_dv; _paid[_f] = _paid.get(_f, 0.0) + (-_dv)
        if _f == _dfg:
            _donor_so += _dv
    _oraw = []; _owip = []
    for _cd in (_dl.get('comp_deltas') or []):
        _cm = str(_cd.get('comp', '') or '').strip(); _oq = float(_cd.get('orphan', 0) or 0)
        if _oq > 0.5 and (ni.get(f'RAW_{_cm}') or {}).get('type') == 'RAW':
            _oraw.append({'item': _cm, 'qty': round(_oq, 1), 'value': round(_oq * _cc(_cm), 2)})
    for _w in (_dl.get('wip_orphans') or []):
        if float(_w.get('orphan', 0) or 0) > 0.5:
            _owip.append({'item': str(_w.get('item', '')), 'qty': round(float(_w.get('orphan', 0)), 1),
                          'value': round(float(_w.get('orphan_value', 0) or 0), 2)})
    _oraw.sort(key=lambda x: -x['value']); _owip.sort(key=lambda x: -x['value'])
    _gv = _gain * _price(_fg); _lv = sum(v * _price(k) for k, v in _paid.items())
    _rv = sum(x['value'] for x in _oraw); _wv = sum(x['value'] for x in _owip); _ov = _rv + _wv
    _fb = (100.0 * _fil / _ord) if _ord > 0.5 else 100.0
    _fa = (100.0 * min(_ord, _fil + _gain) / _ord) if _ord > 0.5 else 100.0
    _pb = (100.0 * _plan_fil / _plan_ord) if _plan_ord > 0.5 else 100.0
    _pa = (100.0 * (_plan_fil + _gain - _lost) / _plan_ord) if _plan_ord > 0.5 else 100.0
    return jsonify({
        'wo': _wo_q, 'fg': _fg, 'donor': _dn_q, 'donor_fg': _dfg, 'cut_to': round(_cut_to, 1),
        'covers_cs': round(_gain, 1), 'gain_value': round(_gv, 2),
        'fill_before': round(_fb, 1), 'fill_after': round(_fa, 1), 'fill_gain_pts': round(_fa - _fb, 1),
        'plan_fill_before': round(_pb, 1), 'plan_fill_after': round(_pa, 1), 'plan_fill_pts': round(_pa - _pb, 1),
        'they_lose_cs': round(_lost, 1), 'they_lose_value': round(_lv, 2),
        'paid_by': [{'fg': k, 'cases': round(v, 1)} for k, v in sorted(_paid.items(), key=lambda x: -x[1])[:4]],
        'orphan_raw': _oraw[:6], 'orphan_wip': _owip[:6], 'orphan_value': round(_ov, 2),
        'recovered_value': round(_ov, 2), 'cost_sales': round(_lv, 2),
        'cost_total': round(_lv - _ov, 2), 'net_value': round(_gv - _lv + _ov, 2),
        'works': _gain > 0.5,
        # the DONOR's OWN SO guardrail — negative = this depth of cut shorted the donor's SO
        'donor_so_delta': round(_donor_so, 1),
        'donor_shorts_so': _donor_so < -0.5,
        'donor_feas_pct': round(float(_dnn.get('feas_pct', 0) or 0), 1),
    })


@app.route('/api/export_cut_matrix_excel')
def export_cut_matrix_excel():
    """THE TRADE MATRIX (user 2026-07-13): "for each short FG WO, how much it could gain IF we cut
    another FG WO - so we can intentionally short FG3 to fill FG1."

    Rows = the WO you would CUT (the donor).  Columns = every SHORT FG, showing what IT gains.
    So one row reads: "cut WO 600008 (FG007) and FG006 gains 100 cs, FG013 gains 40 cs, and FG007
    gives up 200 cs / $5,000."  Pick the row whose trade you like.

    Cheap because a cut is symmetric: ONE forward re-solve of "donor cut to zero" tells us what EVERY
    target gains at once - so it is one re-solve per DONOR, not per donor-target pair.

    Each row is PROVEN by a real forward field_a re-solve (never the old cut cascade, which credited
    targets with material that arrives after they are due).  Cutting to ZERO is the MAXIMUM that donor
    can give; a partial cut gives proportionally less - dial it in the viewer.  A gain of 0 across the
    row means that donor's material cannot reach any short FG (wrong component, or too late).
    """
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    import time as _tm3
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    ni   = G['_node_index']
    econ = G.get('fg_econ') or {}

    def _price(_f):
        return float((econ.get(str(_f).strip()) or {}).get('price', 0.0) or 0.0)

    try:
        _lim = max(1, min(int(request.args.get('limit', 12) or 12), 30))
    except (TypeError, ValueError):
        _lim = 12
    try:
        _budget = max(30.0, float(request.args.get('budget', 400) or 400))
    except (TypeError, ValueError):
        _budget = 400.0

    # -- TARGETS: every FG with a short sales order ----------------------------------------------
    # ?fg=FG013[,FG005] SCOPES the whole report to the FG(s) you actually care about.  On live this is
    # the sane way to run it: every donor costs a real optimizer re-solve, so proving candidates for
    # FGs you are not trying to save is time spent for nothing.  Unscoped, it does the whole plan.
    _only = {s.strip() for s in str(request.args.get('fg', '') or '').split(',') if s.strip()}
    _short_by_fg = {}
    for _n in G['nodes']:
        if _n.get('type') != 'SO':
            continue
        _f = str(_n.get('fg', '')).strip()
        if _only and _f not in _only:
            continue
        _s = max(0.0, float(_n.get('qty', 0) or 0) - float(_n.get('filled_qty', 0) or 0))
        if _s > 0.5:
            _short_by_fg[_f] = _short_by_fg.get(_f, 0.0) + _s
    _targets = sorted(_short_by_fg, key=lambda f: -_short_by_fg[f] * _price(f))
    if not _targets:
        return jsonify({'error': ('no FG is short - nothing to trade for' if not _only else
                                  f'none of {sorted(_only)} is short - nothing to trade for')}), 400

    # -- DONORS: FG WOs that actually PRODUCE and share a component with some short FG ------------
    # (A donor whose material no short FG uses can free all it likes and help nobody.)
    _comp_of = {}                      # wo node id -> set of component items it draws
    for _e in G['edges']:
        _t = ni.get(_e.get('target'), {})
        _s = ni.get(_e.get('source'), {})
        if _t.get('type') not in ('FG_WO', 'WIP_WO'):
            continue
        _ci = str(_s.get('item') or _s.get('label') or '').strip()
        if _ci and float(_e.get('nf_got_lbs', 0) or 0) > 0.5:
            _comp_of.setdefault(_e['target'], set()).add(_ci)
    # THE COMPONENTS SHORT FGs ARE ACTUALLY STARVED OF - not merely "use".  A donor holding a
    # component every short FG already has enough of can free all it likes and change nothing, and on
    # live data that is MOST of them.  Proving those is pure wasted optimizer time, and each proof is
    # a real re-solve.  So donors are ranked by how much of a STARVED component they are holding.
    _tgt_comps = set()
    for _n in G['nodes']:
        if _n.get('type') != 'FG_WO' or str(_n.get('fg', '')).strip() not in _short_by_fg:
            continue
        for _e in G['edges']:
            if _e.get('target') != _n['id']:
                continue
            _need = float(_e.get('need_lbs') or 0)
            _got  = float(_e.get('nf_got_lbs') or 0)
            if _need <= 1e-9 or _got >= _need - 1e-6:
                continue                       # fully supplied -> this is NOT what is starving it
            _s = ni.get(_e.get('source'), {})
            _ci = str(_s.get('item') or _s.get('label') or '').strip()
            if _ci:
                _tgt_comps.add(_ci)

    _donors = []
    for _n in G['nodes']:
        if _n.get('type') != 'FG_WO':
            continue
        _fe = float(_n.get('qty_feasible', 0) or 0)
        if _fe <= 0.5:
            continue                               # produces nothing -> frees nothing
        _held = _comp_of.get(_n['id'], set()) & _tgt_comps
        if not _held:
            continue                               # holds nothing any short FG needs
        # How much STARVED material is this WO actually sitting on?  That - not its size - is what
        # makes it worth a re-solve.
        _hold_qty = 0.0
        for _e in G['edges']:
            if _e.get('target') != _n['id']:
                continue
            _s = ni.get(_e.get('source'), {})
            if str(_s.get('item') or _s.get('label') or '').strip() in _held:
                _hold_qty += float(_e.get('nf_got_lbs', 0) or 0)
        _donors.append({
            'wo':    str(_n.get('wo_num', '')).replace('.0', ''),
            'fg':    str(_n.get('fg') or _n.get('item') or ''),
            'desc':  (_n.get('desc') or '')[:28],
            'feas':  _fe, 'shares': sorted(_held), 'holds': _hold_qty,
            'batch': float(_n.get('batch_multiple', 0) or 0),
        })
    # Biggest holder of starved material first - so a tight ?limit still proves the ones that matter.
    _donors.sort(key=lambda d: -d['holds'])
    _donors = _donors[:_lim]

    # -- Which components are RAW vs WIP, and what do they cost (to price the orphans) -----------
    _is_raw_item, _comp_cost = {}, (G.get('comp_cost') or {})
    for _n in G['nodes']:
        if _n.get('type') in ('RAW', 'WIP_WO'):
            _it = str(_n.get('item') or _n.get('label') or '').strip()
            if _it and _it not in _is_raw_item:
                _is_raw_item[_it] = (_n.get('type') == 'RAW')

    def _cc(_it):
        return float(_comp_cost.get(str(_it).strip(), 0) or 0)

    # -- Forward re-solve per donor PER CUT LEVEL --------------------------------------------------
    # "How much it gains depends on how much is cut" - exactly.  So each donor is priced at TWO
    # levels: ONE BATCH (the marginal trade - what each successive batch buys and strands) and the
    # FULL cut (the maximum it can ever give).  The two together bracket everything in between.
    _levels = str(request.args.get('levels', 'both') or 'both').strip().lower()
    _t0 = _tm3.time()
    _rows = []
    for _d in _donors:
        _bm = _d['batch'] if _d['batch'] > 0 else _d['feas']
        _plan = []
        if _levels in ('both', 'batch') and _bm > 0 and _bm < _d['feas'] - 0.5:
            _plan.append(('1 batch', max(0.0, _d['feas'] - _bm)))
        if _levels in ('both', 'zero') or not _plan:
            _plan.append(('ALL (to zero)', 0.0))
        for _lbl, _new in _plan:
            if _tm3.time() - _t0 > _budget:
                break
            _dl = _scenario_delta(wo_uorg={_d['wo']: _new})
            if not _dl:
                continue
            _gain, _lost = {}, {}
            for _sd in (_dl.get('so_deltas') or []):
                _f  = str(_sd.get('fg', '')).strip()
                _dv = float(_sd.get('delta', 0) or 0)
                if _dv > 0.5:
                    _gain[_f] = _gain.get(_f, 0.0) + _dv
                elif _dv < -0.5:
                    _lost[_f] = _lost.get(_f, 0.0) + (-_dv)
            # THE CASCADE: what this cut STRANDS.  Freed material nothing else can absorb becomes an
            # orphan - raw sitting in a tote, or WIP already made that now has no parent to go into.
            _orph_raw, _orph_wip = [], []
            for _cd in (_dl.get('comp_deltas') or []):
                _cm = str(_cd.get('comp', '') or '').strip()
                _oq = float(_cd.get('orphan', 0) or 0)
                if _oq <= 0.5 or not _is_raw_item.get(_cm, False):
                    continue                       # WIP orphans come from wip_orphans (no double-count)
                _orph_raw.append({'item': _cm, 'qty': _oq, 'val': _oq * _cc(_cm)})
            for _w in (_dl.get('wip_orphans') or []):
                _oq = float(_w.get('orphan', 0) or 0)
                if _oq > 0.5:
                    _orph_wip.append({'item': str(_w.get('item', '')),
                                      'qty': _oq, 'val': float(_w.get('orphan_value', 0) or 0)})
            _orph_raw.sort(key=lambda x: -x['val']); _orph_wip.sort(key=lambda x: -x['val'])
            _own_prod = 0.0
            for _wd in (_dl.get('wo_deltas') or []):
                if str(_wd.get('wo', '')).replace('.0', '') == _d['wo']:
                    _own_prod = float(_wd.get('before', 0) or 0) - float(_wd.get('after', 0) or 0)
            _gain_v = sum(v * _price(k) for k, v in _gain.items())
            _lost_v = sum(v * _price(k) for k, v in _lost.items())
            _rw_v   = sum(x['val'] for x in _orph_raw)
            _wp_v   = sum(x['val'] for x in _orph_wip)
            _rows.append({**_d, 'level': _lbl, 'new_uorg': _new,
                          'prod_lost': _own_prod, 'gain': _gain,
                          'gain_cs': sum(_gain.values()), 'gain_v': _gain_v,
                          'lost_cs': sum(_lost.values()), 'lost_v': _lost_v,
                          'orph_raw': _orph_raw, 'orph_wip': _orph_wip,
                          'orph_raw_v': _rw_v, 'orph_wip_v': _wp_v,
                          'net': _gain_v - _lost_v - _rw_v - _wp_v})
    _rows.sort(key=lambda r: (-r['gain_cs'], -r['net']))

    # ═══════════════════════════════════════════════════════════════════════════════════════════
    #  SPARSE / LONG, NOT WIDE  (user 2026-07-14: "this will not work on live data - there are
    #  THOUSANDS of FGs, we can't have 6,000 columns in one huge table")
    #
    #  Dead right, and it was a real scaling bug: one COLUMN per short FG is fine with 9 FGs and
    #  impossible with 900.  But the matrix was almost ENTIRELY EMPTY - a cut only ever reaches the
    #  handful of FGs that share its components.  So the same information goes in LONG form: ONE ROW
    #  PER TRADE THAT ACTUALLY HAPPENS (donor -> beneficiary), and nothing for the pairs that do not.
    #  The number of FGs now has NO effect on the shape of the sheet - only on how many rows.
    #
    #  Sheet 1 'Trades'   - one row per (cut WO x cut level x FG that actually gains).  Sort/filter it.
    #  Sheet 2 'Per Cut'  - one row per (cut WO x level): the totals, the cost, the cascade.
    # ═══════════════════════════════════════════════════════════════════════════════════════════
    wb = Workbook(); ws = wb.active; ws.title = 'Trades'
    HDR = Font(bold=True, color='FFFFFF'); BG = PatternFill('solid', fgColor='1A2035')
    GAINF = Font(bold=True, color='7ED321'); LOSSF = Font(color='FF8A80')
    MONEY = '"$"#,##0.00'
    _short_of = {f: _short_by_fg.get(f, 0.0) for f in _targets}

    cols = ['CUT this WO', 'its FG', 'Description', 'HOW MUCH CUT', 'Cases cut',
            'GIVES IT TO (short FG)', 'Cases it GAINS', '$ it GAINS',
            "that FG's short (cs)", '% of its short covered',
            'Cut WO OWN sales lost (cs)', 'Cut WO OWN sales lost ($)',
            'This cut TOTAL gained (cs)', 'NET $ (whole cut)']
    widths = [12, 8, 24, 14, 11, 22, 15, 14, 18, 20, 21, 21, 20, 16]
    for _i, (_h, _w) in enumerate(zip(cols, widths), 1):
        _c = ws.cell(1, _i, _h); _c.font = HDR; _c.fill = BG
        ws.column_dimensions[_c.column_letter].width = _w
    ws.freeze_panes = 'D2'
    ws.auto_filter.ref = f"A1:N{max(2, sum(len(r['gain']) for r in _rows) + 1)}"

    _r = 2
    for _row in _rows:
        for _f, _g in sorted(_row['gain'].items(), key=lambda x: -x[1]):
            if _g <= 0.5:
                continue                       # no trade happened - no row.  THIS is what kills the
                                               # column explosion: empty cells simply do not exist.
            _sh = float(_short_of.get(_f, 0.0))
            ws.cell(_r, 1, _row['wo']); ws.cell(_r, 2, _row['fg']); ws.cell(_r, 3, _row['desc'])
            ws.cell(_r, 4, _row['level']); ws.cell(_r, 5, round(_row['prod_lost'], 1))
            ws.cell(_r, 6, _f).font = GAINF
            ws.cell(_r, 7, round(_g, 1)).font = GAINF
            _gv = ws.cell(_r, 8, round(_g * _price(_f), 2)); _gv.number_format = MONEY
            _gv.font = GAINF
            ws.cell(_r, 9, round(_sh, 1))
            ws.cell(_r, 10, round(100.0 * _g / _sh, 1) if _sh > 0.5 else None)
            ws.cell(_r, 11, round(_row['lost_cs'], 1)).font = LOSSF
            _lv = ws.cell(_r, 12, round(_row['lost_v'], 2)); _lv.number_format = MONEY
            _lv.font = LOSSF
            ws.cell(_r, 13, round(_row['gain_cs'], 1))
            _nc = ws.cell(_r, 14, round(_row['net'], 2)); _nc.number_format = MONEY
            _nc.font = GAINF if _row['net'] > 0 else LOSSF
            _r += 1

    if _r == 2:
        ws.cell(2, 1, 'NO CUT HELPS ANY SHORT FG.  Every candidate was re-solved and none moved a '
                      'single case to a short FG - they are blocked on supply or timing, not by a '
                      'rival holding their material.  See the Per Cut sheet for what each cut WOULD '
                      'cost you for nothing.')
    _r += 1
    for _txt in (
        'ONE ROW PER TRADE THAT ACTUALLY HAPPENS: "cut THIS WO -> THAT short FG gains N cases".  '
        'Filter column F to a single FG to see everything you could cut to feed it.',
        'Deliberately LONG, not wide: a column per FG would need thousands of columns on live data, '
        'and almost every cell would be empty - a cut only ever reaches the few FGs that share its '
        'components.  A pair with no trade simply has no row.',
        'EACH WO APPEARS TWICE: "1 batch" = the MARGINAL trade (what ONE more batch off this WO buys '
        'you, and what it strands), and "ALL (to zero)" = the MAXIMUM it can ever give.  In between '
        'scales roughly with the batches you cut - dial the exact qty in the viewer to be sure.',
        'COLUMN MEANINGS.  "Makes now" = what the WO is producing today.  "Cases NOT made" = the '
        'production you lose by cutting.  "Its OWN SO fill lost" = the SALES it loses - which is NOT '
        'the same number: a WO can make 800 cs and lose only 200 cs of sales, because the other 600 '
        'were going to stock nobody ordered.  Cutting THAT part is free.',
        'CASCADE.  Cutting a WO frees its components.  Anything no other WO can absorb is STRANDED: '
        '"strands raw" = material left sitting in the warehouse; "strands WIP" = sub-assembly ALREADY '
        'MADE that now has no parent to go into.  Both are real money you are writing off, so they '
        'are subtracted from NET $ alongside the sales you give up.',
        'Each row is PROVEN by a real forward re-solve - so freed material is only credited to a WO '
        'that can actually USE it, on a day it is actually available.',
        'A WO with NO rows here helps NOBODY: its material is the wrong component, or it frees too '
        'late.  Cutting it would be pure loss - see the Per Cut sheet, which lists every candidate.',
        'The plan is already optimal for TOTAL fill, so NET $ is usually negative.  That is expected - '
        'you are choosing WHO to disappoint, and this prices the choice.',
    ):
        ws.cell(_r, 1, _txt); _r += 1

    # -- Sheet 2: PER CUT - every candidate, whether it helped or not, with its full cascade --------
    ws2 = wb.create_sheet('Per Cut')
    c2 = ['CUT this WO', 'its FG', 'Description', 'Batch size (cs)', 'HOW MUCH CUT',
          'Makes now (cs)', 'Cut down to (cs)', 'Cases NOT made',
          'Its OWN sales lost (cs)', 'Its OWN sales lost ($)',
          'Helps how many FGs?', 'TOTAL gained (cs)', 'TOTAL gained ($)',
          'STRANDS raw ($)', 'STRANDS WIP ($)', 'NET $',
          'CASCADE - raw it strands', 'CASCADE - WIP it strands', 'Shares component(s)']
    w2 = [12, 8, 24, 13, 14, 13, 15, 14, 19, 19, 18, 16, 16, 14, 14, 13, 42, 42, 26]
    for _i, (_h, _w) in enumerate(zip(c2, w2), 1):
        _c = ws2.cell(1, _i, _h); _c.font = HDR; _c.fill = BG
        ws2.column_dimensions[_c.column_letter].width = _w
    ws2.freeze_panes = 'D2'
    _r2 = 2
    for _row in _rows:
        _nfg = sum(1 for _g in _row['gain'].values() if _g > 0.5)
        ws2.cell(_r2, 1, _row['wo']); ws2.cell(_r2, 2, _row['fg']); ws2.cell(_r2, 3, _row['desc'])
        ws2.cell(_r2, 4, round(_row['batch'], 1) if _row['batch'] > 0 else None)
        ws2.cell(_r2, 5, _row['level'])
        ws2.cell(_r2, 6, round(_row['feas'], 1))
        ws2.cell(_r2, 7, round(_row['new_uorg'], 1))
        ws2.cell(_r2, 8, round(_row['prod_lost'], 1))
        ws2.cell(_r2, 9, round(_row['lost_cs'], 1)).font = LOSSF
        _l2 = ws2.cell(_r2, 10, round(_row['lost_v'], 2)); _l2.number_format = MONEY; _l2.font = LOSSF
        _nf = ws2.cell(_r2, 11, _nfg)
        _nf.font = GAINF if _nfg else LOSSF
        ws2.cell(_r2, 12, round(_row['gain_cs'], 1)).font = GAINF if _nfg else LOSSF
        ws2.cell(_r2, 13, round(_row['gain_v'], 2)).number_format = MONEY
        ws2.cell(_r2, 14, round(_row['orph_raw_v'], 2)).number_format = MONEY
        ws2.cell(_r2, 15, round(_row['orph_wip_v'], 2)).number_format = MONEY
        _n2 = ws2.cell(_r2, 16, round(_row['net'], 2)); _n2.number_format = MONEY
        _n2.font = GAINF if _row['net'] > 0 else LOSSF
        ws2.cell(_r2, 17, ', '.join(f"{x['item']} {x['qty']:,.0f} (${x['val']:,.0f})"
                                    for x in _row['orph_raw'][:5]) or '-')
        ws2.cell(_r2, 18, ', '.join(f"{x['item']} {x['qty']:,.0f} (${x['val']:,.0f})"
                                    for x in _row['orph_wip'][:5]) or '-')
        ws2.cell(_r2, 19, ', '.join(_row['shares'][:6]))
        _r2 += 1
    if _r2 > 2:
        ws2.auto_filter.ref = f"A1:S{_r2 - 1}"
    _r2 += 1
    ws2.cell(_r2, 1, 'EVERY candidate, whether it helped or not.  "Helps how many FGs? = 0" means '
                     'cutting it is PURE LOSS - it frees material nobody short can use.')

    buf = io.BytesIO(); _wz_save(wb, buf); buf.seek(0)
    from datetime import datetime as _dt3
    return send_file(buf, as_attachment=True,
                     download_name=f'cut_trade_matrix_{_dt3.now().strftime("%Y%m%d_%H%M%S")}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/api/export_so_cuts_excel')
def export_so_cuts_excel():
    """REPORT: "I WANT THIS SO TO FILL - WHAT CAN I CUT?" (user 2026-07-13)

    One row per SHORTED sales order, biggest $ at risk first.  For each: what is CAPPING it, whether a
    cut can help AT ALL, and if so exactly which WOs to cut, what the SO gains, and what it COSTS -
    which other FGs give up how many cases and how many dollars.

    This is NOT an optimization.  The plan is already optimal for TOTAL fill, so every cut here LOSES
    more than it returns; a negative net is CORRECT.  You are choosing to favour one customer and
    paying for it elsewhere, and this prices that choice.

    Each FG is PROVEN with a real forward re-solve: the FG is pinned to the top of every contested
    split and the optimizer re-run.  The WOs that then lose production ARE the cuts.  Cutting a rival
    WITHOUT pinning does nothing - the freed material just returns to the pool and the same ranking
    that starved the SO takes it again.  Often the honest answer is "no cut can help, you are blocked
    on supply/timing" - that is reported too, with WHAT is blocking it.
    """
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    import time as _tm2
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    econ = G.get('fg_econ') or {}

    def _price(_f):
        return float((econ.get(str(_f).strip()) or {}).get('price', 0.0) or 0.0)

    try:
        _lim = max(1, min(int(request.args.get('limit', 8) or 8), 25))
    except (TypeError, ValueError):
        _lim = 8
    try:
        _budget = max(30.0, float(request.args.get('budget', 300) or 300))
    except (TypeError, ValueError):
        _budget = 300.0
    _only_so = str(request.args.get('so', '') or '').strip()      # optional: just ONE order

    # -- every SHORT sales order, worst $ first ---------------------------------------------------
    _sos = []
    for _n in G['nodes']:
        if _n.get('type') != 'SO':
            continue
        _so_num = str(_n.get('so_num', '')).replace('.0', '').strip()
        if _only_so and _so_num != _only_so:
            continue
        _fg  = str(_n.get('fg', '')).strip()
        _ord = float(_n.get('qty', 0) or 0)
        _fil = float(_n.get('filled_qty', 0) or 0)
        _sh  = max(0.0, _ord - _fil)
        if _sh <= 0.5:
            continue
        _sos.append({'so': _so_num, 'fg': _fg, 'ordered': _ord, 'filled': _fil, 'short': _sh,
                     'short_val': _sh * _price(_fg), 'due': str(_n.get('due_dt', '') or '')})
    _sos.sort(key=lambda s: -s['short_val'])
    _sos = _sos[:_lim]

    # One pin re-solve per distinct FG (several SOs can share an FG - do not pay for it twice).
    _plans = {}
    _t0 = _tm2.time()
    for _s in _sos:
        if _s['fg'] in _plans:
            continue
        if _tm2.time() - _t0 > _budget:
            break
        _plans[_s['fg']] = _target_cut_plan(_s['fg'], verify_n=8,
                                            budget=max(20.0, _budget - (_tm2.time() - _t0)))

    wb = Workbook(); ws = wb.active; ws.title = 'SO Fill - What To Cut'
    HDR = Font(bold=True, color='FFFFFF'); BG = PatternFill('solid', fgColor='1A2035')
    SECF = Font(bold=True, color='FFD27A'); BGS = PatternFill('solid', fgColor='2A1A05')
    GOOD = Font(bold=True, color='7ED321'); BAD = Font(color='FF8A80')
    MONEY = '"$"#,##0.00'
    cols = ['SO', 'FG', 'Ordered (cs)', 'Filled (cs)', 'SHORT (cs)', 'Short ($)', 'Capped by',
            'Can a cut help?', 'CUT WO', 'Cut item', 'Was (cs)', 'Cut to (cs)', 'Cases cut',
            'SO gains (cs)', 'Sacrifice (cs)', 'Sacrifice ($)', '$ per case gained', 'Paid by',
            'Diagnosis / what is really blocking it']
    widths = [10, 8, 12, 11, 11, 12, 22, 16, 10, 10, 10, 12, 11, 13, 14, 14, 17, 26, 78]
    for _i, (_h, _w) in enumerate(zip(cols, widths), 1):
        _c = ws.cell(1, _i, _h); _c.font = HDR; _c.fill = BG
        ws.column_dimensions[_c.column_letter].width = _w
    ws.freeze_panes = 'A2'

    _r = 2
    for _s in _sos:
        _p = _plans.get(_s['fg']) or {}
        _capped = ', '.join(f"{b['comp']} ({b.get('cov_pct', 0):.0f}%)"
                            for b in (_p.get('binding') or [])) or '-'
        _cuts = _p.get('cuts') or []
        _gain = float(_p.get('target_gain', 0) or 0)
        _helps = _gain > 0.5                      # it gains; the cut list may legitimately be EMPTY
        _free  = _helps and not _cuts             # gains with nothing cut = idle supply = free fill
        # SO-level cap: this order can never gain more than IT is short, however much the FG gains.
        _so_gain = min(_gain, _s['short'])
        _paid = ', '.join(f"{x['fg']} -{x['cases']:,.0f}cs" for x in (_p.get('paid_by') or [])[:3])

        def _so_cells(_row):
            ws.cell(_row, 1, _s['so']); ws.cell(_row, 2, _s['fg'])
            ws.cell(_row, 3, round(_s['ordered'], 1)); ws.cell(_row, 4, round(_s['filled'], 1))
            _sc = ws.cell(_row, 5, round(_s['short'], 1)); _sc.font = SECF
            ws.cell(_row, 6, round(_s['short_val'], 2)).number_format = MONEY
            ws.cell(_row, 7, _capped)
            _v = ws.cell(_row, 8, 'YES - no cut needed' if _free else
                                  ('YES - cut below' if _helps else 'NO'))
            _v.font = GOOD if _helps else BAD
            for _cc in range(1, 9):
                ws.cell(_row, _cc).fill = BGS

        if _free:                       # gains with NOTHING cut - free fill, no trade to make
            _so_cells(_r)
            ws.cell(_r, 14, round(_so_gain, 1)).font = GOOD
            _d = ws.cell(_r, 19, _p.get('diagnosis') or '')
            _d.alignment = Alignment(wrap_text=True, vertical='top')
            _r += 1
            continue

        if not _helps:
            _so_cells(_r)
            _d = ws.cell(_r, 19, _p.get('diagnosis') or _p.get('note') or
                         'No work order exists for this FG - a cut cannot help; it needs a WO.')
            _d.alignment = Alignment(wrap_text=True, vertical='top')
            _r += 1
            continue

        _first = True
        for _c in _cuts:
            _so_cells(_r) if _first else None
            if _first:
                ws.cell(_r, 14, round(_so_gain, 1)).font = GOOD
                ws.cell(_r, 15, round(float(_p.get('sacrifice_cs', 0) or 0), 1))
                ws.cell(_r, 16, round(float(_p.get('sacrifice_value', 0) or 0), 2)
                        ).number_format = MONEY
                if _p.get('cost_per_case') is not None:
                    ws.cell(_r, 17, round(float(_p['cost_per_case']), 2)).number_format = MONEY
                ws.cell(_r, 18, _paid)
                _dg = ws.cell(_r, 19, _p.get('diagnosis') or '')
                _dg.alignment = Alignment(wrap_text=True, vertical='top')
            ws.cell(_r, 9, _c.get('wo', '')); ws.cell(_r, 10, _c.get('item', ''))
            ws.cell(_r, 11, round(float(_c.get('was', 0) or 0), 1))
            ws.cell(_r, 12, round(float(_c.get('cut_to', 0) or 0), 1))
            ws.cell(_r, 13, round(float(_c.get('cut_cs', 0) or 0), 1))
            _first = False
            _r += 1

    if not _sos:
        ws.cell(2, 1, 'No sales order is short - nothing to redirect supply to.')
    else:
        _r += 1
        for _txt in (
            'SUGGESTION ONLY - the OP never cuts on its own.  Apply a cut with the WO dial.',
            'Every row is PROVEN by a real forward re-solve: the FG is PINNED to the top of every '
            'contested split and the optimizer re-run.  The WOs that then lose production ARE the cuts.',
            'CUTTING A RIVAL WITHOUT PINNING DOES NOTHING - the freed material returns to the pool and '
            'the same ranking that starved this SO takes it straight back.',
            'The plan is ALREADY optimal for TOTAL fill, so every cut here loses more than it returns. '
            'That is expected: you are buying one customer fill with another\'s, and this is the price.',
        ):
            ws.cell(_r, 1, _txt); _r += 1

    buf = io.BytesIO(); _wz_save(wb, buf); buf.seek(0)
    from datetime import datetime as _dt2
    return send_file(buf, as_attachment=True,
                     download_name=f'so_fill_what_to_cut_{_dt2.now().strftime("%Y%m%d_%H%M%S")}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# Excel reports render in plain English.




def _wz_save(wb, buf):
    """Save a workbook to a bytes buffer.  The single save path for every Excel report."""
    wb.save(buf)


@app.route('/api/po_timing')
def po_timing():
    """Summary of all PO nodes grouped by timing status."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    po_nodes = [n for n in G['nodes'] if n['type'] == 'PO']
    return jsonify({
        'on_time':   [n for n in po_nodes if n.get('timing') == 'ON_TIME'],
        'partial':   [n for n in po_nodes if n.get('timing') == 'PARTIAL'],
        'too_late':  [n for n in po_nodes if n.get('timing') == 'TOO_LATE'],
        'unknown':   [n for n in po_nodes if n.get('timing') == 'UNKNOWN'],
        'total':     len(po_nodes),
    })


@app.route('/api/reload')
def reload_graph():
    """Reload graph.json without restarting the server."""
    global _sim_state, _sim_ledger, _sim_actions, _sim_inv_balance
    global _run1_state, _run2_state, _run3_state, _run4_state
    global _run2_cuts, _run3_dials, _run4_redials
    try:
        load_graph()
        _sim_state = None; _sim_ledger = {}; _sim_actions = []; _sim_inv_balance = {}
        _sim_wo_consumption = {}; _sim_wipwo_consumption = {}; _sim_so_st = {}
        _run1_state = _run2_state = _run3_state = _run4_state = None
        _run2_cuts = []; _run3_dials = []; _run4_redials = []
        try:                                     # a fresh solve = new state.pkl -> drop the re-solve caches
            _wo_forward_cache.clear(); _wo_chain_cache.clear()
        except Exception:
            pass
        return jsonify({'ok': True, 'nodes': len(G['nodes']), 'edges': len(G['edges'])})
    except Exception as e:
        return jsonify({'error': str(e)}), 500


# ============================================================================
#  BRAIN ANALYTICS  (baked into this copy only — connectomics overlay)
#  Computes community modules + bottleneck cliques from the SAME graph this API
#  serves, using the frobozz_brain_analytics/brain package. Cached after the
#  first (~15s) call. Keyed by the same node ids the viewer already uses.
# ============================================================================
_BRAIN_CACHE = None


@app.route('/api/brain')
def api_brain():
    global _BRAIN_CACHE
    if _BRAIN_CACHE is not None:
        return jsonify(_BRAIN_CACHE)
    try:
        import sys as _s
        _s.path.insert(0, os.path.abspath(os.path.join(HERE, '..')))
        from brain import loader as _bl, communities as _bc, higher_order as _bh
        _data = _bl.load_json(DATA_FILE)
        _ei, _es, _nv = _bl.load_exclusions(_data, _bl._default_extra_path())
        _C, _bip, _labels, _cont, _excl = _bl.build_competition(
            _data, excl_items=_ei, excl_substrs=_es, never_substrs=_nv, rarity=True)
        _part, _mod, _method = _bc.detect(_C)
        _cliques = _bh.bottleneck_cliques(_C, _labels, min_size=3, top_n=25)
        _cm = {}
        for _r, _cl in enumerate(_cliques):
            for _m in _cl.get('member_ids', []):
                _cm.setdefault(_m, []).append(_r)
        _summ = _bc.summarize(_C, _part, _labels, top_n=200)
        # Per-module contended-component sets + inter-module competition links, so
        # the Brain Map can lay the modules out as lobes and show "N work orders
        # fighting over M components".
        from collections import defaultdict as _dd
        _mcomp = _dd(set)
        _mlink = _dd(float)
        for _u, _v, _d in _C.edges(data=True):
            _cu = _part.get(_u)
            _cv = _part.get(_v)
            if _cu is None or _cv is None:
                continue
            if _cu == _cv:
                for _bo in _d.get('bottlenecks', []):
                    _mcomp[_cu].add(_bo)
            else:
                _mlink[(_cu, _cv) if _cu < _cv else (_cv, _cu)] += _d.get('weight', 1.0)
        _module_links = [{'a': _a, 'b': _b2, 'w': round(_w, 2)}
                         for (_a, _b2), _w in sorted(_mlink.items(), key=lambda kv: -kv[1])[:600]]
        _cl_lab = {}
        for _co in _summ:
            _cid = _co['community']
            _b = _co['top_bottlenecks'][0]['label'] if _co['top_bottlenecks'] else ''
            _cl_lab[str(_cid)] = {'size': _co['size'], 'top_bottleneck': _b,
                                  'fg': _co.get('fg_work_orders', 0),
                                  'wip': _co.get('wip_work_orders', 0),
                                  'components': len(_mcomp.get(_cid, ())),
                                  'bottlenecks': [x['label'] for x in _co.get('top_bottlenecks', [])[:6]]}
        try:
            from brain import spectral as _bs
            _sp = _bs.spectral(_C, k=6)
            _spec = None if 'coords' not in _sp else {
                'algebraic_connectivity': _sp['algebraic_connectivity'],
                'component_size': _sp['component_size'],
                'node_value': {nid: c[0] for nid, c in _sp['coords'].items()},
            }
        except Exception:
            _spec = None
        _BRAIN_CACHE = {
            'method': _method,
            'num_communities': len(set(_part.values())) if _part else 0,
            'modularity': round(_mod, 4),
            'node_community': _part,
            'clique_members': _cm,
            'community_labels': _cl_lab,
            'module_links': _module_links,
            'contended_suppliers': len(_cont),
            'excluded_suppliers': list(_excl.values())[:40],
            'spectral': _spec,
        }
        return jsonify(_BRAIN_CACHE)
    except Exception as _e:
        import traceback as _tb
        return jsonify({'error': str(_e), 'trace': _tb.format_exc()[-1200:]}), 500


@app.route('/api/brain/reset')
def api_brain_reset():
    global _BRAIN_CACHE
    _BRAIN_CACHE = None
    return jsonify({'ok': True, 'msg': 'brain cache cleared; next /api/brain recomputes'})


@app.route('/api/lesion')
def api_lesion():
    """Knock out a supplier and return the downstream damage + the killed work-order ids
    (so the viewer can highlight them).  ?target=<item code or ingredient name>."""
    q = (request.args.get('target') or '').strip()
    if not q:
        return jsonify({'error': 'pass ?target=<item code or ingredient name>'}), 400
    try:
        import sys as _s
        _s.path.insert(0, os.path.abspath(os.path.join(HERE, '..')))
        from brain import loader as _bl, lesion as _bx
        _data = _bl.load_json(DATA_FILE)
        _cm = None
        _cmp = os.path.abspath(os.path.join(HERE, '..', 'output', 'community_map.json'))
        if os.path.exists(_cmp):
            try:
                _cm = json.load(open(_cmp, encoding='utf-8'))
            except Exception:
                _cm = None
        _t = _bx.resolve_targets(_data, q)
        if not _t:
            return jsonify({'error': "no supplier matched '%s'" % q, 'killed_ids': []}), 404
        return jsonify(_bx.lesion(_data, _t, _cm))
    except Exception as _e:
        import traceback as _tb
        return jsonify({'error': str(_e), 'trace': _tb.format_exc()[-1200:]}), 500


# ============================================================================
#  INFLUENCE CLUSTERING + MULTI-FG TRACE  (tightened, multi-constraint, pruned)
# ============================================================================
_BRAIN_DATA = None
_INFLUENCE_CACHE = {}
_FLOW_WEB_CACHE = {}


def _brain_data():
    """Load + cache the raw solved JSON once (the brain package works on the raw
    node/edge lists, not the API's internal G)."""
    global _BRAIN_DATA
    if _BRAIN_DATA is None:
        import sys as _s
        _s.path.insert(0, os.path.abspath(os.path.join(HERE, '..')))
        from brain import loader as _bl
        _BRAIN_DATA = _bl.load_json(DATA_FILE)
    return _BRAIN_DATA


_BRAIN_DATA_COMMITTED = {'ver': None, 'data': None}


def _brain_data_committed():
    """The raw solved JSON with the CURRENTLY-ACCEPTED cut state overlaid onto each node's
    feasibility, so the 3D influence / flow views color + value every node by the post-cut
    state - the SAME combined accepted-cut state the 2D graph shows via _committed_vals
    (user 2026-09-10: "all currently accepted cuts should be reflected on BOTH graphs -
    colors, values, everything").  Every 3D node's color/value ultimately derives from its
    node's feas_pct (see brain/influence.py: build_influence / flow_web / flow_cut / multi_chain
    all read n['feas_pct']), so overlaying that one field propagates the cuts to every 3D path.

    NON-MUTATING: builds a shallow copy of the node list with per-node dict copies for the few
    nodes a cut touched; the cached raw _brain_data() and the real G node dicts are untouched.
    Returns the plain raw data (same object) when nothing is committed.  Cached by _commit_version."""
    base = _brain_data()
    if not (_graph_committed and _committed_vals):
        return base
    if (_BRAIN_DATA_COMMITTED.get('ver') == _commit_version
            and _BRAIN_DATA_COMMITTED.get('data') is not None):
        return _BRAIN_DATA_COMMITTED['data']
    _new_nodes = []
    for n in base.get('nodes', []):
        cv = _committed_vals.get(n.get('id'))
        if cv and any(k in cv for k in ('feas_pct', 'qty_feasible', 'qty_planned', 'status')):
            n2 = dict(n)
            # 3D feasibility = the committed feasible qty as a % of the ORIGINAL demand (the raw,
            # pre-cut planned qty), NOT of the reduced plan.  So a cut FG visibly drops (100% -> 50%)
            # and a gainer visibly rises - the SAME "% of original demand met" convention the flow-web
            # cut preview + accepted-cut persistence already use (after = feasible / original plan).
            # Without this a cut-to-half FG would still read 100% (fully feasible at its smaller plan)
            # and the cut would be invisible on both 3D views (user 2026-09-10).
            _fq = cv.get('qty_feasible')
            _op = float(n.get('qty_planned') or 0)      # ORIGINAL planned (raw node, never mutated)
            if _fq is not None and _op > 0.5:
                n2['feas_pct'] = round(max(0.0, min(100.0, 100.0 * float(_fq) / _op)), 1)
            elif cv.get('feas_pct') is not None:
                n2['feas_pct'] = cv['feas_pct']
            for _k in ('qty_feasible', 'qty_planned', 'status'):
                if cv.get(_k) is not None:
                    n2[_k] = cv[_k]
            _new_nodes.append(n2)
        else:
            _new_nodes.append(n)
    data2 = dict(base)
    data2['nodes'] = _new_nodes
    _BRAIN_DATA_COMMITTED['ver'] = _commit_version
    _BRAIN_DATA_COMMITTED['data'] = data2
    return data2


@app.route('/api/influence')
def api_influence():
    """Competitive-influence clustering: only genuinely binding constraints, edges
    require >=2 shared constraints, weighted by lambda x contested volume, pruned to a
    backbone. Params: mode(strict|balanced|loose), min_shared, keep_per_node, oversub_min,
    fg_only."""
    try:
        import sys as _s
        _s.path.insert(0, os.path.abspath(os.path.join(HERE, '..')))
        from brain import influence as _bi
        mode = (request.args.get('mode') or 'balanced').lower()
        try:
            min_shared = max(2, int(request.args.get('min_shared', 2)))
        except Exception:
            min_shared = 2
        try:
            keep = max(2, int(request.args.get('keep_per_node', 10)))
        except Exception:
            keep = 10
        try:
            osm = float(request.args.get('oversub_min', 0.25))
        except Exception:
            osm = 0.25
        fom = (request.args.get('fg_only', '0') in ('1', 'true', 'yes'))
        key = (_commit_version, mode, min_shared, keep, round(osm, 3), fom)
        if key in _INFLUENCE_CACHE:
            return jsonify(_INFLUENCE_CACHE[key])
        R = _bi.build_influence(_brain_data_committed(), mode=mode, oversub_min=osm,
                                min_shared=min_shared, keep_per_node=keep, fg_only_members=fom)
        _INFLUENCE_CACHE[key] = R
        return jsonify(R)
    except Exception as _e:
        import traceback as _tb
        return jsonify({'error': str(_e), 'trace': _tb.format_exc()[-1500:]}), 500


@app.route('/api/multi_chain')
def api_multi_chain():
    """Union upstream supply subgraph of several FGs, annotated (reached_by / shared /
    is_binding / is_fork) for the multi-FG traced-chain view.  Param: fgs=id1,id2,..."""
    try:
        import sys as _s
        _s.path.insert(0, os.path.abspath(os.path.join(HERE, '..')))
        from brain import influence as _bi
        raw = request.args.get('fgs') or ''
        fg_ids = [x.strip() for x in raw.split(',') if x.strip()]
        if not fg_ids:
            return jsonify({'error': 'pass ?fgs=id1,id2,...'}), 400
        return jsonify(_bi.multi_chain(_brain_data_committed(), fg_ids))
    except Exception as _e:
        import traceback as _tb
        return jsonify({'error': str(_e), 'trace': _tb.format_exc()[-1500:]}), 500


@app.route('/api/cross_impact')
def api_cross_impact():
    """Quantity cross-impact for the multi-FG trace: change ONE selected FG's planned
    quantity and RE-SOLVE the real optimizer (isolated -- no global what-if state), then
    report every selected FG's feasibility before->after. They move because they share
    scarce constraints. This is a real forward re-solve, not an estimate.
    Params: fgs=id1,id2,..., target=fgId, factor=<mult> (or qty=<new planned>)."""
    import subprocess as _sp, tempfile as _tf, shutil as _sh, json as _json, sys as _sys, time as _time
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    ni = G['_node_index']
    fgs = [x.strip() for x in (request.args.get('fgs') or '').split(',') if x.strip()]
    target = (request.args.get('target') or '').strip()
    if not fgs or not target:
        return jsonify({'error': 'pass fgs=id1,id2,... & target=fgId'}), 400
    tnode = ni.get(target)
    if not tnode:
        return jsonify({'error': 'target not found: %s' % target}), 404

    def _numf(v):
        try:
            return float(v)
        except (TypeError, ValueError):
            return 0.0

    def _wo_of(nid):
        nd = ni.get(nid, {})
        wo = str(nd.get('wo_num', '')).replace('.0', '').strip()
        if not wo and nid.startswith('FGWO_'):
            wo = nid.split('_')[-1]
        return wo

    def _lbl(nd, nid):
        return (nd.get('desc') or nd.get('label') or nid)

    planned_t = _numf(tnode.get('qty_planned'))
    if request.args.get('qty') not in (None, ''):
        new_qty = _numf(request.args.get('qty'))
        factor = (new_qty / planned_t) if planned_t > 0 else 0.0
    else:
        try:
            factor = float(request.args.get('factor', 0.5))
        except (TypeError, ValueError):
            factor = 0.5
        new_qty = round(planned_t * factor, 3)
    two = _wo_of(target)
    if not two:
        return jsonify({'error': 'target FG has no WO number'}), 400

    op_script = os.path.join(HERE, 'Frobozz OP 1.py')
    state_pkl = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')
    # PKL present -> real forward re-solve (exact). PKL missing -> graph-only ESTIMATE
    # (directional; freed volumes exact; magnitude a conservative floor). User rule
    # (2026-08-12): use the pkl whenever it exists, only estimate when it is missing.
    if not os.path.exists(op_script) or not os.path.exists(state_pkl):
        try:
            import sys as _s2
            _s2.path.insert(0, os.path.abspath(os.path.join(HERE, '..')))
            from brain import estimate as _est
            R = _est.estimate_cross_impact(_brain_data_committed(), fgs, target, factor)
            if R.get('error'):
                return jsonify(R), 400
            return jsonify(R)
        except Exception as _e:
            import traceback as _tb
            return jsonify({'error': str(_e), 'trace': _tb.format_exc()[-1500:]}), 500

    tmpd = _tf.mkdtemp(prefix='xi_')
    t0 = _time.time()
    try:
        ov_path = os.path.join(tmpd, 'ov.json')
        delta_path = os.path.join(tmpd, 'delta.json')
        scn_pkl = os.path.join(tmpd, 'scn.pkl')
        with open(ov_path, 'w', encoding='utf-8') as f:
            _json.dump({'wo_uorg': {two: new_qty}, 'force_available': [], 'create_wo': []}, f)
        _env = dict(os.environ)
        _env['OFFLINE'] = '1'
        proc = _sp.run([_sys.executable, op_script, '--scenario', state_pkl,
                        '--snapshot', scn_pkl, '--overrides', ov_path, '--out', delta_path],
                       capture_output=True, text=True, timeout=180, env=_env)
        if not os.path.exists(delta_path):
            return jsonify({'error': 'recompute produced no delta',
                            'stderr': (proc.stderr or '')[-1500:]}), 500
        with open(delta_path, 'r', encoding='utf-8') as f:
            delta = _json.load(f)
    except _sp.TimeoutExpired:
        return jsonify({'error': 'recompute timed out'}), 504
    finally:
        _sh.rmtree(tmpd, ignore_errors=True)

    wo_delta = {}
    for wd in delta.get('wo_deltas', []):
        wo_delta[str(wd.get('wo', '')).replace('.0', '').strip()] = wd

    results = []
    for fid in fgs:
        nd = ni.get(fid)
        if not nd:
            continue
        wo = _wo_of(fid)
        planned = _numf(nd.get('qty_planned'))
        base_feasible = _numf(nd.get('qty_feasible'))
        wd = wo_delta.get(wo)
        before = _numf(wd['before']) if wd else base_feasible
        after = _numf(wd['after']) if wd else base_feasible
        bf = (100.0 * before / planned) if planned > 0 else 0.0
        af = (100.0 * after / planned) if planned > 0 else 0.0
        results.append({'id': fid, 'label': _lbl(nd, fid), 'wo': wo,
                        'planned': round(planned, 1),
                        'before_qty': round(before, 1), 'after_qty': round(after, 1),
                        'before_feas': round(bf, 1), 'after_feas': round(af, 1),
                        'delta_feas': round(af - bf, 1), 'is_target': (fid == target)})
    # the constraints that freed/tightened (the coupling mechanism), most-freed first
    freed = []
    for cd in sorted(delta.get('comp_deltas', []), key=lambda d: -abs(_numf(d.get('freed', 0))))[:8]:
        freed.append({'comp': cd.get('comp'), 'kind': cd.get('kind'),
                      'freed': round(_numf(cd.get('freed', 0)), 1),
                      'reconsumed': round(_numf(cd.get('reconsumed', 0)), 1),
                      'to_fgs': (cd.get('to_fgs') or [])[:6]})

    return jsonify({'ok': True, 'estimated': False, 'target': target, 'target_wo': two,
                    'target_planned': round(planned_t, 1), 'new_qty': round(new_qty, 1),
                    'results': results, 'freed': freed,
                    'elapsed_s': round(_time.time() - t0, 1)})


@app.route('/api/influence_web')
def api_influence_web():
    """Simplified influence web for the 3D trace: shared hubs (materials feeding >=2 of the
    selected FGs) + FG<->hub links + a per-FG orphan catch-all.  Param: fgs=id1,id2,..."""
    try:
        import sys as _s
        _s.path.insert(0, os.path.abspath(os.path.join(HERE, '..')))
        from brain import influence as _bi
        raw = request.args.get('fgs') or ''
        fg_ids = [x.strip() for x in raw.split(',') if x.strip()]
        if not fg_ids:
            return jsonify({'error': 'pass ?fgs=id1,id2,...'}), 400
        return jsonify(_bi.influence_web(_brain_data_committed(), fg_ids))
    except Exception as _e:
        import traceback as _tb
        return jsonify({'error': str(_e), 'trace': _tb.format_exc()[-1500:]}), 500


@app.route('/api/flow_web')
def api_flow_web():
    """The FLOW network for the 3D trace: components -> WIP WOs -> FG WOs, base flow on every
    edge.  Param: fgs=id1,id2,..."""
    try:
        import sys as _s
        _s.path.insert(0, os.path.abspath(os.path.join(HERE, '..')))
        from brain import influence as _bi
        raw = request.args.get('fgs') or ''
        fg_ids = [x.strip() for x in raw.split(',') if x.strip()]
        if not fg_ids:
            return jsonify({'error': 'pass ?fgs=id1,id2,...'}), 400
        _k = (_commit_version,) + tuple(sorted(fg_ids))
        if _k not in _FLOW_WEB_CACHE:
            _FLOW_WEB_CACHE[_k] = _bi.flow_web(_brain_data_committed(), fg_ids)
        return jsonify(_FLOW_WEB_CACHE[_k])
    except Exception as _e:
        import traceback as _tb
        return jsonify({'error': str(_e), 'trace': _tb.format_exc()[-1500:]}), 500


@app.route('/api/flow_cut')
def api_flow_cut():
    """Simulate a cut on one FG and return the per-edge flow deltas (green gained / red released)
    that route through the web.  Params: fgs=id1,id2,..., target=fgId, factor=<0..1> (default 0)."""
    try:
        import sys as _s
        _s.path.insert(0, os.path.abspath(os.path.join(HERE, '..')))
        from brain import influence as _bi
        fg_ids = [x.strip() for x in (request.args.get('fgs') or '').split(',') if x.strip()]
        target = (request.args.get('target') or '').strip()
        if not fg_ids or not target:
            return jsonify({'error': 'pass fgs=id1,id2,... & target=fgId'}), 400
        try:
            factor = float(request.args.get('factor', 0))
        except (TypeError, ValueError):
            factor = 0.0
        factor = max(0.0, min(1.0, factor))
        _web = _FLOW_WEB_CACHE.get((_commit_version,) + tuple(sorted(fg_ids)))
        res = _bi.flow_cut(_brain_data_committed(), fg_ids, target, factor, web=_web)
        # Target meta so the 3D view can ACCEPT this cut into the shared set (needs the ABSOLUTE new qty).
        try:
            _tn = G['_node_index'].get(target, {}) if G else {}
            _tp = float(_tn.get('qty_planned') or 0)
            _tw = str(_tn.get('wo_num', '')).replace('.0', '').strip() or (target.split('_')[-1] if target.startswith('FGWO_') else '')
            res['target_wo'] = _tw
            res['target_planned'] = round(_tp, 1)
            res['target_new_qty'] = round(_tp * factor, 1)
            res['target_label'] = _tn.get('desc') or _tn.get('label') or target
        except Exception:
            pass

        # EXACT overlay (user 2026-09-09): when a solver snapshot (optimizer_state.pkl) is present,
        # recompute the per-FG before->after, the orphans, AND the edge arrows from a REAL forward
        # re-solve (the same machinery the sweep/2D what-if use) instead of the first-order estimate,
        # so the whole cut cascade is the ACTUAL one.  Best-effort: any failure leaves the estimate
        # result untouched.  No pkl (e.g. the anonymized json) -> the graph estimate (arrows + numbers).
        try:
            state_pkl = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')
            op_script = os.path.join(HERE, 'Frobozz OP 1.py')
            if G and os.path.exists(state_pkl) and os.path.exists(op_script):
                ni = G['_node_index']

                def _numf(v):
                    try:
                        return float(v)
                    except (TypeError, ValueError):
                        return 0.0

                def _wo_of(nid):
                    nd = ni.get(nid, {})
                    wo = str(nd.get('wo_num', '')).replace('.0', '').strip()
                    if not wo and nid.startswith('FGWO_'):
                        wo = nid.split('_')[-1]
                    return wo

                two = _wo_of(target)
                planned_t = _numf(ni.get(target, {}).get('qty_planned'))
                if two and planned_t > 0:
                    # COMBINE with the shared accepted-cut set (user 2026-09-09): the re-solve stacks
                    # every already-accepted cut PLUS this target, so the 3D preview shows the true
                    # combined end result (original -> all cuts), consistent with the 2D view + Excel.
                    delta = _scenario_delta(wo_uorg=dict(_whatif_overrides, **{two: round(planned_t * factor, 3)}))
                    if delta and not delta.get('error'):
                        wod = {}
                        for wd in (delta.get('wo_deltas') or []):
                            wod[str(wd.get('wo', '')).replace('.0', '').strip()] = wd
                        fg_feas = []
                        for fid in fg_ids:
                            nd = ni.get(fid)
                            if not nd:
                                continue
                            pl = _numf(nd.get('qty_planned'))
                            if pl <= 0:
                                continue
                            # 'before' = the CURRENT accepted-cut state (what both graphs already show),
                            # not the untouched baseline - so this preview's before->after is THIS new
                            # cut's incremental effect stacked on the cuts already accepted (user 2026-09-10).
                            _cvb = _committed_vals.get(fid) if _graph_committed else None
                            before = _numf(_cvb.get('feas_pct')) if (_cvb and _cvb.get('feas_pct') is not None) \
                                     else _numf(nd.get('feas_pct'))
                            wd = wod.get(_wo_of(fid))
                            after = round(100.0 * _numf(wd.get('after')) / pl, 1) if wd else round(before, 1)
                            after = max(0.0, min(100.0, after))
                            if fid != target and abs(after - before) < 0.05:
                                continue
                            fg_feas.append({'id': fid, 'label': nd.get('desc') or nd.get('label') or fid,
                                            'before': round(before, 1), 'after': after,
                                            'dpts': round(after - before, 1), 'is_target': (fid == target)})
                        fg_feas.sort(key=lambda z: (z['is_target'], -z['dpts']))
                        orphans = []
                        for cd in (delta.get('comp_deltas') or []):
                            oq = _numf(cd.get('orphan'))
                            if oq > 0.5:
                                _cm = str(cd.get('comp', '')).strip()
                                _lbl = _cm
                                _rn = ni.get('RAW_' + _cm)
                                if _rn:
                                    _lbl = _rn.get('desc') or _rn.get('label') or _cm
                                orphans.append({'id': _cm, 'label': _lbl, 'qty': round(oq, 1)})
                        orphans.sort(key=lambda z: -z['qty'])
                        res['fg_feas'] = fg_feas
                        res['orphans'] = orphans[:15]
                        res['orphaned'] = round(sum(o['qty'] for o in orphans), 1)
                        # Fix 1 (user 2026-09-09): draw the ARROWS from the real re-solve too, not the
                        # estimate.  Each web edge's flow delta = the change in the DST WO's production x
                        # the per-unit need on that edge - so a cut WO's inputs go red (released) and a
                        # gainer WO's inputs go green (pulled more), straight from the pkl cascade.
                        _webx = _web or _bi.flow_web(_brain_data_committed(), fg_ids)
                        _ex = []
                        for _e in (_webx.get('edges') or []):
                            _wd = wod.get(_wo_of(_e.get('dst')))
                            _pl = _numf(ni.get(_e.get('dst'), {}).get('qty_planned'))
                            if not _wd or _pl <= 0:
                                continue
                            _ed = (_numf(_wd.get('after')) - _numf(_wd.get('before'))) / _pl * _numf(_e.get('need'))
                            if abs(_ed) > 1.0:
                                _ex.append({'src': _e.get('src'), 'dst': _e.get('dst'),
                                            'delta': round(_ed, 1), 'base': round(_numf(_e.get('flow')), 1)})
                        if _ex:
                            res['edges'] = _ex
                            res['redirected'] = round(sum(_x['delta'] for _x in _ex if _x['delta'] > 0), 1)
                            res['cut_qty'] = round(sum(-_x['delta'] for _x in _ex if _x['delta'] < 0), 1)
                        res['exact'] = True
        except Exception:
            pass   # exact overlay is best-effort; the estimate result still stands
        res.setdefault('exact', False)
        return jsonify(res)
    except Exception as _e:
        import traceback as _tb
        return jsonify({'error': str(_e), 'trace': _tb.format_exc()[-1500:]}), 500


@app.route('/api/cross_impact_sweep')
def api_cross_impact_sweep():
    """Sweep a cut on `target` from 0 -> full; return the response curve + breakpoints so the
    slider can scrub it and mark where cutting stops helping (orphans start) and where the next
    FG engages.  PKL present -> EXACT (a real re-solve at each level, exact case counts + real
    orphans).  PKL absent -> graph-only ESTIMATE (instant).  Params: fgs=, target=, steps=."""
    if not G:
        return jsonify({'error': 'graph not loaded'}), 500
    ni = G['_node_index']
    fgs = [x.strip() for x in (request.args.get('fgs') or '').split(',') if x.strip()]
    target = (request.args.get('target') or '').strip()
    if not fgs or not target or target not in ni:
        return jsonify({'error': 'pass fgs=id1,id2,... & target=fgId'}), 400

    def _numf(v):
        try:
            return float(v)
        except (TypeError, ValueError):
            return 0.0

    def _wo_of(nid):
        nd = ni.get(nid, {})
        wo = str(nd.get('wo_num', '')).replace('.0', '').strip()
        if not wo and nid.startswith('FGWO_'):
            wo = nid.split('_')[-1]
        return wo

    def _lbl(nid):
        nd = ni.get(nid, {})
        return nd.get('desc') or nd.get('label') or nid

    planned_t = _numf(ni[target].get('qty_planned'))
    two = _wo_of(target)
    fg_meta, fg_ids = [], []
    for f in fgs:
        nd = ni.get(f)
        if not nd:
            continue
        pl = _numf(nd.get('qty_planned'))
        fg_meta.append({'id': f, 'wo': _wo_of(f), 'label': _lbl(f), 'planned': round(pl, 1),
                        'feas0': round(100.0 * _numf(nd.get('qty_feasible')) / pl, 1) if pl > 0 else 0.0,
                        'is_target': (f == target)})
        fg_ids.append(f)

    op_script = os.path.join(HERE, 'Frobozz OP 1.py')
    state_pkl = os.path.join(os.path.dirname(DATA_FILE), 'optimizer_state.pkl')

    if os.path.exists(op_script) and os.path.exists(state_pkl):
        # ---- EXACT: a real forward re-solve at each cut level -------------------
        try:
            steps = max(6, min(24, int(request.args.get('steps', 12))))
        except (TypeError, ValueError):
            steps = 12
        plan_by = {m['id']: m['planned'] for m in fg_meta}
        base_feasible = {m['id']: _numf(ni[m['id']].get('qty_feasible')) for m in fg_meta}
        curve = []
        for i in range(steps + 1):
            factor = 1.0 - (i / steps)
            delta = _scenario_delta(wo_uorg={two: round(planned_t * factor, 3)})
            if delta is None:
                break
            wod = {}
            for wd in (delta.get('wo_deltas') or []):
                wod[str(wd.get('wo', '')).replace('.0', '').strip()] = wd
            fills = {}
            for m in fg_meta:
                wd = wod.get(m['wo'])
                after = _numf(wd.get('after')) if wd else base_feasible[m['id']]
                pl = plan_by[m['id']]
                fills[m['id']] = round(100.0 * after / pl, 1) if pl > 0 else 0.0
            orphan = sum(_numf(cd.get('orphan')) for cd in (delta.get('comp_deltas') or []))
            curve.append({'factor': round(factor, 4), 'cut_cases': round(planned_t * (1.0 - factor), 1),
                          'fills': fills, 'orphan': round(orphan, 1)})
        if len(curve) >= 2:
            import sys as _s3
            _s3.path.insert(0, os.path.abspath(os.path.join(HERE, '..')))
            from brain.estimate import _detect_breaks, recommend_cut
            breaks = _detect_breaks(curve, fg_ids, target, planned_t)
            for k in range(1, len(curve)):
                if curve[k]['orphan'] > 1.0 and curve[k - 1]['orphan'] <= 1.0:
                    breaks.append({'fg': None, 'kind': 'orphan_onset',
                                   'cut_cases': curve[k - 1]['cut_cases'],
                                   'orphan_at': curve[k]['cut_cases'], 'orphan': curve[k]['orphan']})
                    break
            _rc, _rr = recommend_cut(curve, breaks)
            return jsonify({'ok': True, 'estimated': False, 'target': target, 'target_wo': two,
                            'target_planned': round(planned_t, 1), 'fgs': fg_meta,
                            'curve': curve, 'breaks': breaks,
                            'recommended_cut': _rc, 'recommended_reason': _rr})
        # re-solve produced nothing usable -> fall through to the estimate

    # ---- ESTIMATE (no pkl, or re-solve unavailable) --------------------------
    try:
        import sys as _s4
        _s4.path.insert(0, os.path.abspath(os.path.join(HERE, '..')))
        from brain import estimate as _est
        try:
            steps = max(8, min(48, int(request.args.get('steps', 24))))
        except (TypeError, ValueError):
            steps = 24
        R = _est.sweep_cross_impact(_brain_data_committed(), fg_ids, target, steps=steps)
        if R.get('error'):
            return jsonify(R), 400
        return jsonify(R)
    except Exception as _e:
        import traceback as _tb
        return jsonify({'error': str(_e), 'trace': _tb.format_exc()[-1500:]}), 500


if __name__ == '__main__':
    if not os.path.exists(DATA_FILE):
        print(f'ERROR: optimizer_graph.json not found.')
        print(f'Searched: {DATA_FILE}')
        print()
        print('Options:')
        print('  1. Put graph_api.py in the same folder as optimizer_graph.json')
        print('  2. Pass the folder path:  python graph_api.py "C:\\path\\to\\folder"')
        print('  3. Run OP_Flat.py first to generate optimizer_graph.json')
        raise SystemExit(1)
    print(f'Loading {DATA_FILE} ...')
    load_graph()
    print(f'  Graph file:   {DATA_FILE}')
    print(f'  Serving HTML from: {HERE}')
    print(f'  graph_viewer.html exists: {os.path.exists(os.path.join(HERE, "graph_viewer.html"))}')
    print(f'  Files in that folder:')
    try:
        for f in os.listdir(HERE):
            if f.endswith(('.html','.py','.json','.bat')):
                print(f'    {f}')
    except: pass
    ensure_cytoscape()
    print(f'\nServer running at http://localhost:8791')
    print('Open that URL in Chrome, Edge, or Firefox.')
    print('Press Ctrl+C to stop.\n')

    # Suppress the flood of 400 errors from HTTPS/TLS handshake attempts
    # hitting this plain HTTP server. These come from browser security scanners,
    # proxies, or extensions trying SSL on every port. Harmless but noisy.
    import logging
    _wz_log = logging.getLogger('werkzeug')

    class _NoTLSFilter(logging.Filter):
        def filter(self, record):
            msg = record.getMessage()
            # Drop log lines for requests that are clearly TLS ClientHello garbage
            # They always produce "Bad request version" or "Bad request syntax"
            # and the raw bytes start with \x16\x03 (TLS handshake record)
            if 'Bad request version' in msg or 'Bad request syntax' in msg:
                return False
            if '\\x16\\x03' in msg or '\x16\x03' in msg:
                return False
            return True

    _wz_log.addFilter(_NoTLSFilter())

    # Threaded Flask dev server - fast, and it handles a single planner's concurrency fine (verified
    # 16 concurrent requests in ~4s).  The "Failed to fetch" errors traced to the SERVER being STOPPED
    # (its console closed), NOT the dev server choking - so waitress only added latency without benefit
    # and was reverted to keep the historical "graph in seconds" speed (user 2026-09-09).
    app.run(host='0.0.0.0', port=8791, debug=False, threaded=True)
