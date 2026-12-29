"""Graph-only cross-impact ESTIMATE + sensitivity SWEEP  (no re-solve / pkl needed).

When there is no solver snapshot to re-solve from -- e.g. a graph smuggled without its
.pkl -- estimate what a cut does directly from the allocation data the graph ALREADY
carries: each order's need & got per supplier, the pools, and FG priority (`pressure`).

Two entry points:
  * estimate_cross_impact(...)  -- one cut level -> per-FG before/after feas.
  * sweep_cross_impact(...)     -- sweep the cut from 0 -> full and return the whole
                                   piecewise-linear RESPONSE CURVE + the BREAKPOINTS
                                   (where a short order saturates = "cutting more stops
                                   helping", and where the next order first engages =
                                   "cuts start filling another FG"). This drives the
                                   live cut-slider path view.

FIRST-ORDER model: conservation on the scarce pools + Liebig min-law + the solver's
priority order (`pressure`), with a one-hop WIP apportionment. It is NOT the full
solver (no whole-batch rounding, no deep multi-hop cascade), so the SHAPE and ORDER of
the response are meaningful but exact breakpoint positions are approximate. Labeled as
an estimate wherever shown; validated against the real re-solve where both exist.
"""
from collections import defaultdict

from . import schema as S
from .influence import binding_constraints


def _num(v):
    return S.num(v)


def _footprints_ng(data, B, out, nodes):
    """consumer_id -> {constraint_id: [need, got]} with a 1-hop WIP apportionment."""
    direct = defaultdict(lambda: defaultdict(lambda: [0.0, 0.0]))
    for sid, oe in out.items():
        if sid not in B:
            continue
        for e in oe:
            d = direct[e["target"]][sid]
            d[0] += S.edge_need(e)
            d[1] += S.edge_got(e)

    wip_to_fg = defaultdict(list)
    wip_out_need = defaultdict(float)
    for e in data.get("edges", []):
        s, t = e.get("source"), e.get("target")
        if s in nodes and t in nodes and nodes[s].get("type") == "WIP_WO" \
                and nodes[t].get("type") == "FG_WO":
            nd = S.edge_need(e)
            wip_to_fg[s].append((t, nd))
            wip_out_need[s] += nd

    foot = {}
    for cons, dd in direct.items():
        foot[cons] = {c: [v[0], v[1]] for c, v in dd.items()}

    for wid, fgs in wip_to_fg.items():
        wdirect = direct.get(wid)
        wscarce = wid in B
        tot = wip_out_need.get(wid, 0.0)
        wfill = (_num(nodes[wid].get("feas_pct")) / 100.0) if nodes[wid].get("feas_pct") is not None else 1.0
        for (fg, nd) in fgs:
            share = (nd / tot) if tot > 0 else 0.0
            fp = foot.setdefault(fg, {})
            if wdirect:
                for c, v in wdirect.items():
                    e = fp.setdefault(c, [0.0, 0.0])
                    e[0] += v[0] * share
                    e[1] += v[1] * share
            if wscarce:
                e = fp.setdefault(wid, [0.0, 0.0])
                e[0] += nd
                e[1] += nd * wfill
    return foot


def _setup(data):
    nodes = {n["id"]: n for n in data["nodes"]}
    B, out, _ = binding_constraints(data)
    foot = _footprints_ng(data, B, out, nodes)
    return nodes, B, foot


def _feas0(nodes, f):
    fp = nodes[f].get("feas_pct")
    return _num(fp) if fp is not None else 100.0


def _apply_cut(nodes, B, foot, sel, target, factor):
    """Cut `target` to `factor` x its plan; redistribute freed supply to short peers in
    priority order. Returns (after{fg: feas%}, freed{c: amt}, gained{(fg,c): amt})."""
    tfoot = foot.get(target, {})
    freed = {c: ng[1] * (1.0 - factor) for c, ng in tfoot.items() if ng[1] > 1e-9 and factor < 1.0}

    recips = defaultdict(list)
    for f in sel:
        if f == target:
            continue
        for c, ng in foot.get(f, {}).items():
            if c in freed:
                unmet = max(0.0, ng[0] - ng[1])
                if unmet > 1e-9:
                    recips[c].append([f, unmet, _num(nodes[f].get("pressure"))])
    gained = defaultdict(float)
    for c, amt in freed.items():
        rem = amt
        for r in sorted(recips.get(c, []), key=lambda x: -x[2]):
            g = min(rem, r[1])
            gained[(r[0], c)] += g
            rem -= g
            if rem <= 1e-9:
                break

    after = {}
    for f in sel:
        bf = _feas0(nodes, f)
        if f == target:
            after[f] = round(bf * factor, 2)
            continue
        r = {}
        for c, ng in foot.get(f, {}).items():
            r[c] = (min(1.0, ng[1] / ng[0]) if ng[0] > 0 else 1.0)
        m0 = min(r.values()) if r else (bf / 100.0)
        for c in list(r.keys()):
            if (f, c) in gained:
                ng = foot[f][c]
                r[c] = (min(1.0, (ng[1] + gained[(f, c)]) / ng[0]) if ng[0] > 0 else 1.0)
        m1 = min(r.values()) if r else m0
        after[f] = round(max(0.0, min(100.0, bf + 100.0 * (m1 - m0))), 2)
    return after, freed, gained


def estimate_cross_impact(data, fg_ids, target, factor):
    """One cut level -> per-FG before/after feas + freed constraints (labeled estimate)."""
    nodes, B, foot = _setup(data)
    if target not in nodes:
        return {"error": "target not found: %s" % target}
    sel = [f for f in fg_ids if f in nodes]
    after, freed, gained = _apply_cut(nodes, B, foot, sel, target, factor)
    planned_t = _num(nodes[target].get("qty_planned"))
    results = []
    for f in sel:
        bf = _feas0(nodes, f)
        af = after.get(f, bf)
        results.append({"id": f, "label": S.node_label(nodes[f]),
                        "wo": nodes[f].get("wo_num"),
                        "planned": round(_num(nodes[f].get("qty_planned")), 1),
                        "before_feas": round(bf, 1), "after_feas": round(af, 1),
                        "delta_feas": round(af - bf, 1), "is_target": (f == target)})
    freed_out = []
    for c, amt in sorted(freed.items(), key=lambda kv: -kv[1])[:8]:
        info = B.get(c, {})
        freed_out.append({"comp": info.get("label", c), "freed": round(amt, 1),
                          "reconsumed": round(sum(gained[(f, c)] for f in fg_ids if (f, c) in gained), 1)})
    return {"ok": True, "estimated": True, "target": target,
            "target_wo": nodes[target].get("wo_num"),
            "target_planned": round(planned_t, 1),
            "new_qty": round(planned_t * factor, 1),
            "results": results, "freed": freed_out}


def _detect_breaks(curve, sel, target, planned_t):
    """From the swept curve, find where each recipient FG first ENGAGES (fill rises above
    baseline) and where it SATURATES (first reaches its ceiling = its max fill on the sweep,
    past which cutting more never helps it). Robust to intermediate staircase steps."""
    breaks = []
    for f in sel:
        if f == target:
            continue
        fills = [pt["fills"].get(f, 0.0) for pt in curve]
        base = fills[0]
        mx = max(fills)
        if mx <= base + 0.5:
            continue                              # this FG never moves -> not coupled to the cut
        for k, pt in enumerate(curve):            # engage: first meaningful rise
            if fills[k] > base + 0.5:
                breaks.append({"fg": f, "kind": "engage", "cut_cases": pt["cut_cases"],
                               "factor": pt["factor"], "fill": round(fills[k], 1)})
                break
        for k, pt in enumerate(curve):            # saturate: first time it reaches its ceiling
            if fills[k] >= mx - 0.5:
                breaks.append({"fg": f, "kind": "saturate", "cut_cases": pt["cut_cases"],
                               "factor": pt["factor"], "fill": round(fills[k], 1)})
                break
    return breaks


def recommend_cut(curve, breaks):
    """The deepest cut worth making: stop where the last helped order saturates, or where
    orphans first appear, whichever comes first. Returns (cut_cases, reason)."""
    orphan = None
    for b in breaks:
        if b.get("kind") == "orphan_onset":
            orphan = b["cut_cases"]
            break
    sats = [b["cut_cases"] for b in breaks if b.get("kind") == "saturate"]
    last_help = max(sats) if sats else 0.0
    if orphan is not None and (not sats or orphan < last_help):
        return round(orphan, 1), "orphans start beyond this"
    if sats:
        return round(last_help, 1), "the last short order is maxed here"
    return 0.0, "cutting this order does not free anything a peer can use"


def sweep_cross_impact(data, fg_ids, target, steps=24):
    """Sweep the cut on `target` from 0 (no cut) to full, returning the whole response
    curve (each FG's fill vs cut amount) + the breakpoints. One expensive setup, then a
    cheap redistribution per step -> the frontend slider is instant off this payload."""
    nodes, B, foot = _setup(data)
    if target not in nodes:
        return {"error": "target not found: %s" % target}
    sel = [f for f in fg_ids if f in nodes]
    planned_t = _num(nodes[target].get("qty_planned"))
    steps = max(4, min(60, int(steps)))
    curve = []
    for i in range(steps + 1):
        factor = 1.0 - (i / steps)
        after, _freed, _g = _apply_cut(nodes, B, foot, sel, target, factor)
        curve.append({"factor": round(factor, 4),
                      "cut_cases": round(planned_t * (1.0 - factor), 1),
                      "fills": {f: after.get(f, _feas0(nodes, f)) for f in sel}})
    breaks = _detect_breaks(curve, sel, target, planned_t)
    rec_cut, rec_reason = recommend_cut(curve, breaks)
    fgs_meta = [{"id": f, "label": S.node_label(nodes[f]),
                 "feas0": round(_feas0(nodes, f), 1), "is_target": (f == target)}
                for f in sel]
    return {"ok": True, "estimated": True, "target": target,
            "target_wo": nodes[target].get("wo_num"),
            "target_planned": round(planned_t, 1),
            "fgs": fgs_meta, "curve": curve, "breaks": breaks,
            "recommended_cut": rec_cut, "recommended_reason": rec_reason}
