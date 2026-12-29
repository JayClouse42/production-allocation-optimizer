#!/usr/bin/env python
"""Stamp per-edge competition / draw-rank metrics on FG-WO ingredient edges.

The optimizer gained this pass on 2026-07-21 (Frobozz OP 1.py, "Competition metrics on
FG-WO ingredient edges too"): it puts the same `#rank/N competing · got/remaining` fields
that WIP-WO incoming edges already carry onto SUPPLY_TO_FG / WIP_TO_FG edges, so clicking an
FG work order shows the same edge-level λ/competition detail as a WIP work order.

Our portfolio snapshot (data/optimizer_graph.json) was captured BEFORE that engine change,
and live access has since ended, so we cannot regenerate it.  This module re-applies the
identical two-pass computation to an already-solved graph in place.  It reads only numeric
allocation fields (no identifiers), so it is safe to run before OR after anonymization and
is idempotent.

Usage:  py enrich_competition.py [graph.json]   (default: data_demo/optimizer_graph.json)
"""
import json, os, sys

FG_TYPES  = ('SUPPLY_TO_FG', 'WIP_TO_FG')
SUP_TYPES = FG_TYPES + ('SUPPLY_TO_WIP', 'WIP_TO_WIP', 'RAW_TO_WIP', 'GHOST_TO_WIP')


def enrich(graph):
    """Mutates graph in place; returns (fg_edges_stamped, shared_sources_ranked)."""
    nodes = graph.get("nodes", [])
    edges = graph.get("edges", [])
    ni = {n["id"]: n for n in nodes}

    # ── Pass 1: base fields (_total_avail_lbs / _competing_nodes) on FG ingredient edges ──
    by_src, all_ct = {}, {}
    for e in edges:
        s = e.get("source")
        all_ct[s] = all_ct.get(s, 0) + 1              # full out-degree of the source
        if e.get("type") in SUP_TYPES:
            by_src.setdefault(s, []).append(e)

    def _avail(snid, sedges):
        # reuse a sibling edge's number if present; else derive from the source node
        for se in sedges:
            if se.get("_total_avail_lbs") is not None:
                return float(se["_total_avail_lbs"])
        sn = ni.get(snid, {})
        if str(sn.get("type", "")) in ("WIP_WO", "WIP"):
            return float(sn.get("pool_qty", sn.get("_feas_qty", sn.get("qty_feasible", 0))) or 0)
        return float(sn.get("oh", 0) or 0) + float(sn.get("po_ontime", sn.get("po_qty", 0)) or 0)

    stamped = 0
    for snid, sedges in by_src.items():
        tav = round(_avail(snid, sedges), 1)
        ncomp = all_ct.get(snid, len(sedges))
        for se in sedges:
            if se.get("type") in FG_TYPES and se.get("_total_avail_lbs") is None:
                se["_total_avail_lbs"] = tav
                se["_competing_nodes"] = ncomp
                stamped += 1

    # ── Pass 2: diminishing remaining denominator + draw rank across every shared pool ──
    # A raw shared by WIP and FG WOs is ONE pool, so all its consumers rank together.
    rem_by_src = {}
    for e in edges:
        if e.get("_total_avail_lbs") is not None or e.get("_competing_nodes"):
            rem_by_src.setdefault(e.get("source"), []).append(e)

    def _alloc(e):
        return float(e.get("nf_got_lbs", e.get("_got_lbs", 0)) or 0)

    def _prio(e):
        tn = ni.get(e.get("target"), {})
        return (-float(tn.get("pressure", 0) or 0), -_alloc(e))   # highest-λ consumer draws first

    srcs = 0
    for _rsrc, res in rem_by_src.items():
        pool = max([float(e.get("_total_avail_lbs", 0) or 0) for e in res] + [0.0])
        pool = max(pool, sum(_alloc(e) for e in res))
        run = pool
        for rk, e in enumerate(sorted(res, key=_prio)):
            e["_avail_remaining_lbs"] = round(max(0.0, run), 1)
            e["_draw_rank"]           = rk + 1
            e["_pool_total_lbs"]      = round(pool, 1)
            run -= _alloc(e)
        srcs += 1
    return stamped, srcs


def main():
    here = os.path.dirname(os.path.abspath(__file__))
    path = sys.argv[1] if len(sys.argv) > 1 else os.path.join(here, "data_demo", "optimizer_graph.json")
    print("loading", path)
    graph = json.load(open(path, encoding="utf-8"))
    stamped, srcs = enrich(graph)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(graph, f)
    print("  stamped competition metrics on %d FG ingredient edge(s)" % stamped)
    print("  ranked %d shared supply source(s) (WIP + FG consumers together)" % srcs)
    print("wrote", path)


if __name__ == "__main__":
    main()
