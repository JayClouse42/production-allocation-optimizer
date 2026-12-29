"""Load a solved Frobozz `optimizer_graph.json` and build the graphs we analyse.

Read-only: opens the JSON copy, never writes to it.

Produces (see `load()`):
  * full           : nx.DiGraph mirror of the whole solved plan (built on demand).
  * competition    : nx.Graph over CONSUMER work orders. Two work orders are linked
                     if they draw on the SAME scarce/contended supplier; the edge
                     weight accumulates that supplier's contention, and the edge
                     remembers which suppliers ("bottlenecks") it came from.
                     This is the "who fights whom for scarce material" graph.
  * bipartite      : nx.Graph of {contended supplier} <-> {consumer}.
  * labels         : {node_id -> slim dict} for readable reporting.
  * contention     : {supplier_id -> contention score}.
  * excluded_suppliers : {supplier_id -> label} skipped as always-available.

ALWAYS-AVAILABLE HANDLING
  Suppliers the OP flags in data["always_available"] (durum / flour blends, etc.) are
  NOT scarcity bottlenecks and are excluded. You can extend that with commodity inputs
  (water, salt, ...) via config/always_available_extra.txt — analytics-side only; it
  never touches the OP.
"""
from __future__ import annotations
import json
import math
import os
from collections import defaultdict

import networkx as nx

from . import schema as S


def load_json(path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


# --------------------------------------------------------------------------
# always-available exclusions
# --------------------------------------------------------------------------
def load_exclusions(data, extra_path=None):
    """Return (excl_items, excl_substrs).
       excl_items   : exact matches against a supplier's item code / node id.
       excl_substrs : case-insensitive substrings matched against a supplier's desc.
    Seeds from the OP's own data["always_available"]; extends from the editable file."""
    excl_items = set(str(x) for x in (data.get("always_available") or []))
    excl_substrs = set()
    never_substrs = set()
    if extra_path and os.path.exists(extra_path):
        with open(extra_path, "r", encoding="utf-8") as f:
            for raw in f:
                line = raw.split("#", 1)[0].strip()
                if not line:
                    continue
                if line.startswith("!"):        # protect: never exclude a name containing this
                    kw = line[1:].strip().upper()
                    if kw:
                        never_substrs.add(kw)
                    continue
                excl_items.add(line)           # allow exact item-code match
                excl_substrs.add(line.upper())  # allow name-prefix match
    return excl_items, excl_substrs, never_substrs


def _prefix_word_match(desc, kw):
    """True if `desc` STARTS WITH keyword `kw` at a word boundary.
    So 'SALT' matches 'SALT NO ADDS' but NOT 'SALTED PB', 'SEA SALT', 'DR/SALT',
    or 'LABEL ... SALTED PB'. Avoids false hits on nuts / labels / product names."""
    d = (desc or "").upper().strip()
    k = (kw or "").upper().strip()
    if not k or not d.startswith(k):
        return False
    return len(d) == len(k) or not d[len(k)].isalnum()


def is_excluded(node, excl_items, excl_substrs, never_substrs=None):
    # Only ever exclude actual supply pools (RAW / GHOST_WIP). A work order whose
    # PRODUCT name contains "salt"/"water" (e.g. "SALTED PB") must never be excluded.
    if node.get("type") not in S.SUPPLY_TYPES:
        return False
    item = str(node.get("item") or "")
    nid = str(node.get("id") or "")
    if item in excl_items or nid in excl_items:      # explicit exact code (e.g. OP durum list)
        return True
    desc = node.get("desc") or ""
    if any(_prefix_word_match(desc, s) for s in excl_substrs):
        u = desc.upper()
        if never_substrs and any(k in u for k in never_substrs):
            return False    # a MADE mixture (e.g. FLOUR) needs a WO — not always-available
        return True
    return False


# --------------------------------------------------------------------------
# contention of a supplier = how scarce / fought-over its output is
# --------------------------------------------------------------------------
def contention_of(supplier_node, out_edges):
    """Score in ~[0, inf). 0 means "not a bottleneck". Blends:
       - the solver's own `pressure` on the supplier node,
       - oversubscription: fraction of total demand left unmet,
       - any `competed` edge, and
       - a WIP_WO-as-supplier's own feasibility shortfall.
    """
    total_need = sum(S.edge_need(e) for e in out_edges)
    total_got = sum(S.edge_got(e) for e in out_edges)
    any_competed = any(bool(e.get(S.EDGE_COMPETED)) for e in out_edges)

    oversub = 0.0
    if total_need > 0:
        oversub = max(0.0, (total_need - total_got) / total_need)

    pressure = S.num(supplier_node.get(S.PRESSURE_FIELD))
    pressure = pressure if pressure > 0 else 0.0

    feas_short = 0.0
    fp = supplier_node.get("feas_pct")
    if fp is not None:
        feas_short = max(0.0, 1.0 - S.num(fp) / 100.0)

    score = max(pressure, oversub, feas_short)
    if any_competed:
        score = max(score, 0.4)
    return score


# --------------------------------------------------------------------------
def build_competition(data, cap_consumers=300, min_score=1e-9,
                      excl_items=None, excl_substrs=None, never_substrs=None, rarity=True):
    """Consumer<->consumer competition graph + supplier<->consumer bipartite.

    Always-available / excluded suppliers are skipped (no competition edges).

    rarity : if True, each shared supplier's contribution to edge weight is scaled by
             an inverse-frequency factor  idf = 1 + log(N / k)  (k = # work orders it
             feeds, N = total competing work orders). A near-universal supplier
             (packaging) keeps a ~baseline weight; a specialty ingredient shared by a
             few products is amplified. This surfaces *specific* bottleneck clusters
             instead of the giant "everyone shares packaging" blob — the connectomics
             move of down-weighting hub edges.
    """
    excl_items = excl_items or set()
    excl_substrs = excl_substrs or set()
    never_substrs = never_substrs or set()

    nodes = {n["id"]: n for n in data["nodes"]}
    labels = {nid: S.slim(n) for nid, n in nodes.items()}

    out_by_src = defaultdict(list)
    for e in data.get("edges", []):
        s, t = e.get("source"), e.get("target")
        if s in nodes and t in nodes and nodes[t].get("type") in S.CONSUMER_TYPES:
            out_by_src[s].append(e)

    # universe size for the inverse-frequency (idf) factor
    universe = set()
    for oe in out_by_src.values():
        universe.update(e["target"] for e in oe)
    N = max(1, len(universe))

    C = nx.Graph()
    bip = nx.Graph()
    contention = {}       # raw contention score per supplier (for reporting)
    excluded_suppliers = {}

    for sid, oe in out_by_src.items():
        targets = sorted({e["target"] for e in oe})
        if len(targets) < 2:
            continue

        snode = nodes[sid]
        if is_excluded(snode, excl_items, excl_substrs, never_substrs):
            excluded_suppliers[sid] = labels[sid]["label"]
            continue

        score = contention_of(snode, oe)
        if score <= min_score:
            continue
        contention[sid] = score

        k = len(targets)
        idf = (1.0 + math.log(N / k)) if rarity else 1.0
        w = score * idf                      # rarity-weighted contention

        bip.add_node(sid, bipartite=0, idf=round(idf, 3), **labels[sid])
        for t in targets:
            bip.add_node(t, bipartite=1, **labels[t])
            bip.add_edge(sid, t, weight=w)

        if k > cap_consumers:
            continue
        for i in range(k):
            for j in range(i + 1, k):
                a, b = targets[i], targets[j]
                if C.has_edge(a, b):
                    d = C[a][b]
                    d["weight"] += w
                    d["shared"] += 1
                    d["bottlenecks"].append(sid)
                else:
                    C.add_edge(a, b, weight=w, shared=1, bottlenecks=[sid])

    for cid in C.nodes():
        C.nodes[cid].update(labels.get(cid, {}))

    return C, bip, labels, contention, excluded_suppliers


# --------------------------------------------------------------------------
def build_full(data):
    """Full directed mirror of the solved plan (for later lesion/robustness work)."""
    G = nx.DiGraph()
    for n in data["nodes"]:
        nid = n.get("id")
        if nid is None:
            continue
        G.add_node(nid, **{k: v for k, v in n.items() if k != "id"})
    for e in data.get("edges", []):
        s, t = e.get("source"), e.get("target")
        if s is None or t is None:
            continue
        G.add_edge(s, t, **{k: v for k, v in e.items() if k not in ("source", "target")})
    return G


# --------------------------------------------------------------------------
def _default_extra_path():
    return os.path.abspath(os.path.join(os.path.dirname(__file__), "..",
                                        "config", "always_available_extra.txt"))


def load(path, cap_consumers=300, build_full_graph=False, always_available_extra=None,
         rarity=True):
    """Load JSON and build the competition + bipartite graphs, honoring exclusions."""
    data = load_json(path)
    extra = always_available_extra if always_available_extra is not None else _default_extra_path()
    excl_items, excl_substrs, never_substrs = load_exclusions(data, extra)

    C, bip, labels, contention, excluded = build_competition(
        data, cap_consumers=cap_consumers, excl_items=excl_items,
        excl_substrs=excl_substrs, never_substrs=never_substrs, rarity=rarity)

    result = {
        "data_meta": {
            "nodes": len(data.get("nodes", [])),
            "edges": len(data.get("edges", [])),
            "running_total": data.get("running_total"),
            "op_always_available": list(data.get("always_available") or []),
            "extra_list_path": extra if os.path.exists(extra) else None,
            "rarity_weighting": rarity,
        },
        "competition": C,
        "bipartite": bip,
        "labels": labels,
        "contention": contention,
        "excluded_suppliers": excluded,
    }
    if build_full_graph:
        result["full"] = build_full(data)
    return data, result
