"""Lesion / robustness analysis.

The connectomics "targeted attack": knock out a supplier (an ingredient / packaging
RAW) and measure how the network degrades -- which work orders die, how many finished-
good cases and sales dollars are lost, and which community module collapses.

Kill rule (Liebig, structural): a work order dies if ANY required component it needs
has ALL of its suppliers removed (no substitute left). A killed WIP is then itself a
removed supplier for the FG work orders it fed, so damage cascades up the BOM chain.

This is a first-order *structural* robustness measure (it follows sole-source
dependencies through the solved graph); it does not model partial on-hand cushions.
"""
from collections import defaultdict

from . import schema as S


def _index(data):
    """nodes, comp_sources[wo][component]=set(source ids), consumers_of[source]=set(wo)."""
    nodes = {n["id"]: n for n in data["nodes"]}
    comp_sources = defaultdict(lambda: defaultdict(set))
    consumers_of = defaultdict(set)
    for e in data.get("edges", []):
        s, t = e.get("source"), e.get("target")
        if s in nodes and t in nodes and nodes[t].get("type") in S.CONSUMER_TYPES:
            comp = e.get("component") or ("WIP::" + str(s))
            comp_sources[t][comp].add(s)
            consumers_of[s].add(t)
    return nodes, comp_sources, consumers_of


def _kill(idx, remove_ids):
    """BFS cascade: return the set of killed work orders."""
    nodes, comp_sources, consumers_of = idx
    removed = set(remove_ids)
    killed = set()
    frontier = set(remove_ids)
    while frontier:
        nxt = set()
        for src in frontier:
            for wo in consumers_of.get(src, ()):
                if wo in killed:
                    continue
                for comp, srcs in comp_sources[wo].items():
                    if srcs and srcs <= removed:      # every supplier of a needed comp is gone
                        killed.add(wo)
                        removed.add(wo)               # a dead WIP now removes supply downstream
                        nxt.add(wo)
                        break
        frontier = nxt
    return killed


def resolve_targets(data, query):
    """Match supplier (RAW/GHOST_WIP) nodes by exact item code / node id, or by name."""
    q = str(query).strip().upper()
    hits = []
    for n in data["nodes"]:
        if n.get("type") not in S.SUPPLY_TYPES:
            continue
        item = str(n.get("item") or "").upper()
        desc = (n.get("desc") or "").upper()
        nid = str(n.get("id") or "").upper()
        if q == item or q == nid or desc.startswith(q) or (len(q) >= 4 and q in desc):
            hits.append(n["id"])
    return hits


def lesion(data, remove_ids, community_map=None, idx=None, top_products=20):
    idx = idx or _index(data)
    nodes = idx[0]
    killed = _kill(idx, remove_ids)

    econ = data.get("fg_econ") or {}
    def price(fg):
        return S.num((econ.get(fg) or {}).get("price"))

    per_fg, lost_cases, lost_value = [], 0.0, 0.0
    killed_wip = 0
    for w in killed:
        n = nodes[w]
        if n.get("type") == "WIP_WO":
            killed_wip += 1
            continue
        if n.get("type") != "FG_WO":
            continue
        cases = S.num(n.get("qty_feasible"))
        if cases <= 0:
            continue
        val = cases * price(n.get("fg"))
        lost_cases += cases
        lost_value += val
        per_fg.append({"label": S.node_label(n), "cases": round(cases, 1), "value": round(val, 2)})
    per_fg.sort(key=lambda d: (-d["value"], -d["cases"]))

    modules = None
    if community_map:
        nc = community_map.get("node_community", {})
        labels = community_map.get("community_labels", {})
        mk = defaultdict(int)
        for w in killed:
            if w in nc:
                mk[nc[w]] += 1
        modules = sorted(
            [{"module": m, "killed": c,
              "top_bottleneck": (labels.get(str(m), {}) or {}).get("top_bottleneck", "")}
             for m, c in mk.items()], key=lambda d: -d["killed"])[:8]

    return {
        "removed": [S.node_label(nodes[r]) for r in remove_ids if r in nodes],
        "removed_ids": list(remove_ids),
        "killed_ids": sorted(killed),
        "fg_work_orders_killed": len([w for w in killed if nodes[w].get("type") == "FG_WO"]),
        "wip_work_orders_killed": killed_wip,
        "lost_fg_cases": round(lost_cases, 1),
        "lost_sales_value": round(lost_value, 2),
        "top_products_lost": per_fg[:top_products],
        "module_collapse": modules,
    }


def rank_fragility(data, community_map=None, top_n=20):
    """Rank suppliers by lesion footprint = the single points of failure whose removal
    costs the most sales value. Only sole-source ingredient suppliers can kill anything."""
    idx = _index(data)
    nodes, comp_sources, _ = idx
    sole = set()
    for comps in comp_sources.values():
        for srcs in comps.values():
            if len(srcs) == 1:
                sole.add(next(iter(srcs)))

    out = []
    for sid in sole:
        n = nodes.get(sid)
        if not n or n.get("type") not in S.SUPPLY_TYPES:
            continue
        r = lesion(data, [sid], community_map, idx=idx, top_products=0)
        if r["fg_work_orders_killed"] > 0:
            out.append({
                "supplier": S.node_label(n),
                "fg_killed": r["fg_work_orders_killed"],
                "cases_lost": r["lost_fg_cases"],
                "value_lost": r["lost_sales_value"],
                "top_module": (r["module_collapse"][0]["top_bottleneck"]
                               if r["module_collapse"] else ""),
            })
    out.sort(key=lambda d: (-d["value_lost"], -d["fg_killed"]))
    return out[:top_n]
