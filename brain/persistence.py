"""Lightweight persistent homology / multi-scale scarcity.

Full TDA needs a heavy library; this computes the 0-dimensional persistence of the
competition graph directly, via a single-linkage merge tree over a SCARCITY filtration
(no external dependency):

  * sweep the competition-edge weight (rarity-weighted contention) from HIGH to LOW,
  * merge work orders as edges appear (union-find),
  * each bottleneck cluster is BORN at the weight of its strongest internal edge and
    DIES when it merges into a bigger cluster; persistence = birth - death.

Clusters with LONG persistence are bottleneck modules that stay distinct across a wide
range of scarcity scales — the robust, multi-scale bottlenecks. Short bars are shallow,
scale-specific groupings. This is the supply-chain analogue of a persistence barcode.
"""
from collections import defaultdict


def persistence(C, labels=None, top_n=25, min_size=3):
    if C.number_of_edges() == 0:
        return {"num_bars": 0, "most_persistent": []}
    labels = labels or {}

    parent, birth, members = {}, {}, {}
    for nd in C.nodes():
        parent[nd] = nd
        birth[nd] = None
        members[nd] = {nd}

    def find(x):
        r = x
        while parent[r] != r:
            r = parent[r]
        while parent[x] != r:
            parent[x], x = r, parent[x]
        return r

    edges = sorted(((d.get("weight", 0.0), u, v) for u, v, d in C.edges(data=True)),
                   key=lambda e: -e[0])

    bars = []
    for w, u, v in edges:
        ru, rv = find(u), find(v)
        if ru == rv:
            continue
        bu = birth[ru] if birth[ru] is not None else w
        bv = birth[rv] if birth[rv] is not None else w
        # the "younger" component is the one born at the lower weight (appeared later)
        if bu >= bv:
            older, younger, b_young = ru, rv, bv
        else:
            older, younger, b_young = rv, ru, bu
        if len(members[younger]) >= min_size:
            bars.append({"birth": round(b_young, 3), "death": round(w, 3),
                         "persistence": round(b_young - w, 3),
                         "size": len(members[younger]),
                         "members": set(members[younger])})
        # union by size
        if len(members[older]) < len(members[younger]):
            older, younger = younger, older
        members[older] |= members[younger]
        parent[younger] = older
        birth[older] = max(bu, bv)
        members[younger] = set()

    bars.sort(key=lambda b: -b["persistence"])
    top = []
    for b in bars[:top_n]:
        ctr = defaultdict(int)
        for _, _, dd in C.subgraph(b["members"]).edges(data=True):
            for bo in dd.get("bottlenecks", []):
                ctr[bo] += 1
        dom = sorted(ctr, key=lambda x: -ctr[x])[:3]
        top.append({
            "birth": b["birth"], "death": b["death"],
            "persistence": b["persistence"], "size": b["size"],
            "bottlenecks": [labels.get(x, {}).get("label", x) for x in dom],
            "sample": [labels.get(m, {}).get("label", m) for m in list(b["members"])[:5]],
        })
    return {"num_bars": len(bars), "most_persistent": top}
