"""Higher-order structure: cliques / dense multi-product bottleneck sets.

A *clique* of work orders in the competition graph is a group in which EVERY pair
fights over shared scarce supply — i.e. a set of products that are all mutually
constrained. Those are the highest-leverage bottleneck clusters: relieve the supplier
they share and the whole clique moves together.

We keep clique enumeration tractable by:
  1. thresholding the competition graph to its strongest edges, and
  2. running the (fast) k-core decomposition first and enumerating maximal cliques
     only inside the dense core.
"""
from collections import Counter

import networkx as nx


def _weight_threshold(C, percentile=0.75):
    ws = sorted(d.get("weight", 0.0) for _, _, d in C.edges(data=True))
    if not ws:
        return 0.0
    idx = min(len(ws) - 1, int(percentile * len(ws)))
    return ws[idx]


def dense_core(C, min_core=None):
    """k-core: the maximal subgraph where every node has >= k neighbours.
    Returns (core_subgraph, k). This is the densest 'everyone-competes-with-everyone-ish'
    region and is polynomial to compute."""
    if C.number_of_edges() == 0:
        return C.copy(), 0
    cores = nx.core_number(C)
    kmax = max(cores.values())
    k = min_core if min_core is not None else kmax
    core_nodes = [n for n, c in cores.items() if c >= k]
    return C.subgraph(core_nodes).copy(), k


def bottleneck_cliques(C, labels, min_size=3, top_n=25, percentile=0.5, max_cliques_scan=200000):
    """Find maximal cliques of mutually-competing work orders, each annotated with the
    scarce supplier(s) the whole clique shares.

    Only the strong-competition subgraph is scanned (edges >= `percentile` weight),
    which keeps enumeration bounded on dense hubs."""
    if C.number_of_edges() == 0:
        return []

    thr = _weight_threshold(C, percentile)
    strong = C.edge_subgraph(
        [(u, v) for u, v, d in C.edges(data=True) if d.get("weight", 0.0) >= thr]
    ).copy()

    results = []
    scanned = 0
    for clique in nx.find_cliques(strong):
        scanned += 1
        if scanned > max_cliques_scan:
            break
        if len(clique) < min_size:
            continue
        # suppliers shared across the clique's internal edges
        ctr = Counter()
        for i in range(len(clique)):
            for j in range(i + 1, len(clique)):
                d = C.get_edge_data(clique[i], clique[j]) or {}
                for b in d.get("bottlenecks", []):
                    ctr[b] += 1
        # suppliers that constrain (nearly) the whole clique
        pair_count = len(clique) * (len(clique) - 1) / 2
        common = [b for b, c in ctr.items() if c >= max(1, 0.5 * pair_count)]
        results.append({
            "size": len(clique),
            "members": [labels.get(m, {}).get("label", m) for m in clique],
            "member_ids": list(clique),
            "shared_bottlenecks": [
                {"supplier": b, "label": labels.get(b, {}).get("label", b)}
                for b in sorted(common, key=lambda x: -ctr[x])
            ] or [
                {"supplier": b, "label": labels.get(b, {}).get("label", b)}
                for b, _ in ctr.most_common(3)
            ],
        })

    results.sort(key=lambda d: -d["size"])
    return results[:top_n]


def summarize_core(core, k, labels, top_n=20):
    """Report the densest bottleneck region (highest k-core)."""
    members = sorted(core.nodes(), key=lambda n: -core.degree(n, weight="weight"))
    ctr = Counter()
    for _, _, d in core.edges(data=True):
        for b in d.get("bottlenecks", []):
            ctr[b] += 1
    return {
        "k": k,
        "size": core.number_of_nodes(),
        "internal_edges": core.number_of_edges(),
        "top_members": [labels.get(m, {}).get("label", m) for m in members[:top_n]],
        "dominant_bottlenecks": [
            {"supplier": b, "label": labels.get(b, {}).get("label", b), "count": c}
            for b, c in ctr.most_common(10)
        ],
    }
