"""Community detection & modularity on the competition/scarcity graph.

A community here = a cluster of work orders that are tightly bound together because
they fight over the same scarce suppliers — a "bottleneck module", the supply-chain
analogue of a functional brain module.
"""
from collections import Counter

import networkx as nx


def detect(C, weight="weight", seed=42):
    """Return (partition {node->community_id}, modularity, method).

    Prefers python-louvain; falls back to networkx's louvain, then greedy modularity.
    """
    if C.number_of_edges() == 0:
        return {}, 0.0, "empty-graph"

    # 1) python-louvain
    try:
        import community as community_louvain  # python-louvain
        part = community_louvain.best_partition(C, weight=weight, random_state=seed)
        mod = community_louvain.modularity(part, C, weight=weight)
        return part, mod, "louvain (python-louvain)"
    except Exception:
        pass

    # 2) networkx louvain
    try:
        comms = nx.community.louvain_communities(C, weight=weight, seed=seed)
        part = {n: i for i, com in enumerate(comms) for n in com}
        mod = nx.community.modularity(C, comms, weight=weight)
        return part, mod, "louvain (networkx)"
    except Exception:
        pass

    # 3) greedy modularity fallback
    comms = list(nx.community.greedy_modularity_communities(C, weight=weight))
    part = {n: i for i, com in enumerate(comms) for n in com}
    mod = nx.community.modularity(C, comms, weight=weight)
    return part, mod, "greedy-modularity (networkx)"


def summarize(C, partition, labels, top_n=15, members_per=8, bottlenecks_per=6):
    """Human-readable summary of the largest communities and the scarce suppliers
    that bind each one together."""
    groups = {}
    for node, cid in partition.items():
        groups.setdefault(cid, []).append(node)

    out = []
    for cid, members in groups.items():
        # scarce suppliers that appear on the community's *internal* competition edges
        bottleneck_ctr = Counter()
        internal_weight = 0.0
        mset = set(members)
        for u, v, d in C.subgraph(members).edges(data=True):
            internal_weight += d.get("weight", 0.0)
            for b in d.get("bottlenecks", []):
                bottleneck_ctr[b] += 1

        # split members by kind
        fgs = [m for m in members if C.nodes[m].get("type") == "FG_WO"]
        wips = [m for m in members if C.nodes[m].get("type") == "WIP_WO"]

        out.append({
            "community": cid,
            "size": len(members),
            "fg_work_orders": len(fgs),
            "wip_work_orders": len(wips),
            "internal_competition_weight": round(internal_weight, 3),
            "top_bottlenecks": [
                {"supplier": b,
                 "label": labels.get(b, {}).get("label", b),
                 "shared_on_edges": c}
                for b, c in bottleneck_ctr.most_common(bottlenecks_per)
            ],
            "sample_members": [
                labels.get(m, {}).get("label", m)
                for m in sorted(members, key=lambda x: -C.degree(x, weight="weight"))[:members_per]
            ],
        })

    out.sort(key=lambda d: (-d["internal_competition_weight"], -d["size"]))
    return out[:top_n]
