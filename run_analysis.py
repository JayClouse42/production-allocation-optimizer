#!/usr/bin/env python
"""frobozz_brain_analytics — main analysis runner.

Reads a COPY of the solved graph from ./data/optimizer_graph.json, builds the
competition/scarcity graph, runs community detection + higher-order (clique /
dense bottleneck) analysis, and writes results to ./output/.

Run:
    cd frobozz_brain_analytics
    py run_analysis.py                      # uses ./data/optimizer_graph.json
    py run_analysis.py path/to/graph.json   # or point it at any solved graph

Never writes to anything outside ./output/.
"""
import json
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)  # so `import brain` works when run directly

from brain import loader, communities, higher_order, spectral, persistence  # noqa: E402


def _default_json():
    return os.path.join(HERE, "data", "optimizer_graph.json")


def main(argv):
    positional = [a for a in argv[1:] if not a.startswith("-")]
    flags = {a for a in argv[1:] if a.startswith("-")}
    json_path = positional[0] if positional else _default_json()
    rarity = "--no-rarity" not in flags   # rarity weighting ON by default
    out_dir = os.path.join(HERE, "output")
    os.makedirs(out_dir, exist_ok=True)

    if not os.path.exists(json_path):
        print(f"[ERROR] graph JSON not found: {json_path}")
        return 2

    t0 = time.time()
    print(f"[1/4] Loading {json_path}  (rarity weighting: {'ON' if rarity else 'OFF'}) ...")
    data, R = loader.load(json_path, rarity=rarity)
    C = R["competition"]
    contention = R["contention"]
    excluded = R["excluded_suppliers"]
    lab = R["labels"]
    dm = R["data_meta"]
    print(f"      nodes={dm['nodes']:,}  edges={dm['edges']:,}  "
          f"| competition graph: {C.number_of_nodes():,} work orders, "
          f"{C.number_of_edges():,} competition links  "
          f"| {len(contention):,} contended suppliers   ({time.time()-t0:.1f}s)")
    print(f"      excluded {len(excluded):,} always-available/commodity suppliers "
          f"(OP list: {len(dm['op_always_available'])} items + your extra file)")

    print("[2/4] Community detection (Louvain + modularity) ...")
    partition, modularity, method = communities.detect(C)
    n_comms = len(set(partition.values())) if partition else 0
    comm_summary = communities.summarize(C, partition, lab, top_n=15)
    print(f"      method={method}  communities={n_comms}  modularity={modularity:.4f}")

    print("[3/4] Higher-order structure (dense core + bottleneck cliques) ...")
    core, k = higher_order.dense_core(C)
    core_summary = higher_order.summarize_core(core, k, lab)
    cliques = higher_order.bottleneck_cliques(C, lab, min_size=3, top_n=25)
    print(f"      densest core: k={k}, {core_summary['size']} work orders  "
          f"| bottleneck cliques found: {len(cliques)}")

    print("[3.5] Spectral + persistence (multi-scale scarcity) ...")
    sp = spectral.spectral(C)
    pe = persistence.persistence(C, lab, top_n=15)
    print(f"      algebraic connectivity lambda2={sp.get('algebraic_connectivity')}  "
          f"| persistence bars={pe.get('num_bars')}")

    # ------------------------------------------------------------------ report
    report = {
        "generated": time.strftime("%Y-%m-%d %H:%M:%S"),
        "source_json": json_path,
        "graph_stats": {
            "total_nodes": dm["nodes"],
            "total_edges": dm["edges"],
            "competition_work_orders": C.number_of_nodes(),
            "competition_links": C.number_of_edges(),
            "contended_suppliers": len(contention),
            "excluded_always_available": len(excluded),
            "op_always_available_count": len(dm["op_always_available"]),
            "excluded_examples": sorted(set(excluded.values()))[:25],
            "running_total": dm.get("running_total"),
        },
        "communities": {
            "method": method,
            "num_communities": n_comms,
            "modularity": modularity,
            "top_communities": comm_summary,
        },
        "higher_order": {
            "densest_core": core_summary,
            "top_bottleneck_cliques": cliques,
        },
        "spectral": {
            "algebraic_connectivity": sp.get("algebraic_connectivity"),
            "eigenvalues": sp.get("eigenvalues"),
            "component_size": sp.get("component_size"),
            "num_components": sp.get("num_components"),
            "bisection_split": sp.get("bisection_split"),
        },
        "persistence": {
            "num_bars": pe.get("num_bars"),
            "most_persistent": pe.get("most_persistent"),
        },
    }
    json_out = os.path.join(out_dir, "brain_report.json")
    with open(json_out, "w", encoding="utf-8") as f:
        json.dump(report, f, indent=2)

    txt_out = os.path.join(out_dir, "brain_report.txt")
    _write_text_report(txt_out, report)

    map_out = os.path.join(out_dir, "community_map.json")
    _write_community_map(map_out, partition, cliques, comm_summary, modularity, n_comms)

    print(f"[4/4] Wrote:\n      {json_out}\n      {txt_out}\n      {map_out}   "
          f"(total {time.time()-t0:.1f}s)")
    _print_headline(report)
    return 0


def _write_text_report(path, r):
    L = []
    g = r["graph_stats"]
    L.append("FROBOZZ BRAIN ANALYTICS — connectomics report")
    L.append("=" * 60)
    L.append(f"generated : {r['generated']}")
    L.append(f"source    : {r['source_json']}")
    L.append("")
    L.append("GRAPH")
    L.append(f"  solved plan          : {g['total_nodes']:,} nodes / {g['total_edges']:,} edges")
    L.append(f"  competition graph    : {g['competition_work_orders']:,} work orders, "
             f"{g['competition_links']:,} competition links")
    L.append(f"  contended suppliers  : {g['contended_suppliers']:,}")
    L.append(f"  excluded (always-avail): {g['excluded_always_available']:,}  "
             f"(OP durum/flour list: {g['op_always_available_count']} + water/salt extra)")
    if g.get("excluded_examples"):
        L.append("     e.g. " + "; ".join(g["excluded_examples"][:10]))
    L.append("")
    c = r["communities"]
    L.append("COMMUNITIES (bottleneck modules)")
    L.append(f"  method={c['method']}  communities={c['num_communities']}  "
             f"modularity={c['modularity']:.4f}")
    for com in c["top_communities"]:
        L.append(f"  -- community {com['community']}: {com['size']} WOs "
                 f"({com['fg_work_orders']} FG / {com['wip_work_orders']} WIP), "
                 f"internal competition {com['internal_competition_weight']}")
        if com["top_bottlenecks"]:
            L.append("     bound by scarce suppliers:")
            for b in com["top_bottlenecks"]:
                L.append(f"       * {b['label']}  (shared on {b['shared_on_edges']} links)")
        L.append("     sample products:")
        for m in com["sample_members"]:
            L.append(f"       - {m}")
    L.append("")
    h = r["higher_order"]
    dc = h["densest_core"]
    L.append("HIGHER-ORDER STRUCTURE")
    L.append(f"  densest bottleneck core: k={dc['k']}, {dc['size']} work orders, "
             f"{dc['internal_edges']} internal links")
    L.append("     dominant scarce suppliers in the core:")
    for b in dc["dominant_bottlenecks"]:
        L.append(f"       * {b['label']}  (x{b['count']})")
    L.append("")
    L.append(f"  top mutually-competing cliques ({len(h['top_bottleneck_cliques'])}):")
    for i, cl in enumerate(h["top_bottleneck_cliques"][:12], 1):
        bl = ", ".join(b["label"] for b in cl["shared_bottlenecks"]) or "(mixed)"
        L.append(f"   {i:>2}. clique of {cl['size']} products  <- shared: {bl}")
        for m in cl["members"][:6]:
            L.append(f"        - {m}")

    sp = r.get("spectral") or {}
    L.append("")
    L.append("SPECTRAL")
    L.append("  algebraic connectivity (lambda2): " + str(sp.get("algebraic_connectivity")))
    L.append("  Fiedler bisection of the giant component: " + str(sp.get("bisection_split")) +
             " (of " + str(sp.get("component_size")) + " nodes)")
    L.append("  low eigenvalues: " + str(sp.get("eigenvalues")))

    pe = r.get("persistence") or {}
    L.append("")
    L.append("PERSISTENCE  (multi-scale scarcity: most scale-robust bottleneck clusters)")
    L.append("  total bars: " + str(pe.get("num_bars")))
    for b in (pe.get("most_persistent") or [])[:10]:
        blt = ", ".join(b.get("bottlenecks", [])[:2]) or "-"
        L.append("   persistence " + str(b.get("persistence")) + "  size " +
                 str(b.get("size")) + "  <- " + blt)

    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(L))


def _write_community_map(path, partition, cliques, comm_summary, modularity, n_comms):
    """Compact node -> community overlay for the viewer toggle (keyed by the SAME node
    ids the viewer uses, e.g. FGWO_/WIPWO_/RAW_...)."""
    clique_members = {}
    for rank, cl in enumerate(cliques):
        for mid in cl.get("member_ids", []):
            clique_members.setdefault(mid, []).append(rank)
    community_labels = {}
    for com in comm_summary:
        bl = com["top_bottlenecks"][0]["label"] if com["top_bottlenecks"] else ""
        community_labels[str(com["community"])] = {"size": com["size"], "top_bottleneck": bl}
    doc = {
        "num_communities": n_comms,
        "modularity": round(modularity, 4),
        "node_community": dict(partition),
        "clique_members": clique_members,
        "community_labels": community_labels,
    }
    with open(path, "w", encoding="utf-8") as f:
        json.dump(doc, f)


def _print_headline(r):
    c = r["communities"]
    h = r["higher_order"]
    print("\n" + "-" * 60)
    print(f"MODULARITY {c['modularity']:.3f} across {c['num_communities']} bottleneck modules.")
    if c["top_communities"]:
        top = c["top_communities"][0]
        bl = top["top_bottlenecks"][0]["label"] if top["top_bottlenecks"] else "?"
        print(f"Biggest module: {top['size']} work orders bound by  {bl}")
    if h["top_bottleneck_cliques"]:
        cl = h["top_bottleneck_cliques"][0]
        bl = ", ".join(b["label"] for b in cl["shared_bottlenecks"]) or "(mixed)"
        print(f"Tightest clique: {cl['size']} products all fighting over  {bl}")
    print("-" * 60)


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
