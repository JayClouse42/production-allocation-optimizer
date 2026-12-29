"""Competitive-influence graph: tightened, multi-constraint, pruned.

Fixes the "everything that uses Molasses" blob that plain shared-supplier graphs
produce. Four moves:

  1. BINDING CONSTRAINTS ONLY. A supplier is a constraint only if it is genuinely
     scarce -- a positive solver shadow price (`pressure`), an observed `competed`
     edge, or a real (not sliver) oversubscription. Everything else is dropped, so
     abundant inputs never induce competition.  Each surviving constraint gets a
     scarcity weight lambda (the shadow price where we have it).
  2. FOOTPRINTS WITH DEPTH. Each work order's constraint footprint = the binding
     constraints it draws on directly PLUS those its input WIPs draw on (one BOM
     hop up), with the contested volume propagated -- so two FGs locked by a scarce
     RAW two levels up, through different WIPs, are correctly coupled.
  3. MULTI-CONSTRAINT EDGES. Two work orders are linked ONLY if they share >= 2
     binding constraints. Weight = sum over shared constraints of
     lambda_c * min(vol_i,c, vol_j,c) / pool_c, times (1 + log|shared|).  A pair
     that shares only ONE scarce input (the molasses star) gets NO edge.
  4. BACKBONE PRUNE. Keep each node's strongest edges (a disparity-style backbone)
     so clusters are crisp, not a hairball.

Louvain then clusters the pruned graph; each cluster reports its member work orders
BY NAME and the binding constraints that lock it together.

Read-only: never mutates the source graph.
"""
import math
from collections import defaultdict, Counter

import networkx as nx

from . import schema as S

try:
    import community as community_louvain  # python-louvain
    _HAS_LOUVAIN = True
except Exception:
    _HAS_LOUVAIN = False


def _num(v):
    return S.num(v)


# --------------------------------------------------------------------------
def binding_constraints(data, mode="balanced", oversub_min=0.25):
    """Return (B, out_edges, nodes).

    B : {supplier_id -> {lam, pool, why, ntargets, label, type}} for genuinely
        scarce suppliers only.
    mode: 'strict'   = shadow price (pressure) only,
          'balanced' = pressure OR competed OR oversub>=oversub_min,
          'loose'    = any oversubscription > 0.
    """
    nodes = {n["id"]: n for n in data["nodes"]}
    out = defaultdict(list)
    for e in data.get("edges", []):
        s, t = e.get("source"), e.get("target")
        if s in nodes and t in nodes and nodes[t].get("type") in S.CONSUMER_TYPES:
            out[s].append(e)

    B = {}
    for sid, oe in out.items():
        tgts = {e["target"] for e in oe}
        if len(tgts) < 2:
            continue
        n = nodes[sid]
        need = sum(S.edge_need(e) for e in oe)
        got = sum(S.edge_got(e) for e in oe)
        over = max(0.0, (need - got) / need) if need > 0 else 0.0
        if n.get("type") == "WIP_WO":              # a scarce WIP is itself a constraint
            fp = n.get("feas_pct")
            if fp is not None:
                over = max(over, 1.0 - _num(fp) / 100.0)
        pres = max(0.0, _num(n.get("pressure")))
        ncomp = sum(1 for e in oe if e.get("competed"))
        fcomp = (ncomp / len(oe)) if oe else 0.0

        lam = 0.0
        why = ""
        if pres > 0:
            lam, why = pres, "shadow price λ=%.2f" % pres
        elif mode != "strict" and fcomp > 0:
            lam, why = 0.4 + fcomp, "competed on %d edge(s)" % ncomp
        elif mode == "balanced" and over >= oversub_min:
            lam, why = over, "%.0f%% short" % (over * 100)
        elif mode == "loose" and over > 0:
            lam, why = over, "%.0f%% short" % (over * 100)

        if lam > 0:
            pool = sum(_num(e.get("_pool_total_lbs")) for e in oe)
            B[sid] = {"lam": round(lam, 4), "pool": max(pool, need, 1.0),
                      "why": why, "ntargets": len(tgts),
                      "label": S.node_label(n), "type": n.get("type")}
    return B, out, nodes


# --------------------------------------------------------------------------
def _footprints(data, B, out, nodes):
    """{consumer_id -> {constraint_id -> contested_volume}} with a 1-hop WIP lift."""
    # direct binding suppliers feeding each consumer, with need volume
    direct = defaultdict(lambda: defaultdict(float))
    for sid, oe in out.items():
        if sid not in B:
            continue
        for e in oe:
            direct[e["target"]][sid] += S.edge_need(e)

    # WIP -> FG edges: need on each, and each WIP's total output (to apportion)
    wip_to_fg = defaultdict(list)          # wip_id -> [(fg_id, need)]
    wip_out_total = defaultdict(float)
    for e in data.get("edges", []):
        s, t = e.get("source"), e.get("target")
        if s in nodes and t in nodes and nodes[s].get("type") == "WIP_WO" \
                and nodes[t].get("type") == "FG_WO":
            nd = S.edge_need(e)
            wip_to_fg[s].append((t, nd))
            wip_out_total[s] += nd

    foot = {}
    for cons, dd in direct.items():
        foot[cons] = dict(dd)

    # lift each FG's footprint with its input WIPs' binding constraints (apportioned)
    for wid, fgs in wip_to_fg.items():
        wdirect = direct.get(wid)
        wscarce = wid in B                    # the WIP itself is a constraint
        tot = wip_out_total.get(wid, 0.0)
        for (fg, nd) in fgs:
            share = (nd / tot) if tot > 0 else 0.0
            fp = foot.setdefault(fg, {})
            if wdirect:
                for c, vol in wdirect.items():
                    fp[c] = fp.get(c, 0.0) + vol * share
            if wscarce:
                fp[wid] = fp.get(wid, 0.0) + nd
    return foot


# --------------------------------------------------------------------------
def build_influence(data, mode="balanced", oversub_min=0.25, min_shared=2,
                    pair_cap=250, keep_per_node=10, fg_only_members=False):
    """Build the pruned competitive-influence graph and cluster it.

    Returns a dict: {params, summary, nodes[], edges[], clusters{}}.
    """
    B, out, nodes = binding_constraints(data, mode=mode, oversub_min=oversub_min)
    foot = _footprints(data, B, out, nodes)

    # keep only consumers that carry demand we care about (FGs, and scarce WIPs)
    def _keep_consumer(cid):
        n = nodes.get(cid) or {}
        if n.get("type") == "FG_WO":
            return True
        if n.get("type") == "WIP_WO":
            return (not fg_only_members) and (cid in B or len(foot.get(cid, ())) >= 2)
        return False

    foot = {c: fp for c, fp in foot.items() if fp and _keep_consumer(c)}

    # candidate pairs: co-occurrence over constraints (cap mega-generic constraints)
    cons_by_c = defaultdict(list)
    for cid, fp in foot.items():
        for c in fp:
            cons_by_c[c].append(cid)
    paircount = Counter()
    for c, lst in cons_by_c.items():
        if len(lst) > pair_cap:                # too generic to define a pairing alone
            continue
        lst = sorted(lst)
        for i in range(len(lst)):
            fi = foot[lst[i]]
            for j in range(i + 1, len(lst)):
                paircount[(lst[i], lst[j])] += 1

    # exact edge weights over the FULL shared set (mega constraints included in weight)
    raw_edges = []
    for (a, b), cnt in paircount.items():
        if cnt < min_shared:
            continue
        shared = set(foot[a]) & set(foot[b])
        if len(shared) < min_shared:
            continue
        w = 0.0
        for c in shared:
            info = B[c]
            vol = min(foot[a][c], foot[b][c])
            w += info["lam"] * vol / info["pool"]
        if w <= 0:
            continue
        w *= (1.0 + math.log(len(shared)))
        raw_edges.append((a, b, w, shared))

    # backbone prune: keep each node's strongest `keep_per_node` edges (union)
    by_node = defaultdict(list)
    for idx, (a, b, w, sh) in enumerate(raw_edges):
        by_node[a].append((w, idx))
        by_node[b].append((w, idx))
    keep_idx = set()
    for _n, lst in by_node.items():
        lst.sort(reverse=True)
        for _w, idx in lst[:keep_per_node]:
            keep_idx.add(idx)

    G = nx.Graph()
    for idx in keep_idx:
        a, b, w, sh = raw_edges[idx]
        G.add_edge(a, b, weight=w, shared=sorted(sh, key=lambda c: -B[c]["lam"]))

    # cluster the backbone
    if G.number_of_edges() and _HAS_LOUVAIN:
        part = community_louvain.best_partition(G, weight="weight", random_state=42)
        modularity = community_louvain.modularity(part, G, weight="weight")
        method = "louvain"
    elif G.number_of_edges():
        communities = nx.algorithms.community.greedy_modularity_communities(G, weight="weight")
        part = {}
        for ci, com in enumerate(communities):
            for nd in com:
                part[nd] = ci
        modularity = nx.algorithms.community.modularity(G, communities, weight="weight")
        method = "greedy"
    else:
        part, modularity, method = {}, 0.0, "none"

    # relabel clusters by size (0 = biggest)
    sizes = Counter(part.values())
    order = {old: new for new, (old, _c) in enumerate(sizes.most_common())}
    part = {nd: order[c] for nd, c in part.items()}

    # per-cluster: members + binding constraints that lock them
    members = defaultdict(list)
    for nd, c in part.items():
        members[c].append(nd)
    clusters = {}
    for c, mem in members.items():
        memset = set(mem)
        # count how many members each constraint binds, and its intra-cluster edge use
        cbind = Counter()
        for m in mem:
            for con in foot.get(m, {}):
                if con in B:
                    cbind[con] += 1
        cedge = Counter()
        for m in mem:
            for nb in G[m]:
                if nb in memset and nb > m:
                    for con in G[m][nb]["shared"]:
                        cedge[con] += 1
        cons_rank = sorted(cbind, key=lambda x: (-cedge.get(x, 0), -cbind[x], -B[x]["lam"]))
        constraints = []
        for con in cons_rank[:12]:
            info = B[con]
            constraints.append({"id": con, "label": info["label"], "type": info["type"],
                                "lam": info["lam"], "pool": round(info["pool"], 1),
                                "why": info["why"], "members_bound": cbind[con],
                                "edge_uses": cedge.get(con, 0)})
        mem_sorted = sorted(mem, key=lambda m: (nodes[m].get("type") != "FG_WO",
                                                -G.degree(m, weight="weight")))
        mem_out = []
        for m in mem_sorted:
            n = nodes[m]
            mem_out.append({"id": m, "label": S.node_label(n), "type": n.get("type"),
                            "feas": None if n.get("feas_pct") is None else _num(n.get("feas_pct")),
                            "wo": n.get("wo_num"),
                            "degree": round(G.degree(m, weight="weight"), 3)})
        fg_feas = [m["feas"] for m in mem_out
                   if m["type"] == "FG_WO" and m["feas"] is not None]
        _fmax = max(fg_feas) if fg_feas else 0.0
        _fmin = min(fg_feas) if fg_feas else 0.0
        clusters[str(c)] = {
            "size": len(mem),
            "n_fg": sum(1 for m in mem if nodes[m].get("type") == "FG_WO"),
            "n_wip": sum(1 for m in mem if nodes[m].get("type") == "WIP_WO"),
            "feas_max": round(_fmax, 1),
            "feas_min": round(_fmin, 1),
            "n_producing": sum(1 for x in fg_feas if x > 0.5),
            # a cut can reallocate only if something is producing (>0) AND something is
            # short (<100): all-0% clusters have nothing to free; all-100% have nobody to help.
            "actionable": bool(_fmax > 0.5 and _fmin < 99.5),
            "constraints": constraints,
            "members": mem_out,
        }

    node_out = []
    for nd in G.nodes():
        n = nodes[nd]
        node_out.append({"id": nd, "label": S.node_label(n), "type": n.get("type"),
                         "cluster": part.get(nd, -1),
                         "feas": None if n.get("feas_pct") is None else _num(n.get("feas_pct")),
                         "degree": round(G.degree(nd, weight="weight"), 3)})
    edge_out = []
    for a, b, dd in G.edges(data=True):
        edge_out.append({"a": a, "b": b, "w": round(dd["weight"], 4),
                         "shared": [B[c]["label"] for c in dd["shared"][:6]],
                         "n_shared": len(dd["shared"])})

    return {
        "params": {"mode": mode, "oversub_min": oversub_min, "min_shared": min_shared,
                   "keep_per_node": keep_per_node, "pair_cap": pair_cap,
                   "fg_only_members": fg_only_members},
        "summary": {"binding_constraints": len(B), "candidate_pairs": len(paircount),
                    "edges_pre_prune": len(raw_edges), "edges_kept": G.number_of_edges(),
                    "nodes": G.number_of_nodes(), "clusters": len(clusters),
                    "modularity": round(modularity, 4), "method": method},
        "nodes": node_out,
        "edges": edge_out,
        "clusters": clusters,
    }


# --------------------------------------------------------------------------
def _learned_depth_cap(data, legacy, margin=2, ceil=64):
    """Depth cap scaled to the engine's learned BOM depth (graph meta.max_bom_depth): never below the
    legacy literal (so shallow BOMs are unchanged), grows with learned depth + margin, hard-ceiled -
    so a deep 7-10 level BOM is walked to its raws instead of truncating at a hardcoded 6/8."""
    d = int((data.get("meta") or {}).get("max_bom_depth", 0) or 0)
    return max(int(legacy), min(d + int(margin), int(ceil)))


def multi_chain(data, fg_ids, max_depth=None):
    """Union of the upstream supply subgraphs of several FGs, annotated for the
    multi-FG traced-chain view.

    Returns {nodes[], edges[], fgs[]} where each node carries reached_by (which of
    the selected FGs pull from it), shared (>=2), is_binding, is_fork.
    """
    if max_depth is None:
        max_depth = _learned_depth_cap(data, 6)
    nodes = {n["id"]: n for n in data["nodes"]}
    B, _out, _n = binding_constraints(data)          # for is_binding tagging
    # reverse adjacency: consumer -> [(supplier, edge)]
    rev = defaultdict(list)
    for e in data.get("edges", []):
        s, t = e.get("source"), e.get("target")
        if s in nodes and t in nodes and nodes[t].get("type") in S.CONSUMER_TYPES:
            rev[t].append((s, e))

    fg_ids = [f for f in fg_ids if f in nodes]
    reached = defaultdict(set)        # node -> set(fg)
    sub_nodes = set()
    sub_edges = {}                    # (s,t) -> edge dict
    for fg in fg_ids:
        stack = [(fg, 0)]
        seen = set()
        while stack:
            cur, dep = stack.pop()
            if cur in seen or dep > max_depth:
                continue
            seen.add(cur)
            sub_nodes.add(cur)
            reached[cur].add(fg)
            for (sup, e) in rev.get(cur, ()):
                sub_nodes.add(sup)
                reached[sup].add(fg)
                key = (sup, cur)
                if key not in sub_edges:
                    sub_edges[key] = {"source": sup, "target": cur,
                                      "need": round(S.edge_need(e), 2),
                                      "got": round(S.edge_got(e), 2),
                                      "competed": bool(e.get("competed")),
                                      "component": e.get("component")}
                stack.append((sup, dep + 1))

    # fork = a node that (within the subgraph) feeds >=2 nodes AND is pulled by >=2 FGs
    outdeg = Counter(s for (s, t) in sub_edges)
    node_out = []
    for nd in sub_nodes:
        n = nodes[nd]
        rb = sorted(reached[nd])
        node_out.append({"id": nd, "label": S.node_label(n), "type": n.get("type"),
                         "reached_by": rb, "shared": len(rb) >= 2,
                         "is_binding": nd in B,
                         "is_fork": (len(rb) >= 2 and outdeg.get(nd, 0) >= 2),
                         "feas": None if n.get("feas_pct") is None else _num(n.get("feas_pct")),
                         "lam": B[nd]["lam"] if nd in B else None})
    edge_out = []
    for (s, t), e in sub_edges.items():
        e2 = dict(e)
        inter = sorted(reached[s] & reached[t])
        e2["shared"] = len(inter) >= 2
        e2["fgs"] = inter                       # which selected FGs pull through this edge
        edge_out.append(e2)
    fgs_meta = [{"id": f, "label": S.node_label(nodes[f]),
                 "feas": None if nodes[f].get("feas_pct") is None else _num(nodes[f].get("feas_pct"))}
                for f in fg_ids]
    return {"nodes": node_out, "edges": edge_out, "fgs": fgs_meta}


def influence_web(data, fg_ids, max_depth=None):
    """Simplified INFLUENCE WEB for the 3D trace: only the SHARED components (materials / WIPs
    that feed >= 2 of the selected FGs -- the things a cut's influence actually travels through),
    the FG<->hub links, and a per-FG catch-all of NON-shared supply (what would just ORPHAN on a
    cut). No per-component listing -- exactly what you need to trace how a cut on one FG reaches
    the others."""
    if max_depth is None:
        max_depth = _learned_depth_cap(data, 6)
    nodes = {n["id"]: n for n in data["nodes"]}
    B, _out, _n = binding_constraints(data)
    rev = defaultdict(list)                       # consumer -> [(supplier, edge)]
    for e in data.get("edges", []):
        s, t = e.get("source"), e.get("target")
        if s in nodes and t in nodes and nodes[t].get("type") in S.CONSUMER_TYPES:
            rev[t].append((s, e))

    fg_ids = [f for f in fg_ids if f in nodes]
    reached = defaultdict(set)                     # supply node -> set(fg that reach it)
    need_by = defaultdict(lambda: defaultdict(float))
    for fg in fg_ids:
        stack, seen = [(fg, 0)], set()
        while stack:
            cur, dep = stack.pop()
            if cur in seen or dep > max_depth:
                continue
            seen.add(cur)
            for (sup, e) in rev.get(cur, ()):
                reached[sup].add(fg)
                need_by[sup][fg] += S.edge_need(e)
                stack.append((sup, dep + 1))

    hubs = []
    for sid, fgs in reached.items():
        if len(fgs) >= 2:                          # SHARED -> a hub that transmits influence
            n = nodes[sid]
            hubs.append({"id": sid, "label": S.node_label(n), "type": n.get("type"),
                         "reached_by": sorted(fgs), "n_fg": len(fgs),
                         "is_binding": sid in B,
                         "lam": B[sid]["lam"] if sid in B else None,
                         "need": round(sum(need_by[sid].values()), 1)})
    hub_ids = {h["id"] for h in hubs}
    edges = []
    for h in hubs:
        for fg in h["reached_by"]:
            edges.append({"fg": fg, "hub": h["id"], "need": round(need_by[h["id"]][fg], 1)})

    orphan = defaultdict(lambda: [0, 0.0])         # fg -> [count, need] of its NON-shared supply
    for sid, fgs in reached.items():
        if len(fgs) == 1 and sid not in hub_ids:
            fg = next(iter(fgs))
            orphan[fg][0] += 1
            orphan[fg][1] += sum(need_by[sid].values())

    fgs_meta2 = [{"id": f, "label": S.node_label(nodes[f]),
                  "feas": None if nodes[f].get("feas_pct") is None else S.num(nodes[f].get("feas_pct")),
                  "orphan_count": orphan[f][0], "orphan_need": round(orphan[f][1], 1)}
                 for f in fg_ids]
    hubs.sort(key=lambda h: -h["n_fg"])            # most-connecting hubs first
    return {"fgs": fgs_meta2, "hubs": hubs, "edges": edges}


def flow_web(data, fg_ids, max_fg=200, max_depth=8):
    """The FLOW network for the 3D trace: components -> WIP WOs -> FG WOs, with the real base
    FLOW (got qty) on every edge -- so a cut can later show the delta + direction of flow as the
    released qty routes back through the WIPs. WIP WOs are shown (they are the redirect/release
    junctions). Shared components (>=2 consumers) are shown as nodes; each WO's private supply is
    folded into a per-WO orphan catch-all (what just dead-ends on a cut)."""
    nodes = {n["id"]: n for n in data["nodes"]}
    B, _o, _n = binding_constraints(data)
    rev = defaultdict(list)                         # consumer -> [(supplier, edge)]
    for e in data.get("edges", []):
        s, t = e.get("source"), e.get("target")
        if s in nodes and t in nodes and nodes[t].get("type") in S.CONSUMER_TYPES:
            rev[t].append((s, e))

    fg_ids = [f for f in fg_ids if f in nodes]
    # PRODUCING (green) FGs first, so a big cluster's cap never hides the ones worth cutting
    fg_ids.sort(key=lambda f: -_num(nodes[f].get("feas_pct")))
    n_total_fg = len(fg_ids)
    capped = n_total_fg > max_fg
    fg_ids = fg_ids[:max_fg]

    wo_set = set(fg_ids)                            # FG + WIP work orders in the network
    edges_acc = {}                                  # (src,dst) -> [flow(got), need]
    consumers_of = defaultdict(set)                 # supplier -> {consumer WOs}
    seen, stack = set(), list(fg_ids)
    while stack:
        cur = stack.pop()
        if cur in seen:
            continue
        seen.add(cur)
        for (sup, e) in rev.get(cur, ()):
            acc = edges_acc.setdefault((sup, cur), [0.0, 0.0])
            acc[0] += S.edge_got(e)
            acc[1] += S.edge_need(e)
            consumers_of[sup].add(cur)
            if nodes[sup].get("type") == "WIP_WO":
                wo_set.add(sup)
                if sup not in seen:
                    stack.append(sup)

    comp_ids = set(c for c, cons in consumers_of.items()
                   if nodes[c].get("type") in S.SUPPLY_TYPES and len(cons) >= 2)
    shown = wo_set | comp_ids

    fgs, wips = [], []
    for w in wo_set:
        n = nodes[w]
        meta = {"id": w, "label": S.node_label(n),
                "feas": None if n.get("feas_pct") is None else S.num(n.get("feas_pct")),
                "level": int(n.get("bom_depth", 0) or 0)}   # BOM depth for the depth-columned overlay
        (fgs if n.get("type") == "FG_WO" else wips).append(meta)
    comps = [{"id": c, "label": S.node_label(nodes[c]), "is_binding": c in B,
              "lam": B[c]["lam"] if c in B else None, "n_consumers": len(consumers_of[c]),
              "level": int(nodes[c].get("bom_depth", 0) or 0)}   # raws/supply sit at their own depth (0)
             for c in comp_ids]

    edges, orphan = [], defaultdict(lambda: [0, 0.0])
    orphan_items = defaultdict(list)                # per-WO private component identities [{id, flow}]
    for (src, dst), (flow, need) in edges_acc.items():
        if src in shown and dst in shown:
            edges.append({"src": src, "dst": dst, "flow": round(flow, 1), "need": round(need, 1)})
        elif dst in shown:                          # src is a private component -> orphan for dst
            orphan[dst][0] += 1
            orphan[dst][1] += flow
            # KEEP the component's identity (not just the aggregate) so a cut can NAME which
            # materials orphan, and never mislabel them as the WO/FG (user 2026-09-09).
            orphan_items[dst].append({"id": src, "flow": round(flow, 1)})
    for m in fgs + wips:
        o = orphan.get(m["id"], [0, 0.0])
        m["orphan_count"] = o[0]
        m["orphan_flow"] = round(o[1], 1)
        m["orphan_items"] = orphan_items.get(m["id"], [])

    comps.sort(key=lambda c: -c["n_consumers"])
    return {"fgs": fgs, "wips": wips, "comps": comps, "edges": edges,
            "capped": capped, "max_fg": max_fg, "n_total_fg": n_total_fg}


def flow_cut(data, fg_ids, target, factor, web=None):
    """Simulate cutting `target` to `factor` of plan and PROPAGATE the flow delta across the
    network (first-order conservation, the graph-only estimate). The released qty flows back up
    the target's edges (release), gets handed to OTHER short consumers at each shared node
    (redirect, in priority order), and where a WIP's freed output finds no taker it makes less and
    releases its own inputs; anything nobody can use ORPHANS. Returns per-edge signed deltas so the
    web can light green (gained) / red (released) and mark orphans."""
    from collections import deque
    web = web if web is not None else flow_web(data, fg_ids)
    if target not in set(f["id"] for f in web["fgs"]):
        return {"error": "target %s is not one of the traced FGs" % target}
    nodes = {n["id"]: n for n in data["nodes"]}
    is_wip = set(w["id"] for w in web["wips"])

    def prio(nid):
        return _num(nodes.get(nid, {}).get("pressure"))

    in_edges, out_edges, eobj = defaultdict(list), defaultdict(list), {}
    for e in web["edges"]:
        o = [e["src"], e["dst"], float(e["flow"]), float(e["need"]), 0.0]   # src,dst,flow,need,delta
        eobj[(e["src"], e["dst"])] = o
        in_edges[e["dst"]].append(o)
        out_edges[e["src"]].append(o)

    priv_in, priv_items = {}, {}
    for m in web["fgs"] + web["wips"]:
        priv_in[m["id"]] = _num(m.get("orphan_flow"))       # each WO's private (exclusive) input flow
        priv_items[m["id"]] = m.get("orphan_items") or []   # ...and WHICH components make it up
    freed, orphan, q = defaultdict(float), defaultdict(float), deque()

    def _spill_private(wo_id, amount):
        # A WO's private/exclusive components return to on-hand unredirected -> ORPHANED, attributed
        # to the actual COMPONENT nodes (never the WO/FG - a finished good cannot itself be orphaned).
        if amount <= 1e-9:
            return
        items = priv_items.get(wo_id) or []
        tot = sum(_num(it.get("flow")) for it in items)
        if tot > 1e-9:
            for it in items:
                orphan[it["id"]] += amount * (_num(it.get("flow")) / tot)
        # else: no nameable private components -> nothing to attribute (keeps totals honest)

    # a WO's private/exclusive raws return to on-hand and, being unredirected, are ORPHANED (user rule)
    _spill_private(target, priv_in.get(target, 0.0) * (1.0 - factor))
    for o in in_edges.get(target, []):                 # cut: target pulls (1-factor) less
        rel = o[2] * (1.0 - factor)
        if rel <= 1e-9:
            continue
        o[4] -= rel
        o[2] -= rel
        freed[o[0]] += rel
        q.append(o[0])

    it = 0
    while q and it < 40000:
        it += 1
        x = q.popleft()
        avail = freed[x]
        if avail <= 1e-9:
            continue
        freed[x] = 0.0
        cons = [o for o in out_edges.get(x, []) if o[1] != target and (o[3] - o[2]) > 1e-9]
        cons.sort(key=lambda o: -prio(o[1]))
        for o in cons:                                 # redirect freed x to short consumers, by priority
            if avail <= 1e-9:
                break
            give = min(avail, o[3] - o[2])
            if give <= 1e-9:
                continue
            o[4] += give
            o[2] += give
            avail -= give
            if o[1] in is_wip:                         # a WIP that gets more makes more -> extra output
                freed[o[1]] += give
                q.append(o[1])
        if avail > 1e-9:
            if x in is_wip:                            # WIP's free output unused -> make less -> release inputs
                tot_in = sum(o[2] for o in in_edges.get(x, [])) + priv_in.get(x, 0.0)
                if tot_in <= 1e-9:
                    orphan[x] += avail                 # no taker, returns to OH unredirected -> orphan
                else:
                    for ie in in_edges.get(x, []):     # shared inputs release back (red edges continue)
                        red = min(ie[2], avail * (ie[2] / tot_in))
                        if red <= 1e-9:
                            continue
                        ie[4] -= red
                        ie[2] -= red
                        freed[ie[0]] += red
                        q.append(ie[0])
                    ohr = avail * priv_in.get(x, 0.0) / tot_in   # private raws -> OH, unredirected -> orphan
                    _spill_private(x, ohr)                        # attribute to the real components, not the WIP WO
            else:
                orphan[x] += avail                     # component nobody can use -> orphan

    edges_out = [{"src": s, "dst": d, "delta": round(o[4], 1), "base": round(o[2] - o[4], 1)}
                 for (s, d), o in eobj.items() if abs(o[4]) > 1e-6]
    # Orphans are ALWAYS components/supply that return to stock - never a WO/FG (safety filter).
    orphan_out = sorted(({"id": k, "label": S.node_label(nodes[k]), "qty": round(v, 1)}
                         for k, v in orphan.items()
                         if v > 1e-6 and nodes.get(k, {}).get("type") not in S.CONSUMER_TYPES),
                        key=lambda z: -z["qty"])[:15]
    fg_delta = {}
    for f in web["fgs"]:
        s = sum(o[4] for o in in_edges.get(f["id"], []))
        if abs(s) > 1e-6:
            fg_delta[f["id"]] = round(s, 1)
    # Per-FG feasibility BEFORE -> AFTER (first-order estimate, user 2026-09-09): the sidebar was
    # showing only cut/redirected/orphaned totals; a planner needs to SEE which FG gains and by how
    # many points.  before = the real optimizer feasibility; the change in points = the FG's net
    # inbound-flow delta as a fraction of its inbound need (the same flow the arrows draw); after is
    # clamped to 0..100.  The cut target is included (its points go DOWN) so the trade is explicit.
    fg_feas = []
    for f in web["fgs"]:
        fid = f["id"]
        d = fg_delta.get(fid, 0.0)
        if fid != target and abs(d) <= 1e-6:
            continue
        before = _num(f.get("feas"))
        if fid == target:
            after = max(0.0, min(100.0, before * factor))   # target now plans factor*plan -> makes ~factor of before
        else:
            need_in = sum(o[3] for o in in_edges.get(fid, []))
            dpts = (100.0 * d / need_in) if need_in > 1e-9 else 0.0
            after = max(0.0, min(100.0, before + dpts))
        fg_feas.append({"id": fid, "label": S.node_label(nodes[fid]),
                        "before": round(before, 1), "after": round(after, 1),
                        "dpts": round(after - before, 1), "is_target": (fid == target)})
    fg_feas.sort(key=lambda z: (z["is_target"], -z["dpts"]))   # winners first, cut target last
    cut_qty = round(sum(-o[4] for o in in_edges.get(target, []) if o[4] < 0)
                    + priv_in.get(target, 0.0) * (1.0 - factor), 1)
    return {"ok": True, "target": target, "factor": factor, "cut_qty": cut_qty,
            "edges": edges_out, "orphans": orphan_out, "fg_delta": fg_delta, "fg_feas": fg_feas,
            "redirected": round(sum(e["delta"] for e in edges_out if e["delta"] > 0), 1),
            "orphaned": round(sum(o["qty"] for o in orphan_out), 1)}
