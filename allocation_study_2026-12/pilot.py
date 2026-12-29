#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Phase-0 pilot: random factory generator + 3-tier accept gate + method sweep.

Generates knob-driven synthetic plants, writes each as a factory JSON the engine's
offline stub can inject (FROBOZZ_FACTORY_FILE), runs the 3-tier accept gate, and (for
accepted factories) solves under each allocation method, capturing normalized metrics.

Usage:
  py pilot.py one                 # generate+validate+run ONE factory end-to-end (smoke test)
  py pilot.py run [N_per_cell]    # full pilot: 2x2 design (scarcity x dispersion)
"""
import os, sys, json, math, random, subprocess, re, glob

HERE      = os.path.dirname(os.path.abspath(__file__))
VIEWER    = r"C:\Users\Owner\OneDrive\Documents\Python scripts\frobozz_brain_analytics\unified_viewer"
ENGINE    = os.path.join(VIEWER, "Frobozz OP 1.py")
GRAPH     = os.path.join(VIEWER, "OP output", "optimizer_graph.json")
PY        = r"C:\Users\Owner\AppData\Local\Programs\Python\Launcher\py.exe"
FAC_DIR   = os.path.join(HERE, "factories")
RUN_TIMEOUT = 240            # seconds per engine solve (tier-2 hang guard)
METHODS = [("profit_minded",""), ("fill_rate",""), ("fill_rate","mrp_fcfs")]  # (mode, alloc)
METHOD_LABEL = {("profit_minded",""):"profit_minded", ("fill_rate",""):"fill_rate",
                ("fill_rate","mrp_fcfs"):"mrp_fcfs"}

# ---------------------------------------------------------------- generation
def gen_factory(seed, knobs):
    rng = random.Random(seed)
    n_fg      = knobs["n_fg"]
    n_shared  = knobs["n_shared_raws"]
    max_depth = knobs["bom_depth"]
    phantom_p = knobs["phantom_prob"]
    storage_p = knobs["storage_wip_prob"]
    po_dens   = knobs["po_density"]
    scarcity  = knobs["scarcity"]            # (OH+PO) supply / total raw demand
    disp      = knobs["margin_dispersion"]   # 'low' | 'high'

    F = dict(ITEMS={}, BOM={}, ON_HAND={}, FG_ON_HAND={}, POS={}, WORK_ORDERS={},
             SALES_ORDERS={}, FORECAST={}, COST={}, SELL_PRICE={}, SAFETY_STOCK={},
             BATCH={}, WP_ORDERS={}, DIV_MAP={}, BA_SIZE={}, BA_BOM={}, NW_LBS={},
             UOM_CONV={}, LINE_UOM={})
    cnt = dict(phantom=0, storage=0, produced=0, wip=0, depth_max=1)

    shared = [f"SR{i}" for i in range(n_shared)]
    for r in shared:
        F["ITEMS"][r] = dict(kind="RAW", gl="IN01", stk="LB", desc=f"shared raw {r}",
                             stkt="", lbs_per_unit=1.0)
        F["COST"][r]  = ("A1", round(rng.uniform(0.5, 3.0), 2))
    PKG = "PKGA"
    F["ITEMS"][PKG] = dict(kind="PKG", gl="PS01", stk="EA", desc="abundant box",
                           stkt="", lbs_per_unit=0.1)
    F["COST"][PKG] = ("P1", 0.15); F["ON_HAND"][PKG] = 1e7

    shared_demand = {r: 0.0 for r in shared}

    def make_chain(fg, i, raws_perunit, wo_qty, fg_start):
        """Build FG -> [WIP chain, 1:1 hops] -> shared raws(+dedicated).  Returns FG's
        direct component list.  Intermediate hops are 1:1 so raw demand = wo_qty*peru."""
        depth = rng.randint(1, max_depth)
        cnt["depth_max"] = max(cnt["depth_max"], depth)
        # bottom component list (shared raws at their per-unit intensity + maybe dedicated + pkg)
        bottom = []
        for r, peru in raws_perunit:
            bottom.append((r, peru)); shared_demand[r] += peru * wo_qty
        if rng.random() < 0.5:
            dr = f"DR{i:03d}"
            F["ITEMS"][dr] = dict(kind="RAW", gl="IN01", stk="LB", desc=f"ded raw {i}",
                                  stkt="", lbs_per_unit=1.0)
            F["COST"][dr] = ("A1", round(rng.uniform(0.3, 2.0), 2))
            peru = float(rng.choice([1, 2])); bottom.append((dr, peru))
            F["ON_HAND"][dr] = peru * wo_qty * rng.uniform(1.1, 2.0)   # dedicated: ample
        if depth == 1:
            bottom.append((PKG, float(rng.choice([6, 12, 24]))))
            return bottom
        # depth>1: FG -> W1 -> ... -> W(depth-1) -> bottom ; FG also carries the pkg
        prev = fg
        for d in range(1, depth):
            w = f"WIP_{i:03d}_{d}"; cnt["wip"] += 1
            kind_roll = rng.random()
            is_phantom = kind_roll < phantom_p
            is_storage = (not is_phantom) and (kind_roll < phantom_p + storage_p)
            F["ITEMS"][w] = dict(kind="WIP", gl=("IP02" if is_phantom else "IP01"),
                                 stk="LB", desc=f"wip {i}.{d}",
                                 stkt=("0" if is_phantom else ""), lbs_per_unit=1.0)
            # link parent -> this wip (1:1)
            if prev == fg:
                fg_direct = [(w, 1.0), (PKG, float(rng.choice([6, 12, 24])))]
            else:
                F["BOM"][prev] = [(w, 1.0)]
            if is_phantom:
                cnt["phantom"] += 1                         # no WO, no OH (made on demand)
            elif is_storage:
                cnt["storage"] += 1
                F["ON_HAND"][w] = wo_qty * rng.uniform(0.6, 1.2)
            else:
                cnt["produced"] += 1
                bm = 10
                F["BATCH"][w] = dict(qty=bm, mn=bm, mx=40000, mult=bm, ba=bm)
                q = int(math.ceil(wo_qty / bm)) * bm
                F["WORK_ORDERS"][w] = [(float(q), 0, max(1, fg_start - 1))]
            prev = w
        F["BOM"][prev] = bottom                             # last WIP -> raws
        return fg_direct

    for i in range(n_fg):
        fg = f"FG{i:03d}"
        F["ITEMS"][fg] = dict(kind="FG", gl="FG01", stk="CS", desc=f"FG {i}",
                              stkt="", lbs_per_unit=float(rng.choice([12, 18, 24, 30])))
        F["DIV_MAP"][fg] = "CODE_1"
        so_qty = 50 * rng.randint(2, 20)
        F["SALES_ORDERS"][fg] = [(float(so_qty), rng.randint(10, 20))]
        ss = 0.0
        if rng.random() < 0.3:
            ss = float(50 * rng.randint(1, 4)); F["SAFETY_STOCK"][fg] = ss
        if rng.random() < 0.2:
            F["FORECAST"][fg] = [(float(50 * rng.randint(2, 6)), rng.randint(30, 50))]
        mult = rng.choice([10, 25, 50])
        F["BATCH"][fg] = dict(qty=mult, mn=mult, mx=40000, mult=mult, ba=mult)
        need = so_qty + ss
        wo_qty = max(mult, int(math.ceil(need / mult)) * mult)
        if rng.random() < 0.3:
            wo_qty += mult * rng.randint(1, 3)               # overage/cut candidate
        fg_start = rng.randint(1, 6); fg_done = fg_start + rng.randint(5, 10)
        F["WORK_ORDERS"][fg] = [(float(wo_qty), fg_start, fg_done)]
        # which shared raws + intensities (raw-efficiency varies between FGs).  REALISM (user
        # 2026-12-21): most FGs have ONE binding scarce input; two-at-once (which is what strands
        # material and makes naive FCFS lose money) is the exception, so losses stay occasional.
        k_shared = 1 if (len(shared) < 2 or rng.random() < 0.75) else 2
        myshared = rng.sample(shared, k=min(len(shared), k_shared))
        raws_perunit = [(r, float(rng.choice([1, 2, 3, 4, 6]))) for r in myshared]
        F["BOM"][fg] = make_chain(fg, i, raws_perunit, wo_qty, fg_start)
        F["FG_ON_HAND"][fg] = 0.0
        # cost/margin: COST[fg] is the standard cost driving profit_minded's margin ranking
        base = round(rng.uniform(6.0, 12.0), 2)
        F["COST"][fg] = ("I1", base)
        if isinstance(disp, (int, float)):
            # CONTINUOUS dispersion (Phase 2): disp is a margin coefficient-of-variation.  Draw the
            # per-unit margin from a lognormal with mean ~15 and that CV, so low CV -> nearly uniform
            # margins (fill_rate ~ profit_minded) and high CV -> a few very-high-margin FGs that only a
            # value-aware allocator will protect.  Smoothly interpolates Phase 1's low/high categories.
            cv = max(1e-3, float(disp)); mu_m = 15.0
            sigma = math.sqrt(math.log(1.0 + cv * cv)); mu = math.log(mu_m) - 0.5 * sigma * sigma
            margin = round(max(1.0, rng.lognormvariate(mu, sigma)), 2)
        elif disp == "high":
            margin = float(rng.choice([2, 4, 8, 20, 45, 70]))
        else:
            margin = round(rng.uniform(8, 12), 2)
        F["SELL_PRICE"][fg] = round(base + margin, 2)

    # scarcity: set total shared-raw supply = scarcity * demand, split OH vs timed PO by po_density.
    # Prune shared raws nothing consumes (realism: no orphan materials in the dataset).
    for r in list(shared):
        dem = shared_demand[r]
        if dem <= 0:
            F["ITEMS"].pop(r, None); F["COST"].pop(r, None)
            F["ON_HAND"].pop(r, None); F["POS"].pop(r, None)
            continue
        total = scarcity * dem
        po_frac = po_dens if rng.random() < 0.8 else 0.0
        F["ON_HAND"][r] = round(total * (1.0 - po_frac), 1)
        if po_frac > 0:
            F["POS"][r] = [(round(total * po_frac, 1), rng.randint(5, 20))]

    F["factory_id"] = knobs["fid"]
    F["meta"] = dict(seed=seed, **{k: knobs[k] for k in
                     ("n_fg","n_shared_raws","bom_depth","phantom_prob","storage_wip_prob",
                      "po_density","scarcity","margin_dispersion","cell")},
                     phantoms=cnt["phantom"], storage_wip=cnt["storage"],
                     produced_wip=cnt["produced"], wip_total=cnt["wip"], depth_realized=cnt["depth_max"])
    return F

# ---------------------------------------------------------------- tier-1 structural validation
def validate_structural(F):
    reasons = []
    items = F["ITEMS"]; bom = F["BOM"]
    def is_raw(x): return items.get(x, {}).get("kind") in ("RAW", "PKG")
    # all components resolve
    for parent, comps in bom.items():
        for c, q in comps:
            if c not in items: reasons.append(f"BOM {parent}->{c}: unknown item")
            if q <= 0:         reasons.append(f"BOM {parent}->{c}: nonpositive qty")
    # DAG (no cycles) + every FG reaches a raw
    def reaches_raw(x, seen):
        if x in seen: return False                 # cycle
        if is_raw(x): return True
        seen = seen | {x}
        kids = bom.get(x, [])
        if not kids: return False
        return any(reaches_raw(c, seen) for c, _ in kids)
    fgs = [k for k, v in items.items() if v.get("kind") == "FG"]
    for fg in fgs:
        if not reaches_raw(fg, set()):
            reasons.append(f"{fg}: cycle or no raw at bottom of BOM")
    # phantoms: stkt 0 AND no work order
    for it, v in items.items():
        if v.get("stkt") == "0" and it in F["WORK_ORDERS"]:
            reasons.append(f"{it}: phantom (stkt=0) must not have a work order")
    # every FG has demand + a WO
    for fg in fgs:
        if fg not in F["SALES_ORDERS"] and fg not in F["FORECAST"]:
            reasons.append(f"{fg}: no demand")
        if fg not in F["WORK_ORDERS"]:
            reasons.append(f"{fg}: no work order")
    # at least one shared raw is contested (demand from >=2 FGs) and tight on input
    return (len(reasons) == 0), reasons

# ---------------------------------------------------------------- engine run (tier-2 + metrics)
def _item_of(n):
    it = n.get("item")
    if it: return str(it).strip()
    nid = str(n.get("id", ""))
    m = re.match(r"FGWO_(.+)_\d+$", nid) or re.match(r"SO_\d+_(.+)$", nid)
    return m.group(1) if m else None

def tier_demands(F):
    """Per-FG stated demand by tier, straight from the plant definition:
       (sales-order qty, safety-stock target, forecast qty).  Authoritative denominators
       for the per-tier (SO/SS/FC) fill breakdown - the engine's running total tracks SO only."""
    t = {}
    for fg, v in F.get("ITEMS", {}).items():
        if v.get("kind") != "FG":
            continue
        so = sum(float(q) for q, *_ in F.get("SALES_ORDERS", {}).get(fg, []))
        ss = float(F.get("SAFETY_STOCK", {}).get(fg, 0.0) or 0.0)
        fc = sum(float(q) for q, *_ in F.get("FORECAST", {}).get(fg, []))
        t[fg] = (so, ss, fc)
    return t

def attribute_tiers(made, tiers, so_dem_g=None, so_fill_g=None):
    """Per-tier (SO / safety-stock / forecast) demand and fill, and firm-order status.

    SO tier is taken from the engine's own SO nodes (so_dem_g = SO qty, so_fill_g = delivered
    qty), so it is timing-aware and sums exactly to the engine running total (the headline
    fill rate). Safety stock and forecast are filled only from production SURPLUS beyond the
    firm order: for each FG we earmark the full sales order first (the larger of the engine's
    SO demand and the plant's stated SO, so production for an SO the engine dropped from its
    running total can't leak into the lower tiers), then give the remainder to safety stock,
    then to forecast. Order status (fully / partially / abandoned) is the engine's delivered
    share of each firm order."""
    so_dem_g = so_dem_g or {}; so_fill_g = so_fill_g or {}
    so_d = ss_d = fc_d = so_f = ss_f = fc_f = 0.0
    full_n = part_n = aband_n = ncust = 0
    for fg, (so_stated, ss, fc) in (tiers or {}).items():
        m   = float(made.get(fg, 0.0) or 0.0)
        sod = float(so_dem_g.get(fg, 0.0) or 0.0)
        sof = float(so_fill_g.get(fg, 0.0) or 0.0)
        so_d += sod; so_f += sof
        surplus = max(0.0, m - max(sod, so_stated))
        ssf = min(surplus, ss); surplus -= ssf
        fcf = min(surplus, fc)
        ss_d += ss; fc_d += fc; ss_f += ssf; fc_f += fcf
        if sod > 1e-9:
            ncust += 1
            ratio = sof / sod
            if ratio <= 1e-3:    aband_n += 1
            elif ratio >= 0.999: full_n += 1
            else:                part_n += 1
    return dict(n_customers=ncust, abandoned=aband_n, filled_full=full_n, filled_partial=part_n,
                tier_dem=dict(so=round(so_d,1), ss=round(ss_d,1), fc=round(fc_d,1)),
                tier_fill=dict(so=round(so_f,1), ss=round(ss_f,1), fc=round(fc_f,1)))

def run_engine(factory_file, mode, alloc):
    env = dict(os.environ)
    env.update(OFFLINE="1", FROBOZZ_FACTORY_FILE=factory_file, FROBOZZ_MODE=mode,
               FROBOZZ_ALLOC_MODE=alloc, FROBOZZ_OFFLINE_CUTDEMO="0", FROBOZZ_TEST_SCEN="0")
    env.pop("FROBOZZ_OFFLINE_LEGACY", None)
    try:
        p = subprocess.run([PY, ENGINE], cwd=VIEWER, env=env, capture_output=True,
                           text=True, timeout=RUN_TIMEOUT)
    except subprocess.TimeoutExpired:
        return dict(ok=False, why="timeout")
    if p.returncode != 0:
        tail = (p.stdout or "")[-400:] + (p.stderr or "")[-400:]
        return dict(ok=False, why=f"exit {p.returncode}: {tail.strip()[-300:]}")
    m = re.search(r"fill (\d+)/(\d+) qty \(([\d.]+)%\).*?\$([\d,]+)/\$([\d,]+).*?margin \$([\-\d,]+) \(cost \$([\-\d,]+)\)",
                  p.stdout)
    if not m:
        return dict(ok=False, why="no RUNNING TOTAL in output")
    r = dict(ok=True, units=int(m.group(1)), demand_units=int(m.group(2)),
             fill_pct=float(m.group(3)), revenue=int(m.group(4).replace(",","")),
             sales_value=int(m.group(5).replace(",","")),
             margin=int(m.group(6).replace(",","")), cost=int(m.group(7).replace(",","")))
    # service / abandonment from the graph
    try:
        g = json.load(open(GRAPH, encoding="utf-8"))
        made, dem = {}, {}
        for n in g["nodes"]:
            t = n.get("type")
            if t == "FG_WO":
                it = _item_of(n); made[it] = made.get(it,0.0)+float(n.get("qty_planned") or 0)*float(n.get("feas_pct") or 0)/100.0
            elif t == "SO":
                it = _item_of(n)
                if it: dem[it] = dem.get(it,0.0)+float(n.get("qty") or 0)
        fgs = [it for it in dem if dem[it] > 1e-9]
        r["n_customers"] = len(fgs)
        r["abandoned"]   = sum(1 for it in fgs if made.get(it,0.0) <= 1e-6)
    except Exception as e:
        r["n_customers"] = r["abandoned"] = None
    return r

# ---------------------------------------------------------------- orchestration
def design_cells():
    return [("tight","low"),("tight","high"),("loose","low"),("loose","high")]

def knobs_for(cell, rng, fid):
    scar = rng.uniform(0.30, 0.55) if cell[0]=="tight" else rng.uniform(0.95, 1.30)
    return dict(fid=fid, cell=f"{cell[0]}-{cell[1]}",
                n_fg=rng.randint(6, 18), n_shared_raws=rng.randint(2, 5),
                bom_depth=rng.randint(1, 4), phantom_prob=rng.uniform(0.1, 0.4),
                storage_wip_prob=rng.uniform(0.1, 0.3), po_density=rng.choice([0.0, 0.2, 0.35]),
                scarcity=scar, margin_dispersion=cell[1])

def accept_gate(F, factory_file):
    ok1, reasons = validate_structural(F)
    if not ok1: return dict(stage="tier1", accepted=False, reasons=reasons[:4])
    smoke = run_engine(factory_file, "fill_rate", "")          # tier-2 runnability
    if not smoke["ok"]: return dict(stage="tier2", accepted=False, reasons=[smoke["why"]])
    # tier-3 realism / non-degenerate (reported; reject only pathological trivial/dead)
    fp = smoke["fill_pct"]
    if fp >= 99.95: return dict(stage="tier3", accepted=False, reasons=[f"trivial (fill {fp}% - no contention)"])
    if fp <= 0.05:  return dict(stage="tier3", accepted=False, reasons=[f"dead (fill {fp}% - nothing feasible)"])
    return dict(stage="accepted", accepted=True, reasons=[], smoke_fill=fp)

def main():
    os.makedirs(FAC_DIR, exist_ok=True)
    cmd = sys.argv[1] if len(sys.argv) > 1 else "one"
    if cmd == "one":
        rng = random.Random(1001)
        F = gen_factory(1001, knobs_for(("tight","high"), rng, "T0001"))
        ff = os.path.join(FAC_DIR, "T0001.json"); json.dump(F, open(ff,"w"), indent=0)
        ok, reasons = validate_structural(F)
        print(f"tier1 structural: {'PASS' if ok else 'FAIL'} {reasons[:4]}")
        print(f"meta: {F['meta']}")
        for mode, alloc in METHODS:
            res = run_engine(ff, mode, alloc)
            print(f"  {METHOD_LABEL[(mode,alloc)]:16s} -> {res}")
        return
    # full pilot
    n_per = int(sys.argv[2]) if len(sys.argv) > 2 else 5
    rows = []; yield_log = []
    fid_n = 0
    for cell in design_cells():
        crng = random.Random(hash(cell) & 0x7fffffff)
        for rep in range(n_per):
            fid_n += 1; fid = f"F{fid_n:04d}"; seed = 7000 + fid_n
            krng = random.Random(seed)
            F = gen_factory(seed, knobs_for(cell, krng, fid))
            ff = os.path.join(FAC_DIR, fid + ".json"); json.dump(F, open(ff,"w"), indent=0)
            gate = accept_gate(F, ff)
            yield_log.append(dict(fid=fid, cell=f"{cell[0]}-{cell[1]}", **gate,
                                  meta={k:F["meta"][k] for k in ("n_fg","bom_depth","phantoms",
                                        "storage_wip","produced_wip","n_shared_raws","scarcity")}))
            if not gate["accepted"]:
                print(f"REJECT {fid} [{gate['stage']}] {gate['reasons']}"); continue
            rec = dict(fid=fid, **F["meta"])
            for mode, alloc in METHODS:
                res = run_engine(ff, mode, alloc)
                lbl = METHOD_LABEL[(mode,alloc)]
                if res["ok"]:
                    rec[f"{lbl}_units"]=res["units"]; rec[f"{lbl}_margin"]=res["margin"]
                    rec[f"{lbl}_cost"]=res["cost"]; rec[f"{lbl}_aband"]=res["abandoned"]
                else:
                    rec[f"{lbl}_units"]="ERR"
            rows.append(rec)
            print(f"OK {fid} [{cell[0]}-{cell[1]}] fill~{gate['smoke_fill']}% "
                  f"nfg={F['meta']['n_fg']} depth={F['meta']['depth_realized']} "
                  f"phantom={F['meta']['phantoms']} storWIP={F['meta']['storage_wip']}")
    json.dump(dict(rows=rows, yield_log=yield_log), open(os.path.join(HERE,"pilot_results.json"),"w"), indent=1)
    # yield table
    from collections import Counter
    stages = Counter(y["stage"] for y in yield_log)
    print("\n==== YIELD ====")
    print(f"generated={len(yield_log)}  accepted={stages.get('accepted',0)}  "
          f"rej_tier1={stages.get('tier1',0)}  rej_tier2={stages.get('tier2',0)}  rej_tier3={stages.get('tier3',0)}")
    print("results -> pilot_results.json")

if __name__ == "__main__":
    main()
