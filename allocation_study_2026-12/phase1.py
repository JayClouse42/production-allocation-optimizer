#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Phase-1: scaled Monte-Carlo (parallel) + rescue metric + Method x Condition ANOVA.

Reuses pilot.py's generator/validator. Each worker gets its OWN offline cache + output dir
(FROBOZZ_OFFLINE_DATA_FILE / FROBOZZ_OUTPUT_DIR) so N workers solve concurrently with no races.

  py phase1.py worker <wid> <nworkers> <n_per_cell>     # one shard (spawned by launch)
  py phase1.py launch <nworkers> <n_per_cell>           # spawn workers, merge, analyze
  py phase1.py analyze                                   # re-run analysis on merged results
"""
import os, sys, json, random, subprocess, re
import pilot

HERE    = pilot.HERE
FAC_DIR = os.path.join(HERE, "factories_p1")
RESULTS = os.path.join(HERE, "phase1_results.json")
RUN_TIMEOUT = 300

def build_plan(n_per):
    plan = []; fid_n = 0
    for cell in pilot.design_cells():
        for _ in range(n_per):
            fid_n += 1; fid = f"P{fid_n:04d}"; seed = 90000 + fid_n
            plan.append((fid, seed, cell, pilot.knobs_for(cell, random.Random(seed), fid)))
    return plan

def run_engine(ff, mode, alloc, fcfs_order, out_dir, data_file, tiers=None):
    env = dict(os.environ)
    env.update(OFFLINE="1", FROBOZZ_FACTORY_FILE=ff, FROBOZZ_MODE=mode, FROBOZZ_ALLOC_MODE=alloc,
               FROBOZZ_OFFLINE_CUTDEMO="0", FROBOZZ_TEST_SCEN="0",
               FROBOZZ_OUTPUT_DIR=out_dir, FROBOZZ_OFFLINE_DATA_FILE=data_file)
    if fcfs_order: env["FROBOZZ_FCFS_ORDER"] = fcfs_order
    env.pop("FROBOZZ_OFFLINE_LEGACY", None)
    try:
        p = subprocess.run([pilot.PY, pilot.ENGINE], cwd=pilot.VIEWER, env=env,
                           capture_output=True, text=True, timeout=RUN_TIMEOUT)
    except subprocess.TimeoutExpired:
        return dict(ok=False, why="timeout")
    if p.returncode != 0:
        return dict(ok=False, why=f"exit{p.returncode}:{(p.stdout or '')[-180:]}")
    m = re.search(r"fill (\d+)/(\d+) qty \(([\d.]+)%\).*?\$([\d,]+)/\$([\d,]+).*?margin \$([\-\d,]+) \(cost \$([\-\d,]+)\)", p.stdout)
    if not m: return dict(ok=False, why="noRT")
    r = dict(ok=True, units=int(m.group(1)), demand_units=int(m.group(2)), fill_pct=float(m.group(3)),
             revenue=int(m.group(4).replace(",","")), sales_value=int(m.group(5).replace(",","")),
             margin=int(m.group(6).replace(",","")), cost=int(m.group(7).replace(",","")))
    try:
        g = json.load(open(os.path.join(out_dir, "OP output", "optimizer_graph.json"), encoding="utf-8"))
        made = {}; so_dem_g = {}; so_fill_g = {}
        for n in g["nodes"]:
            t = n.get("type")
            if t == "FG_WO":
                it = pilot._item_of(n)
                made[it] = made.get(it,0.)+float(n.get("qty_planned") or 0)*float(n.get("feas_pct") or 0)/100.
            elif t == "SO":
                it = pilot._item_of(n)
                if it:
                    so_dem_g[it]  = so_dem_g.get(it,0.)  + float(n.get("qty") or 0)
                    so_fill_g[it] = so_fill_g.get(it,0.) + float(n.get("filled_qty") or 0)
        r.update(pilot.attribute_tiers(made, tiers, so_dem_g, so_fill_g))
    except Exception:
        r["n_customers"] = r["abandoned"] = r["filled_full"] = r["filled_partial"] = None
        r["tier_dem"] = r["tier_fill"] = None
    return r

def worker(wid, nw, n_per):
    plan = build_plan(n_per)
    out_dir = os.path.join(HERE, f"w{wid}"); data_file = os.path.join(out_dir, "offline_data.xlsx")
    os.makedirs(os.path.join(out_dir, "OP output"), exist_ok=True); os.makedirs(FAC_DIR, exist_ok=True)
    res = []
    for idx, (fid, seed, cell, knobs) in enumerate(plan):
        if idx % nw != wid: continue
        F = pilot.gen_factory(seed, knobs)
        ff = os.path.join(FAC_DIR, fid + ".json"); json.dump(F, open(ff,"w"))
        tiers = pilot.tier_demands(F)
        ok, reasons = pilot.validate_structural(F)
        if not ok:
            res.append(dict(fid=fid, cell=knobs["cell"], accepted=False, stage="tier1", reasons=reasons[:3])); continue
        smoke = run_engine(ff, "fill_rate", "", None, out_dir, data_file, tiers)
        if not smoke["ok"]:
            res.append(dict(fid=fid, cell=knobs["cell"], accepted=False, stage="tier2", reasons=[smoke["why"]])); continue
        fp = smoke["fill_pct"]
        if fp >= 99.95 or fp <= 0.05:
            res.append(dict(fid=fid, cell=knobs["cell"], accepted=False, stage="tier3", reasons=[f"fill {fp}%"])); continue
        rec = dict(fid=fid, cell=knobs["cell"], accepted=True, meta=F["meta"], fill_rate=smoke,
                   profit_minded=run_engine(ff,"profit_minded","",None,out_dir,data_file,tiers),
                   mrp_fcfs_asc=run_engine(ff,"fill_rate","mrp_fcfs","asc",out_dir,data_file,tiers),
                   mrp_fcfs_sh1=run_engine(ff,"fill_rate","mrp_fcfs","shuffle:1",out_dir,data_file,tiers))
        res.append(rec)
        print(f"[w{wid}] {fid} {cell} done", flush=True)
    json.dump(res, open(os.path.join(HERE, f"phase1_part_{wid}.json"), "w"), indent=0)
    print(f"[w{wid}] FINISHED {len(res)} factories", flush=True)

def launch(nw, n_per):
    procs = [subprocess.Popen([pilot.PY, os.path.abspath(__file__), "worker", str(wid), str(nw), str(n_per)])
             for wid in range(nw)]
    for p in procs: p.wait()
    allres = []
    for wid in range(nw):
        allres += json.load(open(os.path.join(HERE, f"phase1_part_{wid}.json")))
    json.dump(allres, open(RESULTS, "w"), indent=1)
    print(f"\nMERGED {len(allres)} factories -> {RESULTS}")
    analyze(allres)

def analyze(allres=None):
    if allres is None:
        allres = json.load(open(RESULTS))
    acc = [r for r in allres if r.get("accepted")]
    from collections import Counter
    stages = Counter(r.get("stage","accepted") for r in allres)
    print(f"\n==== YIELD ====\ngenerated={len(allres)} accepted={len(acc)} "
          f"rej_tier1={stages.get('tier1',0)} rej_tier2={stages.get('tier2',0)} rej_tier3={stages.get('tier3',0)}")
    # keep only factories where all method runs parsed
    def okm(r, k): return isinstance(r.get(k), dict) and r[k].get("ok")
    full = [r for r in acc if all(okm(r,k) for k in ("fill_rate","profit_minded","mrp_fcfs_asc","mrp_fcfs_sh1"))]
    print(f"full-data factories for analysis: {len(full)}")
    import pandas as pd
    rows = []
    rescue = 0; rescue_ex = []; mrp_loss = 0
    for r in full:
        sv = max(1.0, r["fill_rate"]["sales_value"])
        fcfs_m = 0.5*(r["mrp_fcfs_asc"]["margin"] + r["mrp_fcfs_sh1"]["margin"])
        fcfs_ab = 0.5*((r["mrp_fcfs_asc"]["abandoned"] or 0)+(r["mrp_fcfs_sh1"]["abandoned"] or 0))
        opt_best = max(r["profit_minded"]["margin"], r["fill_rate"]["margin"])
        if fcfs_m <= 0: mrp_loss += 1
        if fcfs_m <= 0 and opt_best > 0:
            rescue += 1
            if len(rescue_ex) < 4:
                rescue_ex.append((r["fid"], r["cell"], int(fcfs_m), int(opt_best)))
        scar = "tight" if r["cell"].startswith("tight") else "loose"
        disp = "high" if r["cell"].endswith("high") else "low"
        meth = dict(profit_minded=r["profit_minded"], fill_rate=r["fill_rate"],
                    mrp_fcfs=dict(margin=fcfs_m, abandoned=fcfs_ab, units=0.5*(r["mrp_fcfs_asc"]["units"]+r["mrp_fcfs_sh1"]["units"])))
        for mname, mv in meth.items():
            rows.append(dict(factory=r["fid"], method=mname, scarcity=scar, dispersion=disp,
                             margin=mv["margin"], margin_capture=mv["margin"]/sv,
                             units=mv.get("units",0), sales_value=sv,
                             abandon=(mv["abandoned"] if mv.get("abandoned") is not None else 0),
                             n_cust=r["fill_rate"].get("n_customers") or 1))
    df = pd.DataFrame(rows)
    df["abandon_rate"] = df["abandon"] / df["n_cust"]
    print("\n==== MEAN OUTCOMES BY METHOD (all factories) ====")
    g = df.groupby("method").agg(margin_capture=("margin_capture","mean"),
                                 abandon_rate=("abandon_rate","mean"), n=("factory","nunique"))
    print(g.round(4).to_string())
    print("\n==== MARGIN CAPTURE BY METHOD x SCARCITY ====")
    pv = df.pivot_table(index="method", columns="scarcity", values="margin_capture", aggfunc="mean")
    print(pv.round(4).to_string())
    print("\n==== profit_minded - fill_rate margin gap BY DISPERSION (paired) ====")
    wide = df.pivot_table(index=["factory","dispersion"], columns="method", values="margin").reset_index()
    wide["pm_minus_fr"] = wide["profit_minded"] - wide["fill_rate"]
    print(wide.groupby("dispersion")["pm_minus_fr"].mean().round(1).to_string())
    print(f"\n==== RESCUE METRIC ====\nfactories where naive FCFS loses money (mean margin<=0): {mrp_loss}/{len(full)}")
    print(f"of those, Frobozz (best optimizer) flips to PROFIT: {rescue}")
    for ex in rescue_ex: print(f"   {ex[0]} [{ex[1]}]: FCFS ${ex[2]:,} -> optimizer ${ex[3]:,}")
    # ---- mixed-model ANOVA: margin_capture ~ method * scarcity, factory random intercept ----
    try:
        import statsmodels.formula.api as smf
        d = df.copy(); d["method"] = d["method"].astype("category"); d["scarcity"] = d["scarcity"].astype("category")
        md = smf.mixedlm("margin_capture ~ C(method, Treatment('mrp_fcfs')) * C(scarcity, Treatment('loose'))",
                         d, groups=d["factory"])
        mf = md.fit(reml=False, method="lbfgs")
        print("\n==== MIXED-MODEL ANOVA (margin_capture ~ method*scarcity, factory random effect) ====")
        print("baseline = mrp_fcfs @ loose. Positive method coeff => beats FCFS.")
        sm = mf.summary().tables[1]
        print(sm.to_string())
    except Exception as e:
        print(f"\n[mixed model skipped: {e}]")
    json.dump(dict(n_full=len(full), mrp_loss=mrp_loss, rescue=rescue,
                   by_method=g.reset_index().to_dict("records")),
              open(os.path.join(HERE, "phase1_summary.json"), "w"), indent=1)

if __name__ == "__main__":
    cmd = sys.argv[1] if len(sys.argv) > 1 else "analyze"
    if cmd == "worker":  worker(int(sys.argv[2]), int(sys.argv[3]), int(sys.argv[4]))
    elif cmd == "launch": launch(int(sys.argv[2]), int(sys.argv[3]))
    else: analyze()
