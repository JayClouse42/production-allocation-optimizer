#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Phase-2: CONTINUOUS sensitivity sweep + 4 methods (adds MRP-PROPORTIONAL).

Where Phase 1 used a 2x2 scarcity x dispersion grid, Phase 2 samples BOTH factors
continuously so we can estimate the dose-response: how the optimizer's margin-capture
advantage scales as supply tightens, and how profit_minded's edge over fill_rate scales
with margin dispersion.  Four allocation methods per factory:
  fill_rate       - optimizer, units objective        (= the Phase-1 smoke run, reused)
  profit_minded   - optimizer, margin objective
  mrp_fcfs        - naive baseline, first-come by WO release (asc + shuffle:1, averaged)
  mrp_prop        - naive baseline, fair-share pro-rata by requirement  (NEW)

Gate: structural (tier1) + runnable (tier2) + not-dead (fill>0.05%).  The trivial-reject
(fill>=99.95%) used in Phase 1 is DROPPED here on purpose - loose, fully-filled factories
belong on the dose-response curve (they show the methods converging as supply loosens).

  py phase2.py worker <wid> <nworkers> <N>    # one shard
  py phase2.py launch <nworkers> <N>          # spawn workers, merge, analyze
  py phase2.py analyze                         # re-run analysis on merged results
"""
import os, sys, json, random, subprocess, re
import pilot

HERE    = pilot.HERE
FAC_DIR = os.path.join(HERE, "factories_p2")
RESULTS = os.path.join(HERE, "phase2_results.json")
RUN_TIMEOUT = 300

def knobs_p2(rng, fid):
    """Continuous scarcity AND continuous margin dispersion, sampled independently so the
    two effects are de-confounded in the regression."""
    return dict(fid=fid, cell="continuous",
                n_fg=rng.randint(6, 18), n_shared_raws=rng.randint(2, 5),
                bom_depth=rng.randint(1, 4), phantom_prob=rng.uniform(0.1, 0.4),
                storage_wip_prob=rng.uniform(0.1, 0.3), po_density=rng.choice([0.0, 0.2, 0.35]),
                scarcity=round(rng.uniform(0.30, 1.30), 3),       # continuous supply/demand
                margin_dispersion=round(rng.uniform(0.10, 1.20), 3))  # continuous margin CV

def build_plan(n):
    plan = []
    for i in range(1, n + 1):
        fid = f"Q{i:04d}"; seed = 200000 + i
        plan.append((fid, seed, knobs_p2(random.Random(seed), fid)))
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

def worker(wid, nw, n):
    plan = build_plan(n)
    out_dir = os.path.join(HERE, f"w{wid}_p2"); data_file = os.path.join(out_dir, "offline_data.xlsx")
    os.makedirs(os.path.join(out_dir, "OP output"), exist_ok=True); os.makedirs(FAC_DIR, exist_ok=True)
    res = []
    for idx, (fid, seed, knobs) in enumerate(plan):
        if idx % nw != wid: continue
        F = pilot.gen_factory(seed, knobs)
        ff = os.path.join(FAC_DIR, fid + ".json"); json.dump(F, open(ff,"w"))
        tiers = pilot.tier_demands(F)
        ok, reasons = pilot.validate_structural(F)
        if not ok:
            res.append(dict(fid=fid, accepted=False, stage="tier1", reasons=reasons[:3], meta=F["meta"])); continue
        smoke = run_engine(ff, "fill_rate", "", None, out_dir, data_file, tiers)   # = fill_rate method
        if not smoke["ok"]:
            res.append(dict(fid=fid, accepted=False, stage="tier2", reasons=[smoke["why"]], meta=F["meta"])); continue
        if smoke["fill_pct"] <= 0.05:
            res.append(dict(fid=fid, accepted=False, stage="tier3", reasons=[f"dead fill {smoke['fill_pct']}%"], meta=F["meta"])); continue
        rec = dict(fid=fid, accepted=True, meta=F["meta"], fill_rate=smoke,
                   profit_minded=run_engine(ff,"profit_minded","",None,out_dir,data_file,tiers),
                   mrp_fcfs_asc=run_engine(ff,"fill_rate","mrp_fcfs","asc",out_dir,data_file,tiers),
                   mrp_fcfs_sh1=run_engine(ff,"fill_rate","mrp_fcfs","shuffle:1",out_dir,data_file,tiers),
                   mrp_prop=run_engine(ff,"fill_rate","mrp_prop",None,out_dir,data_file,tiers),
                   mrp_value_rev=run_engine(ff,"fill_rate","mrp_value",None,out_dir,data_file,tiers),
                   mrp_value_mar=run_engine(ff,"fill_rate","mrp_value_margin",None,out_dir,data_file,tiers))
        res.append(rec)
        print(f"[w{wid}] {fid} scar={knobs['scarcity']} cv={knobs['margin_dispersion']} done", flush=True)
    json.dump(res, open(os.path.join(HERE, f"phase2_part_{wid}.json"), "w"), indent=0)
    print(f"[w{wid}] FINISHED {len(res)}", flush=True)

def launch(nw, n):
    procs = [subprocess.Popen([pilot.PY, os.path.abspath(__file__), "worker", str(wid), str(nw), str(n)])
             for wid in range(nw)]
    for p in procs: p.wait()
    allres = []
    for wid in range(nw):
        allres += json.load(open(os.path.join(HERE, f"phase2_part_{wid}.json")))
    json.dump(allres, open(RESULTS, "w"), indent=1)
    print(f"\nMERGED {len(allres)} -> {RESULTS}")
    analyze(allres)

def analyze(allres=None):
    if allres is None:
        allres = json.load(open(RESULTS))
    acc = [r for r in allres if r.get("accepted")]
    from collections import Counter
    stages = Counter(r.get("stage","accepted") for r in allres)
    print(f"\n==== YIELD ====\ngenerated={len(allres)} accepted={len(acc)} "
          f"rej_tier1={stages.get('tier1',0)} rej_tier2={stages.get('tier2',0)} rej_tier3={stages.get('tier3',0)}")
    def okm(r,k): return isinstance(r.get(k), dict) and r[k].get("ok")
    full = [r for r in acc if all(okm(r,k) for k in ("fill_rate","profit_minded","mrp_fcfs_asc","mrp_fcfs_sh1","mrp_prop","mrp_value_rev","mrp_value_mar"))]
    print(f"full-data factories: {len(full)}")
    import pandas as pd, numpy as np
    rows = []; rescue=0; naive_loss=0; rescue_ex=[]
    for r in full:
        sv = max(1.0, r["fill_rate"]["sales_value"])
        scar = r["meta"]["scarcity"]; cv = r["meta"]["margin_dispersion"]
        fcfs_m  = 0.5*(r["mrp_fcfs_asc"]["margin"] + r["mrp_fcfs_sh1"]["margin"])
        fcfs_ab = 0.5*((r["mrp_fcfs_asc"]["abandoned"] or 0)+(r["mrp_fcfs_sh1"]["abandoned"] or 0))
        fcfs_u  = 0.5*(r["mrp_fcfs_asc"]["units"]+r["mrp_fcfs_sh1"]["units"])
        meth = {
            "fill_rate":     dict(margin=r["fill_rate"]["margin"],     abandoned=r["fill_rate"]["abandoned"],     units=r["fill_rate"]["units"]),
            "profit_minded": dict(margin=r["profit_minded"]["margin"], abandoned=r["profit_minded"]["abandoned"], units=r["profit_minded"]["units"]),
            "mrp_fcfs":      dict(margin=fcfs_m, abandoned=fcfs_ab, units=fcfs_u),
            "mrp_prop":      dict(margin=r["mrp_prop"]["margin"], abandoned=r["mrp_prop"]["abandoned"], units=r["mrp_prop"]["units"]),
            "mrp_value_rev": dict(margin=r["mrp_value_rev"]["margin"], abandoned=r["mrp_value_rev"]["abandoned"], units=r["mrp_value_rev"]["units"]),
            "mrp_value_mar": dict(margin=r["mrp_value_mar"]["margin"], abandoned=r["mrp_value_mar"]["abandoned"], units=r["mrp_value_mar"]["units"]),
        }
        opt_best   = max(meth["profit_minded"]["margin"], meth["fill_rate"]["margin"])
        naive_best = max(meth["mrp_fcfs"]["margin"], meth["mrp_prop"]["margin"],
                         meth["mrp_value_rev"]["margin"], meth["mrp_value_mar"]["margin"])
        if naive_best <= 0: naive_loss += 1
        if naive_best <= 0 and opt_best > 0:
            rescue += 1
            if len(rescue_ex) < 6: rescue_ex.append((r["fid"], round(scar,2), int(naive_best), int(opt_best)))
        ncust = r["fill_rate"].get("n_customers") or 1
        for mname, mv in meth.items():
            rows.append(dict(factory=r["fid"], method=mname, scarcity=scar, cv=cv,
                             margin=mv["margin"], margin_capture=mv["margin"]/sv,
                             units=mv["units"], abandon_rate=(mv["abandoned"] or 0)/ncust,
                             fill_frac=mv["units"]/max(1,r["fill_rate"]["demand_units"])))
    df = pd.DataFrame(rows)
    print("\n==== MEAN OUTCOMES BY METHOD (all accepted) ====")
    print(df.groupby("method").agg(margin_capture=("margin_capture","mean"),
          abandon_rate=("abandon_rate","mean"), fill_frac=("fill_frac","mean")).round(4).to_string())

    # ---- dose-response: margin_capture by method across scarcity bins ----
    bins = [0.30,0.50,0.70,0.90,1.10,1.30]
    labels = ["0.3-0.5","0.5-0.7","0.7-0.9","0.9-1.1","1.1-1.3"]
    df["scar_bin"] = pd.cut(df["scarcity"], bins=bins, labels=labels, include_lowest=True)
    pv = df.pivot_table(index="scar_bin", columns="method", values="margin_capture", aggfunc="mean", observed=False)
    print("\n==== DOSE-RESPONSE: margin_capture by SCARCITY bin x method ====")
    print(pv.round(4).to_string())
    # optimizer-best vs naive-best advantage per bin (paired within factory, then binned)
    wide = df.pivot_table(index=["factory","scarcity"], columns="method", values="margin_capture").reset_index()
    wide["opt_best"]   = wide[["fill_rate","profit_minded"]].max(axis=1)
    wide["naive_best"] = wide[["mrp_fcfs","mrp_prop","mrp_value_rev","mrp_value_mar"]].max(axis=1)
    wide["adv"] = wide["opt_best"] - wide["naive_best"]
    wide["scar_bin"] = pd.cut(wide["scarcity"], bins=bins, labels=labels, include_lowest=True)
    adv = wide.groupby("scar_bin", observed=False).agg(adv=("adv","mean"), n=("factory","nunique"))
    print("\n==== OPTIMIZER ADVANTAGE (best optimizer - best naive), margin_capture, by scarcity ====")
    print(adv.round(4).to_string())

    # ---- profit_minded - fill_rate gap vs dispersion ----
    wide2 = df.pivot_table(index=["factory","cv"], columns="method", values="margin").reset_index()
    wide2["pm_minus_fr"] = wide2["profit_minded"] - wide2["fill_rate"]
    wide2["cv_bin"] = pd.cut(wide2["cv"], bins=[0.1,0.4,0.7,1.0,1.2], include_lowest=True)
    print("\n==== profit_minded - fill_rate margin gap ($) by DISPERSION (CV) bin ====")
    print(wide2.groupby("cv_bin", observed=False)["pm_minus_fr"].mean().round(1).to_string())

    print(f"\n==== RESCUE METRIC ====\nfactories where BEST naive MRP still loses money: {naive_loss}/{len(full)}")
    print(f"of those, Frobozz (best optimizer) flips to PROFIT: {rescue}")
    for ex in rescue_ex: print(f"   {ex[0]} scar={ex[1]}: naive ${ex[2]:,} -> optimizer ${ex[3]:,}")

    # ---- continuous mixed model: margin_capture ~ method * scarcity_c + dispersion_c ----
    anova_txt = ""
    try:
        import statsmodels.formula.api as smf
        d = df.copy(); d["scar_c"] = d["scarcity"] - 0.80; d["disp_c"] = d["cv"] - 0.65
        md = smf.mixedlm("margin_capture ~ C(method, Treatment('mrp_fcfs'))*scar_c + disp_c", d, groups=d["factory"])
        mf = md.fit(reml=False, method="lbfgs")
        anova_txt = mf.summary().tables[1].to_string()
        print("\n==== MIXED MODEL: margin_capture ~ method*scarcity(cont) + dispersion(cont) ====")
        print("baseline method = mrp_fcfs; scar_c = scarcity-0.80 (negative=tighter); positive method coeff => beats FCFS at mean scarcity.")
        print(anova_txt)
        # pm-fr gap ~ dispersion (paired OLS)
        import statsmodels.api as sm
        X = sm.add_constant(wide2["cv"]); ols = sm.OLS(wide2["pm_minus_fr"], X).fit()
        print(f"\npm-fr gap ($) ~ dispersion:  slope={ols.params['cv']:.1f} per CV unit (p={ols.pvalues['cv']:.4g}), intercept={ols.params['const']:.1f}")
    except Exception as e:
        print(f"\n[mixed model skipped: {e}]")

    # ---- persist for the write-up (curve + tables + raw rows) ----
    curve = {"scar_mid": [0.4,0.6,0.8,1.0,1.2],
             "by_method": {m: [round(float(pv.loc[l, m]),4) if (l in pv.index and m in pv.columns and pd.notna(pv.loc[l,m])) else None
                               for l in labels] for m in ["mrp_fcfs","mrp_prop","mrp_value_rev","mrp_value_mar","fill_rate","profit_minded"]},
             "advantage": [round(float(adv.loc[l,"adv"]),4) if pd.notna(adv.loc[l,"adv"]) else None for l in labels],
             "n_per_bin": [int(adv.loc[l,"n"]) if pd.notna(adv.loc[l,"n"]) else 0 for l in labels]}
    out = dict(n_full=len(full), naive_loss=naive_loss, rescue=rescue, rescue_ex=rescue_ex,
               mean_by_method=df.groupby("method").agg(margin_capture=("margin_capture","mean"),
                   abandon_rate=("abandon_rate","mean"), fill_frac=("fill_frac","mean")).round(5).reset_index().to_dict("records"),
               dose_response=pv.round(5).reset_index().astype(object).where(pd.notna(pv.round(5).reset_index()), None).to_dict("records"),
               curve=curve, anova=anova_txt)
    json.dump(out, open(os.path.join(HERE, "phase2_summary.json"), "w"), indent=1)
    df.to_csv(os.path.join(HERE, "phase2_rows.csv"), index=False)
    print("\nsaved -> phase2_summary.json, phase2_rows.csv")

if __name__ == "__main__":
    cmd = sys.argv[1] if len(sys.argv) > 1 else "analyze"
    if cmd == "worker":  worker(int(sys.argv[2]), int(sys.argv[3]), int(sys.argv[4]))
    elif cmd == "launch": launch(int(sys.argv[2]), int(sys.argv[3]))
    else: analyze()
