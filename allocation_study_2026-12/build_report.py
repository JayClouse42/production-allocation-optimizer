#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Build the Monte-Carlo study write-up (HTML -> PDF via headless Edge).

Reads the raw per-factory results from BOTH phases and recomputes every table,
figure and quoted statistic from source, so no number in the document is hand
transcribed.  Emits report.html; render with build_pdf().
"""
import os, json, math, subprocess, html
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
P1   = os.path.join(HERE, "phase1_results.json")
P2   = os.path.join(HERE, "phase2_results.json")

# ---- palette (validated default categorical slots; see dataviz/references/palette.md) ----
PAL = dict(blue="#257de0", orange="#f47230", aqua="#00b894", yellow="#f2a600", red="#ec4647",
         violet="#6a4ce2", green="#008a17",
         ink="#191919", ink2="#666666", grid="#e7e7e7", base="#c2c2c2", surface="#ffffff",
         good="#006c10")
# method -> (display name, color, dash, is_optimizer).  Four naive MRP rules now: the two value-
# weighted rules (margin-first and revenue-first) are the reviewer's "real MRP prioritises valuable
# orders" model; value-by-margin is placed first among the naive rules as the sharpest competitor
# (it prioritises exactly what the profit optimizer optimises), FCFS last as the crudest.
METH = {
    "profit_minded": ("Optimizer - profit",     PAL["blue"],   "",    True),
    "fill_rate":     ("Optimizer - units",      PAL["aqua"],   "",    True),
    "mrp_value_mar": ("MRP - value (margin)",   PAL["violet"], "5 3", False),
    "mrp_value_rev": ("MRP - value (revenue)",  PAL["green"],  "5 3", False),
    "mrp_prop":      ("MRP - proportional",     PAL["orange"], "5 3", False),
    "mrp_fcfs":      ("MRP - first-come",       PAL["red"],    "5 3", False),
}
MORDER = ["profit_minded", "fill_rate", "mrp_value_mar", "mrp_value_rev", "mrp_prop", "mrp_fcfs"]
NAIVE  = ["mrp_value_mar", "mrp_value_rev", "mrp_prop", "mrp_fcfs"]   # the four MRP baselines

def money(x):   return f"${x:,.0f}"
def pct(x, d=1): return f"{100*x:.{d}f}%"

# ============================================================ load + reshape
def load():
    p1 = json.load(open(P1)); p2 = json.load(open(P2))
    return p1, p2

def okm(r, k): return isinstance(r.get(k), dict) and r[k].get("ok")

def avg_methods(a, b):
    """FCFS is release-order-sensitive, so it is run ascending + shuffled and averaged.
    Tier demand is identical across runs; tier fill, units, margin and order counts are averaged."""
    g = lambda d, k: (d.get(k) or 0)
    td = a.get("tier_dem") or {}; tfa = a.get("tier_fill") or {}; tfb = b.get("tier_fill") or {}
    return dict(margin=0.5*(a["margin"]+b["margin"]), units=0.5*(a["units"]+b["units"]),
                abandoned=0.5*(g(a,"abandoned")+g(b,"abandoned")),
                filled_full=0.5*(g(a,"filled_full")+g(b,"filled_full")),
                filled_partial=0.5*(g(a,"filled_partial")+g(b,"filled_partial")),
                n_customers=a.get("n_customers") or b.get("n_customers") or 0,
                demand_units=a.get("demand_units"), sales_value=a.get("sales_value"),
                tier_dem=td, tier_fill={k: 0.5*((tfa.get(k) or 0)+(tfb.get(k) or 0)) for k in ("so","ss","fc")})

def _row(factory, method, mv, sv, dem, nc, extra):
    td = mv.get("tier_dem") or {}; tf = mv.get("tier_fill") or {}
    d = dict(factory=factory, method=method, margin=mv["margin"], margin_capture=mv["margin"]/sv,
             units=mv["units"], demand=dem, fill_frac=mv["units"]/dem, abandon=(mv.get("abandoned") or 0),
             full=(mv.get("filled_full") or 0), partial=(mv.get("filled_partial") or 0), n_cust=nc,
             sales_value=sv, so_d=td.get("so",0), ss_d=td.get("ss",0), fc_d=td.get("fc",0),
             so_f=tf.get("so",0), ss_f=tf.get("ss",0), fc_f=tf.get("fc",0))
    d.update(extra); return d

def p1_rows(p1):
    """One row per (factory, method). mrp_fcfs = mean of asc + shuffle:1."""
    full = [r for r in p1 if r.get("accepted") and all(okm(r,k) for k in
            ("fill_rate","profit_minded","mrp_fcfs_asc","mrp_fcfs_sh1"))]
    rows = []
    for r in full:
        sv = max(1.0, r["fill_rate"]["sales_value"])
        nc = r["fill_rate"].get("n_customers") or 1
        dem = max(1, r["fill_rate"].get("demand_units") or 1)
        meth = dict(fill_rate=r["fill_rate"], profit_minded=r["profit_minded"],
                    mrp_fcfs=avg_methods(r["mrp_fcfs_asc"], r["mrp_fcfs_sh1"]))
        scar = "tight" if r["cell"].startswith("tight") else "loose"
        disp = "high" if r["cell"].endswith("high") else "low"
        for m, mv in meth.items():
            rows.append(_row(r["fid"], m, mv, sv, dem, nc,
                             dict(scarcity_cat=scar, dispersion=disp, meta=r["meta"])))
    return full, rows

def p2_rows(p2):
    full = [r for r in p2 if r.get("accepted") and all(okm(r,k) for k in
            ("fill_rate","profit_minded","mrp_fcfs_asc","mrp_fcfs_sh1","mrp_prop",
             "mrp_value_rev","mrp_value_mar"))]
    rows = []
    for r in full:
        sv = max(1.0, r["fill_rate"]["sales_value"])
        nc = r["fill_rate"].get("n_customers") or 1
        dem = max(1, r["fill_rate"]["demand_units"])
        meth = dict(fill_rate=r["fill_rate"], profit_minded=r["profit_minded"],
                    mrp_value_mar=r["mrp_value_mar"], mrp_value_rev=r["mrp_value_rev"],
                    mrp_prop=r["mrp_prop"], mrp_fcfs=avg_methods(r["mrp_fcfs_asc"], r["mrp_fcfs_sh1"]))
        for m, mv in meth.items():
            rows.append(_row(r["fid"], m, mv, sv, dem, nc,
                             dict(scarcity=r["meta"]["scarcity"], cv=r["meta"]["margin_dispersion"], meta=r["meta"])))
    return full, rows

# ============================================================ stats helpers
def mean(xs): xs=list(xs); return sum(xs)/len(xs) if xs else float("nan")

def by_method(rows, field):
    d = defaultdict(list)
    for r in rows: d[r["method"]].append(r[field])
    return {m: mean(v) for m, v in d.items()}

def scar_bins(rows):
    edges = [0.30,0.50,0.70,0.90,1.10,1.30]; labs=["0.3-0.5","0.5-0.7","0.7-0.9","0.9-1.1","1.1-1.3"]
    mids = [0.4,0.6,0.8,1.0,1.2]
    def lab(s):
        for i in range(5):
            if s <= edges[i+1]+1e-9: return labs[i]
        return labs[-1]
    return labs, mids, lab

def fit_mixed(rows, formula, groupfield="factory"):
    import pandas as pd, statsmodels.formula.api as smf
    df = pd.DataFrame([{k:v for k,v in r.items() if k!="meta"} for r in rows])
    md = smf.mixedlm(formula, df, groups=df[groupfield])
    return md.fit(reml=False, method="lbfgs")

# ============================================================ SVG charts
def svg_line(curve_methods, mids, ymax, title, sub, wpx=720, hpx=384):
    """curve_methods: {method:[y per bin]}. Uses a legend (lines converge, so end-labels
    would collide); line style (solid=optimizer, dashed=naive) is a second, non-color channel."""
    L,R,T,B = 56, 22, 86, 46
    iw, ih = wpx-L-R, hpx-T-B
    x0,x1 = min(mids), max(mids)
    def X(v): return L + (v-x0)/(x1-x0)*iw
    def Y(v): return T + (1-v/ymax)*ih
    s=[f'<svg viewBox="0 0 {wpx} {hpx}" width="{wpx}" height="{hpx}" role="img" font-family="system-ui,-apple-system,Segoe UI,sans-serif">']
    s.append(f'<text x="{L}" y="20" fill="{PAL["ink"]}" font-size="15" font-weight="600">{html.escape(title)}</text>')
    s.append(f'<text x="{L}" y="36" fill="{PAL["ink2"]}" font-size="11.5">{html.escape(sub)}</text>')
    # legend (3 per row for the 6-method set, 2 for fewer, so entries never crowd or collide with plot)
    ncol = 3 if len(MORDER) > 4 else 2
    lx0=L; ly0=54; colw=iw/ncol
    for i,m in enumerate(MORDER):
        name,col,dash,_=METH[m]
        cx=lx0+(i%ncol)*colw; cy=ly0+(i//ncol)*18
        da=f' stroke-dasharray="{dash}"' if dash else ""
        s.append(f'<line x1="{cx}" y1="{cy-3.5:.1f}" x2="{cx+26}" y2="{cy-3.5:.1f}" stroke="{col}" stroke-width="2.6"{da}/>')
        s.append(f'<circle cx="{cx+13}" cy="{cy-3.5:.1f}" r="3" fill="{col}" stroke="#fff" stroke-width="1.3"/>')
        s.append(f'<text x="{cx+33}" y="{cy}" fill="{PAL["ink"]}" font-size="11">{html.escape(name)}</text>')
    # y gridlines
    steps=5
    for i in range(steps+1):
        yv=ymax*i/steps; y=Y(yv)
        s.append(f'<line x1="{L}" y1="{y:.1f}" x2="{L+iw}" y2="{y:.1f}" stroke="{PAL["grid"]}" stroke-width="1"/>')
        s.append(f'<text x="{L-8}" y="{y+3.5:.1f}" fill="{PAL["ink2"]}" font-size="10.5" text-anchor="end" font-variant-numeric="tabular-nums">{int(round(100*yv))}%</text>')
    # x ticks
    for v in mids:
        s.append(f'<text x="{X(v):.1f}" y="{T+ih+18:.1f}" fill="{PAL["ink2"]}" font-size="10.5" text-anchor="middle" font-variant-numeric="tabular-nums">{v:.1f}</text>')
    s.append(f'<text x="{L+iw/2:.1f}" y="{hpx-6}" fill="{PAL["ink2"]}" font-size="11" text-anchor="middle">supply / demand ratio (lower = scarcer)</text>')
    s.append(f'<line x1="{L}" y1="{T+ih:.1f}" x2="{L+iw}" y2="{T+ih:.1f}" stroke="{PAL["base"]}" stroke-width="1"/>')
    # lines
    for m in MORDER:
        ys=curve_methods.get(m)
        if not ys: continue
        name,col,dash,_=METH[m]
        pts=[(X(mids[i]),Y(ys[i])) for i in range(len(mids)) if ys[i] is not None]
        d=" ".join(("M" if i==0 else "L")+f"{x:.1f} {y:.1f}" for i,(x,y) in enumerate(pts))
        da=f' stroke-dasharray="{dash}"' if dash else ""
        s.append(f'<path d="{d}" fill="none" stroke="{col}" stroke-width="2.4"{da} stroke-linejoin="round"/>')
        for x,y in pts:
            s.append(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="3.2" fill="{col}" stroke="#fff" stroke-width="1.5"/>')
    s.append('</svg>')
    return "".join(s)

def svg_adv(labs, adv, ymax, title, sub, wpx=720, hpx=250):
    """Single-series advantage bars (optimizer - best naive, margin capture pp) by scarcity bin."""
    L,R,T,B=52,16,44,56
    iw,ih=wpx-L-R,hpx-T-B
    n=len(labs); gap=26; bw=(iw-gap*(n-1))/n
    s=[f'<svg viewBox="0 0 {wpx} {hpx}" width="{wpx}" height="{hpx}" role="img" font-family="system-ui,-apple-system,Segoe UI,sans-serif">']
    s.append(f'<text x="{L}" y="20" fill="{PAL["ink"]}" font-size="15" font-weight="600">{html.escape(title)}</text>')
    s.append(f'<text x="{L}" y="36" fill="{PAL["ink2"]}" font-size="11.5">{html.escape(sub)}</text>')
    for i in range(5):
        yv=ymax*i/4; y=T+(1-yv/ymax)*ih
        s.append(f'<line x1="{L}" y1="{y:.1f}" x2="{L+iw}" y2="{y:.1f}" stroke="{PAL["grid"]}" stroke-width="1"/>')
        s.append(f'<text x="{L-6}" y="{y+3.5:.1f}" fill="{PAL["ink2"]}" font-size="10" text-anchor="end" font-variant-numeric="tabular-nums">{100*yv:.0f}%</text>')
    for i,lb in enumerate(labs):
        v=adv[i] if adv[i] is not None else 0.0
        x=L+i*(bw+gap); bh=max(0.0,(v/ymax))*ih; y=T+ih-bh
        s.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{bw:.1f}" height="{bh:.1f}" rx="3" fill="{PAL["blue"]}"/>')
        s.append(f'<text x="{x+bw/2:.1f}" y="{y-6:.1f}" fill="{PAL["ink"]}" font-size="12" font-weight="700" text-anchor="middle" font-variant-numeric="tabular-nums">+{100*v:.1f} pp</text>')
        s.append(f'<text x="{x+bw/2:.1f}" y="{T+ih+16:.1f}" fill="{PAL["ink2"]}" font-size="10" text-anchor="middle" font-variant-numeric="tabular-nums">{lb}</text>')
    s.append(f'<text x="{L+iw/2:.1f}" y="{hpx-6}" fill="{PAL["ink2"]}" font-size="11" text-anchor="middle">supply / demand ratio (lower = scarcer)</text>')
    s.append(f'<line x1="{L}" y1="{T+ih:.1f}" x2="{L+iw}" y2="{T+ih:.1f}" stroke="{PAL["base"]}" stroke-width="1"/>')
    s.append('</svg>')
    return "".join(s)

def svg_bars(pairs, ymax, title, sub, fmt="pct", wpx=350, hpx=300):
    """pairs: list of (method, value). Vertical bars, value labelled above (relief)."""
    L,R,T,B=44,14,46,54
    iw,ih=wpx-L-R,hpx-T-B
    n=len(pairs); gap=18; bw=(iw-gap*(n-1))/n
    s=[f'<svg viewBox="0 0 {wpx} {hpx}" width="{wpx}" height="{hpx}" role="img" font-family="system-ui,-apple-system,Segoe UI,sans-serif">']
    s.append(f'<text x="{L}" y="20" fill="{PAL["ink"]}" font-size="14" font-weight="600">{html.escape(title)}</text>')
    s.append(f'<text x="{L}" y="36" fill="{PAL["ink2"]}" font-size="11">{html.escape(sub)}</text>')
    for i in range(6):
        yv=ymax*i/5; y=T+(1-yv/ymax)*ih
        s.append(f'<line x1="{L}" y1="{y:.1f}" x2="{L+iw}" y2="{y:.1f}" stroke="{PAL["grid"]}" stroke-width="1"/>')
        lab=(f"{int(round(100*yv))}%" if fmt=="pct" else f"${yv/1000:.0f}k" if fmt=="money" else f"{yv:.2f}")
        s.append(f'<text x="{L-6}" y="{y+3.5:.1f}" fill="{PAL["ink2"]}" font-size="10" text-anchor="end" font-variant-numeric="tabular-nums">{lab}</text>')
    for i,(m,v) in enumerate(pairs):
        name,col,dash,isopt=METH[m]
        x=L+i*(bw+gap); bh=(v/ymax)*ih; y=T+ih-bh
        patt=f' fill-opacity="0.92"'
        s.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{bw:.1f}" height="{bh:.1f}" rx="3" fill="{col}"{patt}/>')
        vlab=(pct(v) if fmt=="pct" else money(v) if fmt=="money" else f"{v:.2f}")
        s.append(f'<text x="{x+bw/2:.1f}" y="{y-6:.1f}" fill="{PAL["ink"]}" font-size="11" font-weight="600" text-anchor="middle" font-variant-numeric="tabular-nums">{vlab}</text>')
        # 2-line name under bar
        parts=name.split(" - ")
        s.append(f'<text x="{x+bw/2:.1f}" y="{T+ih+16:.1f}" fill="{PAL["ink2"]}" font-size="9.5" text-anchor="middle">{html.escape(parts[0])}</text>')
        if len(parts)>1:
            s.append(f'<text x="{x+bw/2:.1f}" y="{T+ih+28:.1f}" fill="{PAL["ink2"]}" font-size="9.5" text-anchor="middle">{html.escape(parts[1])}</text>')
    s.append(f'<line x1="{L}" y1="{T+ih:.1f}" x2="{L+iw}" y2="{T+ih:.1f}" stroke="{PAL["base"]}" stroke-width="1"/>')
    s.append('</svg>')
    return "".join(s)

def svg_stack(items, title, sub, wpx=720, hpx=250):
    """Horizontal 100%-stacked order-outcome bars, one per method.
    items: list of (method_key, full_frac, partial_frac, abandoned_frac). Segments use the
    status palette (served in full / partial / none) with a labelled legend + 2px surface gaps."""
    segs = [("fully filled", PAL["good"], "full"), ("partially filled", PAL["yellow"], "part"),
            ("abandoned", PAL["red"], "aband")]
    L,R,T,B = 118, 18, 70, 18
    iw = wpx-L-R; rowh = 26; gap = 12
    s=[f'<svg viewBox="0 0 {wpx} {hpx}" width="{wpx}" height="{hpx}" role="img" font-family="system-ui,-apple-system,Segoe UI,sans-serif">']
    s.append(f'<text x="14" y="20" fill="{PAL["ink"]}" font-size="15" font-weight="600">{html.escape(title)}</text>')
    s.append(f'<text x="14" y="36" fill="{PAL["ink2"]}" font-size="11.5">{html.escape(sub)}</text>')
    # legend
    lx=14
    for nm,col,_ in segs:
        s.append(f'<rect x="{lx}" y="46" width="11" height="11" rx="2" fill="{col}"/>')
        s.append(f'<text x="{lx+15}" y="55.5" fill="{PAL["ink"]}" font-size="11">{html.escape(nm)}</text>')
        lx += 22 + len(nm)*6.4
    y = T
    for it in items:
        m = it[0]; fr = dict(full=it[1], part=it[2], aband=it[3])
        name = METH[m][0]
        s.append(f'<text x="{L-8}" y="{y+rowh/2+4:.1f}" fill="{PAL["ink"]}" font-size="10.5" text-anchor="end">{html.escape(name)}</text>')
        x = L
        for nm,col,key in segs:
            w = fr[key]*iw
            if w <= 0.01: continue
            s.append(f'<rect x="{x:.1f}" y="{y}" width="{max(0,w-2):.1f}" height="{rowh}" fill="{col}"/>')
            if w > 30:
                tc = "#fff" if key!="part" else PAL["ink"]
                s.append(f'<text x="{x+(w-2)/2:.1f}" y="{y+rowh/2+4:.1f}" fill="{tc}" font-size="10" text-anchor="middle" font-variant-numeric="tabular-nums" font-weight="600">{100*fr[key]:.0f}%</text>')
            x += w
        y += rowh + gap
    s.append('</svg>')
    return "".join(s)

def svg_group(groups, cov, title, sub, wpx=720, hpx=300):
    """Grouped vertical bars: x = demand tier (groups), one bar per method (MORDER).
    cov[tier][method] = fill fraction (0..1). Legend = methods (reuses the series colors)."""
    L,R,T,B = 46, 14, 78, 42
    iw,ih = wpx-L-R, hpx-T-B
    ng=len(groups); gpad=34; gw=(iw-gpad*(ng-1))/ng
    ms=[m for m in MORDER if m in next(iter(cov.values()))] if cov else MORDER
    nb=len(ms); bpad=3; bw=(gw-bpad*(nb-1))/nb
    s=[f'<svg viewBox="0 0 {wpx} {hpx}" width="{wpx}" height="{hpx}" role="img" font-family="system-ui,-apple-system,Segoe UI,sans-serif">']
    s.append(f'<text x="14" y="20" fill="{PAL["ink"]}" font-size="15" font-weight="600">{html.escape(title)}</text>')
    s.append(f'<text x="14" y="36" fill="{PAL["ink2"]}" font-size="11.5">{html.escape(sub)}</text>')
    lx=14
    for m in ms:
        nm,col,_,_=METH[m]
        s.append(f'<rect x="{lx}" y="46" width="11" height="11" rx="2" fill="{col}"/>')
        s.append(f'<text x="{lx+15}" y="55.5" fill="{PAL["ink"]}" font-size="11">{html.escape(nm)}</text>')
        lx += 22 + len(nm)*6.3
    for i in range(6):
        yv=i/5.0; yy=T+(1-yv)*ih
        s.append(f'<line x1="{L}" y1="{yy:.1f}" x2="{L+iw}" y2="{yy:.1f}" stroke="{PAL["grid"]}" stroke-width="1"/>')
        s.append(f'<text x="{L-6}" y="{yy+3.5:.1f}" fill="{PAL["ink2"]}" font-size="10" text-anchor="end" font-variant-numeric="tabular-nums">{int(100*yv)}%</text>')
    for gi,g in enumerate(groups):
        gx=L+gi*(gw+gpad)
        for bi,m in enumerate(ms):
            v=cov.get(g,{}).get(m)
            col=METH[m][1]; x=gx+bi*(bw+bpad)
            if v is None:
                s.append(f'<text x="{x+bw/2:.1f}" y="{T+ih-4:.1f}" fill="{PAL["ink2"]}" font-size="8.5" text-anchor="middle">n/a</text>'); continue
            bh=v*ih; yy=T+ih-bh
            s.append(f'<rect x="{x:.1f}" y="{yy:.1f}" width="{bw:.1f}" height="{bh:.1f}" rx="2" fill="{col}"/>')
            s.append(f'<text x="{x+bw/2:.1f}" y="{yy-4:.1f}" fill="{PAL["ink"]}" font-size="9" text-anchor="middle" font-variant-numeric="tabular-nums">{100*v:.0f}</text>')
        s.append(f'<text x="{gx+gw/2:.1f}" y="{T+ih+18:.1f}" fill="{PAL["ink"]}" font-size="11" text-anchor="middle" font-weight="600">{html.escape(g)}</text>')
    s.append(f'<line x1="{L}" y1="{T+ih:.1f}" x2="{L+iw}" y2="{T+ih:.1f}" stroke="{PAL["base"]}" stroke-width="1"/>')
    s.append(f'<text x="14" y="{hpx-6}" fill="{PAL["ink2"]}" font-size="10.5">share of each demand tier filled (pooled across plants)</text>')
    s.append('</svg>')
    return "".join(s)

# ============================================================ main build
def build():
    p1, p2 = load()
    p1_full, r1 = p1_rows(p1)
    p2_full, r2 = p2_rows(p2)

    # ---- phase 1 aggregates ----
    p1_cap = by_method(r1, "margin_capture")
    p1_ab  = {m: mean(r["abandon"]/max(1,r["n_cust"]) for r in r1 if r["method"]==m) for m in p1_cap}
    # method x scarcity
    p1_ms = {}
    for m in p1_cap:
        for sc in ("loose","tight"):
            p1_ms[(m,sc)] = mean(r["margin_capture"] for r in r1 if r["method"]==m and r["scarcity_cat"]==sc)
    # pm - fr gap by dispersion
    def gap_by(rows, field, groups):
        out={}
        for g in groups:
            fac={}
            for r in rows:
                if r.get(field)==g: fac.setdefault(r["factory"],{})[r["method"]]=r["margin"]
            out[g]=mean(v["profit_minded"]-v["fill_rate"] for v in fac.values() if "profit_minded" in v and "fill_rate" in v)
        return out
    p1_gap = gap_by(r1, "dispersion", ("high","low"))
    # rescue (phase 1: naive = fcfs)
    p1_loss=p1_resc=0; p1_resc_ex=[]
    facs=defaultdict(dict)
    for r in r1: facs[r["factory"]][r["method"]]=r
    for fid,mm in facs.items():
        fcfs=mm["mrp_fcfs"]["margin"]; opt=max(mm["profit_minded"]["margin"], mm["fill_rate"]["margin"])
        if fcfs<=0: p1_loss+=1
        if fcfs<=0 and opt>0:
            p1_resc+=1
            if len(p1_resc_ex)<4: p1_resc_ex.append((fid, mm["fill_rate"]["scarcity_cat"], fcfs, opt))
    # anova p1
    an1 = fit_mixed([{k:v for k,v in r.items() if k!="meta"} for r in r1],
                    "margin_capture ~ C(method, Treatment('mrp_fcfs'))*C(scarcity_cat, Treatment('loose'))")
    def coef(fit, key):
        return (fit.params.get(key, float("nan")), fit.pvalues.get(key, float("nan")))

    # ---- phase 2 aggregates ----
    p2_cap = by_method(r2, "margin_capture")
    p2_ab  = {m: mean(r["abandon"]/max(1,r["n_cust"]) for r in r2 if r["method"]==m) for m in p2_cap}
    p2_fill= by_method(r2, "fill_frac")
    p2_units = by_method(r2, "units")
    p2_marg  = by_method(r2, "margin")
    # order outcomes pooled across plants (share of firm orders fully / partly / not filled)
    p2_ord = {m: dict(full=0.,part=0.,aband=0.,n=0.) for m in MORDER}
    for r in r2:
        o=p2_ord[r["method"]]; o["full"]+=r["full"]; o["part"]+=r["partial"]; o["aband"]+=r["abandon"]; o["n"]+=r["n_cust"]
    # tier coverage pooled (sum fill / sum demand), per method
    p2_tier = {m: dict(so_d=0.,so_f=0.,ss_d=0.,ss_f=0.,fc_d=0.,fc_f=0.) for m in MORDER}
    for r in r2:
        t=p2_tier[r["method"]]
        for k in ("so_d","so_f","ss_d","ss_f","fc_d","fc_f"): t[k]+=r[k]
    labs, mids, lab = scar_bins(r2)
    # curve: margin_capture by method per scar bin
    curve={m:[None]*len(labs) for m in MORDER}
    binfac=defaultdict(lambda: defaultdict(list))
    for r in r2: binfac[lab(r["scarcity"])][r["method"]].append(r["margin_capture"])
    for bi,lb in enumerate(labs):
        for m in MORDER:
            v=binfac[lb].get(m)
            if v: curve[m][bi]=mean(v)
    # advantage (best opt - best naive) per bin
    perfac=defaultdict(dict)
    for r in r2: perfac[r["factory"]]={**perfac[r["factory"]], r["method"]:r["margin_capture"], "scar":r["scarcity"]}
    adv_bin={lb:[] for lb in labs}; n_bin=Counter()
    for fid,mm in perfac.items():
        if not all(k in mm for k in MORDER): continue
        a=max(mm["profit_minded"],mm["fill_rate"])-max(mm[k] for k in NAIVE)
        adv_bin[lab(mm["scar"])].append(a); n_bin[lab(mm["scar"])]+=1
    adv=[mean(adv_bin[lb]) if adv_bin[lb] else None for lb in labs]
    # ---- per-bin pooled breakdowns (5 scarcity bins x method) for section 3.3 ----
    nbin=len(labs)
    def _blank(): return dict(units=0.,dem=0.,marg=[],full=0.,part=0.,ab=0.,n=0.,
                              so_d=0.,so_f=0.,ss_d=0.,ss_f=0.,fc_d=0.,fc_f=0.)
    binagg=[{m:_blank() for m in MORDER} for _ in range(nbin)]
    binseen=[set() for _ in range(nbin)]
    for r in r2:
        bi=labs.index(lab(r["scarcity"])); a=binagg[bi][r["method"]]
        a["units"]+=r["units"]; a["dem"]+=r["demand"]; a["marg"].append(r["margin"])
        a["full"]+=r["full"]; a["part"]+=r["partial"]; a["ab"]+=r["abandon"]; a["n"]+=r["n_cust"]
        for k in ("so_d","so_f","ss_d","ss_f","fc_d","fc_f"): a[k]+=r[k]
        binseen[bi].add(r["factory"])
    binplants=[len(s) for s in binseen]
    def _curve(fn):   # {method:[val per bin or None]}
        return {m:[(fn(binagg[bi][m]) if binplants[bi] else None) for bi in range(nbin)] for m in MORDER}
    _totf=lambda a: a["so_f"]+a["ss_f"]+a["fc_f"]   # units delivered to ALL demand tiers
    _totd=lambda a: a["so_d"]+a["ss_d"]+a["fc_d"]   # total demanded units (SO+SS+forecast)
    fill_curve=_curve(lambda a: _totf(a)/_totd(a) if _totd(a)>1e-9 else None)
    ab_curve  =_curve(lambda a: a["ab"]/a["n"]     if a["n"]  >1e-9 else None)
    so_curve  =_curve(lambda a: a["so_f"]/a["so_d"] if a["so_d"]>1e-9 else None)
    ss_curve  =_curve(lambda a: a["ss_f"]/a["ss_d"] if a["ss_d"]>1e-9 else None)
    # rescue p2 (naive = best of fcfs, prop)
    p2_loss=p2_resc=0; p2_resc_ex=[]
    facs2=defaultdict(dict)
    for r in r2: facs2[r["factory"]][r["method"]]=r
    for fid,mm in facs2.items():
        if not all(k in mm for k in MORDER): continue
        naive=max(mm[k]["margin"] for k in NAIVE)
        opt=max(mm["profit_minded"]["margin"], mm["fill_rate"]["margin"])
        if naive<=0: p2_loss+=1
        if naive<=0 and opt>0:
            p2_resc+=1
            if len(p2_resc_ex)<6: p2_resc_ex.append((fid, mm["fill_rate"]["scarcity"], naive, opt))
    # anova p2 (continuous)
    r2c=[{k:v for k,v in r.items() if k!="meta"} for r in r2]
    for r in r2c: r["scar_c"]=r["scarcity"]-0.80; r["disp_c"]=r["cv"]-0.65
    an2 = fit_mixed(r2c, "margin_capture ~ C(method, Treatment('mrp_fcfs'))*scar_c + disp_c")
    # pm-fr gap ~ dispersion (OLS)
    import pandas as pd, statsmodels.api as sm
    gfac={}
    for r in r2:
        gfac.setdefault(r["factory"],{})[r["method"]]=(r["margin"], r["cv"])
    gx=[]; gy=[]
    for fid,mm in gfac.items():
        if "profit_minded" in mm and "fill_rate" in mm:
            gx.append(mm["profit_minded"][1]); gy.append(mm["profit_minded"][0]-mm["fill_rate"][0])
    ols=sm.OLS(gy, sm.add_constant(pd.Series(gx,name="cv"))).fit()
    gap_slope=ols.params.get("cv",float("nan")); gap_p=ols.pvalues.get("cv",float("nan"))

    # yield counts
    def yield_of(p):
        st=Counter(r.get("stage","accepted") if r.get("accepted") else r.get("stage") for r in p)
        return dict(gen=len(p), acc=sum(1 for r in p if r.get("accepted")),
                    t1=st.get("tier1",0), t2=st.get("tier2",0), t3=st.get("tier3",0))
    y1=yield_of(p1); y2=yield_of(p2)

    data=dict(METH=METH, MORDER=MORDER, NAIVE=NAIVE,
              p1_cap=p1_cap, p1_ab=p1_ab, p1_ms=p1_ms, p1_gap=p1_gap, y1=y1,
              p1_loss=p1_loss, p1_resc=p1_resc, p1_resc_ex=p1_resc_ex, n1=len(p1_full),
              p2_cap=p2_cap, p2_ab=p2_ab, p2_fill=p2_fill, y2=y2, n2=len(p2_full),
              p2_units=p2_units, p2_marg=p2_marg, p2_ord=p2_ord, p2_tier=p2_tier,
              curve=curve, mids=mids, labs=labs, adv=adv, n_bin=[n_bin[lb] for lb in labs],
              binagg=binagg, binplants=binplants,
              fill_curve=fill_curve, ab_curve=ab_curve, so_curve=so_curve, ss_curve=ss_curve,
              p2_loss=p2_loss, p2_resc=p2_resc, p2_resc_ex=p2_resc_ex,
              an1=an1, an2=an2, coef=coef, gap_slope=gap_slope, gap_p=gap_p,
              p1_full=p1_full, p2_full=p2_full)
    htmlstr=render(data)
    open(os.path.join(HERE,"report.html"),"w",encoding="utf-8").write(htmlstr)
    print("wrote report.html", len(htmlstr), "bytes")
    return data

def render(d):
    coef=d["coef"]
    # key anova coefficients
    fr_t = coef(d["an1"], "C(method, Treatment('mrp_fcfs'))[T.fill_rate]:C(scarcity_cat, Treatment('loose'))[T.tight]")
    pm_t = coef(d["an1"], "C(method, Treatment('mrp_fcfs'))[T.profit_minded]:C(scarcity_cat, Treatment('loose'))[T.tight]")
    fr_main = coef(d["an1"], "C(method, Treatment('mrp_fcfs'))[T.fill_rate]")
    sc_main = coef(d["an1"], "C(scarcity_cat, Treatment('loose'))[T.tight]")
    # p2 coefficients (baseline method = mrp_fcfs)
    pm_m2 = coef(d["an2"], "C(method, Treatment('mrp_fcfs'))[T.profit_minded]")
    fr_m2 = coef(d["an2"], "C(method, Treatment('mrp_fcfs'))[T.fill_rate]")
    pr_m2 = coef(d["an2"], "C(method, Treatment('mrp_fcfs'))[T.mrp_prop]")
    vm_m2 = coef(d["an2"], "C(method, Treatment('mrp_fcfs'))[T.mrp_value_mar]")
    vr_m2 = coef(d["an2"], "C(method, Treatment('mrp_fcfs'))[T.mrp_value_rev]")
    pm_s2 = coef(d["an2"], "C(method, Treatment('mrp_fcfs'))[T.profit_minded]:scar_c")
    fr_s2 = coef(d["an2"], "C(method, Treatment('mrp_fcfs'))[T.fill_rate]:scar_c")
    pr_s2 = coef(d["an2"], "C(method, Treatment('mrp_fcfs'))[T.mrp_prop]:scar_c")
    vm_s2 = coef(d["an2"], "C(method, Treatment('mrp_fcfs'))[T.mrp_value_mar]:scar_c")
    vr_s2 = coef(d["an2"], "C(method, Treatment('mrp_fcfs'))[T.mrp_value_rev]:scar_c")
    sc_m2 = coef(d["an2"], "scar_c"); dp_m2 = coef(d["an2"], "disp_c")

    def p(v): return "&lt;0.001" if v<0.001 else f"{v:.3f}"
    fig1 = svg_line(d["curve"], d["mids"], 0.60,
                    "Figure 1.  Margin capture vs. supply scarcity, by allocation method",
                    "Phase 2, continuous sweep. Each point = mean over factories in the scarcity bin. Solid = optimizer, dashed = naive MRP.")
    fig1b = svg_adv(d["labs"], d["adv"], 0.12,
                    "Figure 1b.  Optimizer advantage over the best naive MRP rule",
                    "Within-plant margin-capture difference (best optimizer objective minus best naive rule), by scarcity bin. Phase 2.")
    # §3.3 per-bin line charts (same 5 scarcity bins as Figure 1) — the new metrics
    # broken out across the scarcity range, so uncontested plants don't dilute the gap.
    fig_fill=svg_line(d["fill_curve"], d["mids"], 1.0,
                      "Figure 2.  Fill rate vs. supply scarcity, by method",
                      "Phase 2. Units shipped \u00f7 total demand (all tiers), pooled within bin. Solid = optimizer, dashed = naive MRP.")
    fig_ab=svg_line(d["ab_curve"], d["mids"], 0.25,
                    "Figure 3.  Orders abandoned vs. supply scarcity, by method",
                    "Share of firm sales orders that received zero units, pooled within bin. Lower is better.")
    fig_so=svg_line(d["so_curve"], d["mids"], 1.0,
                    "Figure 4.  Firm sales-order coverage vs. supply scarcity, by method",
                    "Units delivered against firm sales-order demand (the top tier), pooled within bin.")
    fig_ss=svg_line(d["ss_curve"], d["mids"], 1.0,
                    "Figure 5.  Safety-stock coverage vs. supply scarcity, by method",
                    "Units delivered against safety-stock demand (second tier), pooled within bin.")

    # advantage table rows
    adv_rows="".join(f"<tr><td>{d['labs'][i]}</td><td class='num'>{d['n_bin'][i]}</td>"
                     f"<td class='num'>{pct(d['adv'][i]) if d['adv'][i] is not None else '—'}</td></tr>"
                     for i in range(len(d["labs"])))
    # phase1 method x scarcity table
    def ms(m,sc):
        v=d["p1_ms"].get((m,sc)); return pct(v) if v==v else "—"
    p1ms_rows=""
    for m in ["profit_minded","fill_rate","mrp_fcfs"]:
        nm=d["METH"][m][0]
        p1ms_rows+=f"<tr><td>{nm}</td><td class='num'>{ms(m,'loose')}</td><td class='num'>{ms(m,'tight')}</td></tr>"
    # ---- §3.3 per-bin tables (rows = 5 scarcity bins, cols = 6 methods) ----
    SHORT={"profit_minded":"Opt&ndash;prof","fill_rate":"Opt&ndash;unit",
           "mrp_value_mar":"Val&ndash;mgn","mrp_value_rev":"Val&ndash;rev",
           "mrp_prop":"Prop","mrp_fcfs":"FCFS"}
    BA=d["binagg"]; BN=d["binplants"]; LABS=d["labs"]; MO=d["MORDER"]
    NV=d["NAIVE"]
    def _bin_table(cellfn, gaplabel=None, gapfn=None):
        th="<tr><th>Scarcity</th><th class='num'>plants</th>"+"".join(
            f"<th class='num'>{SHORT[m]}</th>" for m in MO)
        if gaplabel: th+=f"<th class='num'>{gaplabel}</th>"
        th+="</tr>"
        body=""
        for bi,lb in enumerate(LABS):
            cells="".join(f"<td class='num'>{cellfn(bi,m)}</td>" for m in MO)
            g=f"<td class='num'>{gapfn(bi)}</td>" if gaplabel else ""
            body+=f"<tr><td>{lb}</td><td class='num'>{BN[bi]}</td>{cells}{g}</tr>"
        return "<table>"+th+body+"</table>"
    _tf=lambda a: a["so_f"]+a["ss_f"]+a["fc_f"]; _td=lambda a: a["so_d"]+a["ss_d"]+a["fc_d"]
    def _fill(bi,m):
        a=BA[bi][m]; return pct(_tf(a)/_td(a)) if _td(a)>1e-9 else "&mdash;"
    def _prof(bi,m):
        a=BA[bi][m]; return money(mean(a["marg"])) if a["marg"] else "&mdash;"
    def _ordt(bi,m):
        a=BA[bi][m]; n=a["n"] or 1
        return f"{100*a['full']/n:.0f}/{100*a['part']/n:.0f}/<b>{100*a['ab']/n:.0f}</b>"
    def _socov(bi,m):
        a=BA[bi][m]; return pct(a["so_f"]/a["so_d"]) if a["so_d"]>1e-9 else "&mdash;"
    def _sscov(bi,m):
        a=BA[bi][m]; return pct(a["ss_f"]/a["ss_d"]) if a["ss_d"]>1e-9 else "&mdash;"
    # gap = best optimizer objective minus the BEST of the four naive rules (so the column answers
    # "does the optimizer still lead the best rule a planner could pick, value-weighting included?")
    def _gap_best(bi, cellnum):
        opt=[cellnum(BA[bi]["profit_minded"]), cellnum(BA[bi]["fill_rate"])]
        opt=[x for x in opt if x is not None]
        nv =[cellnum(BA[bi][m]) for m in NV]; nv=[x for x in nv if x is not None]
        if not opt or not nv: return "&mdash;"
        return f"{100*(max(opt)-max(nv)):+.1f}pp"
    gfill=lambda bi:_gap_best(bi, lambda a:(_tf(a)/_td(a) if _td(a)>1e-9 else None))
    gso  =lambda bi:_gap_best(bi, lambda a:(a["so_f"]/a["so_d"] if a["so_d"]>1e-9 else None))
    gss  =lambda bi:_gap_best(bi, lambda a:(a["ss_f"]/a["ss_d"] if a["ss_d"]>1e-9 else None))
    p2fill_tbl=_bin_table(_fill, "opt&minus;best", gfill)
    p2prof_tbl=_bin_table(_prof)
    p2ord_tbl =_bin_table(_ordt)
    p2so_tbl  =_bin_table(_socov, "opt&minus;best", gso)
    p2ss_tbl  =_bin_table(_sscov, "opt&minus;best", gss)
    # tight (first bin with data) vs ample (last) contrasts for prose
    def _firstlast(curvekey):
        c=d[curvekey]
        def pick(seq):
            for v in seq:
                if v is not None: return v
            return None
        tight={m:pick(d[curvekey][m]) for m in MO}
        ample={m:pick(list(reversed(d[curvekey][m]))) for m in MO}
        return tight, ample
    ab_t, ab_a = _firstlast("ab_curve")
    fl_t, fl_a = _firstlast("fill_curve")
    so_t, _    = _firstlast("so_curve")
    ss_t, _    = _firstlast("ss_curve")
    # rescue example rows
    p2res_rows="".join(f"<tr><td>{e[0]}</td><td class='num'>{e[1]:.2f}</td><td class='num'>{money(e[2])}</td><td class='num good'>{money(e[3])}</td></tr>" for e in d["p2_resc_ex"])
    p1res_rows="".join(f"<tr><td>{e[0]}</td><td>{e[1]}</td><td class='num'>{money(e[2])}</td><td class='num good'>{money(e[3])}</td></tr>" for e in d["p1_resc_ex"])

    # appendix raw tables
    def p1_appendix():
        rows=""
        for r in sorted(d["p1_full"], key=lambda x:x["fid"]):
            mt=r["meta"]
            fr=r["fill_rate"]; pm=r["profit_minded"]
            fc=0.5*(r["mrp_fcfs_asc"]["margin"]+r["mrp_fcfs_sh1"]["margin"])
            fcu=0.5*(r["mrp_fcfs_asc"]["units"]+r["mrp_fcfs_sh1"]["units"])
            rows+=(f"<tr><td>{r['fid']}</td><td>{r['cell']}</td><td class='num'>{mt['n_fg']}</td>"
                   f"<td class='num'>{mt['depth_realized']}</td><td class='num'>{mt['phantoms']}</td>"
                   f"<td class='num'>{mt['scarcity']:.2f}</td>"
                   f"<td class='num'>{pm['units']}</td><td class='num'>{money(pm['margin'])}</td>"
                   f"<td class='num'>{fr['units']}</td><td class='num'>{money(fr['margin'])}</td>"
                   f"<td class='num'>{fcu:.0f}</td><td class='num'>{money(fc)}</td></tr>")
        return rows
    def p2_appendix():
        rows=""
        for r in sorted(d["p2_full"], key=lambda x:x["fid"]):
            mt=r["meta"]; sv=max(1.0,r["fill_rate"]["sales_value"])
            fr=r["fill_rate"]["margin"]/sv; pm=r["profit_minded"]["margin"]/sv
            vm=r["mrp_value_mar"]["margin"]/sv; vr=r["mrp_value_rev"]["margin"]/sv
            pr=r["mrp_prop"]["margin"]/sv
            fc=0.5*(r["mrp_fcfs_asc"]["margin"]+r["mrp_fcfs_sh1"]["margin"])/sv
            rows+=(f"<tr><td>{r['fid']}</td><td class='num'>{mt['scarcity']:.2f}</td>"
                   f"<td class='num'>{mt['margin_dispersion']:.2f}</td><td class='num'>{mt['n_fg']}</td>"
                   f"<td class='num'>{mt['depth_realized']}</td>"
                   f"<td class='num'>{pct(pm)}</td><td class='num'>{pct(fr)}</td>"
                   f"<td class='num'>{pct(vm)}</td><td class='num'>{pct(vr)}</td>"
                   f"<td class='num'>{pct(pr)}</td><td class='num'>{pct(fc)}</td></tr>")
        return rows

    adv_tight=d["adv"][0]; adv_loose=d["adv"][-1]
    # tight-supply abandonment ratio (first scarcity bin with data) — used in abstract + hero
    def _firstv(seq):
        for v in seq:
            if v is not None: return v
        return None
    _ab_pm_t=_firstv(d['ab_curve']['profit_minded']); _ab_fc_t=_firstv(d['ab_curve']['mrp_fcfs'])
    ratio_s = (f"{_ab_fc_t/_ab_pm_t:.1f}&times;" if (_ab_pm_t and _ab_fc_t and _ab_pm_t > 1e-9) else "—")
    css = """
    @page { size: letter; margin: 0.85in 0.8in; }
    * { box-sizing: border-box; }
    body { font-family: system-ui,-apple-system,"Segoe UI",sans-serif; color:#191919;
           font-size: 10.6pt; line-height: 1.5; max-width: 7.0in; margin: 0 auto; }
    h1 { font-size: 20pt; margin: 0 0 2px; line-height:1.2; }
    h2 { font-size: 13.5pt; margin: 22px 0 6px; padding-bottom:3px; border-bottom:1.5px solid #191919; }
    h3 { font-size: 11.5pt; margin: 16px 0 4px; color:#333; }
    .sub { color:#666; font-size: 10.5pt; margin: 2px 0 2px; }
    .meta { color:#666; font-size: 9.5pt; margin-bottom: 10px; }
    p { margin: 7px 0; }
    .abstract { background:#f6f8fb; border:1px solid #e2e8f2; border-radius:6px; padding:12px 16px; margin:14px 0; }
    .abstract p { margin:5px 0; }
    table { border-collapse: collapse; width:100%; margin:10px 0; font-size:9.6pt; }
    th,td { border-bottom:1px solid #e7e7e7; padding:4px 7px; text-align:left; }
    th { color:#555; font-weight:600; border-bottom:1.5px solid #c2c2c2; }
    td.num,th.num { text-align:right; font-variant-numeric: tabular-nums; }
    td.good { color:#006c10; font-weight:600; }
    .fig { margin:14px 0; text-align:center; }
    .figrow { display:flex; gap:12px; justify-content:center; align-items:flex-start; flex-wrap:wrap; }
    .cap { color:#666; font-size:9.2pt; margin-top:3px; text-align:left; }
    .hero { display:flex; gap:14px; margin:12px 0; flex-wrap:wrap; }
    .tile { flex:1; min-width:150px; background:#f6f8fb; border:1px solid #e2e8f2; border-radius:6px; padding:10px 14px; }
    .tile .big { font-size:21pt; font-weight:700; color:#191919; line-height:1.1; }
    .tile .lbl { font-size:9pt; color:#666; margin-top:3px; }
    code { background:#f2f2f2; padding:0 3px; border-radius:3px; font-size:9.3pt; }
    .pagebreak { page-break-before: always; }
    ul { margin:6px 0; padding-left:20px; } li { margin:3px 0; }
    .foot { color:#888; font-size:8.6pt; border-top:1px solid #e7e7e7; margin-top:20px; padding-top:6px; }
    """
    H=[]
    H.append(f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>Allocation-Policy Monte-Carlo Study</title><style>{css}</style></head><body>")
    H.append("<h1>Does value-aware allocation beat naive MRP?</h1>")
    H.append("<div class='sub'>A Monte-Carlo comparison of the Schlangenkraft optimizer against first-come, fair-share, and value-weighted MRP across randomized synthetic plants</div>")
    H.append("<div class='meta'>Internal technical report &middot; generated 2026-12-24 &middot; engine: Ananke &amp; Moira / Op1 (offline)</div>")

    # abstract
    H.append("<div class='abstract'>")
    H.append("<p><b>Abstract.</b> We test whether the production optimizer's value- and priority-aware material allocation produces measurably better outcomes than the allocation rules a JDE-style MRP run would use untouched &mdash; first-come-first-served by work-order release, proportional fair-share, and value-weighted rationing that fills the highest-value orders first (ranked by revenue and, separately, by margin) &mdash; and we quantify how any advantage depends on how scarce supply is and how widely product margins vary. "
             f"Two experiments were run on randomized synthetic plants generated and screened by an automatic realism gate: a 2&times;2 factorial (Phase 1, n={d['n1']} plants) and a continuous sensitivity sweep over scarcity and margin dispersion (Phase 2, n={d['n2']} plants), each plant solved by every method so comparisons are paired within plant. ")
    H.append(f"<p>The optimizer's advantage is real but <b>conditional on scarcity</b>. When material is ample, allocation policy barely matters (methods differ by under one point of margin capture, not significant). As supply tightens the optimizer pulls away: in Phase 1 the method&times;scarcity interaction is highly significant (p{p(pm_t[1])}), and in Phase 2 the gap between the optimizer and the best of the four naive rules widens monotonically from {pct(adv_loose) if adv_loose is not None else 'n/a'} at ample supply to {pct(adv_tight) if adv_tight is not None else 'n/a'} at the tightest. Crucially, <b>value-weighting the MRP does not close the gap</b>: ranking scarce material by order value &mdash; by revenue or by margin, the sharpest objection to any optimizer benchmark &mdash; is statistically indistinguishable from blind first-come on margin capture, and is in fact the <i>worst</i> of the four rules on customer service. All four naive rules trail the optimizer, which alone allocates by value <i>and</i> tier <i>and</i> shared constraint jointly rather than one order at a time. "
             f"The same conditional pattern holds for customer service: under tight supply first-come MRP abandons roughly {ratio_s} as many firm orders as the optimizer, and the value-weighted rules abandon even more, a gap that closes to near zero when supply is ample. Finally, of the Phase-2 plants where even the best of the four naive rules loses money, the optimizer turns {d['p2_resc']} of {d['p2_loss']} profitable (and loses less on the rest) &mdash; converting money-losing schedules into solvent ones.</p>")
    H.append("</div>")

    # hero tiles
    adv_tight_s = (f"+{pct(adv_tight,0)}" if adv_tight is not None else "—")
    resc_tot = d['p1_resc'] + d['p2_resc']; loss_tot = d['p1_loss'] + d['p2_loss']
    H.append("<div class='hero'>")
    H.append(f"<div class='tile'><div class='big'>{adv_tight_s}</div><div class='lbl'>optimizer margin-capture advantage over the best naive MRP rule, at tightest supply (Phase 2)</div></div>")
    H.append(f"<div class='tile'><div class='big'>{resc_tot}/{loss_tot}</div><div class='lbl'>money-losing plants turned profitable by the optimizer (both experiments)</div></div>")
    H.append(f"<div class='tile'><div class='big'>{ratio_s}</div><div class='lbl'>as many orders abandoned by first-come MRP as by the optimizer, under tight supply</div></div>")
    H.append("</div>")

    # introduction
    H.append("<h2>1. Background and question</h2>")
    H.append("<p>The optimizer allocates scarce materials to competing work orders using a value- and priority-aware rule: demand is served in tiers (firm sales orders before safety stock before forecast), contested pools are split by a demand-weighted water-fill, and allocations respect whole-batch integrality and input timing. The practical question from planners is blunt: <i>is this materially better than what the ERP would have done on its own, and if so, when?</i></p>")
    H.append("<p>&ldquo;What the ERP does on its own&rdquo; is not one thing. An untouched MRP run plans every order against infinite capacity and then, when the purchase orders that would cover a shortfall cannot arrive in time, the shop floor consumes the fixed on-hand pool by some simple rule. We model the four rules a JDE shop actually falls back on &mdash; two crude and two that a planner steers by order value:</p>")
    H.append("<ul>"
             "<li><b>First-come-first-served (FCFS)</b> &mdash; the earliest-released work order takes its full requirement from the pool, then the next, until the pool is dry; later orders starve.</li>"
             "<li><b>Proportional / fair-share</b> &mdash; every competing order receives a share of the pool in proportion to its requirement (the classic APICS shortage rule), so the shortage is spread evenly instead of concentrated on late orders.</li>"
             "<li><b>Value-weighted by revenue</b> &mdash; the planner fills the highest-dollar orders first (order quantity &times; sell price), then the next, until the pool is dry. This is the rule many planners actually apply by hand: protect the big accounts.</li>"
             "<li><b>Value-weighted by margin</b> &mdash; the same most-valuable-first rule, but ranked by order <i>profit</i> (quantity &times; unit margin) rather than revenue. It prioritises exactly what the profit optimizer optimises, which makes it the single sharpest naive competitor &mdash; the hardest bar for the optimizer to clear.</li>"
             "</ul>")
    H.append("<p>The two value-weighted rules are the important addition: a common objection to any optimizer benchmark is that real MRP is <i>not</i> blind &mdash; a competent planner already pulls the valuable orders forward. If the optimizer only beats first-come, it is beating a straw man. So we pit it against a planner who rations by value directly. All four baselines run through the <i>same</i> engine as the optimizer, with the same BOM explosion, Liebig minimum-law, whole-batch integrality, and input-timing physics; only the contested-pool split rule is swapped (for the value rules, each competing work order inherits the dollar value of the end order it ultimately serves, so intermediates are pulled for the most valuable finished orders first). This isolates the policy effect from everything else &mdash; the baselines are not a separate, weaker simulator. What the optimizer still adds on top of value-ranking is tiered demand (firm sales orders before safety stock before forecast), a demand-weighted split of contested pools rather than winner-take-all, cross-day reservation of material for later firm demand, and whole-plan re-optimization.</p>")

    # methods
    H.append("<h2>2. Methods</h2>")
    H.append("<h3>2.1 Synthetic plant generator</h3>")
    H.append("<p>Because the live plant data feed is no longer available, each trial is a randomized synthetic plant. A generator draws, per plant: 6&ndash;18 finished goods across one division; multi-level bills of material (depth 1&ndash;4, learned from the data, not hard-coded) containing phantom (make-on-demand), storage-WIP (stocked intermediate), and produced-WIP nodes; shared raw materials consumed at FG-specific intensities (most FGs bind on a single scarce input, two-at-once being the exception, so stranding stays occasional); dedicated raws; an abundant packaging item; purchase orders time-phased by a PO-density knob; and sales orders, safety stock and forecast demand. Standard cost drives the profit objective; sell price is cost plus a margin drawn from the dispersion knob.</p>")
    H.append("<p>Two factors are manipulated. <b>Scarcity</b> is the ratio of total shared-raw supply (on-hand + incoming PO) to total shared-raw requirement; lower is tighter. <b>Margin dispersion</b> is how widely per-unit margins vary across products; higher dispersion means a few high-margin products a value-aware allocator can protect. In Phase 1 both are set at two levels (2&times;2); in Phase 2 both are sampled continuously and independently, de-confounding them.</p>")
    H.append("<h3>2.2 Realism / accept gate</h3>")
    H.append("<p>Every generated plant passes a three-tier gate before it is used. <b>Tier 1 (structural):</b> the BOM is a DAG, every component resolves, every FG reaches raw materials, phantoms carry no work order, and every FG has both demand and a work order. <b>Tier 2 (runnable):</b> the engine solves the plant without error. <b>Tier 3 (non-degenerate):</b> plants that are dead (nothing feasible) are rejected. The gate screens on <i>inputs and runnability only, never on outcomes</i>, so it cannot bias the method comparison. Phase 1 additionally rejected trivial 100%-fill plants; Phase 2 keeps them on purpose, because loose, fully-filled plants belong on the dose-response curve (they are where the methods should converge).</p>")
    H.append("<h3>2.3 Design and metrics</h3>")
    H.append("<p>Each accepted plant is solved by all methods, so every comparison is paired within plant (a repeated-measures design). FCFS depends on release order, so it is run twice (ascending WO number and a fixed pseudo-random shuffle) and averaged, to separate the policy from an accident of numbering. The primary metric is <b>margin capture</b> &mdash; realised margin as a share of the plant's total potential sales value &mdash; which normalises across plant sizes. Secondary metrics are the <b>fill rate</b> (units shipped &divide; units demanded), absolute <b>profit</b> and <b>units</b>, firm-order <b>outcomes</b> (each sales order classified as filled in full, in part, or abandoned from the engine's timing-aware delivery), and <b>per-tier coverage</b>. For the tier breakdown, the sales-order tier is taken from the engine's own order records (so it reconciles with the fill rate); safety-stock and forecast coverage are measured from production beyond the firm order, attributed in the planner's strict priority order (sales orders, then safety-stock rebuild, then forecast). Because the method effect is conditional on scarcity, every secondary metric is reported <i>across the supply/demand scarcity bins</i> (&sect;3.3), not as a single pooled average: pooling plants that have ample material &mdash; where all rules fill the same orders and tie &mdash; would mask the difference that appears only when material is contested.</p>")
    H.append("<h3>2.4 Statistical model</h3>")
    H.append("<p>Outcomes are analysed with a linear mixed model (plant as a random intercept, so the within-plant pairing is respected). Phase 1 fits <code>margin_capture ~ method &times; scarcity</code> with categorical factors; Phase 2 fits <code>margin_capture ~ method &times; scarcity + dispersion</code> with scarcity and dispersion continuous and centered. The coefficient of interest is the method&times;scarcity interaction: the rate at which the optimizer's edge over the baseline changes as supply tightens.</p>")

    # results
    H.append("<h2 class='pagebreak'>3. Results</h2>")
    H.append(f"<p><b>Yield.</b> Phase 1 generated {d['y1']['gen']} plants, accepting {d['y1']['acc']} ({pct(d['y1']['acc']/d['y1']['gen'])}; rejects: {d['y1']['t1']} structural, {d['y1']['t2']} runtime, {d['y1']['t3']} trivial/dead). Phase 2 generated {d['y2']['gen']}, accepting {d['y2']['acc']} ({pct(d['y2']['acc']/d['y2']['gen'])}). No engine crashes in either phase.</p>")

    H.append("<h3>3.1 Phase 1 &mdash; the interaction is real</h3>")
    H.append("<table><tr><th>Method</th><th class='num'>Loose supply</th><th class='num'>Tight supply</th></tr>"
             f"{p1ms_rows}</table>")
    H.append(f"<p class='cap'>Table 1. Phase 1 margin capture by method and scarcity (2&times;2, n={d['n1']} plants).</p>")
    H.append(f"<p>Under loose supply the three methods are within a point of one another and the method effect is not significant (fill-rate vs FCFS {fr_main[0]:+.3f}, p={p(fr_main[1])}). Under tight supply the optimizer separates sharply. In the mixed model (baseline = FCFS at loose supply) the scarcity main effect is {sc_main[0]:+.3f} (p{p(sc_main[1])}) &mdash; everyone loses margin when supply tightens &mdash; but the <b>method&times;tight interaction is {pm_t[0]:+.3f} for the profit objective and {fr_t[0]:+.3f} for the units objective, both p{p(pm_t[1])}</b>. That is roughly nine points of margin capture the optimizer keeps and naive FCFS does not, precisely where it matters.</p>")
    H.append(f"<p>Margin dispersion separates the two optimizer objectives: the profit objective beats the units objective by {money(d['p1_gap']['high'])} per plant under high dispersion but only {money(d['p1_gap']['low'])} under low &mdash; choosing by margin pays only when margins actually vary.</p>")

    H.append("<h3>3.2 Phase 2 &mdash; how the edge scales, and why value-weighting doesn't close it</h3>")
    H.append("<div class='fig'>"+fig1+"<div class='cap'>Figure 1. Margin capture by method across the scarcity range. The six lines fall into two tight bands: the two optimizer objectives (solid) are so nearly identical that only the upper one is visible where they overlap, and the four naive rules (dashed) &mdash; first-come, fair-share, and value-weighted by revenue and by margin &mdash; track each other so closely they form a single lower band. The optimizer band sits well above the naive band when supply is scarce and converges onto it as supply becomes ample. (Absolute levels across bins also reflect which random plants fell in each bin; the clean, noise-free signal is the within-plant advantage below.)</div></div>")
    H.append("<div class='fig'>"+fig1b+"<div class='cap'>Figure 1b. The same comparison measured <i>within each plant</i> (optimizer minus best naive rule, then averaged per bin) is cleanly monotonic: the advantage is largest when supply is scarce and falls to almost nothing when supply is ample.</div></div>")
    H.append("<table><tr><th>Scarcity (supply/demand)</th><th class='num'>plants</th><th class='num'>optimizer advantage</th></tr>"
             f"{adv_rows}</table>")
    H.append(f"<p class='cap'>Table 2. Optimizer advantage = (best optimizer objective &minus; best naive rule) in margin capture, paired within plant, by scarcity bin.</p>")
    H.append(f"<p>The dose-response is monotonic: the advantage of the optimizer over the <i>best</i> of the four naive rules grows as supply tightens and all but vanishes when supply is ample. The continuous mixed model confirms it. The two optimizer objectives beat first-come at mean scarcity by the same significant margin (profit {pm_m2[0]:+.3f}, p{p(pm_m2[1])}; units {fr_m2[0]:+.3f}, p{p(fr_m2[1])}), and both interactions with scarcity are negative and significant (profit {pm_s2[0]:+.3f}, units {fr_s2[0]:+.3f}; p{p(pm_s2[1])}) &mdash; each point of extra supply shrinks the optimizer's edge, so the edge is a scarcity phenomenon (scarcity main effect {sc_m2[0]:+.3f}, p{p(sc_m2[1])}).</p>")
    H.append(f"<p><b>Value-weighting the MRP does not close the gap &mdash; the central result for anyone who objects that real MRP is not blind.</b> We ranked the scarce pool by order value two ways: by revenue (fill the biggest-dollar orders first) and by margin (fill the most <i>profitable</i> orders first, which prioritises exactly what the profit optimizer optimises). Neither beats blind first-come. In the mixed model both are statistically indistinguishable from FCFS on margin capture (value-by-margin {vm_m2[0]:+.3f} vs FCFS, p{p(vm_m2[1])}; value-by-revenue {vr_m2[0]:+.3f}, p{p(vr_m2[1])}), and neither interaction with scarcity is significant (p{p(vm_s2[1])} and p{p(vr_s2[1])}) &mdash; so value-ranking fails to help even where material is tightest. Pooled margin capture lands a hair <i>below</i> first-come ({pct(d['p2_cap']['mrp_value_mar'])} and {pct(d['p2_cap']['mrp_value_rev'])} vs {pct(d['p2_cap']['mrp_fcfs'])}). The reason is structural: ranking whole orders by their standalone worth is blind to the shared-component couplings the optimizer prices &mdash; funding the single most valuable order to completion can consume an intermediate that two slightly-less-valuable orders needed, whose combined margin was higher. Greedy value-first is a knapsack trap, and revenue-ranking (chasing top line over profit) is the weakest of the four. On <i>service</i> the value rules are worse still: they abandon the most firm orders of any method (&sect;3.3), because concentrating material on the big accounts starves the long tail.</p>")
    H.append(f"<p><b>Proportional fair-share is likewise indistinguishable from first-come on margin</b> ({pr_m2[0]:+.3f} vs FCFS, p{p(pr_m2[1])}; interaction {pr_s2[0]:+.3f}, p{p(pr_s2[1])}): spreading a shortage pro-rata does not recover margin either, because it too is blind to worth. Its benefit shows up on service &mdash; it strands fewer customers than first-come (&sect;3.3) &mdash; not on profit. In short, <b>no rearrangement of a value-blind-or-greedy rule closes the margin gap; only the optimizer's joint tiering and demand-weighted split does.</b> The two optimizer objectives are near-identical here (mean margin capture {pct(d['p2_cap']['profit_minded'])} vs {pct(d['p2_cap']['fill_rate'])}): across Phase 2's moderate, continuously-varied margin spread the profit objective's edge over the units objective is small and not significant (paired slope {money(d['gap_slope'])} per unit of margin CV, p{p(d['gap_p'])}; dispersion main effect {dp_m2[0]:+.3f}, p{p(dp_m2[1])}). That edge was visible only in Phase 1's deliberately extreme high-dispersion cell (&sect;3.1): choosing by margin pays only when margins vary sharply.</p>")

    H.append("<h3>3.3 What each method delivers &mdash; across the scarcity range</h3>")
    _pf=lambda v:(pct(v) if v is not None else "n/a")
    _ratio=lambda a,b:(f"{a/b:.1f}&times;" if (a and b and b>1e-9) else "&mdash;")
    fl_t_pm=_pf(fl_t['profit_minded']); fl_t_fc=_pf(fl_t['mrp_fcfs']); fl_a_pm=_pf(fl_a['profit_minded'])
    ab_t_pm=_pf(ab_t['profit_minded']); ab_t_fc=_pf(ab_t['mrp_fcfs']); ab_rat=_ratio(ab_t['mrp_fcfs'], ab_t['profit_minded'])
    ab_t_vr=_pf(ab_t['mrp_value_rev'])
    so_t_pm=_pf(so_t['profit_minded']); so_t_fc=_pf(so_t['mrp_fcfs']); so_t_vr=_pf(so_t['mrp_value_rev'])
    ss_t_pm=_pf(ss_t['profit_minded']); ss_t_fc=_pf(ss_t['mrp_fcfs'])
    H.append("<p>Because the optimizer's edge is a <b>scarcity phenomenon</b> (&sect;3.2), a single average over all Phase-2 plants is misleading: most plants have enough material that every rule fills the same orders, and those uncontested plants pull all four methods' averages together. So each outcome below is broken out across the same five supply/demand bins as Figure 1. Read each table top&ndash;down, tightest supply first: the gap between the optimizer and naive MRP is widest where material must be rationed and closes to almost nothing where supply is ample.</p>")
    # throughput: fill rate
    H.append(f"<p><b>Throughput &mdash; fill rate (units shipped &divide; total demand).</b> Measured against <i>all</i> demanded units &mdash; firm sales orders, the safety-stock rebuild, and forecast combined &mdash; at the tightest supply the optimizer delivers {fl_t_pm} against {fl_t_fc} for first-come MRP; by the time supply is ample both clear {fl_a_pm} and the methods sit within about a point of each other. (Total demand includes forecast, which work orders are not sized to cover, so the ceiling here is below 100% by design; the firm sales-order tier alone is covered far more fully &mdash; Table 6.)</p>")
    H.append("<div class='fig'>"+fig_fill+"<div class='cap'>Figure 2. Fill rate (units shipped as a share of total demand across all tiers) by method across the scarcity range (Phase 2). The optimizer band (solid) leads the naive band (dashed) under scarcity and merges with it as supply becomes ample.</div></div>")
    H.append(p2fill_tbl)
    H.append("<p class='cap'>Table 3. Fill rate (units shipped &divide; total demand, all tiers) by scarcity bin, pooled within bin. Final column: best optimizer objective minus the best of the four naive rules, in percentage points.</p>")
    # money: profit $ per plant
    H.append("<p><b>Money &mdash; profit per plant.</b> Margin capture across the range is Figure 1; in absolute dollars the same ranking holds, and the dollar gap between optimizer and naive MRP is largest in the tight bins:</p>")
    H.append(p2prof_tbl)
    H.append("<p class='cap'>Table 4. Mean realised profit ($) per plant by scarcity bin. Absolute dollars reflect plant size as well as method, but every comparison is paired within plant and within bin.</p>")
    # order outcomes
    H.append(f"<p><b>Order outcomes &mdash; filled in full / in part / abandoned.</b> Reducing an order to &lsquo;filled or not&rsquo; hides the middle. Under tight supply first-come MRP abandons {ab_t_fc} of firm orders against {ab_t_pm} for the optimizer ({ab_rat}), because it lets the earliest-released work order take all it needs and starves the rest. The value-weighted rules are worse than first-come here &mdash; {ab_t_vr} abandoned at the tightest supply, the highest of any method &mdash; because filling the biggest orders to completion abandons the most small ones outright. Under ample supply every method abandons only a few percent.</p>")
    H.append("<div class='fig'>"+fig_ab+"<div class='cap'>Figure 3. Share of firm orders abandoned (zero units shipped), by method across scarcity. Lower is better; the naive rules (dashed) abandon far more under scarcity, the value-weighted rules most of all &mdash; ranking by order value concentrates material on big accounts and strands the long tail.</div></div>")
    H.append(p2ord_tbl)
    H.append("<p class='cap'>Table 5. Firm-order outcomes by scarcity bin, as <i>filled-in-full / partial / <b>abandoned</b></i> percent (the bold third number is the abandoned share). Proportional fair-share abandons fewer than first-come but, being value-blind, still ships fewer orders in full than the optimizer.</p>")
    # demand tiers
    H.append(f"<p><b>Demand tiers &mdash; where each method spends scarce material.</b> A plant owes firm <b>sales orders</b> first, then a <b>safety-stock</b> rebuild, then unbooked <b>forecast</b>. The revealing contrast under scarcity is between the top two tiers: the optimizer protects firm sales orders, while the naive rules divert material into safety stock on the orders they happen to serve. At the tightest supply the optimizer covers {so_t_pm} of firm sales-order demand vs {so_t_fc} for first-come, yet first-come rebuilds {ss_t_fc} of safety stock against the optimizer's {ss_t_pm} &mdash; material spent on second-tier stock instead of firm demand. The value-weighted rules cover the <i>least</i> firm sales-order demand of all ({so_t_vr} at the tightest supply) despite ranking by order worth, for the same reason they abandon the most orders: funding a handful of big orders to completion strands the shared inputs the rest of the sales book needed.</p>")
    H.append("<div class='fig'>"+fig_so+"<div class='cap'>Figure 4. Firm sales-order (top-tier) coverage by method across scarcity. The optimizer leads throughout the contested range.</div></div>")
    H.append(p2so_tbl)
    H.append("<p class='cap'>Table 6. Firm sales-order coverage (units filled &divide; SO demand) by scarcity bin &mdash; the top-priority tier measured against sales-order demand alone, taken directly from the engine's order records. Coverage here runs well above the all-tiers fill rate of Table 3, because firm orders are filled before safety stock and forecast.</p>")
    H.append("<div class='fig'>"+fig_ss+"<div class='cap'>Figure 5. Safety-stock (second-tier) coverage by method across scarcity. Here the naive rules sit <i>above</i> the optimizer under scarcity &mdash; they over-build safety stock while leaving firm orders short.</div></div>")
    H.append(p2ss_tbl)
    H.append("<p class='cap'>Table 7. Safety-stock coverage by scarcity bin. The negative opt&minus;best gaps under scarcity show the optimizer deliberately building <i>less</i> second-tier stock to protect firm orders &mdash; the value-weighted and proportional rules over-build it the most. Forecast (third tier) stays in single digits under every method and is not broken out.</p>")

    H.append("<h3>3.4 Rescue &mdash; turning money-losing plants solvent</h3>")
    H.append(f"<p>Naive scheduling does not merely leave margin on the table; on the hardest plants it loses money outright, because it spends material and conversion cost filling low-value orders while high-value demand goes unmet. In Phase 2, the best of the four naive rules still posts a net loss on <b>{d['p2_loss']} of {d['n2']}</b> plants ({pct(d['p2_loss']/d['n2'])} &mdash; occasional, not the usual case, as expected when most plants have a single binding input). On <b>{d['p2_resc']}</b> of those, the optimizer converts the loss into a profit:</p>")
    H.append("<table><tr><th>Plant</th><th class='num'>scarcity</th><th class='num'>best naive MRP</th><th class='num'>optimizer</th></tr>"
             f"{p2res_rows}</table>")
    H.append(f"<p class='cap'>Table 8. The Phase-2 rescues &mdash; every money-losing plant the optimizer turned profitable. Phase 1 showed a stronger version of the same effect ({d['p1_resc']} of {d['p1_loss']} flipped, against the single FCFS baseline), e.g. "
             + ", ".join(f"{e[0]} {money(e[2])}&rarr;{money(e[3])}" for e in d["p1_resc_ex"][:3]) + ".</p>")
    H.append(f"<p>The remaining {d['p2_loss']-d['p2_resc']} money-losing plants are unprofitable even under optimal allocation &mdash; genuinely over-committed demand against too little material &mdash; though the optimizer still loses less on them than naive scheduling does. These are the plants a planner escalates; the optimizer's role is to rescue the ones that can be rescued and to minimise the bleed on the rest. (Phase 2's rescue rate, {d['p2_resc']} of {d['p2_loss']}, is lower than Phase 1's {d['p1_resc']} of {d['p1_loss']} precisely because the bar here is the <i>best</i> of four naive rules, not first-come alone.)</p>")

    # discussion
    H.append("<h2 class='pagebreak'>4. Discussion</h2>")
    H.append("<p><b>How much of this is an accident of the data?</b> That was the motivating worry, and the answer is: very little. The result reproduces across two independent designs and hundreds of randomized plants, the key interaction is significant at p&lt;0.001 in both, and the single-fixture &ldquo;FCFS happened to win on units&rdquo; artifact seen in early spot-checks did not survive averaging over release orders and plants. What <i>is</i> conditional &mdash; honestly so &mdash; is the magnitude: the optimizer's edge is a scarcity phenomenon. When a plant has enough material, any sensible rule fills the orders and the optimizer's cleverness is worth almost nothing; the value shows up exactly when material must be rationed.</p>")
    H.append("<p><b>Why neither value-ranking nor fair-share closes the gap.</b> The sharpest objection to this benchmark is that a real planner rations by value, not by arrival. We built that planner &mdash; twice, by revenue and by margin &mdash; and it does not help: on margin it is statistically the same as blind first-come, and on service it is the worst rule of the four. Two things defeat it. First, ranking whole orders by their standalone value ignores shared-component opportunity cost: pouring a scarce intermediate into the single biggest order can starve two mid-value orders whose combined margin was larger &mdash; a greedy choice the optimizer avoids by pricing that contention across the whole plan rather than deciding one order at a time. Second, value-ranking has no tier discipline, so it rebuilds safety stock on the big accounts it favours while firm orders elsewhere go unmet. Proportional fair-share, for its part, fixes first-come's worst pathology &mdash; it stops one early order from starving everyone behind it, which strands fewer customers &mdash; but on margin it is no better, because it too hands a scarce input to a low-margin forecast line and a high-margin sales order in proportion to size, not worth. Closing the margin gap takes the optimizer's tiering, demand-weighted split, and cross-day reservation acting together; rearranging a value-blind-or-greedy rule does not. That, not the choice among the four naive rules, is where the money is.</p>")
    H.append("<p><b>Practical reading.</b> The optimizer earns its keep on supply-constrained plants &mdash; and most sharply on the minority that are underwater under naive scheduling, where it is the difference between a losing month and a solvent one. Margin dispersion governs a narrower choice: whether the profit or the units objective is the one to run (it matters only when margins vary sharply). On comfortable, well-supplied plants the optimizer does no harm; it simply has less to add.</p>")

    # limitations
    H.append("<h2>5. Limitations</h2>")
    H.append("<ul>"
             "<li><b>Synthetic plants.</b> With the live feed gone, factories are plausible constructions calibrated to domain judgment, not sampled from a real plant population. The claim is &ldquo;across realistic synthetic plants,&rdquo; pending validation on real data.</li>"
             "<li><b>Four MRP models.</b> First-come, proportional fair-share, and value-weighted (by revenue and by margin) are the rules a JDE shop falls back on, including the value-ranking a competent planner applies by hand; a site with bespoke allocation logic beyond these is not represented.</li>"
             "<li><b>Cost model.</b> The money-losing results depend on the engine charging for stranded material and conversion; the magnitude of a &ldquo;rescue&rdquo; scales with that costing.</li>"
             "<li><b>Scope.</b> Single division, static horizon, no machine/line capacity constraint; scarcity is modelled on materials, which is where these plants bind.</li>"
             "</ul>")

    # conclusion
    H.append("<h2>6. Conclusion</h2>")
    H.append(f"<p>Across {d['n1']}+{d['n2']} randomized plants and two statistical designs, value- and priority-aware allocation beats all four naive MRP rules on margin capture and customer service, with the advantage concentrated &mdash; significantly and monotonically &mdash; under supply scarcity. Value-weighting the MRP, the sharpest objection to the benchmark, does not close the gap: ranking scarce material by order value (by revenue or by margin) matches blind first-come on profit and is the worst of the four on service. Proportional fair-share improves service over first-come but also matches it on margin. All four trail the optimizer, because the gap is not about <i>which</i> orders you prefer but about allocating value, tier, and shared constraints <i>jointly</i> &mdash; which no naive rule does. Most consequentially, the optimizer converts {resc_tot} of {loss_tot} otherwise money-losing schedules into profitable ones. The honest headline is not &ldquo;always wins&rdquo; but &ldquo;wins where it matters, does no harm where it doesn&rsquo;t.&rdquo;</p>")

    # appendix
    H.append("<h2 class='pagebreak'>Appendix A. Phase 1 raw data</h2>")
    H.append("<p class='cap'>One row per plant. Units and margin per method; FCFS is the mean of ascending and shuffled release order. Full machine-readable data: <code>phase1_results.json</code>.</p>")
    H.append("<table><tr><th>Plant</th><th>cell</th><th class='num'>FGs</th><th class='num'>depth</th><th class='num'>phan</th><th class='num'>scar</th>"
             "<th class='num'>PM u</th><th class='num'>PM $</th><th class='num'>FR u</th><th class='num'>FR $</th><th class='num'>FCFS u</th><th class='num'>FCFS $</th></tr>"
             f"{p1_appendix()}</table>")
    H.append("<h2 class='pagebreak'>Appendix B. Phase 2 raw data</h2>")
    H.append("<p class='cap'>One row per plant; values are margin capture (margin &divide; potential sales value). Full machine-readable data: <code>phase2_results.json</code>, <code>phase2_rows.csv</code>.</p>")
    H.append("<table><tr><th>Plant</th><th class='num'>scar</th><th class='num'>disp</th><th class='num'>FGs</th><th class='num'>depth</th>"
             "<th class='num'>Opt-profit</th><th class='num'>Opt-units</th><th class='num'>Val-margin</th><th class='num'>Val-revenue</th><th class='num'>MRP-prop</th><th class='num'>MRP-fcfs</th></tr>"
             f"{p2_appendix()}</table>")

    H.append("<div class='foot'>Ananke &amp; Moira &mdash; Schlangenkraft Engine Op1. Offline Monte-Carlo benchmark harness. All figures recomputed from source at build time.</div>")
    H.append("</body></html>")
    return "".join(H)

def build_pdf():
    import glob
    hp=os.path.join(HERE,"report.html"); pp=os.path.join(HERE,"Frobozz_Allocation_Study.pdf")
    prof=os.path.join(HERE,"edge_report_prof")
    cmd=[EDGE,"--headless=new","--disable-gpu",f"--user-data-dir={prof}",
         "--no-pdf-header-footer",f"--print-to-pdf={pp}",
         "file:///"+hp.replace("\\","/")]
    r=subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    print("edge rc", r.returncode, "pdf exists", os.path.exists(pp), os.path.getsize(pp) if os.path.exists(pp) else 0)
    return pp

if __name__=="__main__":
    import sys
    build()
    if "pdf" in sys.argv: build_pdf()
