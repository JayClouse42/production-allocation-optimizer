ALLOCATION-POLICY MONTE-CARLO STUDY  (2026-12-24)
==================================================

Question: does the optimizer's value- and priority-aware material allocation beat the
allocation rules a JDE-style MRP run uses untouched, and when? Four naive baselines:
first-come-first-served, proportional fair-share, and -- added 2026-12-24 in response to
reviewer feedback -- value-weighted rationing that fills the highest-value orders first,
ranked two ways: by REVENUE (qty x sell price) and by MARGIN (qty x unit profit).

DELIVERABLE
  Frobozz_Allocation_Study.pdf   The write-up: abstract, methods, results (6 figures +
                                 8 tables), discussion, limitations, and a raw-data
                                 appendix (every plant, every method).
  report.html                    Source of the PDF (self-contained; inline SVG charts).

THE HEADLINE FINDING ON VALUE-WEIGHTING (the reviewer's question)
  Value-weighting the MRP does NOT close the gap. Ranking the scarce pool by order value --
  by revenue or by margin -- is statistically indistinguishable from blind first-come on
  margin capture (mixed model: value-by-margin -0.001 vs FCFS p=0.875; value-by-revenue
  -0.002 p=0.598; neither scarcity interaction significant), and pooled margin capture lands
  a hair BELOW first-come (34.9% / 34.8% vs 35.0%). On SERVICE the value rules are the WORST
  of all six methods: highest abandonment (21.7% of firm orders at tightest supply vs 18.7%
  first-come vs 11.2% optimizer) and lowest firm sales-order coverage (58.8% vs 60.5% FCFS vs
  ~70% optimizer). Reason: ranking whole orders by standalone worth is blind to shared-
  component couplings -- funding one big order to completion strands inputs two mid-value
  orders needed -- and has no tier discipline, so it over-builds safety stock. A greedy
  knapsack trap; revenue-ranking (top line over profit) is the weakest of the four.

WHAT THE RESULTS SHOW (section 3.3, "What each method delivers across the scarcity range")
  KEY FRAMING: the optimizer's edge is a SCARCITY phenomenon, so every secondary metric is
  broken out across the five supply/demand scarcity bins (0.3-0.5 ... 1.1-1.3), NOT pooled.
  Pooling ample-supply plants -- where every rule fills the same orders and ties -- would
  dilute the contrast toward zero. Each outcome is a line chart + a 5-bin x 6-method table
  (gap column = best optimizer objective minus best of the FOUR naive rules):
    * fill rate vs TOTAL demand (all tiers)            -- Fig 2, Table 3
    * mean profit ($) per plant                        -- (margin capture = Fig 1), Table 4
    * each firm order split 3 ways full/part/abandoned -- Fig 3, Table 5
    * firm sales-order (top tier) coverage             -- Fig 4, Table 6
    * safety-stock (second tier) coverage              -- Fig 5, Table 7
  The gap optimizer-vs-best-naive is largest in the tight bins and closes to ~0 when supply
  is ample (margin capture +10.9pp tight -> +0.2pp ample; fill +5.9pp -> +0.3pp; SO coverage
  +9.1pp -> +0.2pp; abandoned ~1.7x under tight supply; naive OVER-build of safety stock
  about -21pp at tightest -- value and proportional rules over-build SS the most).
  The sales-order tier is read from the engine's own order records; safety-stock/forecast
  coverage is measured from production beyond the firm order, in strict SO>SS>FC priority.

RAW DATA (machine-readable; the figures/tables are recomputed from these)
  phase1_results.json  Phase 1 (2x2 factorial), per-plant per-method engine outputs.
  phase2_results.json  Phase 2 (continuous sweep, N=180), per-plant per-method outputs.
                       Each method block carries: units, demand_units, revenue, margin,
                       sales_value, cost, fill_pct; the 3-way order split (filled_full,
                       filled_partial, abandoned, n_customers); and per-tier demand/fill
                       (tier_dem / tier_fill = {so, ss, fc}). Phase 2 now includes the two
                       value methods per plant (mrp_value_rev, mrp_value_mar); Phase 1 keeps
                       its original 3-method design (optimizer x2 + FCFS) as the interaction
                       proof and was not re-run.
  phase1_rows.csv      Phase 1 tidy rows (one row per plant x method).
  phase2_rows.csv      Phase 2 tidy rows (one row per plant x method).
  phase1_summary.json / phase2_summary.json   Aggregates (yields, means, rescue, ANOVA).

REPRODUCE (needs the engine + Python with pandas, numpy, statsmodels)
  pilot.py        Synthetic-plant generator + 3-tier realism/accept gate (shared by both).
  phase1.py       Phase 1 runner  :  py phase1.py launch 4 30
  phase2.py       Phase 2 runner  :  py phase2.py launch 6 180
                  NOTE: run study scripts WITHOUT -I (isolated mode strips the script dir
                  from sys.path and breaks `import pilot`). Plants are seed-deterministic
                  (seed 200000+i), so a re-run regenerates identical plants + method runs.
  build_report.py Report generator:  py build_report.py        (writes report.html)
                  PDF render (PowerShell, because headless print is async there):
                    & "<Edge>\msedge.exe" --headless=new --disable-gpu `
                      --user-data-dir=<tmp> --no-pdf-header-footer `
                      --print-to-pdf=Frobozz_Allocation_Study.pdf "file:///<path>\report.html"

HOW THE BASELINES WORK (engine env var FROBOZZ_ALLOC_MODE; default = optimizer)
  (unset)           OPTIMIZER      tiered SO>SS>FC, demand-weighted water-fill, whole-batch,
                                   cross-day reservation, whole-plan re-optimization.
  mrp_fcfs          FCFS           earliest-released WO takes its full need; later orders starve.
  mrp_prop          PROPORTIONAL   every order gets a pro-rata share of the contested pool.
  mrp_value         VALUE-REVENUE  fill the highest-revenue orders first (qty x sell price).
  mrp_value_margin  VALUE-MARGIN   fill the highest-margin orders first (qty x unit profit).
  All run the SAME engine physics (BOM/Liebig/batch/timing); only the contested-pool split
  rule differs. For the value modes each competing WO inherits the dollar value of the end
  order it ultimately serves (value propagated DOWN the BOM via item_to_comps), so inter-
  mediates are pulled for the most valuable finished orders first. All naive modes drop the
  SO>SS>FC tiering and cross-day reservations. These are benchmark levers only -- intention-
  ally NOT in the control panel: real plant data is MRP by default.

HEADLINE
  The optimizer's edge over naive MRP is real, significant (method x scarcity p<0.001 in
  both experiments) and CONDITIONAL ON SCARCITY: +10.9 pp margin capture at tightest supply,
  +0.2 pp when supply is ample. NONE of the four naive rules closes it: proportional and both
  value-weighted rules all tie first-come on margin; the value rules are the worst of all on
  service (they abandon the most firm orders and cover the least sales-order demand, because
  value-greedy allocation starves the long tail). First-come MRP abandons ~1.7x as many orders
  as the optimizer (8.0% vs 4.9% of firm orders pooled; value rules 8.6%). Across both
  experiments the optimizer turned 10 of 16 money-losing plants profitable (Phase 1: 7 of 8
  vs FCFS; Phase 2: 3 of 8 vs the best of four naive rules).

CAVEAT: synthetic plants (live feed retired 2026-07); claim is "across realistic synthetic
plants," pending validation on real plant data.
