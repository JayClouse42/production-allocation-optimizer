# Production Allocation Optimizer

**A factory gets more orders than it has materials to build. Which orders do you fill — and how do you justify the ones you cut?** This is a planning engine that answers both: it steers scarce materials to the most important demand, and — the part that actually matters on a plant floor — it explains *why* every shortfall happens and the single best thing to do about it, in plain English.

https://github.com/user-attachments/assets/5147d617-3061-41cc-aabd-f444f2529071

*▶ The walkthrough plays right here with pause / rewind / fullscreen controls (click play). Not loading? [Download the MP4](docs/demo.mp4) · [animated preview](docs/demo.gif).*

*A short tour: the plant is 85% filled with $247K of orders short → click a short order and the panel explains the cause in plain words (starved of an ingredient; a component out-competed by other orders) → ask "what can I cut?" and every option is priced by a real re-solve → open the full cascade to see the true cost of a rescue and exactly where every freed component flows across the whole plan. Everything here runs on synthetic data, live as of the day it was generated.*

---

## In plain English

Factories plan production with MRP software. MRP is good at exactly one thing: exploding a bill of materials to tell you *what* you'll run short of. It's bad at the thing a planner actually needs when supply is tight — deciding **which orders to protect when you can't build everything**, and telling you **why** an order fell short and **what to do** about it.

So planners quietly stop trusting the system, export everything to Excel, and decide by gut. This project is an attempt to fix that:

- It **routes scarce materials to the highest-priority, highest-value demand** instead of first-come-first-served — firm customer orders first, then safety stock, then forecast, on a dial you control.
- For every order it can't fill, it names the **real reason** — not enough supply, out-competed by a more important order, a purchase order that's too small or arrives too late, or ingredients that expire before they can be used — and the **single highest-impact fix**.
- You can **test a change before committing to it** — *what if I expedite this PO, move this work order, or transfer stock between plants?* — and it re-solves the entire plan and shows the honest trade-off: dollars gained vs. lost, orders won vs. given up.

That's the whole pitch: a plan a planner will actually trust, because every number on the screen traces back to a cause they can read.

## How it's different from standard MRP

| Standard MRP / black-box optimizer | This engine |
|---|---|
| Tells you *what* is short | Tells you *why*, and *what to do* |
| Plan is a black box; planners override it | Every number traces to a legible cause |
| First-come allocation | Demand-weighted allocation you can tune |
| Static run | Live what-if re-solves with honest trade-offs |

## What it does

- **Multi-level BOM explosion with shared-component contention.** Resolves finished goods down through every sub-assembly and raw material, correctly handling ingredients that multiple products compete for.
- **Time-phased feasibility.** Respects on-hand inventory, dated purchase-order and work-order arrivals, lead times, batch sizes, and lot expiration (FEFO) across a rolling 90-day horizon.
- **Demand-prioritized allocation.** When supply can't cover everything, it allocates by a tunable demand priority (firm orders → safety stock → forecast) instead of first-come-first-served.
- **Plain-language diagnostics — the core differentiator.** For every shortfall it identifies the *specific* root cause and names the single most effective corrective action.
- **What-if analysis.** Re-solves the full plan under changes — expedite a PO, move a work order, transfer stock between plants — and shows the honest downstream effect, including what a cut really costs in lost vs. gained orders.
- **Interactive supply-chain graph.** A visual map of the production network where feasibility, bottlenecks, and competing demands are visible at a glance.

## Under the hood — in plain terms

Three ideas do the heavy lifting, and each is a real, named method, not a black box:

- **It weighs many ways to split shared ingredients at once**, instead of first-come-first-served that lets one product hoard a material and starve the rest. *(A QUBO annealing search.)*
- **It puts a live "price" on every material** — higher when it's scarcer and when the orders competing for it are more valuable — and lets those prices settle into balance. It's the same idea that sets electricity prices across a power grid. *(Augmented-Lagrangian shadow pricing.)*
- **It respects time** — each order's weight depends on how soon it's due, day by day, not lumped together. *(A Pontryagin costate, from optimal-control theory.)*

None of this is hand-waving: it's benchmarked against ordinary MRP across hundreds of simulated plants, and the edge shows up exactly when materials get tight — which is the study below.

## Does it actually beat plain MRP? (a validation study)

Included in [`allocation_study_2026-12/`](allocation_study_2026-12/) is a Monte-Carlo study — hundreds of randomized synthetic plants — that benchmarks this optimizer against four naive MRP allocation rules (first-come, fair-share, and value-weighted by revenue and by margin). The short version: the optimizer's advantage is **real but conditional on scarcity** — when materials are ample, allocation policy barely matters; as supply tightens, the optimizer pulls away and converts money-losing schedules into solvent ones. The full write-up with charts is [`Frobozz_Allocation_Study.pdf`](allocation_study_2026-12/Frobozz_Allocation_Study.pdf).

---

# How it works — the technical detail

*Not technical? Everything above is the whole story. The rest is for anyone who wants to see under the hood.*

The system is a pipeline — data in, an executable *and explained* plan out:

```mermaid
flowchart LR
    A["ERP / Data Warehouse<br/>(JD Edwards, Snowflake)"] --> B["Model Builder<br/>time-phased, multi-level network"]
    B --> C["Stage 1: Warm start<br/>balanced global allocation"]
    C --> D["Stage 2: Shadow pricing<br/>demand priority and scarcity"]
    D --> E["Stage 3: Settlement<br/>feasible whole-batch plan"]
    E --> F["Diagnostics<br/>root cause + best fix per shortfall"]
    F --> G["Interactive Viewer<br/>mirrors final state, plain language"]
```

### 1. Data & model layer
Reads demand (firm orders, safety stock, forecast), supply (on-hand inventory by lot and expiry date, dated purchase orders, work-in-process), bills of material, lead times, batch and round-up rules, and plant/sourcing eligibility from the ERP or data warehouse. It assembles these into a **directed, time-phased production network** over a rolling 90-day horizon: nodes are items, work orders, and supply pools; edges are the material flows between them. Multi-level BOMs are fully exploded, so a finished good traces down through every sub-assembly to raw materials — including components that several products draw from one shared, limited pool.

### 2. Solver — three stages
A multi-stage optimizer, deliberately layered so a global view informs a locally feasible result:

- **Warm start — a QUBO-annealing search (combinatorial).** A global, simulated-annealing search over a **QUBO** (quadratic unconstrained binary optimization) encoding of the allocation space finds a *balanced* starting point. It matters because a naive greedy start produces lopsided solutions — one product hoards a shared ingredient and starves the others. The warm start keeps every work order in contention before the fine-tuning begins.
- **Shadow pricing (Lagrangian).** An augmented-Lagrangian stage treats each supply/demand balance as a priced constraint and iterates the multipliers to a consistent equilibrium. Those multipliers behave as **marginal prices** — the same mathematical object as the locational marginal prices that clear electricity markets — so every unit of every component is valued by both *how scarce it is* and *how much the demand it serves is worth*. Demand priority (firm orders → safety stock → forecast) enters here as a tunable pressure, not a hard gate — and it is **time-phased by a Pontryagin costate** (a daily adjoint step on the multipliers), so each order's pull is valued earliest-due-first across its work orders rather than lumped in time.
- **Settlement.** A final pass turns those prices into an executable plan via whole-batch apportionment (largest-remainder, so scarce shared supply is split fairly without fractional batches), first-expiry-first-out consumption, and strict conservation: material is never created or lost across the network (Kirchhoff), and a work order's output is capped by its scarcest input (the minimum-constraint, or Liebig, rule). Production is distributed across each work order's time window rather than treated as instantaneous — and an input that lands mid-window only enables the days *after* it arrives.

### 3. Diagnostic layer
The part that makes planners trust it. For every shortfall, the engine runs a **counterfactual analysis** to isolate the *true* binding constraint — separating "out-competed by a higher-priority order" from "genuinely no supply" from "a purchase order too small or too late" from "stock that expires before it can be used." For each, it names the single highest-impact fix, and the same machinery powers the live what-if re-solves (expedite a PO, move a work order, transfer stock between plants) with honest downstream effects — including what a cut really costs in orders lost versus gained.

### 4. Presentation layer
The viewer mirrors the solver's final state *exactly* — it never recomputes or second-guesses the engine, so there is no "second model" that can quietly disagree with the plan — and renders it as an interactive graph with plain-language explanations. Every number on screen traces back to a cause.

![The interactive flow map with the plain-language root-cause panel](docs/flow-map.png)

*The flow map for a single order (`Alfredo #702`), traced from raw materials (left) through to the sales order (right). It can't be built, and the panel on the right says why in plain language: the truffle it needs is stranded at another plant, and the box it needs is out-competed by 25 other work orders — each with the specific fix.*

---

## What's in this repo

This is the **full source**, open under the MIT license. The engine is data-source-agnostic — point it at a live data warehouse and it runs in full, or run it entirely offline against the built-in synthetic generator with no data connection. What you'll find:

- **[`unified_viewer/`](unified_viewer/)** — the engine (`Frobozz OP 1.py`), the Flask service layer (`brain_graphapi.py`), the interactive graph viewer (`graph_viewer.html`), the pre-run control panel, and the offline data generator (`offline_jde_stub.py`).
- **[`allocation_study_2026-12/`](allocation_study_2026-12/)** — the Monte-Carlo validation study described above: the write-up (`Frobozz_Allocation_Study.pdf`), the raw results, and the scripts that produced them.
- **[`brain/`](brain/) + `frobozz_brain_app.py`** — a companion network-analysis toolkit (communities, spectral structure, higher-order motifs, lesioning) for studying the production graph.
- **Documentation and a case study** — `Frobozz_OP_Documentation.pdf` and `Production_Planner_Case_Study.pdf`.
- **Synthetic data only** — no real company data. The optimizer fabricates its own anonymized test plants via `offline_jde_stub.py`.

> **A note on the `frobozz` / `Frobozz OP` names in the code:** that's an internal project codename, nothing more. The project itself is just the production allocation optimizer described here.

### Quick start

```bash
pip install -r requirements.txt
python frobozz_brain_app.py        # then choose the OFFLINE test-data option
```

No data-warehouse connection is required — offline mode fabricates a realistic multi-level plant to run against, then opens the interactive viewer at `http://localhost:8791`. (To run LIVE, set your own Snowflake connection targets at the top of `unified_viewer/Frobozz OP 1.py`; the defaults are placeholders.)

## Tech stack

Python (pandas, NumPy, SciPy, NetworkX), a Flask service layer, and an HTML/JavaScript interactive viewer. Designed to integrate with JD Edwards / data-warehouse back ends in production.

## Status — an honest note

I built this between **November 2025 and July 2026**, developing and validating it against **live production data** at the manufacturer where I worked. After I was laid off in July 2026, I kept iterating against an **anonymized snapshot of the last real run**, and switched to the built-in **synthetic data generator** only once that snapshot had drifted too far from current conditions to stay meaningful — which is what this public repo ships with.

So the engine has been exercised against real manufacturing data throughout its development. What it has **not** had is a controlled trial as the official system of record against the existing planning process — that comparison is what the case study lays out. The claims here are about **design and capability validated on real data and structure**, not audited, before-and-after deployment savings.

## License

MIT — see [LICENSE](LICENSE). You're free to use, modify, and build on this; attribution is appreciated.

## About

Built by **Jay Clouse** — supply chain analyst with ~10 years in manufacturing and distribution operations, ERP (JD Edwards, SAP), and applied optimization. The aim of this project: bring rigorous, proven planning methods into a field that still largely runs on spreadsheets — carefully, and legibly enough to earn a planner's trust.

📫 clousejay@gmail.com
