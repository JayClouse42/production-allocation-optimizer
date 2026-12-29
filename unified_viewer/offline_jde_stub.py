"""
offline_jde_stub.py
===================
Fabricated test data to run the OP-GUI optimizer with NO Snowflake access.

  1. A synthetic, internally-consistent data universe (edit the UNIVERSE section)
     seeded to cover the FULL array of real problem types:
        - normal WIP WOs (scheduled, feasible chains)
        - ghost WIP with a WP planned order on file   (WIP25)
        - ghost WIP with NO planned order             (WIP26)
        - phantom WIP (stocking type 0, no WO)        (WIP24)
        - raw with zero supply / no PO (GHOST_RAW)    (RAW07)
        - raw covered only by a LATE PO               (RAW08)
        - overage FG (WO qty >> SO demand → cut)      (FG005)
        - shortage FGs (scarce RAW / ghost WIP)       (FG001, FG004)
        - fully-feasible green FG                      (FG003)
        - non-LB stocking UOM (TOTES) for conversion  (RAW05)

  2. build_excel() writes it to offline_data.xlsx — ONE SHEET PER SQL TABLE,
     each sheet NAMED EXACTLY as the optimizer's expected input (its
     dataframes.get("...") key) with the exact post-alias columns.  Open it in
     Excel to inspect or tweak the numbers.

  3. ExcelConnection is a drop-in for snowflake.connector.connect(...): the
     optimizer's own cursor/query code runs unchanged and reads these sheets.

AUTO-REGENERATION (user 2026-07-15): the sheets store ABSOLUTE dates (computed
     once, relative to the build day), while the optimizer's "today" keeps
     advancing - so a frozen xlsx slowly drifts out of the planning window.
     ExcelConnection now rebuilds the xlsx whenever its date-anchor is >=
     FROBOZZ_OFFLINE_REGEN_DAYS old (default 7), re-anchoring every date to the
     current day so the whole universe stays inside the HORIZON.  Manual tweaks
     to the xlsx survive within that freshness window; delete the file or set
     FROBOZZ_OFFLINE_FORCE_REGEN=1 to force an immediate rebuild.

SCALE (user 2026-07-15): FROBOZZ_OFFLINE_SCALE (default 60) appends that many
     self-contained, fully-feasible FG chains (varied UOMs, multi-level WIP,
     packaging, forecast/safety-stock, due dates staggered across the horizon).
     They share NO item with the hand-crafted core, so the 20.00/20.00 shortage
     regression is untouched.  Set it to 0 for the lean core, or to hundreds/
     thousands to stress-test the viewer and reports at scale.

REGENERATE:   python offline_jde_stub.py
"""

from __future__ import annotations
import os
import re
import sys
import types
import random
from datetime import date, timedelta

random.seed(42)
TODAY = date.today()

# ── SCALE / HORIZON / AUTO-REGEN knobs (user 2026-07-15) ─────────────────────
HORIZON_DAYS = int(os.environ.get("FROBOZZ_OFFLINE_HORIZON", "90"))     # planning window
REGEN_AFTER  = int(os.environ.get("FROBOZZ_OFFLINE_REGEN_DAYS", "7"))   # rebuild when older
SCALE        = int(os.environ.get("FROBOZZ_OFFLINE_SCALE", "0"))        # extra FGs (0 = clean core)
# DATASET DEFINITION VERSION (user 2026-10-10): a stub DATA change (new/edited FG, batch-aligned WO qty,
# etc.) must force a regen even when the date anchor is still fresh — otherwise a cached offline_data.xlsx
# keeps the OLD numbers and the fix never shows.  Bump this whenever _build_realistic's data changes.
DATA_VERSION = "2026-11-06-deep-bom-chain-demo"
# REALISTIC DATASET (user 2026-09-21): the DEFAULT offline universe is now a full production-like set
# (see _build_realistic) that REPLACES the tiny hand-crafted toy core, so modes/sliders run on plant-
# like data.  It is DETERMINISTIC (seeded) - the items and quantities are identical on every regen;
# only the DATES re-anchor to today via _d(), so the auto-regen keeps it inside the 90-day horizon
# without changing the plan.  FROBOZZ_OFFLINE_LEGACY=1 restores the old small core + feature demos
# (the 20.00/20.00 regression bed).  FROBOZZ_OFFLINE_REAL_FGS overrides the fixed default FG count.
_REALISTIC   = os.environ.get("FROBOZZ_OFFLINE_REALISTIC", "1").strip().lower() not in ("0", "false", "no")
_LEGACY_ONLY = os.environ.get("FROBOZZ_OFFLINE_LEGACY", "0").strip().lower() in ("1", "true", "yes")
REAL_FGS     = int(os.environ.get("FROBOZZ_OFFLINE_REAL_FGS", "120"))   # fixed default size (deterministic)
# Which dataset this build is - stamped into _META so a cached offline_data.xlsx built under a
# DIFFERENT flavour (realistic-N vs the legacy core) forces a regen.  Without this, _needs_regen
# keyed only on data_version, so toggling FROBOZZ_OFFLINE_LEGACY / _REALISTIC / _REAL_FGS silently
# reused whatever xlsx was cached and never switched datasets (the legacy regression bed was
# unreachable without manually deleting the file).
_DATASET_FLAVOR = "legacy" if _LEGACY_ONLY else (f"realistic-{REAL_FGS}" if _REALISTIC else "core")


def _d(n):
    return (TODAY + timedelta(days=n)).strftime("%Y-%m-%d")


# ============================================================================
# SYNTHETIC UNIVERSE  — edit here to change the test scenario
# ============================================================================
PLANT = "10001"
DIV_CODE = "CODE_1"
# Per-FG division so the "run one division alone vs the others together" filter is testable offline.
#   CODE_1=DIV1 (runs alone) | CODE_2=DIV2 | CODE_3=DIV3 | CODE_4=DIV4  (the last three = "OTHERS")
DIV_MAP = {
    "FG001": "CODE_1", "FG002": "CODE_1", "FG003": "CODE_1", "FG004": "CODE_1",
    "FG005": "CODE_1", "FG006": "CODE_1", "FG011": "CODE_1", "FG012": "CODE_1",   # DIV1 (runs alone)
    "FG007": "CODE_4", "FG008": "CODE_3", "FG009": "CODE_2", "FG010": "CODE_4",   # the OTHERS group
    "FG013": "CODE_3", "FG50": "CODE_1",
    "CMFGA": "CODE_1", "CMFGB": "CODE_1", "PLFG": "CODE_1", "GRFG1": "CODE_1", "GRFG2": "CODE_1",
    "MDFG1": "CODE_1", "MDFG2": "CODE_1", "MDFG3": "CODE_1", "OBFG": "CODE_1",   # feature demos (DIV1)
}

# kind FG/WIP/RAW/PKG · gl FG*/IP*/IN*/PS* · stk stocking UOM · stkt '0'=phantom
ITEMS = {
    # ── Finished goods (cases) ──────────────────────────────────────────────
    "FG001": dict(kind="FG",  gl="FG01", stk="CS", desc="PASTA SHELLS 12CT",   stkt="", lbs_per_unit=18.0),
    "FG002": dict(kind="FG",  gl="FG01", stk="CS", desc="PASTA ELBOW 24CT",    stkt="", lbs_per_unit=30.0),
    "FG003": dict(kind="FG",  gl="FG01", stk="CS", desc="MAC AND CHEESE 12CT", stkt="", lbs_per_unit=20.0),
    "FG004": dict(kind="FG",  gl="FG01", stk="CS", desc="LASAGNA 8CT",         stkt="", lbs_per_unit=24.0),
    "FG005": dict(kind="FG",  gl="FG01", stk="CS", desc="RAVIOLI 6CT",         stkt="", lbs_per_unit=22.0),
    # tier-precedence / back-flow test FGs (all pull scarce RAW10):
    "FG006": dict(kind="FG",  gl="FG01", stk="CS", desc="PENNE 12CT",          stkt="", lbs_per_unit=18.0),  # SO demand; capped by scarce RAW11
    "FG007": dict(kind="FG",  gl="FG01", stk="CS", desc="ZITI 12CT",           stkt="", lbs_per_unit=18.0),  # FORECAST only (no SO)
    "FG008": dict(kind="FG",  gl="FG01", stk="CS", desc="ORZO 24CT",           stkt="", lbs_per_unit=30.0),  # SS replenishment only
    "FG009": dict(kind="FG",  gl="FG01", stk="CS", desc="EARLY NODEM 6CT",     stkt="", lbs_per_unit=12.0),  # cross-day: early WO, NO demand -> overfill candidate
    "FG010": dict(kind="FG",  gl="FG01", stk="CS", desc="LATE SO 6CT",         stkt="", lbs_per_unit=12.0),  # cross-day: late WO, real SO -> must win RAW12
    # ── WIP intermediates (lbs) ─────────────────────────────────────────────
    "WIP21": dict(kind="WIP", gl="IP01", stk="LB", desc="SEMOLINA DOUGH",      stkt="", lbs_per_unit=1.0),
    "WIP22": dict(kind="WIP", gl="IP01", stk="LB", desc="CHEESE SAUCE",        stkt="", lbs_per_unit=1.0),
    "WIP23": dict(kind="WIP", gl="IP01", stk="LB", desc="PASTA SHEET",         stkt="", lbs_per_unit=1.0),
    "WIP24": dict(kind="WIP", gl="IP02", stk="LB", desc="ENRICHMENT PREMIX",   stkt="0", lbs_per_unit=1.0),  # phantom
    "WIP25": dict(kind="WIP", gl="IP01", stk="LB", desc="TOMATO BASE",         stkt="", lbs_per_unit=1.0),  # ghost (has WP)
    "WIP26": dict(kind="WIP", gl="IP01", stk="LB", desc="HERB BLEND",          stkt="", lbs_per_unit=1.0),  # ghost (no WP)
    # ── Raw ingredients ─────────────────────────────────────────────────────
    "RAW01": dict(kind="RAW", gl="IN01", stk="LB",    desc="DURUM SEMOLINA",   stkt="", lbs_per_unit=1.0),   # scarce
    "RAW02": dict(kind="RAW", gl="IN01", stk="LB",    desc="WATER",            stkt="", lbs_per_unit=1.0),
    "RAW03": dict(kind="RAW", gl="IN01", stk="LB",    desc="CHEDDAR CHEESE",   stkt="", lbs_per_unit=1.0),
    "RAW04": dict(kind="RAW", gl="IN01", stk="LB",    desc="MILK POWDER",      stkt="", lbs_per_unit=1.0),
    "RAW05": dict(kind="RAW", gl="IN02", stk="TOTES", desc="ENRICHMENT BLEND", stkt="", lbs_per_unit=2000.0),  # non-LB
    "RAW06": dict(kind="RAW", gl="IN01", stk="LB",    desc="EGG",              stkt="", lbs_per_unit=1.0),
    "RAW07": dict(kind="RAW", gl="IN01", stk="LB",    desc="FRESH BASIL",      stkt="", lbs_per_unit=1.0),   # NO supply
    "RAW08": dict(kind="RAW", gl="IN01", stk="LB",    desc="SPECIALTY FLOUR",  stkt="", lbs_per_unit=1.0),   # late PO
    "RAW09": dict(kind="RAW", gl="IN01", stk="LB",    desc="TOMATO PASTE",     stkt="", lbs_per_unit=1.0),
    "RAW10": dict(kind="RAW", gl="IN01", stk="LB",    desc="SHARED CHILI",     stkt="", lbs_per_unit=1.0),   # scarce, shared by FG006/007/008 (tier test)
    "RAW11": dict(kind="RAW", gl="IN01", stk="LB",    desc="RARE SAFFRON",     stkt="", lbs_per_unit=1.0),   # very scarce -> caps FG006 (back-flow test)
    "RAW12": dict(kind="RAW", gl="IN01", stk="LB",    desc="SHARED LATE",      stkt="", lbs_per_unit=1.0),   # cross-day: scarce, shared FG009 overfill vs FG010 SO
    # ── Packaging (eaches); LL* = labels ────────────────────────────────────
    "PKG01": dict(kind="PKG", gl="PS01", stk="EA", desc="BOX 12CT",            stkt="", lbs_per_unit=0.1),
    "PKG02": dict(kind="PKG", gl="PS01", stk="EA", desc="BOX 24CT",            stkt="", lbs_per_unit=0.15),
    "PKG03": dict(kind="PKG", gl="PS01", stk="EA", desc="BOX 8CT",             stkt="", lbs_per_unit=0.08),
    "PKG04": dict(kind="PKG", gl="PS01", stk="EA", desc="BOX MIXED", stkt="", lbs_per_unit=0.1),  # abundant; isolates tier-test FGs
    "LL001": dict(kind="PKG", gl="PS02", stk="EA", desc="LABEL SHELLS",        stkt="", lbs_per_unit=0.001),  # scarce label
    "PKGN":  dict(kind="PKG", gl="PS01", stk="EA", desc="SHRINK WRAP NONSTOCK", stkt="N", lbs_per_unit=0.05),  # always-avail test: stkt N, NO on-hand -> must auto-fill, not block FG007
    # -- L3 phantom-chain test (issue #2) --------------------------------------
    # FG011: 3-level phantom chain FG011 -> WIP31[L2 phantom] -> WIP32[L3 phantom]
    #        -> RAW20, AND FG011 also uses WIP32 (the L3) directly.
    # FG012: uses the same L3 item (WIP32) via its OWN chain -> must stay isolated
    #        (no competition for phantom WIP32 across chains).
    # RAW21: a shared REAL raw both pull -> must compete + conserve.
    "FG011": dict(kind="FG",  gl="FG01", stk="CS", desc="PHANTOM L3 CHAIN A",  stkt="",  lbs_per_unit=18.0),
    "FG012": dict(kind="FG",  gl="FG01", stk="CS", desc="PHANTOM L3 CHAIN B",  stkt="",  lbs_per_unit=18.0),
    "WIP31": dict(kind="WIP", gl="IP02", stk="LB", desc="PHANTOM L2 SUBASSY",  stkt="0", lbs_per_unit=1.0),  # L2 phantom
    "WIP32": dict(kind="WIP", gl="IP02", stk="LB", desc="PHANTOM L3 SUBASSY",  stkt="0", lbs_per_unit=1.0),  # L3 phantom (used at L2 AND FG)
    "RAW20": dict(kind="RAW", gl="IN01", stk="LB", desc="PHANTOM CHAIN RAW",   stkt="",  lbs_per_unit=1.0),
    "RAW21": dict(kind="RAW", gl="IN01", stk="LB", desc="SHARED REAL RAW",     stkt="",  lbs_per_unit=1.0),
    # -- edge-timing test (#6): WIP41's WO completes day 15, AFTER FG013 is due day 10
    "FG013": dict(kind="FG",  gl="FG01", stk="CS", desc="LATE-WIP TIMING TEST", stkt="",  lbs_per_unit=18.0),
    "WIP41": dict(kind="WIP", gl="IP01", stk="LB", desc="LATE WIP (done d15)",  stkt="",  lbs_per_unit=1.0),
    "RAW40": dict(kind="RAW", gl="IN01", stk="LB", desc="TIMING TEST RAW",      stkt="",  lbs_per_unit=1.0),
    # -- LOT-TAG test: WIP50 has an EARLY WO (empty: its raw hasn't arrived at start)
    #    + a LATE WO (feasible). FG50 draws WIP50; the draw must NOT be tagged to the
    #    empty early lot (green-FG-with-red-producer-edge bug).
    "FG50":  dict(kind="FG",  gl="FG01", stk="CS", desc="LOT-TAG TEST FG",          stkt="", lbs_per_unit=18.0),
    "WIP50": dict(kind="WIP", gl="IP01", stk="LB", desc="LOT-TAG TEST WIP",         stkt="", lbs_per_unit=1.0),
    "RAW50": dict(kind="RAW", gl="IN01", stk="LB", desc="LOT-TAG TEST RAW (late PO)", stkt="", lbs_per_unit=1.0),
    # ── COMMITMENT-LOCK demo (user 2026-07-22): CMFGA (COMMITTED, later due) and CMFGB (uncommitted,
    #    EARLIER due) both need the same scarce CMRAW - only ONE can fill.  commit_lock=100 -> the
    #    committed CMFGA draws first and wins; commit_lock=0 -> the higher-priority (earlier-due) CMFGB
    #    wins.  A visible A/B for the Commitment-lock slider (env FROBOZZ_COMMIT_LOCK / panel).
    "CMFGA": dict(kind="FG",  gl="FG01", stk="CS", desc="COMMIT-LOCK A (committed)",    stkt="", lbs_per_unit=18.0),
    "CMFGB": dict(kind="FG",  gl="FG01", stk="CS", desc="COMMIT-LOCK B (uncommitted)",  stkt="", lbs_per_unit=18.0),
    "CMRAW": dict(kind="RAW", gl="IN01", stk="LB", desc="COMMIT-LOCK SCARCE RAW",       stkt="", lbs_per_unit=1.0),
    "CMPKG": dict(kind="PKG", gl="PS01", stk="EA", desc="COMMIT-LOCK BOX",              stkt="", lbs_per_unit=0.1),
    # ── PLANT-BLOCK / UNREACHABLE demo (user 2026-07-22): PLFG sources PLRAW from its plant (10001) but
    #    ALL PLRAW stock sits at 10002 -> STRANDED -> PLFG can't reach it -> UNREACHABLE, shorts.  Shows
    #    the green/red per-plant panel + the FINAL LIEBIG CAP.  FROBOZZ_PLANT_SUPPLEMENT=10001:10002 un-
    #    strands it (proves PLANT_SUPPLEMENT).
    "PLFG":  dict(kind="FG",  gl="FG01", stk="CS", desc="PLANT-BLOCK (raw @wrong plant)", stkt="", lbs_per_unit=18.0),
    "PLRAW": dict(kind="RAW", gl="IN01", stk="LB", desc="PLANT-BLOCK RAW (all @10002)",    stkt="", lbs_per_unit=1.0),
    # ── ALLOC-TEMP DIFFERENT-YIELD demo (user 2026-07-25): GRFG1 & GRFG2 share the scarce GRRAW but have
    #    DIFFERENT yields - GRFG1 uses 1 GRRAW/cs (efficient), GRFG2 uses 5 GRRAW/cs (inefficient).  Because
    #    the yields differ, WHERE the raw goes changes the TOTAL cases: greedy(0) concentrates GRRAW on the
    #    efficient GRFG1 (made 400+20 = 420 cs); Lagrangian(100) spreads more onto GRFG2 (350+30 = 380 cs) ->
    #    40 FEWER total cases.  So the alloc-temp slider moves the TOTAL, not just the split, whenever the
    #    competitors have different raw-per-unit.  (Equal yields -> distribution only; verified both ways.)
    "GRFG1": dict(kind="FG",  gl="FG01", stk="CS", desc="ALLOC A (efficient 1 raw/cs)", stkt="", lbs_per_unit=18.0),
    "GRFG2": dict(kind="FG",  gl="FG01", stk="CS", desc="ALLOC B (inefficient 5 raw/cs)",stkt="", lbs_per_unit=18.0),
    "GRRAW": dict(kind="RAW", gl="IN01", stk="LB", desc="ALLOC SHARED SCARCE RAW",     stkt="", lbs_per_unit=1.0),
    "GRPKG": dict(kind="PKG", gl="PS01", stk="EA", desc="ALLOC BOX (abundant)",        stkt="", lbs_per_unit=0.1),
    # ── OBJECTIVE-MODE demo (user 2026-07-25): 3 FGs compete for one scarce MDRAW, each objective picks
    #    a DIFFERENT winner - fill_rate -> MDFG1 (efficient 1 raw/cs = most cases), high_value -> MDFG2
    #    (priciest $120), profit_minded -> MDFG3 (best margin $50).  Switching FROBOZZ_MODE changes which
    #    product the plan makes -> different total cases/$/margin (same code live would run).
    "MDFG1": dict(kind="FG",  gl="FG01", stk="CS", desc="MODE fill-rate winner (1 raw/cs)",  stkt="", lbs_per_unit=18.0),
    "MDFG2": dict(kind="FG",  gl="FG01", stk="CS", desc="MODE high-value winner ($120)",     stkt="", lbs_per_unit=18.0),
    "MDFG3": dict(kind="FG",  gl="FG01", stk="CS", desc="MODE profit winner (margin $50)",   stkt="", lbs_per_unit=18.0),
    "MDRAW": dict(kind="RAW", gl="IN01", stk="LB", desc="MODE SHARED SCARCE RAW",            stkt="", lbs_per_unit=1.0),
    "MDPKG": dict(kind="PKG", gl="PS01", stk="EA", desc="MODE BOX (abundant)",               stkt="", lbs_per_unit=0.1),
    # ── OBSOLETE demo (user 2026-07-25): OBFG is stocking-type 'O' -> shows Obsolete=Y on the FG Run-Out
    #    report.  Abundant recipe so it is 100% feasible (the flag is the point, not a shortage).
    "OBFG":  dict(kind="FG",  gl="FG01", stk="CS", desc="OBSOLETE demo (discontinued)",      stkt="O", lbs_per_unit=18.0),
}

# BOM: parent → [(component, qty per ONE parent stocking unit)]
BOM = {
    "FG001": [("WIP21", 2.0),  ("PKG01", 12.0), ("LL001", 1.0)],
    "FG002": [("WIP24", 0.5),  ("PKG02", 24.0)],  # phantom-isolation test: WIP24=phantom(STKT=0) healthy; PKG02 is the FG's binding limiter
    "FG003": [("WIP22", 1.5),  ("PKG01", 12.0)],
    "FG004": [("WIP23", 3.0),  ("WIP25", 1.0), ("PKG03", 8.0)],   # WIP25 = ghost → FG004 short
    "FG005": [("WIP21", 2.5),  ("WIP26", 0.5), ("PKG03", 6.0)],   # WIP26 = ghost; big WO vs small SO → overage
    "WIP21": [("RAW01", 0.80), ("RAW02", 0.20)],                   # RAW01 scarce (regular stocked WIP)
    # tier-precedence + back-flow FGs: all pull scarce RAW10; FG006 also needs
    # very-scarce RAW11 (caps it) so it frees its RAW10 surplus to FG008 / FG007.
    "FG006": [("RAW10", 5.0), ("RAW11", 2.0), ("PKG04", 12.0)],
    "FG007": [("RAW10", 5.0), ("PKG04", 12.0), ("PKGN", 2.0)],   # PKGN = stkt N, no OH -> always-available test (must not block FG007)
    "FG008": [("RAW10", 5.0), ("PKG04", 24.0)],
    "FG009": [("RAW12", 5.0), ("PKG04", 6.0)],
    "FG010": [("RAW12", 5.0), ("PKG04", 6.0)],
    "FG013": [("WIP41", 2.0), ("PKG01", 12.0)],   # edge-timing test (#6): needs WIP41
    "WIP41": [("RAW40", 1.0)],                     # WIP41's WO finishes day 15 > FG013 due day 10
    "WIP22": [("RAW03", 0.60), ("RAW04", 0.40)],
    "WIP23": [("RAW01", 0.50), ("RAW06", 0.30), ("RAW02", 0.20)],
    "WIP24": [("RAW05", 0.0005)],                                  # phantom → totes (non-LB)
    "WIP25": [("RAW09", 0.70), ("RAW07", 0.05)],                  # RAW07 no supply
    "WIP26": [("RAW07", 0.30), ("RAW08", 0.20)],                  # RAW07 no supply, RAW08 late PO
    # L3 phantom-chain test (#2): each FG builds its OWN phantom WIP32 (isolated).
    "FG011": [("WIP31", 2.0), ("WIP32", 1.0), ("PKG01", 12.0), ("RAW21", 5.0)],  # L2 phantom + L3 phantom direct + shared raw
    "FG012": [("WIP32", 2.0), ("PKG01", 12.0), ("RAW21", 5.0)],                  # L3 phantom (own chain) + shared raw
    "WIP31": [("WIP32", 3.0), ("RAW20", 0.5)],                                   # L2 pulls L3 phantom (3) + raw
    "WIP32": [("RAW20", 0.8)],                                                   # L3 pulls raw
    "FG50":  [("WIP50", 2.0), ("PKG01", 12.0)],   # lot-tag test: FG50 needs WIP50
    "WIP50": [("RAW50", 1.0)],                     # WIP50 needs RAW50 (late PO)
    # commitment-lock demo: CMFGA (committed) is raw-INEFFICIENT (10 CMRAW/cs), CMFGB (uncommitted) is
    # EFFICIENT (2/cs).  Locking the commitment (100) forces the scarce CMRAW onto the inefficient CMFGA
    # -> FEWER total cases; unlocking (0) lets the optimizer feed the efficient CMFGB -> MORE total cases.
    # So the commit slider now moves the TOTAL fill (different yields), not just who is short.
    "CMFGA": [("CMRAW", 10.0), ("CMPKG", 12.0)],
    "CMFGB": [("CMRAW", 2.0),  ("CMPKG", 12.0)],
    # plant-block demo: PLFG needs PLRAW (stranded at 10002) + abundant PKG01.
    "PLFG":  [("PLRAW", 4.0), ("PKG01", 12.0)],
    # alloc-temp / DIFFERENT-YIELD demo: GRFG1 is raw-EFFICIENT (1 GRRAW/cs), GRFG2 is INEFFICIENT
    # (5 GRRAW/cs).  Concentrating GRRAW on GRFG1 makes far more cases than spreading it onto GRFG2 ->
    # the alloc-temp slider now changes the TOTAL units, not just the split.
    "GRFG1": [("GRRAW", 1.0), ("GRPKG", 12.0)],
    "GRFG2": [("GRRAW", 5.0), ("GRPKG", 12.0)],
    # objective-mode demo: 3 FGs, one scarce MDRAW, different yield/price/margin -> each mode a diff winner
    "MDFG1": [("MDRAW", 1.0), ("MDPKG", 12.0)],   # efficient 1 raw/cs -> most cases -> fill_rate winner
    "MDFG2": [("MDRAW", 6.0), ("MDPKG", 12.0)],   # inefficient but priciest -> high_value winner
    "MDFG3": [("MDRAW", 3.0), ("MDPKG", 12.0)],   # mid yield, best margin -> profit_minded winner
    "OBFG":  [("RAW02", 1.0), ("PKG01", 12.0)],   # obsolete demo: abundant recipe -> 100% feasible
}

# On-hand (stocking UOM). RAW07 absent (no supply); RAW08 absent (late PO only);
# WIP25/WIP26 absent (ghosts). RAW01 / LL001 scarce → shortages.
ON_HAND = {
    "RAW01": 5000.0, "RAW02": 9.9e5, "RAW03": 270.0,  "RAW04": 6000.0,  # RAW03 scarce -> WIP22 ~50% -> FG003 ~60% (multi-level Liebig partial)
    "RAW05": 10.0,   "RAW06": 4000.0, "RAW09": 5000.0,
    "RAW10": 2500.0,  # scarce: covers FG006 SO + FG008 SS fully, FG007 forecast only partially (SO>SS>forecast)
    "RAW11": 500.0,   # very scarce: caps FG006 ~250 cs -> frees its RAW10 surplus (back-flow)
    "PKG04": 60000.0, # abundant
    "RAW12": 1000.0,  # cross-day: 1000/5=200 units -> only FG009 overfill OR FG010 SO, not both
    "PKG01": 50000.0, "PKG02": 7200.0,  "PKG03": 15000.0, "LL001": 3000.0,  # PKG02 ~50% of FG002 need (24x600=14400) -> FG002's binding limiter; phantom stays 100% own
    "WIP21": 3000.0,  # enough WIP21 (3000 OH + 4000 WO = 7000) to cover FG001+FG005 demand so FG005's binding is clearly its WIP26 ghost, not WIP21 contention
    "RAW20": 100000.0,  # plenty -> phantom chain not raw-limited (isolate the routing test)
    "RAW21": 2000.0,    # shared real raw: exactly FG011(1000)+FG012(1000) -> fully consumed, conserved
    "RAW40": 100000.0,  # edge-timing test: plenty (the constraint is WIP41's timing, not raw)
    "CMRAW": 1000.0,    # commit-lock: scarce - CMFGA(200x5=1000) OR CMFGB(1000), not both
    "CMPKG": 20000.0,   # commit-lock: abundant box (CMRAW is the binding constraint)
    "GRRAW": 500.0,     # alloc-temp: scarce shared raw - GRFG1 uses 1/cs (efficient), GRFG2 uses 5/cs (inefficient)
    "GRPKG": 20000.0,   # alloc-temp: abundant box
    "MDRAW": 600.0,     # objective-mode: scarce shared - MDFG1(1/cs)=600cs OR MDFG2(6/cs)=100cs OR MDFG3(3/cs)=200cs
    "MDPKG": 20000.0,   # objective-mode: abundant box
    # PLRAW is NOT here - it lives only in ON_HAND_LOTS at plant 10002 (stranded from PLFG@10001)
}

# -- PLANT / LOT / EXPIRATION model (user 2026-06-16) ------------------------
# A second plant + per-lot on-hand with expiration dates.  Any item listed in
# ON_HAND_LOTS OVERRIDES its flat ON_HAND total with explicit (plant, lot, qty,
# expiration) lots; items NOT listed default to one lot at PLANT, no expiry - so
# existing behaviour and the 20/20 coverage are unchanged.  expiration None = never.
# Phase 1 exercises the data model on RAW20 (abundant -> no coverage impact): two
# plants + one already-EXPIRED lot that must be dropped on ingest.  The UNEXPIRED
# total stays 100000 (= the old flat value); the expired 500 is EXTRA.
PLANT2 = "10002"
ON_HAND_LOTS = {
    "RAW20": [
        (PLANT,  "L20A", 99000.0, None),     # main lot, home plant, never expires
        (PLANT2, "L20B",  1000.0, _d(120)),  # second plant, far-future expiry
        (PLANT,  "L20X",   500.0, _d(-5)),   # EXPIRED 5 days ago -> removed on ingest
    ],
    # FEFO + run-day-expiry test: LL001 is consumed ONLY by FG001 (WO1 start day 2, WO2 start
    # day 12), so the move-log is clean.  The EARLY lot expires day 10 (between WO1 and WO2):
    #  - WO1 (starts day 2) draws LL1EARLY FIRST (FEFO, soonest-to-expire), it is still good.
    #  - WO2 (starts day 12) CANNOT use LL1EARLY (expired day 10 < 12) -> draws LL1MAIN.
    # Unexpired total = 3000 (= the old flat ON_HAND[LL001]) so coverage is unchanged.
    "LL001": [
        (PLANT, "LL1EARLY", 1200.0, _d(10)),   # expires day 10
        (PLANT, "LL1MAIN",  1800.0, None),     # never expires
    ],
    # WIP multi-plant test: WIP21 on-hand split between its home plant (usable) and a second
    # plant (STRANDED - a WO sourcing WIP21 from the home plant can't pull the 10002 lot).
    # Home total = 3000 (= the old flat ON_HAND[WIP21]) so feasibility/coverage are unchanged;
    # the 800 at 10002 is extra + stranded.  Exercises WIP-OH-by-plant + per-lot WIP pegging.
    "WIP21": [
        (PLANT,  "W21A", 3000.0, None),        # home plant, usable
        (PLANT2, "W21B",  800.0, _d(90)),      # second plant -> stranded (wrong plant)
    ],
    # plant-block demo: ALL PLRAW stock is at 10002, but PLFG's WO sources from 10001 -> the whole
    # 4000 is STRANDED/UNREACHABLE -> PLFG shorts.  FROBOZZ_PLANT_SUPPLEMENT=10001:10002 un-strands it.
    "PLRAW": [
        (PLANT2, "PL10002", 4000.0, None),
    ],
}
# To DEMONSTRATE plant BLOCKING (a WO that SHORTS because its component is at the wrong plant)
# or a multi-plant WIP green-but-empty, set a BOM_COMP_PLANT entry to a plant where the
# component has NO stock - e.g. BOM_COMP_PLANT[("FG004","WIP23")] = PLANT2 would short FG004.
# Left OFF by default so the offline regression stays at 20.00/20.00.
# (parent, component) -> component sourcing plant (BOM IXCMCU).  Empty in Phase 1
# (every component sourced from its parent's plant); Phase 2 adds cross-plant cases.
BOM_COMP_PLANT = {}
FG_ON_HAND = {"FG001": 200.0, "FG002": 50.0, "FG003": 0.0, "FG004": 30.0, "FG005": 0.0,
              "FG006": 0.0, "FG007": 0.0, "FG008": 0.0, "FG009": 0.0, "FG010": 0.0,
              "FG011": 0.0, "FG012": 0.0, "FG013": 0.0, "FG50": 0.0,
              "CMFGA": 0.0, "CMFGB": 0.0, "PLFG": 0.0, "GRFG1": 0.0, "GRFG2": 0.0,
              "MDFG1": 0.0, "MDFG2": 0.0, "MDFG3": 0.0, "OBFG": 0.0}

# Open POs: component → [(qty stocking UOM, days_out)].  RAW08 arrives day 60 —
# after every WO completes → LATE PO that can't be used in window.
POS = {
    "RAW01": [(10000.0, 10), (8000.0, 25)],
    "RAW05": [(5.0, 20)],
    "RAW03": [(4000.0, 14)],
    "RAW08": [(3000.0, 60)],
    "RAW50": [(1000.0, 8)],   # lot-tag: arrives day 8 - AFTER WIP50 early WO (start 0), BEFORE late WO (start 10)
}

# Work orders: item → [(qty, start_days, complete_days)].
# WIP25 / WIP26 have NO WO → ghosts.  WIP24 phantom → no WO.
WORK_ORDERS = {
    "FG001": [(1000.0, 2, 9), (800.0, 12, 19)],
    "FG002": [(600.0, 3, 10)],
    "FG003": [(500.0, 1, 8)],
    "FG004": [(400.0, 5, 12)],
    "FG005": [(1000.0, 4, 11)],      # large WO; SO only 200 → overage / cut candidate
    "FG006": [(300.0, 3, 10)],       # tier test: SO only (scarce RAW11 caps it ~200 cs)
    "FG007": [(300.0, 3, 10)],       # tier test: forecast only
    "FG008": [(100.0, 3, 10)],       # tier test: SS replenishment only
    "FG009": [(200.0, 1, 3)],        # cross-day: EARLY complete (day 3), no demand -> overfill
    "FG010": [(200.0, 18, 25)],      # cross-day: LATE complete (day 25), real SO -> reserve RAW12
    "FG011": [(200.0, 2, 9)],        # phantom L3 chain A (with the FGs so MAIN_WO + WO_TIME_CONSTRAINTS number it the same)
    "FG012": [(200.0, 2, 9)],        # phantom L3 chain B
    "FG013": [(200.0, 2, 10)],       # edge-timing test (#6): FG013 due day 10
    "WIP21": [(4000.0, 0, 6)],
    "WIP22": [(900.0, 0, 6)],
    "WIP23": [(1500.0, 1, 7)],
    "WIP41": [(400.0, 5, 15)],       # edge-timing test (#6): finishes day 15, AFTER FG013 due day 10
    "WIP50": [(500.0, 0, 2), (1000.0, 10, 12)],   # lot-tag: EARLY WO empty (RAW50 not at d0), LATE WO feasible (RAW50 d8)
    "FG50":  [(400.0, 12, 14)],                    # lot-tag: consumes WIP50 -> draw must skip the empty early lot
    # commit-lock: CMFGA (committed, small demand) and CMFGB (uncommitted, BIG demand) complete the
    # SAME day so the priority SORT decides who draws the scarce CMRAW first (not the day order).
    # lock=100 -> CMFGA's commitment wins; lock=0 -> CMFGB's bigger unmet demand (higher lambda) wins.
    "CMFGA": [(200.0, 3, 10)],
    "CMFGB": [(600.0, 3, 10)],
    "PLFG":  [(200.0, 3, 10)],     # plant-block: needs 200x4=800 PLRAW, all stranded at 10002
    # alloc-temp / different-yield: same completion day so the alloc-temp SHARPNESS (not day order) splits GRRAW.
    "GRFG1": [(500.0, 3, 10)],     # EFFICIENT (1 GRRAW/cs), big demand -> greedy concentrates GRRAW here -> max cases
    "GRFG2": [(200.0, 3, 10)],     # INEFFICIENT (5 GRRAW/cs) -> Lagrangian spreads raw here -> fewer total cases
    "MDFG1": [(600.0, 3, 10)], "MDFG2": [(200.0, 3, 10)], "MDFG3": [(300.0, 3, 10)],  # objective-mode: same-day contention for MDRAW
    "OBFG":  [(100.0, 3, 10)],     # obsolete demo: fills 100%, flagged Obsolete on the Run-Out report
}

# Sales orders: FG → [(qty cs, ship_days)].  FG005 tiny vs its 1000 WO → overage.
SALES_ORDERS = {
    "FG001": [(700.0, 11), (500.0, 18)],
    "FG011": [(200.0, 11)], "FG012": [(200.0, 11)], "FG013": [(200.0, 13)],   # phantom + timing test demand
    "FG002": [(650.0, 12)],
    "FG003": [(520.0, 9)],
    "FG004": [(420.0, 13)],
    "FG005": [(200.0, 14)],
    "FG006": [(300.0, 12)],          # FG006: real SO (tier 1)
    "FG010": [(200.0, 25)],          # cross-day: real SO for the LATE WO (tier 1)
    "FG50":  [(400.0, 15)],          # lot-tag test: shortage FG fed by the LATE WIP50 lot
    "CMFGA": [(200.0, 12)], "CMFGB": [(600.0, 12)],  # commit-lock: CMFGB bigger unmet demand -> higher lambda
    "PLFG":  [(200.0, 11)],                          # plant-block: real SO (can't fill - raw stranded)
    "GRFG1": [(500.0, 12)], "GRFG2": [(200.0, 12)],  # alloc-temp different-yield: greedy(efficient) vs Lagrangian(spread) => TOTAL cases differ
    "MDFG1": [(600.0, 12)], "MDFG2": [(200.0, 12)], "MDFG3": [(300.0, 12)],  # objective-mode: each mode a different winner
    "OBFG":  [(100.0, 12)],                          # obsolete demo (fills; carries the Obsolete flag)
}

FORECAST = {"FG001": [(300.0, 40)], "FG003": [(200.0, 50)], "FG005": [(150.0, 45)], "FG007": [(300.0, 42)]}

COST = {  # item: (cost_type, standard_cost per stocking unit)
    "RAW01": ("A1", 0.45), "RAW02": ("A1", 0.01), "RAW03": ("A1", 2.80),
    "RAW04": ("A1", 1.20), "RAW05": ("A1", 900.0), "RAW06": ("A1", 1.50),
    "RAW07": ("A1", 3.50), "RAW08": ("A1", 0.80), "RAW09": ("A1", 0.95),
    "PKG01": ("P1", 0.18), "PKG02": ("P1", 0.25), "PKG03": ("P1", 0.15),
    "LL001": ("P2", 0.03),
    "RAW10": ("A1", 1.10), "RAW11": ("A1", 5.00), "PKG04": ("P1", 0.18), "RAW12": ("A1", 1.00),
    "WIP21": ("I1", 0.10), "WIP22": ("I1", 0.12), "WIP23": ("I1", 0.11),
    "WIP25": ("I1", 0.13), "WIP26": ("I1", 0.14),
    "FG001": ("I1", 0.50), "FG002": ("I1", 0.60), "FG003": ("I1", 0.55),
    "FG004": ("I1", 0.58), "FG005": ("I1", 0.62),
    "FG006": ("I1", 0.52), "FG007": ("I1", 0.52), "FG008": ("I1", 0.60), "FG009": ("I1", 0.40), "FG010": ("I1", 0.40),
    "FG50": ("I1", 0.50), "WIP50": ("I1", 0.10), "RAW50": ("A1", 1.00),
    "CMRAW": ("A1", 1.10), "CMPKG": ("P1", 0.18), "PLRAW": ("A1", 1.00),
    "CMFGA": ("I1", 0.50), "CMFGB": ("I1", 0.50), "PLFG": ("I1", 0.50),
    "GRRAW": ("A1", 1.00), "GRPKG": ("P1", 0.18),
    "GRFG1": ("I1", 0.50), "GRFG2": ("I1", 0.50),
    "MDRAW": ("A1", 1.00), "MDPKG": ("P1", 0.18),
    "MDFG1": ("I1", 45.0), "MDFG2": ("I1", 110.0), "MDFG3": ("I1", 20.0),  # margins: 5 / 10 / 50 -> MDFG3 best
    "OBFG":  ("I1", 0.50),
}
SELL_PRICE = {"FG001": 24.50, "FG002": 31.00, "FG003": 27.75, "FG004": 29.00, "FG005": 33.50, "FG006": 25.00, "FG007": 25.00, "FG008": 31.50, "FG009": 14.00, "FG010": 14.00,
              "FG011": 95.00, "FG012": 8.00, "FG013": 28.00, "FG50": 24.50,
              "CMFGA": 25.00, "CMFGB": 25.00, "PLFG": 25.00, "GRFG1": 25.00, "GRFG2": 25.00,
              "MDFG1": 50.00, "MDFG2": 120.00, "MDFG3": 70.00, "OBFG": 20.00}   # FG011 high-$ / FG012 low-$ for value-weight testing; CMFGA=CMFGB price so due-date (not $) is the lock=0 tie-break
SAFETY_STOCK = {"FG001": 50.0, "FG003": 40.0, "FG008": 100.0}

BATCH = {
    "FG001": dict(qty=100, mn=100, mx=2000, mult=100, ba=100),
    "FG002": dict(qty=100, mn=100, mx=2000, mult=100, ba=100),
    "FG003": dict(qty=100, mn=100, mx=1500, mult=100, ba=100),
    "FG004": dict(qty=50,  mn=50,  mx=1000, mult=50,  ba=50),
    "FG005": dict(qty=50,  mn=50,  mx=1500, mult=50,  ba=50),
    "FG006": dict(qty=100, mn=100, mx=2000, mult=100, ba=100),
    "FG007": dict(qty=100, mn=100, mx=2000, mult=100, ba=100),
    "FG008": dict(qty=50, mn=50, mx=2000, mult=50, ba=50),
    "FG009": dict(qty=50, mn=50, mx=2000, mult=50, ba=50),
    "FG010": dict(qty=50, mn=50, mx=2000, mult=50, ba=50),
    "WIP21": dict(qty=2000, mn=2000, mx=8000, mult=2000, ba=2000),
    "WIP22": dict(qty=900,  mn=900,  mx=3600, mult=900,  ba=900),
    "WIP23": dict(qty=1500, mn=1500, mx=6000, mult=1500, ba=1500),
    "WIP25": dict(qty=800,  mn=800,  mx=3200, mult=800,  ba=800),
    "WIP26": dict(qty=300,  mn=300,  mx=1200, mult=300,  ba=300),
    "CMFGA": dict(qty=50, mn=50, mx=2000, mult=50, ba=50),
    "CMFGB": dict(qty=50, mn=50, mx=2000, mult=50, ba=50),
    "PLFG":  dict(qty=50, mn=50, mx=2000, mult=50, ba=50),
    "GRFG1": dict(qty=10, mn=10, mx=2000, mult=10, ba=10),  # small batch so the Liebig cap + split show
    "GRFG2": dict(qty=10, mn=10, mx=2000, mult=10, ba=10),
    "MDFG1": dict(qty=10, mn=10, mx=4000, mult=10, ba=10),  # objective-mode: fine batch so the mode split shows
    "MDFG2": dict(qty=10, mn=10, mx=4000, mult=10, ba=10),
    "MDFG3": dict(qty=10, mn=10, mx=4000, mult=10, ba=10),
    "OBFG":  dict(qty=50, mn=50, mx=2000, mult=50, ba=50),
}

# F3412 WP planned orders: WIP25 has one (→ "WP exists"); WIP26 has none (→ "NO WO").
WP_ORDERS = {"WIP24": [(2, 8)], "WIP25": [(1, 9)]}

# F3111 QNTA commitments (user 2026-07-22): {(item, wo_index): [(component, committed_lbs)]} — JDE has
# earmarked this component supply to this specific WO, so Field A serves it FIRST (how hard = the
# Commitment-lock slider).  Emitted as the "COMP COMMITTED F3412" sheet by t_comp_committed(), keyed to
# the WO via _WO_NUM so the number matches MAIN_WO / WO_TIME_CONSTRAINTS (the FG WO field_a scores).
#   CMFGA's WO gets ALL of CMRAW committed -> at commit_lock=100 it draws the scarce CMRAW before the
#   earlier-due CMFGB and wins; at commit_lock=0 the commitment is ignored and CMFGB (earlier due) wins.
#   NOTE: _wo_commit_score falls back to the AGGREGATE committed/OH ratio for a component a WO doesn't
#   have a per-WO commitment on, so committing only CMRAW lets CMFGB inherit it and tie.  Commit CMFGA's
#   FULL recipe (both comps) so its score (1.0) clearly beats CMFGB's fallback (~0.56) at lock=100.
COMMITMENTS = {
    ("CMFGA", 0): [("CMRAW", 1000.0), ("CMPKG", 2400.0)],
}

# ── BA-MODEL coverage (user 2026-07-16) ─────────────────────────────────────
# BA_SIZE[parent]     = F41002 BA size (parent units per batch); 0 => no BA row (fallback path).
# BA_BOM[parent]      = [(component, qty_PER_BATCH, line_uom)] — line_uom 'BA' is a per-batch line
#                       (must be divided by the batch size), anything else is already per-unit.
# NW_LBS[item]        = net weight (lbs) per stocking unit, so t_bom can emit comp_nw_factor and the
#                       engine can compute "sum of components in lbs = the lbs in 1 BA" as the divisor
#                       when the F41002 BA size is absent (user: "still calculate sum of lbs on BOM=1 BA").
# These let the OFFLINE harness exercise the real _main_qpu BA-divide path (which the plain stub
# sidesteps), so a batch-unit regression is caught offline instead of only on live.
BA_SIZE = {}
BA_BOM  = {}
NW_LBS  = {}
# PAR_NW_LBS[fg] / PAR_LB_LBS[fg] = NW / LB lbs in ONE parent stocking unit (F41002 <stk>->NW / ->LB).
# For a CASE-stocked FG with a Σ-NW (no F41002 BA row), the engine divides the Σ-NW batch weight by
# this to get cases-per-batch (user 2026-07-20: "if BOM=100lb & 1 CA=5lb then 1 BA = 20 CA").
PAR_NW_LBS = {}
PAR_LB_LBS = {}
# UOM_CONV[item] = [(from_uom, to_uom, conv)] — the item's RAW F41002 conversion rows.  JDE stores
# conversions TOWARD the primary unit, so an item typically has BA->CS and LB->CS but NOT CS->LB.
# Emitted as the 'UOM CONV F41002' sheet so the engine's CHAINED resolver can walk BA->CS->LB
# (user 2026-07-17: "1 BA = 5 cs and 1 cs = 10lb so 1BA = 50lbs").
UOM_CONV = {}
# LINE_UOM[(parent, comp)] = the BOM line UOM (IXUM) when it DIFFERS from the component's stocking
# UOM and has NO direct F41002 conversion row — the (B) "convert the WIP output to the unit the
# component is used in" test.  The engine must chain IXUM->stocking on the COMPONENT's own table.
LINE_UOM = {}


# ============================================================================
# BULK SCALE UNIVERSE  (user 2026-07-15/16) — many FG chains appended to the core to make the offline
# graph large and varied.  They pull from a small pool of SHARED, moderately-scarce raws (each ~85% of
# the demand on it), so — exactly like the real core — every bulk WO is SUPPLY-BOUND at <=100% (no idle
# residual, so no runaway secondary fill / no >100% WO) AND the pool contention naturally produces
# cut-benefit cases (cutting a low-tier FG frees the shared raw for a higher-tier SO on the same pool).
# The lean core (FROBOZZ_OFFLINE_SCALE=0) still reproduces 20.00/20.00 exactly; the scaled dataset is
# intentionally short in places (that is what gives the cut reports something to act on).
# ============================================================================
def _build_bulk(n=SCALE):
    if n <= 0:
        return
    divs = ["CODE_1", "CODE_4", "CODE_3", "CODE_2"]          # DIV1 / DIV4 / DIV3 / DIV2
    span = max(10, HORIZON_DAYS - 35)            # keep every generated date < HORIZON
    POOL = 8
    pool_raws = [f"RAWBP{p}" for p in range(POOL)]
    for p, r in enumerate(pool_raws):
        ITEMS[r] = dict(kind="RAW", gl="IN01", stk="LB",
                        desc=f"SHARED BULK RAW {p}", stkt="", lbs_per_unit=1.0)
        COST[r]  = ("A1", round(0.50 + 0.25 * p, 2))
    for b in range(6):                            # small pool of ABUNDANT bulk boxes
        pk = f"PKGB{b}"
        ITEMS[pk] = dict(kind="PKG", gl="PS01", stk="EA",
                         desc=f"BULK BOX {b}", stkt="", lbs_per_unit=0.1)
        ON_HAND[pk] = 5_000_000.0
        COST[pk]    = ("P1", 0.15)
    pool_demand = {r: 0.0 for r in pool_raws}
    for i in range(n):
        fg = f"FGB{i:04d}"
        DIV_MAP[fg] = divs[i % len(divs)]
        fg_start = 1 + (i % span)                # staggered across the horizon
        fg_done  = fg_start + 6
        so_ship  = fg_done + 3
        Q    = 50 * random.randint(4, 20)                     # WO capacity 200..1000
        base = 50 * max(1, int(round(Q * 0.6 / 50)))          # demand ~60% of capacity
        price = round(random.uniform(12.0, 40.0), 2)
        pr    = pool_raws[i % POOL]              # the shared, scarce binder
        per   = float(random.choice([1.0, 2.0]))
        pkg   = f"PKGB{i % 6}"
        pkg_per = float(random.choice([6, 12, 24]))
        ITEMS[fg] = dict(kind="FG", gl="FG01", stk="CS",
                         desc=f"BULK {['SHELLS','PENNE','ZITI','ORZO'][i % 4]} {i:04d}",
                         stkt="", lbs_per_unit=float(random.choice([12, 18, 24, 30])))
        SELL_PRICE[fg] = price
        COST[fg]       = ("I1", round(price * 0.02, 2))
        FG_ON_HAND[fg] = 0.0
        WORK_ORDERS[fg] = [(float(Q), fg_start, fg_done)]
        BATCH[fg]       = dict(qty=50, mn=50, mx=4000, mult=50, ba=50)
        BOM[fg]         = [(pr, per), (pkg, pkg_per)]
        tier = i % 4                             # demand-tier mix -> cut-contention variety
        if tier == 0:                            # pure SO
            SALES_ORDERS[fg] = [(float(base), so_ship)]
            dem = base
        elif tier == 1:                          # SO + forecast
            SALES_ORDERS[fg] = [(float(base), so_ship)]
            FORECAST[fg]     = [(float(base // 2), min(HORIZON_DAYS - 3, fg_done + 20))]
            dem = base + base // 2
        elif tier == 2:                          # safety stock only (low priority -> cut candidate)
            SAFETY_STOCK[fg] = float(base)
            dem = base
        else:                                    # forecast only (lowest -> cut candidate)
            FORECAST[fg] = [(float(base), min(HORIZON_DAYS - 3, so_ship + 5))]
            dem = base
        pool_demand[pr] += dem * per
    # moderately scarce: each shared raw covers ~85% of the demand on it.
    for r in pool_raws:
        ON_HAND[r] = round(pool_demand[r] * 0.85, 1) or 1.0


# ============================================================================
# REALISTIC DATASET (user 2026-09-21) — the DEFAULT offline universe.
# Deterministic (seeded), full production-like: raws -> dough/sauce/sheet WIP -> FG, shared components
# with varied scarcity, mixed batch sizes, a 2nd plant with stranded stock, PO arrivals, and a real
# SO/SS/FC tier mix with same-day AND cross-day contention on the scarce pools.
# ============================================================================
def _build_realistic(n_fg=None):
    rng  = random.Random(20260921)            # local, independent RNG -> stable regardless of other builders
    n_fg = int(n_fg or REAL_FGS)
    span = max(20, HORIZON_DAYS - 35)         # keep every generated date well inside the horizon

    # -- raw ingredients: (name, cost, scarcity-class) -------------------------
    RAWS = [
        ("SEMOLINA", 0.45, "tight"),   ("DURUM", 0.60, "scarce"),   ("FLOUR", 0.30, "abundant"),
        ("EGG", 1.20, "tight"),        ("WATER", 0.01, "abundant"), ("CHEDDAR", 2.80, "scarce"),
        ("MOZZ", 2.40, "tight"),       ("PARM", 4.50, "scarce"),    ("MILK", 0.55, "abundant"),
        ("CREAM", 1.50, "tight"),      ("BUTTER", 1.90, "tight"),   ("TOMATO", 0.35, "abundant"),
        ("BASIL", 3.20, "scarce"),     ("GARLIC", 1.10, "abundant"),("OLIVEOIL", 2.10, "tight"),
        ("SALT", 0.05, "abundant"),    ("SUGAR", 0.20, "abundant"), ("PEPPER", 3.80, "tight"),
        ("SPINACH", 1.40, "tight"),    ("BEEF", 3.50, "scarce"),    ("CHICKEN", 2.60, "tight"),
        ("MUSHROOM", 1.80, "abundant"),("ONION", 0.40, "abundant"), ("YEAST", 0.90, "tight"),
    ]
    raw_class = {}
    for nm, c, cls in RAWS:
        ITEMS[nm] = dict(kind="RAW", gl="IN01", stk="LB", desc=f"RAW {nm.title()}", stkt="", lbs_per_unit=1.0)
        COST[nm]  = ("A1", c)
        raw_class[nm] = cls

    # -- packaging (abundant) --------------------------------------------------
    for pk in ("BOX6", "BOX8", "BOX12", "BOX24", "FILM", "TRAY", "LABEL"):
        ITEMS[pk] = dict(kind="PKG", gl="PS01", stk="EA", desc=f"PKG {pk}", stkt="", lbs_per_unit=0.1)
        ON_HAND[pk] = 8_000_000.0
        COST[pk]    = ("P1", round(rng.uniform(0.10, 0.30), 2))

    # -- WIP intermediates (multi-level: SHEET pulls DOUGH_SEM; PREMIX is a phantom) --
    WIPS = {
        "DOUGH_SEM": [("SEMOLINA", 0.70), ("WATER", 0.20), ("EGG", 0.10)],
        "DOUGH_DUR": [("DURUM", 0.75), ("WATER", 0.25)],                     # scarce durum -> contested WIP
        "SHEET":     [("DOUGH_SEM", 0.60), ("FLOUR", 0.40)],                 # 3rd level
        "SAUCE_CHZ": [("CHEDDAR", 0.50), ("MILK", 0.30), ("BUTTER", 0.20)],
        "SAUCE_TOM": [("TOMATO", 0.60), ("BASIL", 0.05), ("GARLIC", 0.05), ("OLIVEOIL", 0.10)],
        "PREMIX":    [("SALT", 0.50), ("PEPPER", 0.30), ("SUGAR", 0.20)],    # phantom TEMPLATE (see below)
        "FILLING":   [("PARM", 0.40), ("SPINACH", 0.30), ("CREAM", 0.30)],
        "RAGU":      [("BEEF", 0.50), ("TOMATO", 0.30), ("ONION", 0.20)],
    }
    _phantom = {"PREMIX"}
    for w, recipe in WIPS.items():
        ITEMS[w] = dict(kind="WIP", gl=("IP02" if w in _phantom else "IP01"),
                        stk="LB", desc=f"WIP {w}", stkt=("0" if w in _phantom else ""), lbs_per_unit=1.0)
        COST[w]  = ("I1", round(rng.uniform(0.10, 0.40), 2))
        BOM[w]   = list(recipe)

    # A phantom (stocking-type-0, made-on-demand) is a composite built for ONE specific FG WO and
    # is never pooled/shared across FGs (user 2026-09-29: "a Phantom ... is used in only 1 specific
    # work order ... not shared between 2 different FGs ... In reality the Phantom and the FG WO are
    # one and the same production").  So the shared "PREMIX" above is only a TEMPLATE: capture its
    # recipe+cost, then delete the shared item.  Each FG that uses a premix gets its OWN distinct
    # PREMIX_<fg> phantom (minted in the FG loop) carrying this identical recipe -- so raw
    # consumption (and therefore feasibility) is byte-for-byte unchanged, only the item IDENTITY is
    # de-pooled.  Real stockable intermediates (DOUGH_SEM, SAUCE_CHZ, ...) legitimately serve many
    # WOs and stay shared -- that shared-pool contention is the deliberate model.
    _PREMIX_RECIPE = list(BOM["PREMIX"])
    _PREMIX_COST   = COST["PREMIX"]
    del ITEMS["PREMIX"], COST["PREMIX"], BOM["PREMIX"]

    # -- FG families: (prefix, [wip comps], [direct raw comps], pkg, price_lo, price_hi, lbs, division) --
    FAMILIES = [
        ("SHELLS",  [("DOUGH_SEM", 2.0)],                                  [("SALT", 0.1)],                                   "BOX12", 20, 30, 18, "CODE_1"),
        ("PENNE",   [("DOUGH_DUR", 2.0)],                                  [("SALT", 0.1)],                                   "BOX12", 22, 32, 18, "CODE_1"),
        ("ZITI",    [("DOUGH_SEM", 2.0), ("PREMIX", 0.15)],               [("PEPPER", 0.05)],                                "BOX12", 20, 30, 18, "CODE_1"),
        ("MACCHZ",  [("DOUGH_SEM", 1.5), ("SAUCE_CHZ", 1.0)],              [],                                                "BOX12", 24, 34, 20, "CODE_1"),
        ("LASAGNA", [("SHEET", 2.0), ("SAUCE_TOM", 1.0), ("RAGU", 0.8)],   [],                                                "BOX8",  28, 40, 24, "CODE_2"),
        ("RAVIOLI", [("SHEET", 1.5), ("FILLING", 1.2)],                    [("EGG", 0.2)],                                    "BOX6",  30, 42, 22, "CODE_2"),
        ("ALFREDO", [("DOUGH_SEM", 1.5), ("SAUCE_CHZ", 0.8)],              [("CREAM", 0.3), ("CHICKEN", 0.5)],                "BOX8",  26, 38, 20, "CODE_3"),
        ("MARINARA",[("DOUGH_SEM", 1.8), ("SAUCE_TOM", 1.0), ("PREMIX", 0.10)], [("MUSHROOM", 0.2)],                          "BOX12", 22, 32, 18, "CODE_3"),
        ("PESTO",   [("DOUGH_DUR", 1.8)],                                  [("BASIL", 0.2), ("PARM", 0.15), ("OLIVEOIL", 0.2)],"BOX12",24, 36, 18, "CODE_4"),
        ("STUFFED", [("SHEET", 1.2), ("FILLING", 1.0), ("SAUCE_CHZ", 0.6)],[],                                                "BOX6",  32, 44, 22, "CODE_4"),
    ]

    # Per-SKU SIGNATURE raws (user 2026-09-22): FGs in a family are DISTINCT SKUs, not the same item -
    # they share the family CORE (its WIP intermediates, which drive the shared-pool contention) but each
    # variant differs by a signature ingredient AND by per-component quantities, so NO two FGs are
    # byte-identical.  (Identical-BOM FGs would really be one item with multiple WOs; a real distinct item
    # "shares some but not all ingredients, or the same ingredients in different quantities".)
    SIG_RAWS = ["MOZZ", "PARM", "SPINACH", "BEEF", "CHICKEN", "MUSHROOM", "GARLIC", "ONION"]

    fg_names = []
    for i in range(n_fg):
        pref, wips, rawc, pkg, plo, phi, lbs, div = FAMILIES[i % len(FAMILIES)]
        fg = f"{pref}{i:03d}"
        fg_names.append(fg)
        ITEMS[fg]      = dict(kind="FG", gl="FG01", stk="CS", desc=f"{pref.title()} #{i:03d}", stkt="", lbs_per_unit=float(lbs))
        DIV_MAP[fg]    = div
        SELL_PRICE[fg] = round(rng.uniform(plo, phi), 2)
        COST[fg]       = ("I1", round(SELL_PRICE[fg] * 0.02, 2))
        FG_ON_HAND[fg] = float(rng.choice([0, 0, 0, 50, 100]))
        # DISTINCT recipe per variant (no rng -> the deterministic stream is unchanged): perturb each core
        # component's per-unit qty by a (variant, position)-keyed ratio (~0.76..1.24, so ingredient RATIOS
        # differ, not a uniform scale), then add one signature raw not already in the core.
        _vk   = i // len(FAMILIES)                                  # variant index WITHIN this family
        _core = []
        for _pos, (_w, _q) in enumerate(list(wips) + list(rawc)):
            _f = 1.0 + 0.08 * (((_vk * 3 + _pos * 5) % 7) - 3)
            if _w == "PREMIX":
                # de-pooled phantom: this FG's OWN premix item, identical recipe (no rng draw ->
                # deterministic stream unchanged; raw consumption identical to the shared template).
                _pm = f"PREMIX_{fg}"
                ITEMS[_pm] = dict(kind="WIP", gl="IP02", stk="LB", desc=f"WIP Premix {fg}",
                                  stkt="0", lbs_per_unit=1.0)
                BOM[_pm]   = list(_PREMIX_RECIPE)
                COST[_pm]  = _PREMIX_COST
                _w = _pm
            _core.append((_w, round(_q * _f, 3)))
        _corenames = {_c for _c, _ in _core}
        _sig = next((SIG_RAWS[(_vk + _o) % len(SIG_RAWS)] for _o in range(len(SIG_RAWS))
                     if SIG_RAWS[(_vk + _o) % len(SIG_RAWS)] not in _corenames), None)
        _sig_bom       = [(_sig, round(0.10 + 0.04 * (_vk % 4), 3))] if _sig else []
        BOM[fg]        = _core + _sig_bom + [(pkg, float(rng.choice([6, 8, 12, 24])))]
        bm             = rng.choice([50, 50, 100, 100, 250])
        BATCH[fg]      = dict(qty=bm, mn=bm, mx=8000, mult=bm, ba=bm)
        start          = 1 + (i % span)
        done           = min(HORIZON_DAYS - 2, start + rng.randint(4, 9))
        Q              = bm * rng.randint(4, 16)
        WORK_ORDERS[fg] = [(float(Q), start, done)]
        # demand-tier mix, decorrelated from family so same-family FGs on different days differ in tier
        base    = bm * max(1, round(Q * 0.6 / bm))
        so_ship = min(HORIZON_DAYS - 2, done + rng.randint(1, 5))
        tier    = (i * 3) % 5      # 0 SO / 1 SO+SS / 2 SO+FC / 3 SS-only / 4 FC-only
        if tier in (0, 1, 2):
            SALES_ORDERS[fg] = [(float(base), so_ship)]
        if tier in (1, 3):
            SAFETY_STOCK[fg] = float(bm * rng.randint(1, 3))
        if tier in (2, 4):
            FORECAST[fg] = [(float(bm * rng.randint(1, 4)), min(HORIZON_DAYS - 2, so_ship + rng.randint(10, 25)))]

    # -- explode total (SO+SS+FC) demand down the BOM to size the shared pools --
    def _explode(item, qty, acc):
        for comp, qpu in BOM.get(item, []):
            need = qty * qpu
            acc[comp] = acc.get(comp, 0.0) + need
            # Recurse into ANY sub-assembly that has its own BOM -- not just items in WIPS.
            # The per-FG phantom premixes (PREMIX_<fg>) are minted into BOM but NOT into WIPS,
            # so keying on `comp in WIPS` here would skip them and under-size the salt/pepper/
            # sugar pools (sugar is premix-ONLY -> its pool collapsed to 1.0).  `comp in BOM`
            # catches every intermediate (WIP or phantom) and stops at raws/pkg (no BOM entry);
            # for the shared-premix / legacy sets it explodes identically to the old condition.
            if comp in BOM:
                _explode(comp, need, acc)
    req = {}
    for fg in fg_names:
        dem = sum(q for q, _ in SALES_ORDERS.get(fg, [])) \
              + float(SAFETY_STOCK.get(fg, 0.0)) \
              + sum(q for q, _ in FORECAST.get(fg, []))
        if dem > 0:
            _explode(fg, dem, req)

    # -- raw on-hand by scarcity class (abundant never binds; scarce/tight contend) --
    frac = {"abundant": 3.0, "tight": 0.90, "scarce": 0.70}
    STRANDED = {"PARM", "CHEDDAR"}        # a scarce cheese partly stuck at the 2nd plant -> transfer advice
    for nm in raw_class:
        need = req.get(nm, 0.0)
        oh   = round(max(need * frac[raw_class[nm]], 1.0), 1)
        if nm in STRANDED and oh > 0:
            # ~40% stranded at plant 10002 (unreachable from 10001 WOs), 60% usable at 10001
            _home = round(oh * 0.60, 1); _far = round(oh * 0.40, 1)
            ON_HAND_LOTS[nm] = [(PLANT,  f"{nm[:4]}H", _home, None),
                                (PLANT2, f"{nm[:4]}F", _far,  None)]
        else:
            ON_HAND[nm] = oh

    # -- WIP work orders: cover their exploded requirement (a couple deliberately short / late) --
    for w in WIPS:
        if w in _phantom:
            continue                      # phantom: no WO, produced on demand
        need = req.get(w, 0.0)
        bm   = 500 if need > 4000 else 250
        BATCH[w] = dict(qty=bm, mn=bm, mx=200000, mult=bm, ba=bm)
        if w == "DOUGH_DUR":              # WIP-level shortage (scarce durum chain) -> ~85% coverage
            wq = bm * max(1, int(need * 0.85 // bm))
            WORK_ORDERS[w] = [(float(max(wq, bm)), 0, 6)]
        elif w == "SHEET":                # LATE WIP -> a timing short for some sheet-based FGs
            wq = bm * max(1, int((need * 1.05) // bm) + 1)
            WORK_ORDERS[w] = [(float(wq), 2, min(HORIZON_DAYS - 2, span // 2 + 8))]
        else:
            wq = bm * max(1, int((need * 1.05) // bm) + 1)
            WORK_ORDERS[w] = [(float(wq), 0, 6)]
        ON_HAND[w] = round(need * 0.10, 1)   # a little starting WIP stock

    # -- PO arrivals mid-horizon for the scarce raws (partial replenishment / timing) --
    for nm in ("DURUM", "CHEDDAR", "BASIL", "BEEF", "PARM"):
        need = req.get(nm, 0.0)
        if need > 0:
            ON_HAND_qty = need * 0.15
            POS[nm] = [(round(ON_HAND_qty, 1), rng.randint(12, 30))]

    # ========================================================================
    # WHAT-IF DEMO ANCHORS (user 2026-10-10): three dedicated, realistically-named FGs that each
    # exhibit ONE time-or-place problem in isolation, so the late-PO / late-WIP / inter-plant-transfer
    # what-if levers have a reliable, discoverable test target (the "feature key").  Each demo FG uses
    # a DEDICATED signature input (specialty raw / stranded raw / dedicated late WIP) so its shortage is
    # unambiguous, plus abundant shared packaging - adding them does not perturb the 120-FG core solve.
    #   LATE PO .......... ZITI700 + MARINARA701  (both on one multi-line PO "POLATE01")
    #   TRANSFER ......... ALFREDO702             (TRUFFLE stranded at plant 10002)
    #   LATE WIP ......... STUFFED703             (needs WIP GLAZE whose WO completes late)
    _late_day = max(span - 5, 20)      # PO / WIP arrival well AFTER the demo WOs complete (day 8)
    _wo_start, _wo_done, _so_ship = 2, 8, 12

    def _demo_fg(fg, desc, div, price, lbs, sig_item, sig_qpu, pkg):
        ITEMS[fg]      = dict(kind="FG", gl="FG01", stk="CS", desc=desc, stkt="", lbs_per_unit=float(lbs))
        DIV_MAP[fg]    = div
        SELL_PRICE[fg] = float(price)
        COST[fg]       = ("I1", round(price * 0.02, 2))
        FG_ON_HAND[fg] = 0.0
        BATCH[fg]      = dict(qty=50, mn=50, mx=4000, mult=50, ba=50)
        BOM[fg]        = [(sig_item, float(sig_qpu)), (pkg, 12.0)]
        WORK_ORDERS[fg]  = [(200.0, _wo_start, _wo_done)]
        SALES_ORDERS[fg] = [(120.0, _so_ship)]
        return 200.0 * float(sig_qpu)      # the WO's full need of the signature input (lb)

    # --- LATE PO: two specialty spices, zero on hand, their ONLY supply is one late multi-line PO ---
    for _sp, _spdesc, _spcost in (("SAFFRON", "RAW Saffron (specialty)", 42.0),
                                  ("FENNELSEED", "RAW Fennel Seed (specialty)", 6.5)):
        ITEMS[_sp] = dict(kind="RAW", gl="IN01", stk="LB", desc=_spdesc, stkt="", lbs_per_unit=1.0)
        COST[_sp]  = ("A1", _spcost)
    _saf_need = _demo_fg("ZITI700",     "Ziti #700 (LATE-PO demo)",     "CODE_1", 28.0, 18, "SAFFRON",    0.10, "BOX12")
    _fen_need = _demo_fg("MARINARA701", "Marinara #701 (LATE-PO demo)", "CODE_3", 24.0, 18, "FENNELSEED", 0.10, "BOX12")
    # ONE purchase order "POLATE01" carries BOTH lines -> pulling its date in fills BOTH FGs; a per-line
    # qty change scales only that FG.  Arrives day _late_day (after the WOs complete) -> both FGs 0% now.
    POS["SAFFRON"]    = [(round(_saf_need, 1), _late_day, "POLATE01")]
    POS["FENNELSEED"] = [(round(_fen_need, 1), _late_day, "POLATE01")]

    # --- TRANSFER: a luxury raw whose entire stock is STRANDED at plant 10002; the FG WO runs at 10001 ---
    ITEMS["TRUFFLE"] = dict(kind="RAW", gl="IN01", stk="LB", desc="RAW Truffle (luxury)", stkt="", lbs_per_unit=1.0)
    COST["TRUFFLE"]  = ("A1", 95.0)
    _tru_need = _demo_fg("ALFREDO702", "Alfredo #702 (TRANSFER demo)", "CODE_3", 38.0, 20, "TRUFFLE", 0.10, "BOX8")
    ON_HAND_LOTS["TRUFFLE"] = [(PLANT2, "TRUFL", round(_tru_need * 1.5, 1), None)]   # all at 10002 -> stranded

    # --- LATE WIP: a dedicated finishing-glaze WIP whose single WO completes AFTER the FG is due ---
    ITEMS["GLAZEBASE"] = dict(kind="RAW", gl="IN01", stk="LB", desc="RAW Glaze Base", stkt="", lbs_per_unit=1.0)
    COST["GLAZEBASE"]  = ("A1", 0.8); ON_HAND["GLAZEBASE"] = 1_000_000.0      # abundant -> GLAZE is timing-bound, not raw-short
    ITEMS["GLAZE"] = dict(kind="WIP", gl="IP01", stk="LB", desc="WIP Finishing Glaze", stkt="", lbs_per_unit=1.0)
    COST["GLAZE"]  = ("I1", 0.25); BOM["GLAZE"] = [("GLAZEBASE", 1.0)]; ON_HAND["GLAZE"] = 0.0
    _glz_need = _demo_fg("STUFFED703", "Stuffed #703 (LATE-WIP demo)", "CODE_4", 44.0, 22, "GLAZE", 0.50, "BOX6")
    BATCH["GLAZE"] = dict(qty=100, mn=100, mx=200000, mult=100, ba=100)
    # WHOLE-BATCH aligned (user 2026-10-10): a WO can only run whole batches, so the planned qty must be
    # a multiple of the 100-batch or it can never read 100% (the old 120 capped at 1 batch = 83%).  Round
    # the need UP to whole 100s so GLAZE fills 100% once it's on time - its shortfall is TIMING, not batch.
    _gbm = 100.0
    _gq  = max(_gbm, float(int(-(-_glz_need // _gbm))) * _gbm)   # ceil(need/batch)*batch
    # SHORT production window scheduled LATE (user 2026-10-11): a glaze batch runs in a few days, it is not a
    # 48-day job.  Give it a realistic 3-day window ENDING at _late_day so the WIP-WO-date what-if (window-SHIFT,
    # keep length) can slide the whole window earlier and the FG recovers as the window moves into range.
    _glz_start = max(_wo_start, _late_day - 2)
    WORK_ORDERS["GLAZE"] = [(_gq, _glz_start, _late_day)]   # 3-day batch, completes LATE

    # --- EXPIRED LOT (PARTIAL): a dedicated raw with TWO on-hand lots - one already expired, one still
    # good - so the paradox is visible (user 2026-10-15/20): on-hand (30 lb) EXCEEDS the WO's need
    # (20 lb), yet the WO still shorts because only the fresh lot is usable by its run day.
    #   lot AGEDX: 20 lb, expires day 1  -> DEAD before the WO window [2,8] (shelf life gone)
    #   lot AGEDF: 10 lb, expires day 40 -> FRESH, usable
    # => usable = 10 of the 20 needed -> WO fills ~50%, short_cause = EXPIRED_BEFORE_RUN ("20 lb expired
    # before the run day; only 10 lb usable").  BOTH lots are finite-expiry (no never-expires lot), so the
    # per-lot expiry schedule bites ONLY here; no PO -> no other supply; dedicated raw + abundant shared
    # packaging, so it does not perturb the 120-FG core solve.
    ITEMS["AGEDCHEESE"] = dict(kind="RAW", gl="IN01", stk="LB", desc="RAW Aged Cheese (short shelf life)", stkt="", lbs_per_unit=1.0)
    COST["AGEDCHEESE"]  = ("A1", 7.5)
    _age_need = _demo_fg("BAKED704", "Baked #704 (EXPIRED-lot demo)", "CODE_2", 30.0, 20, "AGEDCHEESE", 0.10, "BOX12")
    ON_HAND_LOTS["AGEDCHEESE"] = [
        (PLANT, "AGEDX", round(_age_need * 1.0, 1), _d(1)),    # 20 lb, expires day 1  -> dead before WO window [2,8]
        (PLANT, "AGEDF", round(_age_need * 0.5, 1), _d(40)),   # 10 lb, expires day 40 -> fresh, usable
    ]

    # ========================================================================
    # DEEP-BOM DEPTH DEMO (user 2026-11-06): an 8-level-deep finished good, so the
    # LEARNED-depth caps (triage / binding-chain / run-out / overlay columns, 11-04)
    # and the Laplacian pain-point screen can be exercised past the core set's depth-3.
    # A sourdough-style FG with a long ferment chain whose ONLY scarce input is the
    # DEEPEST raw (STARTERGRAIN); every intermediate above it is abundant.  So the
    # whole 8-level chain shorts to ~70% and the one true ROOT sits 8 levels down --
    # the test is whether a diagnostic PINS STARTERGRAIN and treats the 7 WIPs above
    # it as pass-through symptoms.  Fully DEDICATED items (+ abundant shared BOX12) ->
    # the 120-FG core solve is byte-unperturbed.
    #   GRANDE705 -> ASSEMBLY -> LAYERSTACK -> PASTRYSHEET -> LAMINATED ->
    #                MOTHERDOUGH -> PREFERMENT -> LEVAIN -> STARTERGRAIN (raw, scarce)
    # ========================================================================
    for _nm, _c in (("STARTERGRAIN", 1.3), ("SPRINGWATER", 0.02)):
        ITEMS[_nm] = dict(kind="RAW", gl="IN01", stk="LB", desc=f"RAW {_nm.title()}", stkt="", lbs_per_unit=1.0)
        COST[_nm]  = ("A1", _c)
    ON_HAND["SPRINGWATER"] = 1_000_000.0                       # abundant, dedicated -> never binds

    # chain recipes, TOP-of-chain first; each WIP = one deeper WIP + abundant SPRINGWATER
    _DEEP = [
        ("ASSEMBLY",    "LAYERSTACK",   0.80, 0.20),
        ("LAYERSTACK",  "PASTRYSHEET",  0.60, 0.40),
        ("PASTRYSHEET", "LAMINATED",    0.90, 0.10),
        ("LAMINATED",   "MOTHERDOUGH",  0.70, 0.30),
        ("MOTHERDOUGH", "PREFERMENT",   0.80, 0.20),
        ("PREFERMENT",  "LEVAIN",       0.70, 0.30),
        ("LEVAIN",      "STARTERGRAIN", 0.60, 0.40),
    ]
    _deep_fg_wo = 200.0
    _dneed = {"ASSEMBLY": _deep_fg_wo * 2.0}                   # FG pulls ASSEMBLY @ 2.0/unit
    for _w, _child, _cq, _sw in _DEEP:
        ITEMS[_w] = dict(kind="WIP", gl="IP01", stk="LB", desc=f"WIP {_w.title()}", stkt="", lbs_per_unit=1.0)
        COST[_w]  = ("I1", 0.20)
        BOM[_w]   = [(_child, _cq), ("SPRINGWATER", _sw)]
        _need     = _dneed[_w]
        _dneed[_child] = _dneed.get(_child, 0.0) + _need * _cq
        _bm = 50.0
        _wq = _bm * max(1, int((_need * 1.05) // _bm) + 1)
        BATCH[_w] = dict(qty=_bm, mn=_bm, mx=200000, mult=_bm, ba=_bm)
        WORK_ORDERS[_w] = [(float(_wq), 0, 1)]                 # completes day 1, before the FG WO starts day 2
        ON_HAND[_w] = round(_need * 0.10, 1)
    # the ONE planted bottleneck: deepest raw at ~70% of its chain need, no PO -> whole chain caps ~70%
    ON_HAND["STARTERGRAIN"] = round(_dneed.get("STARTERGRAIN", 0.0) * 0.70, 1)

    _demo_fg("GRANDE705", "Grande #705 (DEEP-BOM depth demo)", "CODE_2", 48.0, 24, "ASSEMBLY", 2.0, "BOX12")


# ============================================================================
# CUT-BENEFITS DEMO  (user 2026-07-15: "examples where cuts will benefit SOs").  Two real SALES ORDERS
# share ONE scarce raw (CUTRAW = 200 lb, 1 lb/case).  200 lb fills exactly ONE of the two 200-case SOs.
# CUTFGA ships EARLIER (day 9) and is higher-value, so the optimizer fills A's SO and leaves B's SO
# SHORT.  Cutting A frees the 200 lb and B's SO fills to 100% -> a clean HELPFUL-cut-for-an-SO example
# (both are SOs, so it is a genuine lateral trade = exactly the "is this fill worth the cost" question
# the cut tool answers).  The core's supply/timing-blocked shortages remain the UNHELPFUL-cut case.
# ============================================================================
def _build_cut_demo():
    ITEMS["CUTRAW"] = dict(kind="RAW", gl="IN01", stk="LB", desc="CONTESTED CUT RAW",
                           stkt="", lbs_per_unit=1.0)
    ON_HAND["CUTRAW"] = 400.0                      # scarce: both FGs short -> cutting either one helps the other
    COST["CUTRAW"]    = ("A1", 1.25)
    ITEMS["CUTPKG"] = dict(kind="PKG", gl="PS01", stk="EA", desc="CUT DEMO BOX",
                           stkt="", lbs_per_unit=0.1)
    ON_HAND["CUTPKG"] = 5_000_000.0               # abundant -> CUTRAW is the sole binder
    COST["CUTPKG"]    = ("P1", 0.15)
    # CUTFGA is raw-EFFICIENT (1 CUTRAW/cs), CUTFGB is INEFFICIENT (2/cs) -> DIFFERENT recipes (user rule:
    # no two FGs share a BOM) AND an ASYMMETRIC cut cascade: cutting 100 cs of the efficient CUTFGA frees
    # 100 CUTRAW so CUTFGB can make only 50 (+ orphaned CUTPKG that CUTFGB never uses); cutting 100 cs of
    # the inefficient CUTFGB frees 200 CUTRAW so CUTFGA can make 200.  Both compete same-day for the scarce
    # CUTRAW so BOTH end up short -> the cut tool can steal in EITHER direction.
    for fg, dsc, div, price, yld, dem in (
            ("CUTFGA", "CUT DEMO efficient (1 raw/cs)",   "969", 40.0, 1.0, 400.0),
            ("CUTFGB", "CUT DEMO inefficient (2 raw/cs)", "973", 20.0, 2.0, 200.0)):
        ITEMS[fg] = dict(kind="FG", gl="FG01", stk="CS", desc=dsc, stkt="",
                         lbs_per_unit=18.0)
        DIV_MAP[fg]      = div
        FG_ON_HAND[fg]   = 0.0
        COST[fg]         = ("I1", 0.50)
        SELL_PRICE[fg]   = price
        BATCH[fg]        = dict(qty=50, mn=50, mx=4000, mult=50, ba=50)
        BOM[fg]          = [("CUTRAW", yld), ("CUTPKG", 12.0)]
        WORK_ORDERS[fg]  = [(dem, 2, 9)]
        SALES_ORDERS[fg] = [(dem, 9)]             # same ship day -> compete on supply, not the calendar


def _build_ba_model():
    # BA BATCH MODEL guard (user 2026-07-07..10, re-affirmed 2026-07-16).  EVERY F3002 BOM qty is per BA
    # (one complete batch); the engine divides UNGATED by the base-units-in-1-BA.  IXUM is the component
    # LINE UOM (never 'BA'), so production_uom carries the component's own stock UOM — the divide is
    # driven by parent_ba_size, NOT by IXUM.  These two FGs make the offline harness verify that:
    #   BAFG1 (F41002 BA=100 cs/batch):  per-batch 500 lb / 200 lb / 1200 ea  ->  qpu 5 / 2 / 12 per cs.
    #   BAFG2 (NO F41002 BA row):        batch size = Σ(comp -> NW lbs) = 400+100 = 500  ->  qpu 0.8 / 0.2.
    # If a future change ever RE-GATES the divide on IXUM=='BA' (the original ~1000x inflation bug), the
    # divide stops firing and these qpu explode to 500 / 200 / 1200 -> the offline run catches it.
    ITEMS["BAFG1"]  = dict(kind="FG",  gl="FG01", stk="CS", desc="BA-MODEL FG (real BA=100)", stkt="", lbs_per_unit=20.0)
    ITEMS["BARAW1"] = dict(kind="RAW", gl="IN01", stk="LB", desc="BA FLOUR", stkt="", lbs_per_unit=1.0)
    ITEMS["BARAW2"] = dict(kind="RAW", gl="IN01", stk="LB", desc="BA SUGAR", stkt="", lbs_per_unit=1.0)
    ITEMS["BABOX1"] = dict(kind="PKG", gl="PS01", stk="EA", desc="BA BOX",   stkt="", lbs_per_unit=0.1)
    DIV_MAP["BAFG1"] = "973"; FG_ON_HAND["BAFG1"] = 0.0; SELL_PRICE["BAFG1"] = 28.0
    COST["BAFG1"] = ("I1", 0.55); COST["BARAW1"] = ("A1", 0.80)
    COST["BARAW2"] = ("A1", 1.20); COST["BABOX1"] = ("P1", 0.20)
    BATCH["BAFG1"] = dict(qty=100, mn=100, mx=2000, mult=100, ba=100)
    BA_SIZE["BAFG1"] = 100.0
    # per-BATCH quantities in the component's OWN stock unit (lb, lb, ea); ÷100 -> 5, 2, 12 per case.
    BA_BOM["BAFG1"]  = [("BARAW1", 500.0), ("BARAW2", 200.0), ("BABOX1", 1200.0)]
    NW_LBS.update({"BARAW1": 1.0, "BARAW2": 1.0})
    WORK_ORDERS["BAFG1"]  = [(200.0, 2, 9)]
    SALES_ORDERS["BAFG1"] = [(120.0, 12)]
    ON_HAND["BARAW1"] = 200 * 5.0     # exactly the 200-cs WO's need at qpu=5
    ON_HAND["BARAW2"] = 200 * 2.0
    ON_HAND["BABOX1"] = 5_000_000.0

    # BAFG2 — NO F41002 BA row: batch size falls back to Σ(components -> NW lbs) = the lbs in 1 BA
    # (user 2026-07-16 "still calculate sum of lbs on BOM = 1 BA").  400 + 100 = 500 -> qpu 0.8 / 0.2.
    ITEMS["BAFG2"]  = dict(kind="FG",  gl="FG01", stk="CS", desc="BA-MODEL FG (Sum-lbs fallback)", stkt="", lbs_per_unit=20.0)
    ITEMS["BARAW3"] = dict(kind="RAW", gl="IN01", stk="LB", desc="BA GRAIN", stkt="", lbs_per_unit=1.0)
    ITEMS["BARAW4"] = dict(kind="RAW", gl="IN01", stk="LB", desc="BA WATER", stkt="", lbs_per_unit=1.0)
    DIV_MAP["BAFG2"] = "973"; FG_ON_HAND["BAFG2"] = 0.0; SELL_PRICE["BAFG2"] = 26.0
    COST["BAFG2"] = ("I1", 0.50); COST["BARAW3"] = ("A1", 0.60); COST["BARAW4"] = ("A1", 0.05)
    BATCH["BAFG2"] = dict(qty=100, mn=100, mx=2000, mult=100, ba=100)
    BA_SIZE["BAFG2"] = 0.0            # no BA row -> engine uses the Σ-lbs fallback
    BA_BOM["BAFG2"]  = [("BARAW3", 400.0), ("BARAW4", 100.0)]
    NW_LBS.update({"BARAW3": 1.0, "BARAW4": 1.0})
    WORK_ORDERS["BAFG2"]  = [(200.0, 2, 9)]
    SALES_ORDERS["BAFG2"] = [(120.0, 12)]
    ON_HAND["BARAW3"] = 200 * 0.8
    ON_HAND["BARAW4"] = 200 * 0.2

    # BAFG3 — THE CHAIN TEST (user 2026-07-17).  It STOCKS IN LB, and its F41002 rows are ONLY
    # BA->CS (5) and LB->CS (0.1) — there is NO direct BA->LB row, exactly the live gap the user
    # fears.  A single-hop join returns nothing; the chained resolver must derive
    #     BA->LB = BA->CS (5) x 1/(LB->CS) (1/0.1) = 50   ->  "1 BA = 5 cs, 1 cs = 10 lb => 50 lb"
    # NOTE the BA divide only applies to NON-WEIGHT components (an LB component of an LB parent takes
    # the LB->LB weight-yield branch instead, per the 2026-07-09 rule).  So the CHAIN is asserted on
    # BABOX3 (EA): 100 boxes per BA / 50 = **2.0 ea per lb**.  If the chain regresses, parent_ba_size
    # falls to 0 -> the Sigma-NW fallback -> qpu != 2.0 and the offline run catches it.
    ITEMS["BAFG3"]  = dict(kind="FG",  gl="FG01", stk="LB", desc="BA-MODEL FG (chained BA->CS->LB)",
                           stkt="", lbs_per_unit=1.0)
    ITEMS["BARAW5"] = dict(kind="RAW", gl="IN01", stk="LB", desc="BA CHAIN RAW", stkt="", lbs_per_unit=1.0)
    ITEMS["BABOX3"] = dict(kind="PKG", gl="PS01", stk="EA", desc="BA CHAIN BOX", stkt="", lbs_per_unit=0.1)
    DIV_MAP["BAFG3"] = "973"; FG_ON_HAND["BAFG3"] = 0.0; SELL_PRICE["BAFG3"] = 3.00
    COST["BAFG3"] = ("I1", 0.05); COST["BARAW5"] = ("A1", 0.40); COST["BABOX3"] = ("P1", 0.10)
    BATCH["BAFG3"] = dict(qty=50, mn=50, mx=4000, mult=50, ba=50)
    BA_SIZE["BAFG3"] = 0.0                     # NO direct BA->LB hop -> must be CHAINED
    BA_BOM["BAFG3"]  = [("BARAW5", 500.0),     # LB comp of an LB parent -> weight-yield branch
                        ("BABOX3", 100.0)]     # EA comp -> THE BA DIVIDE -> 100/50 = 2.0  <- CHAIN TEST
    NW_LBS.update({"BARAW5": 1.0})
    UOM_CONV["BAFG3"] = [("BA", "CS", 5.0),    # 1 BA = 5 cases        (direct row exists)
                         ("LB", "CS", 0.1)]    # 1 lb = 0.1 case  => 1 cs = 10 lb (needs the RECIPROCAL)
    WORK_ORDERS["BAFG3"]  = [(200.0, 2, 9)]
    SALES_ORDERS["BAFG3"] = [(120.0, 12)]
    ON_HAND["BARAW5"] = 1000.0
    ON_HAND["BABOX3"] = 5_000_000.0

    # BAFG4 — THE (B) COMPONENT-LINE test (user 2026-07-17: "convert the WIP output to the unit the
    # component is used in").  BACMP STOCKS IN LB, but BAFG4's BOM line asks for it in CS, and there is
    # NO direct CS->LB F41002 row — only LB->CS (0.1).  The SQL would silently use 1.0, booking the
    # 3 as 3 LB.  The chain must derive CS->LB = 1/(LB->CS 0.1) = 10 and correct qpu to 3 x 10 = 30 lb.
    ITEMS["BAFG4"]  = dict(kind="FG",  gl="FG01", stk="CS", desc="COMP-CONV chain test", stkt="",
                           lbs_per_unit=30.0)
    ITEMS["BACMP"]  = dict(kind="RAW", gl="IN01", stk="LB", desc="COMP-CONV RAW (stocks LB)", stkt="",
                           lbs_per_unit=1.0)
    DIV_MAP["BAFG4"] = "973"; FG_ON_HAND["BAFG4"] = 0.0; SELL_PRICE["BAFG4"] = 40.0
    COST["BAFG4"] = ("I1", 0.60); COST["BACMP"] = ("A1", 0.50)
    BATCH["BAFG4"] = dict(qty=50, mn=50, mx=4000, mult=50, ba=50)
    BOM["BAFG4"]  = [("BACMP", 3.0)]              # "3 CS of BACMP per case" - line UOM overridden below
    LINE_UOM[("BAFG4", "BACMP")] = "CS"           # IXUM = CS, but BACMP stocks in LB, no CS->LB row
    UOM_CONV["BACMP"] = [("LB", "CS", 0.1)]       # 1 lb = 0.1 cs  =>  CS->LB = 10 (via reciprocal)
    WORK_ORDERS["BAFG4"]  = [(200.0, 2, 9)]
    SALES_ORDERS["BAFG4"] = [(120.0, 12)]
    ON_HAND["BACMP"] = 200 * 30.0                 # 200 cases x 30 lb/case need at the CORRECT qpu

    # FGND — NO-DEMAND UORG TOP-OFF test (user 2026-07-17, live WO 1234567).  A WO with NO SO/SS/FC,
    # only its UORG (planned qty), and UNIQUE PLENTIFUL uncontested components at ITS OWN plant.  Per the
    # tier model UORG is the lowest demand but NOT zero, so with free supply field_a SHOULD top it off to
    # its planned qty.  If it stays 0 offline -> the top-off is broken (engine bug).  If it fills -> a
    # live 0 on such a WO is a PLANT-SOURCING issue (material sits at a plant the WO can't source from).
    ITEMS["FGND"]  = dict(kind="FG",  gl="FG01", stk="CS", desc="NO-DEMAND UORG TOP-OFF", stkt="", lbs_per_unit=18.0)
    ITEMS["NDRAW"] = dict(kind="RAW", gl="IN01", stk="LB", desc="ND RAW", stkt="", lbs_per_unit=1.0)
    ITEMS["NDBOX"] = dict(kind="PKG", gl="PS01", stk="EA", desc="ND BOX", stkt="", lbs_per_unit=0.1)
    DIV_MAP["FGND"] = "973"; FG_ON_HAND["FGND"] = 0.0; SELL_PRICE["FGND"] = 25.0
    COST["FGND"] = ("I1", 0.5); COST["NDRAW"] = ("A1", 0.5); COST["NDBOX"] = ("P1", 0.1)
    BATCH["FGND"] = dict(qty=50, mn=50, mx=4000, mult=50, ba=50)
    BOM["FGND"] = [("NDRAW", 2.0), ("NDBOX", 12.0)]   # unique, plentiful, uncontested
    WORK_ORDERS["FGND"] = [(200.0, 2, 9)]             # planned 200 cs; NO SO / SS / forecast = UORG only
    ON_HAND["NDRAW"] = 200 * 2.0 * 5                  # 5x the WO's full need
    ON_HAND["NDBOX"] = 5_000_000.0


# The extras (BA-model, bulk scale, cut-demo) are gated behind FROBOZZ_OFFLINE_SCALE>0 so the DEFAULT
# run is the pristine hand-crafted core: 20.00/20.00, audit 0, no >100% WOs.  A KNOWN-OPEN graph bug
# (ledger-bounded feasibility / mirror gap) inflates the DISPLAYED feas% of feasible non-core FGs above
# 100% even though the material draws stay conserved (audit 0) — so the scaled dataset carries that
# caveat until that graph recompute is fixed.  Set FROBOZZ_OFFLINE_SCALE=N for the large/comprehensive
# dataset (BA-model divide coverage + cut-benefit examples).
# BA-model (batch-unit conversion) + cut-benefits demos live in the DEFAULT (core) dataset so those
# features have a visible sample without SCALE (user 2026-07-25).  Only _build_bulk (the scaled bulk
# that trips the known >100% display bug) stays gated behind SCALE.
_build_ba_model()
if os.environ.get("FROBOZZ_OFFLINE_CUTDEMO", "1").strip().lower() not in ("0", "false", "no"):
    _build_cut_demo()
if SCALE > 0:
    _build_bulk()

# REALISTIC DATASET is the DEFAULT (user 2026-09-21): discard the small hand-crafted toy core + feature
# demos built above and rebuild the universe as a full production-like set.  FROBOZZ_OFFLINE_LEGACY=1
# keeps the old core (the 20.00/20.00 regression bed).  The opt-in test scenarios below still layer on
# top of whichever base is active (they share no items with either).
if _REALISTIC and not _LEGACY_ONLY:
    for _c in (DIV_MAP, ITEMS, BOM, ON_HAND, ON_HAND_LOTS, BOM_COMP_PLANT, FG_ON_HAND, POS,
               WORK_ORDERS, SALES_ORDERS, FORECAST, COST, SELL_PRICE, SAFETY_STOCK, BATCH,
               WP_ORDERS, COMMITMENTS, BA_SIZE, BA_BOM, NW_LBS, PAR_NW_LBS, PAR_LB_LBS,
               UOM_CONV, LINE_UOM):
        _c.clear()
    _build_realistic()

# ── RANDOM-FACTORY INJECTION (experiment harness, user 2026-12-21) ───────────────────────────────
# When FROBOZZ_FACTORY_FILE points at a generated factory JSON, DISCARD whatever base was built above
# and rebuild the universe from that file.  Mirrors the realistic-dataset swap exactly (clear the same
# input globals, then repopulate), and stamps a factory-unique dataset flavour so _needs_regen always
# rebuilds a fresh offline_data.xlsx per factory (no stale-cache bleed between factories).  JSON has no
# tuples, so list values are restored to the list-of-tuples / tuple shapes the t_*() builders expect.
# Default OFF - zero effect on normal legacy/realistic runs.
_FACTORY_FILE = os.environ.get("FROBOZZ_FACTORY_FILE", "").strip()
if _FACTORY_FILE:
    import json as _json_fac
    with open(_FACTORY_FILE, "r", encoding="utf-8") as _ff:
        _FAC = _json_fac.load(_ff)
    for _c in (DIV_MAP, ITEMS, BOM, ON_HAND, ON_HAND_LOTS, BOM_COMP_PLANT, FG_ON_HAND, POS,
               WORK_ORDERS, SALES_ORDERS, FORECAST, COST, SELL_PRICE, SAFETY_STOCK, BATCH,
               WP_ORDERS, COMMITMENTS, BA_SIZE, BA_BOM, NW_LBS, PAR_NW_LBS, PAR_LB_LBS,
               UOM_CONV, LINE_UOM):
        _c.clear()
    def _restore_scalar(_name, _dst):
        for _k, _v in _FAC.get(_name, {}).items():
            _dst[_k] = _v
    def _restore_dictval(_name, _dst):            # value is itself a dict (ITEMS, BATCH)
        for _k, _v in _FAC.get(_name, {}).items():
            _dst[_k] = dict(_v)
    def _restore_listtup(_name, _dst):            # value is a list of tuples (BOM, WOs, POs, ...)
        for _k, _v in _FAC.get(_name, {}).items():
            _dst[_k] = [tuple(_x) if isinstance(_x, list) else _x for _x in _v]
    _restore_scalar("DIV_MAP", DIV_MAP);   _restore_scalar("ON_HAND", ON_HAND)
    _restore_scalar("FG_ON_HAND", FG_ON_HAND); _restore_scalar("SELL_PRICE", SELL_PRICE)
    _restore_scalar("SAFETY_STOCK", SAFETY_STOCK); _restore_scalar("BA_SIZE", BA_SIZE)
    _restore_scalar("NW_LBS", NW_LBS)
    _restore_dictval("ITEMS", ITEMS);      _restore_dictval("BATCH", BATCH)
    _restore_listtup("BOM", BOM);          _restore_listtup("POS", POS)
    _restore_listtup("WORK_ORDERS", WORK_ORDERS); _restore_listtup("SALES_ORDERS", SALES_ORDERS)
    _restore_listtup("FORECAST", FORECAST);_restore_listtup("WP_ORDERS", WP_ORDERS)
    _restore_listtup("BA_BOM", BA_BOM);    _restore_listtup("UOM_CONV", UOM_CONV)
    for _k, _v in _FAC.get("COST", {}).items():           # single (cost_type, cost) tuple
        COST[_k] = tuple(_v) if isinstance(_v, list) else _v
    for _lk, _lv in _FAC.get("LINE_UOM", {}).items():     # key "FG|COMP" -> (FG, COMP)
        _p = str(_lk).split("|"); LINE_UOM[(_p[0], _p[1])] = _lv
    _DATASET_FLAVOR = "factory-" + str(_FAC.get("factory_id") or os.path.basename(_FACTORY_FILE))
    DATA_VERSION = _DATASET_FLAVOR                         # force a per-factory regen
    print(f"  [FACTORY] injected '{_FACTORY_FILE}': {len(ITEMS)} items, {len(BOM)} FGs/WIPs with BOMs, "
          f"flavour={_DATASET_FLAVOR}")

def _build_test_scenarios():
    """OPT-IN (FROBOZZ_TEST_SCEN=1) diagnostic scenarios (user 2026-09-19) that reproduce the WO-panel
    edge-cases on CONSISTENT, re-solvable data so the fixes can be proven against ground truth:
      IDLE-POOL   — a scarce shared raw 3 FGs 'want' but NONE draws (each blocked by its own 0-oh comp);
                    must NOT read 'out-competed' (nobody won).  Also tells us if the ENGINE mislabels it.
      WIN/LOSE    — WINRAW covers exactly one FG; the committed WINFG wins 100%, LOSEFG gets 0 and IS
                    genuinely out-competed BY WINFG (a real winner) — the positive competed test.
      SEQUENTIAL  — SEQ_A caps SEQFG at 40% (primary); SEQ_B at 60% (genuine second, binds after A);
                    SEQ_C/SEQ_D are ample (idle → must be dropped).
    Default offline data is untouched (20/20 preserved); this is a separate opt-in test bed."""
    if os.environ.get("FROBOZZ_TEST_SCEN", "").strip().lower() not in ("1", "true", "yes"):
        return
    box = "TSTBOX"
    ITEMS[box] = dict(kind="PKG", gl="PS01", stk="EA", desc="TEST ABUNDANT BOX", stkt="", lbs_per_unit=0.1)
    ON_HAND[box] = 1_000_000.0; COST[box] = ("P1", 0.15)
    def _fg(name, desc, bom, q=200):
        ITEMS[name] = dict(kind="FG", gl="FG01", stk="CS", desc=desc, stkt="", lbs_per_unit=18.0)
        DIV_MAP[name] = "CODE_1"; SELL_PRICE[name] = 25.0; COST[name] = ("I1", 0.50); FG_ON_HAND[name] = 0.0
        WORK_ORDERS[name] = [(float(q), 3, 10)]; SALES_ORDERS[name] = [(float(q), 12)]
        BATCH[name] = dict(qty=50, mn=50, mx=2000, mult=50, ba=50); BOM[name] = bom
    def _raw(name, desc, oh):
        ITEMS[name] = dict(kind="RAW", gl="IN01", stk="LB", desc=desc, stkt="", lbs_per_unit=1.0)
        COST[name] = ("A1", 1.0)
        if oh is not None: ON_HAND[name] = float(oh)
    # 1. IDLE-POOL (ITM01090): IDPOOL scarce (1781 < 3000 wanted) but nobody draws it — each IDFG is
    #    capped at 0% by its own hard-missing IDBLKn.
    _raw("IDPOOL", "TEST idle scarce pool (nobody draws)", 1781.0)
    for i in (1, 2, 3):
        _raw(f"IDBLK{i}", f"TEST hard-missing blocker {i}", None)   # 0 on hand
        _fg(f"IDFG{i}", f"IDLE-POOL FG {i} (blocked by IDBLK{i})",
            [("IDPOOL", 5.0), (f"IDBLK{i}", 2.0), (box, 12.0)])
    # 2. WIN/LOSE: WINRAW = exactly WINFG's need; committed WINFG wins 100%, LOSEFG → 0 (out-competed).
    _raw("WINRAW", "TEST scarce raw (one winner)", 1000.0)
    _fg("WINFG", "WIN/LOSE winner (committed)", [("WINRAW", 5.0), (box, 12.0)])
    _fg("LOSEFG", "WIN/LOSE loser (out-competed by WINFG)", [("WINRAW", 5.0), (box, 12.0)])
    COMMITMENTS[("WINFG", 0)] = [("WINRAW", 1000.0)]               # WINFG earmarks all WINRAW → wins at lock=100
    # 3. SEQUENTIAL (ITM03840): A=40% cap (primary), B=60% (genuine second), C/D ample (idle → dropped).
    _raw("SEQ_A", "SEQ primary (40% cap)", 400.0)
    _raw("SEQ_B", "SEQ genuine second (60%)", 600.0)
    _raw("SEQ_C", "SEQ ample idle 1", 2000.0)
    _raw("SEQ_D", "SEQ ample idle 2", 5000.0)
    _fg("SEQFG", "SEQUENTIAL (A primary / B second / C,D idle)",
        [("SEQ_A", 5.0), ("SEQ_B", 5.0), ("SEQ_C", 5.0), ("SEQ_D", 5.0), (box, 12.0)])
    # 4. TIER-PRIORITY (user 2026-09-20): CLEAN test of the FULL demand-tier order. Four FGs share ONE
    #    scarce raw SPRAW, batch=1, no other constraint (TSTBOX abundant), each wanting 100 cs (500 lb):
    #      SPFG_SO = store order | SPFG_SS = safety stock | SPFG_FC = forecast | SPFG_TP = top-off (no demand).
    #    SPRAW=1200 lb covers SO(500)+SS(500) fully with 200 left -> forecast 40 cs, top-off 0.
    #    STRICT (slider=100): SPFG_SO 100%, SPFG_SS 100%, SPFG_FC 40%, SPFG_TP 0% (SO>SS>forecast>top-off).
    #    BLEND (slider=0): the soft split leaks supply down the tiers (each gets a proportional share).
    _raw("SPRAW", "TIER-PRIORITY shared scarce raw", 1200.0)
    for _nm, _desc in (("SPFG_SO", "TIER store-order FG"), ("SPFG_SS", "TIER safety-stock FG"),
                       ("SPFG_FC", "TIER forecast FG"),    ("SPFG_TP", "TIER top-off-only FG")):
        ITEMS[_nm] = dict(kind="FG", gl="FG01", stk="CS", desc=_desc, stkt="", lbs_per_unit=18.0)
        DIV_MAP[_nm] = "CODE_1"; SELL_PRICE[_nm] = 25.0; COST[_nm] = ("I1", 0.50); FG_ON_HAND[_nm] = 0.0
        WORK_ORDERS[_nm] = [(100.0, 3, 10)]
        BATCH[_nm] = dict(qty=1, mn=1, mx=2000, mult=1, ba=1)   # batch=1: no batch rounding to mask the tier
        BOM[_nm] = [("SPRAW", 5.0), (box, 12.0)]
    SALES_ORDERS["SPFG_SO"] = [(100.0, 12)]     # store order
    SAFETY_STOCK["SPFG_SS"] = 100.0             # safety stock only
    FORECAST["SPFG_FC"] = [(100.0, 42)]         # forecast only
    # SPFG_TP: work order planned, NO SO / SS / forecast -> pure top-off (lowest tier)
    # 5. CROSS-DAY (user 2026-09-20): proves the STRICT cross-day closer.  A shared STORABLE raw
    #    XDRAW=500 lb = exactly ONE FG's worth.  XDFG_SS wants it EARLY (WO due day 5) for SAFETY
    #    STOCK; XDFG_SO wants it LATE (WO due day 12) for a STORE ORDER.  Global SO-first ACROSS days:
    #      STRICT (default closers): later SO WINS, earlier SS shorts  -> XDFG_SO 100%, XDFG_SS 0%.
    #      BLEND, or STRICT+FROBOZZ_XDAY_STRICT=0 (gap open): earlier SS wins -> XDFG_SS 100%, SO 0%.
    _raw("XDRAW", "CROSS-DAY shared storable raw (one FG's worth)", 500.0)
    for _nm, _desc, _due in (("XDFG_SS", "CROSS-DAY early safety-stock FG", 5),
                             ("XDFG_SO", "CROSS-DAY late store-order FG", 12)):
        ITEMS[_nm] = dict(kind="FG", gl="FG01", stk="CS", desc=_desc, stkt="", lbs_per_unit=18.0)
        DIV_MAP[_nm] = "CODE_1"; SELL_PRICE[_nm] = 25.0; COST[_nm] = ("I1", 0.50); FG_ON_HAND[_nm] = 0.0
        WORK_ORDERS[_nm] = [(100.0, 1, _due)]
        BATCH[_nm] = dict(qty=1, mn=1, mx=2000, mult=1, ba=1)      # batch=1: isolate the cross-day effect
        BOM[_nm] = [("XDRAW", 5.0), (box, 12.0)]
    SAFETY_STOCK["XDFG_SS"] = 100.0             # early, lower tier
    SALES_ORDERS["XDFG_SO"] = [(100.0, 14)]     # late, higher tier
    # 6. BATCH-STRICT (user 2026-09-20): proves the STRICT whole-batch closer.  Same-day SO vs SS share
    #    scarce BTRAW=400 lb with a real batch (mult=50, 250 lb/batch).  BTFG_SO wants 50 cs (STORE
    #    ORDER); BTFG_SS wants 120 cs (SAFETY STOCK) - its BLENDED weight 120x0.5=60 EXCEEDS the SO's
    #    50x1.0=50, so the whole-batch re-apportionment ranked by the OLD blended weight hands the one
    #    fundable batch to SS and shorts the SO.
    #      STRICT (default closers): SO keeps the batch -> BTFG_SO 100%.
    #      STRICT+FROBOZZ_BATCH_STRICT=0 (gap open): SS takes the batch -> BTFG_SO shorted.
    _raw("BTRAW", "BATCH-STRICT shared scarce raw", 400.0)
    for _nm, _desc, _q in (("BTFG_SO", "BATCH-STRICT store-order FG", 50),
                           ("BTFG_SS", "BATCH-STRICT safety-stock FG", 120)):
        ITEMS[_nm] = dict(kind="FG", gl="FG01", stk="CS", desc=_desc, stkt="", lbs_per_unit=18.0)
        DIV_MAP[_nm] = "CODE_1"; SELL_PRICE[_nm] = 25.0; COST[_nm] = ("I1", 0.50); FG_ON_HAND[_nm] = 0.0
        WORK_ORDERS[_nm] = [(float(_q), 3, 10)]
        BATCH[_nm] = dict(qty=50, mn=50, mx=2000, mult=50, ba=50)
        BOM[_nm] = [("BTRAW", 5.0), (box, 12.0)]
    SALES_ORDERS["BTFG_SO"] = [(50.0, 12)]      # store order (50 cs)
    SAFETY_STOCK["BTFG_SS"] = 120.0             # safety stock (120 cs -> higher blended weight)
_build_test_scenarios()

LEAD_TIMES = {it: dict(buy=7, mfg=3, src=("M" if m["kind"] in ("FG", "WIP") else "P"))
              for it, m in ITEMS.items()}
_SHORT = {it: 100000 + i for i, it in enumerate(ITEMS)}

# Canonical WO number per (item, wo_index) — the SAME physical WO MUST carry the SAME number in
# every sheet (MAIN_WO / WO_TIME_CONSTRAINTS / COMP_WO).  In live JDE it does (one F4801 DOCO).  The
# old stub numbered each sheet independently, so an FG defined after a WIP got 600021 in MAIN_WO but
# 600015 in WO_TIME_CONSTRAINTS -> field_a and the graph keyed feasibility off DIFFERENT numbers and
# treated them as two unrelated WOs (user 2026-07-16: "different WO numbers = a totally different WO"),
# so a WO field_a made 100% showed 0% in the graph.  One shared map fixes it. (user 2026-07-16)
_WO_NUM = {}
_wo_seq = 600000
for _wit, _wlist in WORK_ORDERS.items():
    for _wi in range(len(_wlist)):
        _wo_seq += 1
        _WO_NUM[(_wit, _wi)] = str(_wo_seq)


# ============================================================================
# TABLE BUILDERS  → (column_names, rows) matching the SQL aliases exactly
# ============================================================================
def t_sales_orders():
    cols = ["branch_plant", "item_number", "order_number", "promise_ship", "qty_ordered"]
    rows, n = [], 5000
    for fg, sos in SALES_ORDERS.items():
        for qty, days in sos:
            n += 1
            rows.append((int(PLANT), fg, str(n), _d(days), float(qty)))
    return cols, rows


def t_inv_on_hand_fg():
    return ["item_number", "qoh"], [(fg, float(q)) for fg, q in FG_ON_HAND.items()]


def t_fg_oh_by_plant():
    # Per-plant FG on-hand (all at the primary plant offline). Feeds the FG-classed-component
    # per-plant merge (user 2026-07-18) so an FG used as a BOM component shows WHICH plant its
    # stock sits at; item-level total is unchanged.
    return ["item_number", "plant", "qoh"], [(fg, PLANT, float(q))
                                             for fg, q in FG_ON_HAND.items() if float(q) > 0]


def t_bom():
    # component_plant = the plant a WO must source this component FROM (F3002 IXCMCU);
    # plant = the parent/production plant (IXMMCU = the WO plant).  Default both to PLANT;
    # BOM_COMP_PLANT overrides component_plant for cross-plant sourcing tests.
    # parent_ba_size + comp_nw_factor mirror the LIVE SQL columns so the offline BOM can drive the real
    # _main_qpu BA-divide.  Ordinary (pre-divided) rows carry 0.0 for both -> the engine leaves qpb
    # as-is (production_uom != 'BA'), preserving the 20.00/20.00 core exactly.  BA-model parents (BA_BOM)
    # carry per-BATCH quantities with production_uom='BA' + a real/absent parent_ba_size.
    cols = ["item_number", "component_item_number", "plant", "component_plant",
            "component_gl_type",
            "stocking_type", "quantity_per_batch", "production_uom", "stocking_uom",
            "batch_quantity", "parent_stocking_uom", "effective_from_date",
            "effective_thru_date", "parent_ba_size", "comp_nw_factor", "parent_short",
            "comp_conv_missing", "component_short",
            # parent per-unit weight (F41002 <stk>->NW / ->LB), for the Σ-NW-lbs -> cases-per-BA divide.
            "parent_nw_factor", "parent_lb_factor"]
    rows = []
    for parent in [p for p in BOM if ITEMS[p]["kind"] == "FG"]:
        pstk = ITEMS[parent]["stk"]
        for comp, qpu in BOM[parent]:
            m = ITEMS[comp]
            _cpl = BOM_COMP_PLANT.get((parent, comp), PLANT)
            # quantity_per_batch holds the ALREADY-per-unit rate; production_uom = the component's own
            # stocking UOM (never 'BA') unless LINE_UOM overrides it, so _main_qpu uses it as-is.
            # comp_conv_missing=1 only when the line UOM DIFFERS (the (B) chain fires there).
            _luom = LINE_UOM.get((parent, comp), m["stk"])
            _miss = 1 if str(_luom).upper() != str(m["stk"]).upper() else 0
            rows.append((parent, comp, PLANT, _cpl, m["gl"], m["stkt"], float(qpu),
                         _luom, m["stk"], 0.0,
                         pstk, "2000-01-01", "", 0.0, 0.0, _SHORT[parent], _miss, _SHORT[comp],
                         float(PAR_NW_LBS.get(parent, 0.0)), float(PAR_LB_LBS.get(parent, 0.0))))
    # BA-model parents: per-BATCH quantities.  production_uom carries the component's OWN stock UOM
    # (IXUM is never 'BA'); the engine divides UNGATED by parent_ba_size (or Σ comp_nw_factor).
    # LINE_UOM[(parent,comp)] overrides the line UOM to a DIFFERENT unit than the component stocks in,
    # WITHOUT an F41002 row (comp_conv_missing=1) — the (B) "convert the WIP output to the component's
    # unit" test: the engine must chain IXUM->stocking on the component's own conversion set.
    for parent, lines in BA_BOM.items():
        if ITEMS[parent]["kind"] != "FG":
            continue
        pstk = ITEMS[parent]["stk"]
        _ba  = float(BA_SIZE.get(parent, 0.0))
        for comp, qpb in lines:
            m = ITEMS[comp]
            _cpl = BOM_COMP_PLANT.get((parent, comp), PLANT)
            _nwf = float(NW_LBS.get(comp, 1.0 if str(m["stk"]).upper() in ("LB", "LBS") else 0.0))
            _luom = LINE_UOM.get((parent, comp), m["stk"])     # line UOM (IXUM); default = comp stock
            _miss = 1 if str(_luom).upper() != str(m["stk"]).upper() else 0
            rows.append((parent, comp, PLANT, _cpl, m["gl"], m["stkt"], float(qpb),
                         _luom, m["stk"], 0.0,
                         pstk, "2000-01-01", "", _ba, _nwf, _SHORT[parent], _miss, _SHORT[comp],
                         float(PAR_NW_LBS.get(parent, 0.0)), float(PAR_LB_LBS.get(parent, 0.0))))
    return cols, rows


def t_sub_bom():
    # sub_component_plant = the plant a WIP WO must source its raw FROM (BOM IXCMCU);
    # default PLANT, overridable via BOM_COMP_PLANT[(wip, sub)] for cross-plant tests.
    cols = ["component_item_number", "sub_component_item_number", "sub_component_plant",
            "component_gl_type",
            "stocking_type", "quantity_per_batch", "production_uom", "stocking_uom",
            "parent_stocking_uom", "effective_from_date", "effective_thru_date",
            "parent_ba_size", "comp_nw_factor", "parent_short",
            "comp_conv_missing", "component_short"]
    rows = []
    for parent in [p for p in BOM if ITEMS[p]["kind"] == "WIP"]:
        pstk = ITEMS[parent]["stk"]
        for comp, qpu in BOM[parent]:
            m = ITEMS[comp]
            _cpl = BOM_COMP_PLANT.get((parent, comp), PLANT)
            rows.append((parent, comp, _cpl, m["gl"], m["stkt"], float(qpu),
                         m["stk"], m["stk"], pstk, "2000-01-01", "", 0.0, 0.0,
                         _SHORT[parent], 0, _SHORT[comp]))
    return cols, rows


def t_comp_on_hand():
    # plant / lot_number / expiration_date carry the per-lot-by-plant model.  Items in
    # ON_HAND_LOTS emit one row per (plant, lot, exp); others emit a single default lot at
    # PLANT with no expiry (so the flat ON_HAND total is preserved exactly).
    cols = ["component_item_number", "gl_type", "lot_status", "qoh",
            "plant", "lot_number", "expiration_date"]
    rows = []
    _seen = set()
    for it, q in ON_HAND.items():
        gl = ITEMS[it]["gl"]
        if it in ON_HAND_LOTS:
            for pl, lot, lq, exp in ON_HAND_LOTS[it]:
                rows.append((it, gl, "", float(lq), str(pl), str(lot), exp or ""))
        else:
            rows.append((it, gl, "", float(q), PLANT, f"OH_{it}", ""))
        _seen.add(it)
    # items defined ONLY in ON_HAND_LOTS (not in the flat ON_HAND dict)
    for it, lots in ON_HAND_LOTS.items():
        if it in _seen:
            continue
        gl = ITEMS[it]["gl"]
        for pl, lot, lq, exp in lots:
            rows.append((it, gl, "", float(lq), str(pl), str(lot), exp or ""))
    return cols, rows


def t_comp_committed():
    # F3111 ICCOMM per-WO commitments, keyed to the FG/WIP WO number via _WO_NUM so the qnta binds the
    # SAME WO field_a scores (the commit-lock sort key).  The legacy RAW01->700001 row is kept as a
    # harmless extra (700001 is not a plan WO, so it binds nothing - preserves prior behaviour).
    cols = ["wo_number", "component_item_number", "qnta"]
    rows = [("700001", "RAW01", 500.0)]
    for (item, widx), comps in COMMITMENTS.items():
        wo = _WO_NUM.get((item, widx))
        if not wo:
            continue
        for comp, qnta in comps:
            rows.append((wo, comp, float(qnta)))
    return cols, rows


def t_comp_po():
    # plant = PDMCU (branch/plant the PO is received into).  Single-plant offline (all at PLANT),
    # so the plant-aware PO restate is a no-op here and coverage stays at 20/20.
    cols = ["component_item_number", "po_number", "plant", "promise_date", "qty_ordered_pounds"]
    rows, n = [], 8000
    for comp, pos in POS.items():
        for entry in pos:
            # A POS entry is (qty, days) or (qty, days, po_number).  An EXPLICIT po_number lets
            # several component lines share ONE PO (a real multi-line PO) so a PO-date what-if moves
            # every item on that PO together; without it each line gets its own auto number as before.
            qty, days = entry[0], entry[1]
            pnum = str(entry[2]) if (len(entry) > 2 and entry[2]) else None
            if pnum is None:
                n += 1
                pnum = str(n)
            rows.append((comp, pnum, PLANT, _d(days), float(qty)))
    return cols, rows


def t_comp_wo():
    cols = ["component_item_number", "comp_wo_number", "complete_dt", "wo_uom", "wo_qty"]
    rows = []
    for it, wos in WORK_ORDERS.items():
        if ITEMS[it]["kind"] not in ("WIP", "RAW"):
            continue
        for i, (qty, sd, cd) in enumerate(wos):
            rows.append((it, _WO_NUM[(it, i)], _d(cd), ITEMS[it]["stk"], float(qty)))
    return cols, rows


def t_forecast():
    cols = ["item_number", "request_date", "qty_ordered"]
    rows = []
    for fg, fcs in FORECAST.items():
        for qty, days in fcs:
            rows.append((fg, _d(days), float(qty)))
    return cols, rows


def t_batch_info():
    cols = ["item_number", "bu", "batch_quantity", "batch_min", "batch_max", "batch_mult"]
    return cols, [(it, PLANT, float(b["qty"]), float(b["mn"]), float(b["mx"]), float(b["mult"]))
                  for it, b in BATCH.items()]


def t_batch_ba():
    cols = ["item_number", "stocking_uom", "units_per_batch"]
    return cols, [(it, ITEMS[it]["stk"], float(b["ba"])) for it, b in BATCH.items()]


def t_uom_conv():
    # Raw F41002 conversion rows, keyed by SHORT item — what the engine's CHAINED resolver walks.
    # Only items in UOM_CONV emit rows; everything else has no conversion set (so the chain simply
    # can't fire for them and the direct-hop behaviour is untouched).
    cols = ["item_short", "from_uom", "to_uom", "conv"]
    rows = []
    for it, convs in UOM_CONV.items():
        for _f, _t, _c in convs:
            rows.append((_SHORT[it], _f, _t, float(_c)))
    return cols, rows


def t_wo_time_constraints():
    cols = ["wo_number", "item_number", "plant", "order_qty", "uom",
            "start_date", "completion_date", "window_days"]
    rows = []
    for it, wos in WORK_ORDERS.items():
        if ITEMS[it]["kind"] != "FG":
            continue
        for i, (qty, sd, cd) in enumerate(wos):
            rows.append((_WO_NUM[(it, i)], it, PLANT, float(qty), ITEMS[it]["stk"],
                         _d(sd), _d(cd), cd - sd))
    return cols, rows


def t_item_descriptions():
    return ["item_number", "item_description"], [(it, m["desc"]) for it, m in ITEMS.items()]


def t_item_costs():
    cols = ["item_number", "business_unit", "cost_type", "standard_cost"]
    return cols, [(it, int(PLANT), ct, float(c)) for it, (ct, c) in COST.items()]


def t_lead_times():
    cols = ["item_number", "business_unit", "purchasing_lead_time",
            "manufacturing_lead_time", "make_buy_code"]
    return cols, [(it, PLANT, lt["buy"], lt["mfg"], lt["src"]) for it, lt in LEAD_TIMES.items()]


def t_selling_price():
    cols = ["item_number", "avg_unit_price", "max_unit_price", "order_count"]
    return cols, [(fg, float(p), float(p) * 1.05, 12) for fg, p in SELL_PRICE.items()]


def t_base_price():
    return ["item_number", "base_price", "uom"], [(fg, float(p), "CS") for fg, p in SELL_PRICE.items()]


def t_wp_orders():
    cols = ["item_number", "item_number_short", "dcto", "wo_date", "wo_count"]
    rows = []
    for it, wps in WP_ORDERS.items():
        for cnt, days in wps:
            rows.append((it, str(_SHORT[it]), "WP", _d(days), int(cnt)))
    return cols, rows


def t_official_division():
    cols = ["item_number", "division_code", "division"]
    dm = {"CODE_1": "DIV1", "CODE_2": "DIV2", "CODE_3": "DIV3", "CODE_4": "DIV4"}
    rows = []
    for it in ITEMS:
        if it in DIV_MAP:
            _code = DIV_MAP[it]
        elif str(it).startswith("FG"):
            _code = DIV_CODE          # any unlisted FG -> base division (DIV1)
        else:
            _code = ""                # WIP / raw -> 'WIP' (kept regardless of filter)
        rows.append((it, _code, dm.get(_code, "WIP")))
    return cols, rows


def t_safety_stock():
    return (["short_item", "item_number", "safe_stock"],
            [(_SHORT[fg], fg, float(s)) for fg, s in SAFETY_STOCK.items()])


def t_phantom_wip():
    return ["item_number"], [(it,) for it, m in ITEMS.items() if m["stkt"] == "0"]


def t_item_obsolete():
    # Item Obsolete F4102 (user 2026-07-08): IBSTKT 'O'/'U' at any plant -> the Run-Out "Obsolete" flag.
    return ["item_number"], [(it,) for it, m in ITEMS.items()
                             if str(m.get("stkt", "")).strip().upper() in ("O", "U")]


def t_main_wo():
    cols = ["branch_plant", "item_number", "wo_number", "complete_dt", "start_dt",
            "wo_uom", "stocking_uom", "qty_ordered"]
    rows = []
    for it, wos in WORK_ORDERS.items():
        for i, (qty, sd, cd) in enumerate(wos):
            rows.append((int(PLANT), it, _WO_NUM[(it, i)], _d(cd), _d(sd),
                         ITEMS[it]["stk"], ITEMS[it]["stk"], float(qty)))
    return cols, rows


def t_item_plant_stocking():
    # PER-PLANT stocking status (user 2026-07-03): F4102.IBSTKT by IBMCU.  Offline is single-plant,
    # so every status-0/N item's status lives at PLANT (== its sourcing plant), which is exactly
    # what Rule 1 keys on.  PKGN (stkt N) becomes always-available at PLANT -> FG007 no longer blocks
    # on it.  Add a PLANT2-only row here later to exercise the "status at B, stock at A" distinction.
    cols = ["item_number", "plant", "stocking_type", "gl_type"]
    rows = []
    for it, m in ITEMS.items():
        st = str(m.get("stkt", "")).strip().upper()
        if st in ("0", "N"):
            rows.append((it, PLANT, st, m.get("gl", "")))
    return cols, rows


# Sheet name == the optimizer's expected input (its dataframes key); "MAIN_WO"
# feeds the separate work_orders_all query.  All names <=31 chars, Excel-valid.
TABLES = {
    "MAIN_WO":              t_main_wo,
    "SALES ORDERS F4211":   t_sales_orders,
    "INV ON HAND F41021":   t_inv_on_hand_fg,
    "FG OH BY PLANT F41021": t_fg_oh_by_plant,
    "BOM F3002":            t_bom,
    "SUB_BOM F3002":        t_sub_bom,
    "COMP ON HAND F41021":  t_comp_on_hand,
    "COMP COMMITTED F3412": t_comp_committed,
    "COMP PO F4311":        t_comp_po,
    "COMP WO F4801":        t_comp_wo,
    "Forecast F3460":       t_forecast,
    "Batch Info":           t_batch_info,
    "Batch Size BA":        t_batch_ba,
    "UOM CONV F41002":      t_uom_conv,
    "WO_TIME_CONSTRAINTS":  t_wo_time_constraints,
    "Item Descriptions":    t_item_descriptions,
    "Item Costs F30026":    t_item_costs,
    "Item Lead Times F4102": t_lead_times,
    "Selling Price F4211":  t_selling_price,
    "Base Price F4106":     t_base_price,
    "F3412 WP ORDERS":      t_wp_orders,
    "Official Division":    t_official_division,
    "Safety Stock F4102":   t_safety_stock,
    "Phantom WIP F4102":    t_phantom_wip,
    "Item Plant Stocking F4102": t_item_plant_stocking,
    "Item Obsolete F4102":       t_item_obsolete,
}
SUBBOM_SHEET = "SUB_BOM F3002"


# ============================================================================
# SQL → sheet-name classifier  (recognise each query by its alias signature)
# ============================================================================
def classify(sql: str) -> str:
    s = sql.upper()
    if "SUB_COMPONENT_ITEM_NUMBER" in s:
        return SUBBOM_SHEET
    if "AS START_DT" in s and "AS WO_NUMBER" in s and "AS STOCKING_UOM" in s:
        return "MAIN_WO"
    if "SRC_F4211" in s and "AS ORDER_NUMBER" in s and "AS PROMISE_SHIP" in s:
        return "SALES ORDERS F4211"
    if "AS AVG_UNIT_PRICE" in s:
        return "Selling Price F4211"
    if "AS BASE_PRICE" in s:
        return "Base Price F4106"
    if "LIGLPT LIKE 'FG%'" in s and "AS QOH" in s and "AS PLANT" in s and "COMPONENT_ITEM_NUMBER" not in s:
        return "FG OH BY PLANT F41021"
    if "LIGLPT LIKE 'FG%'" in s and "AS QOH" in s and "COMPONENT_ITEM_NUMBER" not in s:
        return "INV ON HAND F41021"
    if "AS COMPONENT_GL_TYPE" in s and "AS ITEM_NUMBER" in s and "QUANTITY_PER_BATCH" in s:
        return "BOM F3002"
    if "AS GL_TYPE" in s and "AS LOT_STATUS" in s:
        return "COMP ON HAND F41021"
    if "AS QNTA" in s:
        return "COMP COMMITTED F3412"
    if "AS QTY_ORDERED_POUNDS" in s and "AS PO_NUMBER" in s:
        return "COMP PO F4311"
    if "AS COMP_WO_NUMBER" in s:
        return "COMP WO F4801"
    if "SRC_F3460" in s or ("AS REQUEST_DATE" in s and "AS QTY_ORDERED" in s):
        return "Forecast F3460"
    if "AS BATCH_MULT" in s and "AS BATCH_MIN" in s:
        return "Batch Info"
    if "AS UNITS_PER_BATCH" in s:
        return "Batch Size BA"
    # raw F41002 conversion set (chained UOM resolver) - matched before other F41002 aliases
    if "AS FROM_UOM" in s and "AS TO_UOM" in s and "AS CONV" in s:
        return "UOM CONV F41002"
    if "AS COMPLETION_DATE" in s and "AS WINDOW_DAYS" in s:
        return "WO_TIME_CONSTRAINTS"
    if "AS ITEM_DESCRIPTION" in s:
        return "Item Descriptions"
    if "AS COST_TYPE" in s and "AS STANDARD_COST" in s:
        return "Item Costs F30026"
    if "AS PURCHASING_LEAD_TIME" in s:
        return "Item Lead Times F4102"
    if "AS WO_COUNT" in s and "MWDCTO" in s:
        return "F3412 WP ORDERS"
    if "DIVISION_MAP" in s or "AS DIVISION_CODE" in s:
        return "Official Division"
    if "AS SAFE_STOCK" in s:
        return "Safety Stock F4102"
    if "AS PLANT" in s and "AS STOCKING_TYPE" in s and "AS GL_TYPE" in s and "IBSTKT" in s:
        return "Item Plant Stocking F4102"
    if "IBGLPT LIKE 'IP%'" in s and "IBSTKT" in s:
        return "Phantom WIP F4102"
    if ("IBSTKT" in s and "IN('O','U')" in s.replace(" ", "")
            and "IXKITL" not in s and "STOCKING_TYPE" not in s):
        return "Item Obsolete F4102"
    return "__EMPTY__"


def _subbom_parents(sql: str):
    m = re.search(r"IXKITL\)\s+IN\s*\(([^)]*)\)", sql, re.IGNORECASE)
    if not m:
        return None
    return {p.strip().strip("'").strip('"') for p in m.group(1).split(",") if p.strip()}


# ============================================================================
# EXCEL EXPORT
# ============================================================================
def build_dataframes():
    import pandas as pd
    out = {}
    for name, fn in TABLES.items():
        cols, rows = fn()
        out[name] = pd.DataFrame(rows, columns=cols)
    return out


def build_excel(path="offline_data.xlsx"):
    import pandas as pd
    dfs = build_dataframes()
    # _META stamps the build day so ExcelConnection can tell when the (absolute)
    # dates have drifted out of the horizon and the file must be regenerated.
    meta = pd.DataFrame(
        [("anchor_date",      TODAY.strftime("%Y-%m-%d")),
         ("horizon_days",     str(HORIZON_DAYS)),
         ("regen_after_days", str(REGEN_AFTER)),
         ("scale",            str(SCALE)),
         ("data_version",     DATA_VERSION),
         ("dataset_flavor",   _DATASET_FLAVOR)],
        columns=["key", "value"])
    with pd.ExcelWriter(path, engine="openpyxl") as xl:
        for name, df in dfs.items():
            df.to_excel(xl, sheet_name=name[:31], index=False)
        meta.to_excel(xl, sheet_name="_META", index=False)
    print(f"[offline_jde_stub] wrote {path}  ({len(dfs)} sheets, "
          f"{sum(len(d) for d in dfs.values())} rows; anchor {TODAY}, scale {SCALE})")
    return path


def _needs_regen(xlsx="offline_data.xlsx"):
    """(rebuild?, why) — rebuild when the file is missing, forced, or its date
    anchor has drifted >= REGEN_AFTER days (or the clock moved back), so the
    absolute dates stay inside the planning horizon as real time advances."""
    if os.environ.get("FROBOZZ_OFFLINE_FORCE_REGEN", "").strip().lower() in ("1", "true", "yes"):
        return True, "force flag set"
    if not os.path.exists(xlsx):
        return True, "file missing"
    try:
        import pandas as pd
        meta = pd.read_excel(xlsx, sheet_name="_META", dtype=object)
        kv = {str(r["key"]): str(r["value"]) for _, r in meta.iterrows()}
        anchor = date.fromisoformat(kv["anchor_date"])
    except Exception:
        return True, "no/invalid anchor (pre-regen file)"
    # a cached file built from an OLDER dataset definition must be rebuilt even if its dates are fresh
    if str(kv.get("data_version", "")) != DATA_VERSION:
        return True, f"dataset changed ({kv.get('data_version','<none>')} -> {DATA_VERSION})"
    # a cached file built for a DIFFERENT dataset flavour (legacy vs realistic-N) must be rebuilt
    # when the flag changes, even if data_version + dates are fresh (else the flag silently no-ops)
    if str(kv.get("dataset_flavor", "")) != _DATASET_FLAVOR:
        return True, f"dataset flavour changed ({kv.get('dataset_flavor','<none>')} -> {_DATASET_FLAVOR})"
    drift = (TODAY - anchor).days
    if drift < 0:
        return True, f"clock moved back ({drift}d)"
    if drift >= REGEN_AFTER:
        return True, f"stale ({drift}d >= {REGEN_AFTER}d)"
    return False, f"fresh ({drift}d old)"


# ============================================================================
# EXCEL-BACKED FAKE CONNECTOR  (the optimizer's cursor reads these sheets)
# ============================================================================
class ExcelCursor:
    def __init__(self, sheets):
        self._sheets = sheets
        self.description = []
        self._rows = []

    def execute(self, sql, *a, **k):
        import pandas as pd
        key = classify(sql if isinstance(sql, str) else str(sql))
        if key == "__EMPTY__":
            df = pd.DataFrame(columns=["x"])
        else:
            df = self._sheets.get(key, pd.DataFrame())
            if key == SUBBOM_SHEET:
                parents = _subbom_parents(sql if isinstance(sql, str) else str(sql))
                if parents is not None and "component_item_number" in df.columns:
                    df = df[df["component_item_number"].astype(str).isin(parents)]
        self.description = [(c, None, None, None, None, None, None) for c in df.columns]
        self._rows = [tuple(r) for r in df.itertuples(index=False, name=None)]
        return self

    def fetchall(self):
        return list(self._rows)

    def fetchone(self):
        return self._rows[0] if self._rows else None

    def close(self):
        pass

    def __iter__(self):
        return iter(self._rows)


class ExcelConnection:
    """Drop-in for snowflake.connector.connect(...). Reads offline_data.xlsx."""
    def __init__(self, xlsx="offline_data.xlsx"):
        import pandas as pd
        _regen, _why = _needs_regen(xlsx)
        if _regen:
            print(f"[offline_jde_stub] regenerating {xlsx} ({_why}) - re-anchoring dates to {TODAY}")
            build_excel(xlsx)
        self._sheets = pd.read_excel(xlsx, sheet_name=None, dtype=object)
        self._sheets.pop("_META", None)   # bookkeeping sheet, not a queryable table
        print(f"[offline_jde_stub] OFFLINE MODE - {len(self._sheets)} sheets from {xlsx}")

    def cursor(self):
        return ExcelCursor(self._sheets)

    def close(self):
        pass


def connect(*a, **k):
    return ExcelConnection(k.get("xlsx", "offline_data.xlsx"))


def install(xlsx="offline_data.xlsx"):
    """For the run_offline.py launcher: patch snowflake.connector so connect()
    returns the Excel-backed connection. TEST2 instead calls ExcelConnection."""
    sf = types.ModuleType("snowflake")
    sfc = types.ModuleType("snowflake.connector")
    sfc.connect = lambda *a, **k: ExcelConnection(xlsx)
    sfc.errors = types.SimpleNamespace(Error=Exception)
    sf.connector = sfc
    sys.modules["snowflake"] = sf
    sys.modules["snowflake.connector"] = sfc


if __name__ == "__main__":
    build_excel()
