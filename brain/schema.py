"""Schema of Frobozz `optimizer_graph.json` (read-only understanding).

Derived by inspecting a live solved graph. Nothing here mutates the source graph.

Top-level keys observed:
    meta, nodes, edges, pressure_map, filters, bom,
    inventory_timeline, always_available, running_total, fg_econ

NODES  (data["nodes"], list of dicts, keyed by "id")
    type in {RAW, GHOST_WIP, WIP_WO, FG_WO, SO, FG_STOCK}
      RAW / GHOST_WIP : supply pools / ingredients that FEED work orders.
                        RAW carries `pressure` (the solver's scarcity / shadow-price
                        signal), `oh`, `po_qty`, `item`, `uom`, `desc`, `status`.
      WIP_WO / FG_WO  : work orders that CONSUME supply. Carry `qty_planned`,
                        `qty_feasible`, `feas_pct`, `limiting_comp`, `comp_diag`,
                        `fill_reason`, `pressure`. A WIP_WO is *also* a supply to the
                        FG_WOs it feeds (WIP_TO_FG edges).
      SO              : customer demand (sales orders). `qty`, `filled_qty`, `covered`.
      FG_STOCK        : finished-good on-hand pool feeding SOs.

EDGES  (data["edges"], list of dicts with "source"/"target" node ids)
    Directed SUPPLY -> CONSUMER (and CONSUMER -> STOCK -> SO downstream).
    Competition-relevant fields:
      need_lbs / _need_qty        : how much the consumer needed on this edge
      nf_got_lbs / _got_lbs       : how much it actually received
      competed (bool)             : supply existed but a higher-pressure WO took it
      _pool_total_lbs             : size of the shared pool this edge draws from
      _avail_remaining_lbs        : pool left after higher-ranked draws (diminishing)
      _draw_rank                  : this consumer's priority rank on the shared pool
      component                   : the item id being supplied
"""

# ---- node type groupings -------------------------------------------------
NODE_TYPES     = {"RAW", "GHOST_WIP", "WIP_WO", "FG_WO", "SO", "FG_STOCK"}
SUPPLY_TYPES   = {"RAW", "GHOST_WIP"}     # pure supply pools
CONSUMER_TYPES = {"WIP_WO", "FG_WO"}      # work orders that contend for supply
DEMAND_TYPES   = {"SO"}
STOCK_TYPES    = {"FG_STOCK"}

# A WIP_WO acts as supply to FG_WOs, so anything that is the SOURCE of an edge whose
# TARGET is a CONSUMER is treated as a "supplier" for competition purposes.

# ---- field names ---------------------------------------------------------
PRESSURE_FIELD = "pressure"

EDGE_NEED_FIELDS = ("need_lbs", "_need_qty")
EDGE_GOT_FIELDS  = ("nf_got_lbs", "_got_lbs")
EDGE_COMPETED    = "competed"
EDGE_POOL        = "_pool_total_lbs"
EDGE_AVAIL_REMAIN = "_avail_remaining_lbs"
EDGE_COMPONENT   = "component"


def num(v, default=0.0):
    """Coerce a possibly-None / string field to float."""
    if v is None:
        return default
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def edge_need(e):
    for f in EDGE_NEED_FIELDS:
        if e.get(f) is not None:
            return num(e[f])
    return 0.0


def edge_got(e):
    for f in EDGE_GOT_FIELDS:
        if e.get(f) is not None:
            return num(e[f])
    return 0.0


def node_label(n):
    """Short human label for a node, for reports."""
    t = n.get("type", "?")
    if t in ("FG_WO",):
        return f"[FG] {n.get('desc') or n.get('fg') or n.get('id')} (WO {n.get('wo_num')})"
    if t in ("WIP_WO",):
        return f"[WIP] {n.get('desc') or n.get('item') or n.get('id')} (WO {n.get('wo_num')})"
    if t in ("RAW", "GHOST_WIP"):
        return f"[{t}] {n.get('desc') or n.get('item') or n.get('id')}"
    return f"[{t}] {n.get('desc') or n.get('id')}"


def slim(n):
    """A compact, report-friendly view of a node (no huge nested diagnostics)."""
    return {
        "id": n.get("id"),
        "type": n.get("type"),
        "desc": n.get("desc"),
        "label": node_label(n),
        "item": n.get("item"),
        "fg": n.get("fg"),
        "wo_num": n.get("wo_num"),
        "status": n.get("status"),
        "pressure": num(n.get(PRESSURE_FIELD)),
        "feas_pct": None if n.get("feas_pct") is None else num(n.get("feas_pct")),
    }
