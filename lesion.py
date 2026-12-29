#!/usr/bin/env python
"""Lesion / robustness CLI.

    py lesion.py "LINER DARK BLU"      # knock out a supplier, show the damage
    py lesion.py 8410100561            # ...by item code
    py lesion.py --rank                # rank the biggest single points of failure
    py lesion.py --rank 30             # ...top 30

Reads a COPY of the solved graph (data/optimizer_graph.json) plus, if present,
output/community_map.json (for module attribution). Writes nothing but the console.
"""
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from brain import loader, lesion as L  # noqa: E402


def _load_community_map():
    p = os.path.join(HERE, "output", "community_map.json")
    if os.path.exists(p):
        try:
            return json.load(open(p, encoding="utf-8"))
        except Exception:
            return None
    return None


def main(argv):
    json_path = os.path.join(HERE, "data", "optimizer_graph.json")
    args = argv[1:]
    if not args:
        print(__doc__)
        return 0
    if not os.path.exists(json_path):
        print(f"[ERROR] {json_path} not found.")
        return 2

    print(f"Loading {json_path} ...")
    data = loader.load_json(json_path)
    cm = _load_community_map()

    if args[0] in ("--rank", "-r"):
        top_n = int(args[1]) if len(args) > 1 and args[1].isdigit() else 20
        print(f"\nMOST FRAGILE SUPPLIERS (single points of failure, by lost sales value)")
        print("=" * 72)
        rows = L.rank_fragility(data, cm, top_n=top_n)
        if not rows:
            print("  (no sole-source ingredient kills any FG — network is robust here)")
        for i, r in enumerate(rows, 1):
            print(f"{i:>2}. {r['supplier']}")
            print(f"      kills {r['fg_killed']} FG WOs · {r['cases_lost']:,.0f} cases · "
                  f"${r['value_lost']:,.0f} · module: {r['top_module'] or '-'}")
        return 0

    query = " ".join(args)
    targets = L.resolve_targets(data, query)
    if not targets:
        print(f"\nNo supplier matched '{query}'. Try an exact item code or a name prefix "
              f"(e.g. \"LINER DARK BLU\").")
        return 1

    r = L.lesion(data, targets, cm)
    print("\n" + "=" * 72)
    print(f"LESION: removed {len(r['removed'])} supplier(s):")
    for lab in r["removed"]:
        print(f"   - {lab}")
    print("-" * 72)
    print(f"  work orders killed : {r['fg_work_orders_killed']} FG  +  "
          f"{r['wip_work_orders_killed']} WIP")
    print(f"  FG cases lost      : {r['lost_fg_cases']:,.0f}")
    print(f"  sales value lost   : ${r['lost_sales_value']:,.0f}")
    if r["module_collapse"]:
        print("  modules hit:")
        for m in r["module_collapse"]:
            print(f"      module {m['module']}: {m['killed']} WOs down"
                  f"{('  (' + m['top_bottleneck'] + ')') if m['top_bottleneck'] else ''}")
    if r["top_products_lost"]:
        print("  top products lost (by $):")
        for p in r["top_products_lost"][:15]:
            print(f"      {p['label']}  —  {p['cases']:,.0f} cs  ${p['value']:,.0f}")
    print("=" * 72)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
