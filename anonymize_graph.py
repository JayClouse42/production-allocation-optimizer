#!/usr/bin/env python
"""Anonymize a solved optimizer_graph.json for portfolio / demo use.

Every identifier (item / FG / WO / SO / PO code, node id, lot id) and every product /
component description is replaced by a generic, consistent placeholder, while topology,
quantities, feasibility and flow are preserved -- so the brain viewer and analytics run
unchanged on the result.

Passes:
  1. collect() gathers codes (from code fields, code-keyed dict keys, node.item/lot fields)
     and descriptions (from desc fields and description dicts such as bom['desc']).  Node
     ids, edge endpoints and free-text reasons are composites/text that reference those same
     codes, so they are scrubbed by run-replacement in pass 3 rather than collected directly.
  2. register_truncations() maps a truncated code shown in a node label/title (a prefix of
     that node's real item code) to the same placeholder, so it does not survive intact.
  3. xform() rewrites keys and string values:
       - an exact description             -> its typed generic (FINISHED GOOD / INTERMEDIATE / MATERIAL)
       - a whole string that is a code     -> its placeholder (handles codes containing spaces)
       - a description embedded in a reason -> its generic (substring scrub of free-text fields)
       - every remaining alphanumeric run  -> its placeholder if that run is a known code
     so codes are scrubbed inside composite ids (RAW_<code>_<lot>) and free-text too.

verify_anon.py then scans the output for any surviving original code or description.
Usage:  py anonymize_graph.py [src.json] [out.json]
"""
import json, re, sys, os, collections

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "data", "optimizer_graph.json")
OUT = sys.argv[2] if len(sys.argv) > 2 else os.path.join(HERE, "data_demo", "optimizer_graph.json")

ITEM_F = {"item", "fg", "component", "comp", "for_fg", "hopeless_comp", "limiting_comp",
          "nf_binding_comp", "nf_dialup_bind", "timing_comp", "parent_fg_wo", "specific_for",
          "lot_id", "origin_lot_id"}
WO_F = {"wo_num", "source_wo", "specific_for_wo", "from_wo", "earliest_wo"}
SO_F = {"so_num", "son"}
PO_F = {"po_num"}
DESC_F = {"desc", "for_fg_desc", "item_desc"}
CODE_KEYED = {"lambda_fg", "raw_pressure", "wip_pressure", "wo_window_pressure",
              "fg_bom", "wip_bom", "oh", "po", "wip_wos", "on_hand", "fg_econ"}
# free-text diagnostic fields that may embed a product/component description inline
FREE_TEXT = {"why", "reason", "nf_reason", "nf_zero_reason", "_supply_summary",
             "nf_source_chain", "nf_cut_reason", "label", "title"}
# controlled-vocabulary fields (status colors, categories, units, dates): pass through
# unchanged -- a value like "RED" or "SHORT" must never be mistaken for a description/code
ENUM_FIELDS = {"status", "color", "type", "source_type", "timing", "category", "fill_reason",
               "nf_action", "cover_source", "gl_type", "uom", "_got_uom", "_need_uom",
               "_individual_feas_uom", "production_date", "supply_date"}
KEEP = set(["TODAY", "NONE", "TRUE", "FALSE", "FEFO", "UORG"])

tok, desc_map, desc_hint = {}, {}, {}
ctr = collections.Counter()
_RUN = re.compile(r"[A-Za-z0-9]+")
_DESC_RE = None          # alternation of node-origin descriptions, built after collect


def _ph(kind):
    ctr[kind] += 1
    n = ctr[kind]
    return {"item": "ITM%05d" % n, "wo": str(8000000 + n),
            "so": str(9000000 + n), "po": str(7000000 + n)}.get(kind, "X%d" % n)


def add_code(kind, v):
    if v is None:
        return
    s = str(v).strip()
    if not s or s in tok or s in KEEP or not re.search(r"[A-Za-z0-9]", s):
        return
    if "_" in s:            # composite node/lot id (RAW_<code>_<lot>); scrub its inner codes,
        return              # not the whole thing, so the id keeps its structural prefix
    if len(s) < 3 or s.upper() in ("TODAY", "NONE"):
        return
    if s.isdigit() and len(s) < 6:            # short pure numbers are quantities/flags, not codes
        return
    if s.isalpha() and len(s) < 5:            # short pure-letter tokens may be words in free text
        return
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}.*", s):
        return
    tok[s] = _ph(kind)


def add_desc(v, ntype=None):
    if isinstance(v, str) and v.strip() and v.strip() not in desc_map:
        s = v.strip()
        desc_map[s] = None
        desc_hint[s] = ntype


def collect(o, key=None, ntype=None):
    if isinstance(o, dict):
        t = o.get("type", ntype)
        for k, v in o.items():
            if k in ITEM_F:
                add_code("item", v)
            elif k in WO_F:
                add_code("wo", v)
            elif k in SO_F:
                add_code("so", v)
            elif k in PO_F:
                add_code("po", v)
            elif k in DESC_F and isinstance(v, str):
                add_desc(v, t)
            elif k == "desc" and isinstance(v, dict):        # bom['desc'] = {code: description}
                for ck, cv in v.items():
                    add_code("item", ck)
                    add_desc(cv, None)
            elif k in CODE_KEYED and isinstance(v, dict):
                for ck, cv in v.items():
                    add_code("item", ck)
                    if k in ("fg_bom", "wip_bom") and isinstance(cv, dict):
                        for cc in cv:
                            add_code("item", cc)
                    collect(cv, k, t)
            else:
                collect(v, k, t)
    elif isinstance(o, list):
        for x in o:
            collect(x, key, ntype)


def register_truncations(d):
    """A node's label/title may show a *truncated* item code (a prefix of node['item']).
    Map that truncation to the same placeholder so it is scrubbed too."""
    for n in d.get("nodes", []):
        it = str(n.get("item", "")).strip()
        if not it or it not in tok:
            continue
        for f in ("label", "title"):
            val = n.get(f)
            if not isinstance(val, str):
                continue
            head = val.split("\n", 1)[0]
            for m in _RUN.finditer(head):
                t = m.group(0)
                if (len(t) >= 5 and re.search(r"[A-Za-z]", t) and t not in tok
                        and (it.startswith(t) or t.startswith(it))):
                    tok[t] = tok[it]


def assign_descs():
    per = collections.Counter()
    for s in list(desc_map.keys()):
        t = desc_hint.get(s)
        kind = ("FINISHED GOOD" if t in ("FG_WO", "SO", "FG_STOCK")
                else "INTERMEDIATE" if t == "WIP_WO" else "MATERIAL")
        per[kind] += 1
        desc_map[s] = "%s %05d" % (kind, per[kind])


def build_desc_re():
    global _DESC_RE
    # only descriptions that live on a node can be embedded in a node's reason text
    node_descs = [s for s in desc_map if desc_hint.get(s) is not None and len(s.strip()) >= 4]
    node_descs.sort(key=len, reverse=True)          # longest first so the fullest match wins
    if node_descs:
        _DESC_RE = re.compile("|".join(re.escape(s) for s in node_descs))


def xstr(s, field=None):
    if field in ENUM_FIELDS:                          # status / color / category / units / dates
        return s                                     # controlled vocabulary -- leave verbatim
    if s in desc_map:
        return desc_map[s]
    if s in tok:                                     # whole-string code (may contain spaces)
        return tok[s]
    r = s
    if field in FREE_TEXT and _DESC_RE is not None:
        r = _DESC_RE.sub(lambda m: desc_map.get(m.group(0), m.group(0)), r)
    return _RUN.sub(lambda m: tok.get(m.group(0), m.group(0)), r)


def xform(o, field=None):
    if isinstance(o, dict):
        return {(xstr(k) if isinstance(k, str) else k): xform(v, k) for k, v in o.items()}
    if isinstance(o, list):
        return [xform(x, field) for x in o]
    if isinstance(o, str):
        return xstr(o, field)
    return o


def main():
    print("loading", SRC)
    d = json.load(open(SRC, encoding="utf-8"))
    print("pass 1: collecting identifiers ...")
    collect(d)
    register_truncations(d)
    assign_descs()
    build_desc_re()
    print("  codes=%d  descriptions=%d  (node-desc scrub set built)" % (len(tok), len(desc_map)))
    print("pass 2: transforming ...")
    out = xform(d)
    # pass 3: replay the engine's 2026-07-21 FG-edge competition pass (this snapshot predates it),
    # so FG work orders show the same per-edge #rank/N-competing detail WIP work orders do.
    try:
        from enrich_competition import enrich
        _s, _r = enrich(out)
        print("pass 3: competition metrics -> %d FG edges, %d shared sources" % (_s, _r))
    except Exception as _e:
        print("  [enrich] skipped:", _e)
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w", encoding="utf-8") as f:
        json.dump(out, f)
    print("wrote", OUT, "(%.1f MB)" % (os.path.getsize(OUT) / 1e6))


if __name__ == "__main__":
    main()
