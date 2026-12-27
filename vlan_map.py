#!/usr/bin/env python3
"""
vlan_map.py - show the path of every VLAN / service on the network map

Needs lldp_map.py in the same folder. No login: it uses the results of the last lldp_map.py run.

RUN
    python "<path>\\vlan_map.py" "<VLAN list.xlsx>" "<LLDP results>" "<output.html>"
        VLAN list       columns VLAN, Description, SAP1, SAP2, BW, SheetName (= node name)
        LLDP results    the lldp_<date>_<time> folder, or the network_map.html made by lldp_map.py
        output          the page to write
    All three can be left out: Vlan_list.xlsx next to the script, the newest LLDP results, VLAN_map.html

OUTPUT      three pages that link to each other; keep them in the same folder
    Network_home.html            start page with links to everything
    VLAN_map.html            every VLAN and its path, hop by hop
    VLAN_map_network.html    the LLDP network map, with the VLANs of each node and link

HOW A VLAN IS FOLLOWED
    A SAP is a port or LAG plus a tag. LLDP tells which node is on that port. If that node has a SAP
    with the same tag on the other end of the link, the two belong together, and so on to the end.
"""
import argparse
import datetime as dt
import html
import inspect
import json
import re
import sys
from collections import Counter
from pathlib import Path

import lldp_map as lldp

HERE = Path(__file__).resolve().parent
COLUMNS = {
    "vlan": ("vlan", "service id", "service", "vlan id"),
    "desc": ("description", "service description"),
    "sap1": ("sap1", "sap 1"),
    "sap2": ("sap2", "sap 2"),
    "bw": ("bw", "bandwidth"),
    "node": ("sheetname", "router name", "node", "node name"),
}
OPERATORS = [(r"operator a", "Operator A"), (r"operator b", "Operator B")]


# --------------------------------------------------------------------------- input
def read_vlans(path):
    """Read the VLAN list. Returns rows: node, vlan, desc, saps [(port, tag)], bw."""
    from openpyxl import load_workbook
    book = load_workbook(path, read_only=True, data_only=True)
    out, seen = [], {}
    for ws in book.worksheets:
        where = None
        for cells in ws.iter_rows(values_only=True):
            text = ["" if c is None else str(c).strip() for c in cells]
            if where is None:
                low = [t.lower() for t in text]
                found = {k: next((low.index(n) for n in names if n in low), None) for k, names in COLUMNS.items()}
                if found["vlan"] is not None and found["sap1"] is not None and found["node"] is not None:
                    where = found
                continue
            rec = {k: text[i] if i is not None and i < len(text) else "" for k, i in where.items()}
            vlan = re.sub(r"\.0$", "", rec["vlan"])
            if not vlan or not rec["node"]:
                continue
            saps = []
            for s in (rec["sap1"], rec["sap2"]):
                port, _, tag = s.partition(":")
                if port and (port.lower(), tag) not in saps:
                    saps.append((port.lower(), tag))
            desc = "" if rec["desc"].lower() == "no description" else rec["desc"]
            key = (rec["node"].upper(), vlan)
            if key in seen:                     # the same service listed again on this node
                old = out[seen[key]]
                old["saps"] += [x for x in saps if x not in old["saps"]]
                old["desc"] = max(old["desc"], desc, key=len)
                old["bw"] = old["bw"] or number(rec["bw"])
                continue
            seen[key] = len(out)
            out.append(dict(node=rec["node"], vlan=vlan, desc=desc, saps=saps, bw=number(rec["bw"]), guess=False))
    book.close()
    if not out:
        sys.exit(f'{path}: no table with the headings "VLAN", "SAP1" and "SheetName" was found')
    return out


def number(text):
    try:
        return round(float(text), 1)
    except ValueError:
        return None


# --------------------------------------------------------------------------- tracing
def match_names(rows, nodes):
    """Node name in the VLAN list -> key in the LLDP topology. Short names (CNNET) match a unique longer one."""
    out, notes = {}, []
    listed = {r["node"].upper() for r in rows}
    for name in sorted({r["node"] for r in rows}):
        key = name.upper()
        if key in nodes:
            out[name] = key
            continue
        near = [k for k in nodes if k not in listed and re.match(re.escape(key) + r"[^A-Z0-9]", k)]
        if len(near) == 1:
            out[name] = near[0]
            notes.append(f"{name} in the VLAN list is taken as {nodes[near[0]]['name']}")
        else:
            out[name] = key
            notes.append(f"{name} is in the VLAN list but LLDP does not see it, so its links are not known")
    return out, notes


def trace(rows, topo):
    """Follow every VLAN from node to node. Returns circuits."""
    nodes = topo["nodes"]
    names, notes = match_names(rows, nodes)
    for r in rows:
        r["key"] = names[r["node"]]
        nodes.setdefault(r["key"], dict(name=r["node"], role="accs", region="", ip="", model="", mac="", polled=False))
    at = {}
    for i, r in enumerate(rows):
        at.setdefault(r["key"], []).append(i)

    # what is connected to each port and LAG
    ends = {}
    for l in topo["links"]:
        for a, pa, la, b, pb, lb in ((l["a"], l["pa"], l["laga"], l["b"], l["pb"], l["lagb"]),
                                     (l["b"], l["pb"], l["lagb"], l["a"], l["pa"], l["laga"])):
            for name in {pa.lower(), f"lag-{la}" if la else pa.lower()}:
                ends.setdefault((a, name), {}).setdefault(b, []).append((pa, pb, lb))

    edges, outside, stops, used = [], [], [], set()
    todo = list(range(len(rows)))
    for i in todo:                              # grows while nodes missing from the list are added
        r = rows[i]
        for port, tag in r["saps"]:
            far = ends.get((r["key"], port), {})
            if not far:
                continue
            for b, ports in far.items():
                sap = f"{port}:{tag}"
                if b not in at or all(rows[j]["guess"] for j in at[b]):
                    if nodes[b]["role"] in ("aggr", "accs"):
                        j = next((j for j in at.get(b, []) if rows[j]["vlan"] == r["vlan"]), None)
                        if j is None:           # a node that is not in the VLAN list: assume that it passes the VLAN on
                            j = len(rows)
                            rows.append(dict(node=nodes[b]["name"], key=b, vlan=r["vlan"], desc="", saps=[], bw=None, guess=True))
                            at.setdefault(b, []).append(j)
                        edges.append((i, sap, j, "", "guess"))
                    else:
                        outside.append((i, sap, nodes[b]["name"], ports[0][1]))
                    used.add((i, sap))
                    continue
                hit = None
                for j in at[b]:
                    for p2, t2 in rows[j]["saps"]:
                        direct = any(p2 == pb.lower() or (lb and p2 == f"lag-{lb}") for _, pb, lb in ports)
                        # the LAG number of a node without login is not known, so its tag decides
                        likely = not nodes[b]["polled"] and p2.startswith("lag-")
                        if t2 == tag and (direct or likely) and (hit is None or direct):
                            hit = (j, f"{p2}:{t2}")
                if hit is None:                 # the far node lists the VLAN without any SAP
                    j = next((j for j in at[b] if rows[j]["vlan"] == r["vlan"] and not rows[j]["saps"]), None)
                    hit = (j, "") if j is not None else None
                if hit:
                    edges.append((i, sap, hit[0], hit[1], "lldp"))
                    used |= {(i, sap), hit}
                else:
                    j = next((j for j in at[b] if rows[j]["vlan"] == r["vlan"]), None)
                    mine, theirs = (order_number(rows[x]["desc"]) if x is not None else "" for x in (i, j))
                    if j is None:
                        stops.append((i, sap, b, ""))
                    elif mine and theirs and mine != theirs:
                        stops.append((i, sap, b, theirs))
                    else:                       # the VLAN is there, but the list holds only two SAPs per service
                        edges.append((i, sap, j, "", "third"))
                    used.add((i, sap))
    parent = list(range(len(rows)))

    def root(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x
    links, seen = [], set()
    for i, si, j, sj, how in edges:
        key = frozenset(((i, si), (j, sj) if sj else (j, "")))
        if key not in seen and not (how == "third" and any({i, j} == {l[0], l[2]} for l in links)):
            seen.add(key)
            links.append((i, si, j, sj, how))
        parent[root(i)] = root(j)
    # one SAP only on each of two nodes with the same service number: the other half is not in the list (an SDP)
    halves = {}
    for i, r in enumerate(rows):
        if len(r["saps"]) == 1 and not r["guess"]:
            halves.setdefault(r["vlan"], []).append(i)
    for group in halves.values():
        for i, j in zip(group, group[1:]):
            if root(i) != root(j):
                links.append((i, "", j, "", "sdp"))
                parent[root(i)] = root(j)
    # nodes that list a VLAN without any SAP (management) become one entry for each VLAN
    alone, linked = {}, {x for l in links for x in (l[0], l[2])}
    for i, r in enumerate(rows):
        if not r["saps"] and i not in linked:
            j = alone.setdefault(r["vlan"], i)
            parent[root(i)] = root(j)
    groups = {}
    for i in range(len(rows)):
        groups.setdefault(root(i), []).append(i)
    return list(groups.values()), links, outside, stops, used, notes


# --------------------------------------------------------------------------- circuits
def operator(desc):
    return next((name for rule, name in OPERATORS if re.search(rule, desc, re.I)), "Other")


def order_id(desc):
    """ORD-157 ... only to find the other VLANs of the same order."""
    m = re.search(r"\b(ORD)-(\d{1,3}(?:-\d{1,2}(?=\b))?)(?!\d)", desc, re.I)
    if m:
        return f"{m.group(1).upper()}-{m.group(2)}"
    m = re.search(r"-(\d{1,3})-(ORD)\b", desc, re.I)
    return f"{m.group(2).upper()}-{m.group(1)}" if m else ""


def order_number(desc):
    return "-".join(order_id(desc).split("-")[:2])


def make_circuits(rows, topo, traced):
    groups, links, outside, stops, used, _ = traced
    nodes, out = topo["nodes"], []
    for members in groups:
        inside = {i: n for n, i in enumerate(members)}
        items = [dict(k=rows[i]["key"], vlan=rows[i]["vlan"], saps=[":".join(s) for s in rows[i]["saps"]],
                      bw=rows[i]["bw"], guess=rows[i]["guess"], desc=rows[i]["desc"]) for i in members]
        name = [nodes[x["k"]]["name"] for x in items]
        joins, ends, notes = [], [], []
        for i, si, j, sj, how in links:
            if i not in inside:
                continue
            a, b = inside[i], inside[j]
            joins.append(dict(a=a, b=b, sa=si, sb=sj, how=how))
            if how == "third":
                notes.append(f"{name[b]} lists {' and '.join(items[b]['saps'])}, but no SAP towards {name[a]}. "
                             "The list holds two SAPs per service, so a third one is probably left out.")
            elif how == "guess":
                notes.append(f"{name[b]} is not in the VLAN list. It is assumed to pass this VLAN on.")
            elif how == "sdp":
                notes.append(f"No SAP is listed between {name[a]} and {name[b]}. Both have service {items[a]['vlan']} "
                             "with one SAP each, so they are probably joined by an SDP.")
        for i, sap, far, port in outside:
            if i in inside:
                ends.append(dict(a=inside[i], sap=sap, kind="outside", name=far, port=port))
        breaks = []
        for i, sap, far, other in stops:
            if i in inside:
                far_name = nodes[far]["name"]
                ends.append(dict(a=inside[i], sap=sap, kind="break", name=far_name, k=far, port="", other=other))
                breaks.append(f"{name[inside[i]]} sends VLAN {rows[i]['vlan']} to {far_name} on {sap}, "
                              + (f"but {far_name} lists VLAN {rows[i]['vlan']} only for {other}, with no SAP towards "
                                 f"{name[inside[i]]}. Check that the VLAN is not used twice." if other else
                                 f"but the list has no VLAN {rows[i]['vlan']} on {far_name}."))
        for i in members:
            for s in rows[i]["saps"]:
                sap = ":".join(s)
                if (i, sap) not in used:
                    ends.append(dict(a=inside[i], sap=sap, kind="port", name="", port=""))
        orders = {}
        for x in items:
            if order_id(x["desc"]):
                orders.setdefault(order_number(x["desc"]), []).append(nodes[x["k"]]["name"])
        if len(orders) > 1:
            breaks.append("The nodes on this path name different orders, so check the descriptions: "
                         + "; ".join(f"{o} on {', '.join(k)}" for o, k in orders.items()) + ".")
        texts = Counter(x["desc"] for x in items if x["desc"])
        desc = max(texts, key=lambda t: (texts[t], len(t))) if texts else ""
        vlans = sorted({x["vlan"] for x in items}, key=lldp.natural)
        if not desc:
            desc = "No description" + (" and no SAP in the list" if not any(x["saps"] for x in items) else "")
        c = dict(vlan=", ".join(vlans), desc=desc, op=operator(desc), order=order_id(desc), items=items, joins=joins,
                 ends=ends, breaks=breaks, notes=list(dict.fromkeys(notes)))
        c["chains"] = chains(c, nodes)
        out.append(c)
    out.sort(key=lambda c: (lldp.natural(c["vlan"]), c["desc"]))
    return out


def chains(c, nodes):
    """The circuit as rows of boxes: the longest path first, then each branch from where it leaves."""
    near = {("n", i): [] for i in range(len(c["items"]))}
    for n, j in enumerate(c["joins"]):
        near["n", j["a"]].append((("n", j["b"]), ("j", n)))
        near["n", j["b"]].append((("n", j["a"]), ("j", n)))
    for n, e in enumerate(c["ends"]):
        near["e", n] = [(("n", e["a"]), ("e", n))]
        near["n", e["a"]].append((("e", n), ("e", n)))
    done, out = set(), []

    def farthest(start):
        back, todo = {start: None}, [start]
        for v in todo:
            for w, edge in near[v]:
                if w not in back and edge not in done:
                    back[w] = (v, edge)
                    todo.append(w)
        path, v = [todo[-1]], todo[-1]
        while back[v]:
            v, edge = back[v]
            path += [edge, v]
        return path[::-1]

    def rank(v):                                # customer side on the left, other operator on the right
        if v[0] == "e":
            return {"port": 0, "break": 2, "outside": 3}[c["ends"][v[1]]["kind"]]
        return 1 if nodes[c["items"][v[1]]["k"]]["role"] == "aggr" else 0
    seen = set()
    while True:
        fresh = [v for v in near if v not in seen]
        if not fresh:
            break
        starts = [v for v in seen if any(edge not in done for _, edge in near[v])]
        if starts:                              # a branch
            path = max((farthest(v) for v in starts), key=len)
        else:
            path = farthest(farthest(fresh[0])[-1])
            if rank(path[0]) > rank(path[-1]):
                path.reverse()
        for x in path[1::2]:
            done.add(x)
        out.append([list(x) for x in path])
        seen |= set(path[::2])
    return out


# --------------------------------------------------------------------------- LLDP results
def raw_folder(given):
    """The folder with one text file for each node."""
    if given:
        path = Path(given)
        for p in (path / "raw", path.with_name(path.stem + "_raw"), path):
            if p.is_dir() and list(p.glob("*.txt")):
                return p
        found = [p for p in path.glob("*_raw") if p.is_dir()] if path.is_dir() else []
        if not found:
            sys.exit(f"No LLDP results in {given}. Run lldp_map.py first.")
    else:
        found = [p for p in [*HERE.glob("*/raw"), *HERE.glob("*_raw")] if p.is_dir() and list(p.glob("*.txt"))]
        if not found:
            sys.exit(f"No LLDP results next to the script ({HERE}). Run lldp_map.py first.")
    # a test run with --only holds one node, so the most complete one of the newest runs is wanted
    found.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    most = max(len(list(p.glob("*.txt"))) for p in found)
    return next(p for p in found if len(list(p.glob("*.txt"))) >= most * 0.7)


def read_topology(folder, node_list):
    parsed = {}
    for path in sorted(folder.glob("*.txt")):
        text = path.read_text(encoding="utf-8", errors="replace")
        for host, lines in lldp.split_by_host(text, path.stem).items():
            node = lldp.parse_host(host, lines)
            if node["ports"] or node["table"]:
                parsed[node["name"].upper()] = node
    inventory = lldp.read_inventory(node_list) if node_list else []
    topo = lldp.build(list(parsed.values()), inventory)
    topo["parsed"] = parsed
    return topo


def base_map(plan):
    """Positions and lines of the backbone nodes and of the switches with two uplinks."""
    return plan["plain"], [dict(a=e["a"], b=e["b"], text=e["text"].replace("\n", " "), width=lldp.line_width(e))
                           for e in plan["edges"]]


# --------------------------------------------------------------------------- page
def write_home(folder, vlan_page, network_page, circuits, topo):
    """Start page: links to the maps, the IPAM and every LLDP run."""
    runs = []
    for p in [*folder.glob("*/topology.html"), *(q.with_name(q.name[:-4] + ".html") for q in folder.glob("*_raw"))]:
        if p.exists():
            m = re.search(r"(\d{4}-\d\d-\d\d)_(\d\d)(\d\d)", str(p.relative_to(folder)))
            when = f"{m[1]} {m[2]}:{m[3]}" if m else f"{dt.datetime.fromtimestamp(p.stat().st_mtime):%Y-%m-%d %H:%M}"
            runs.append(dict(href=p.relative_to(folder).as_posix(), when=when))
    runs.sort(key=lambda r: r["when"], reverse=True)
    nodes = topo["nodes"].values()
    data = dict(vlan=vlan_page, network=network_page, runs=runs, folder=folder.name, made=f"{dt.datetime.now():%d %b %Y, %H:%M}",
                vlans=len({v for c in circuits for v in c["vlan"].split(", ")}), check=sum(bool(c["breaks"]) for c in circuits),
                nodes=topo["seen"], aggr=sum(n["role"] == "aggr" for n in nodes))
    blob = json.dumps(data, ensure_ascii=True).replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
    path = folder / "Network_home.html"
    path.write_text(HOME.replace("__DATA__", blob), encoding="utf-8")
    return path


def for_network(circuits, nodes):
    """What the network map needs to know about each circuit: its nodes and the links it uses."""
    out = []
    for c in circuits:
        keys = [x["k"] for x in c["items"] if not x["guess"]]
        pairs = [(c["items"][j["a"]]["k"], c["items"][j["b"]]["k"]) for j in c["joins"]]
        for e in c["ends"]:
            if e["kind"] == "outside":
                pairs.append((c["items"][e["a"]]["k"], e["name"].upper()))
                keys.append(e["name"].upper())
        out.append(dict(v=c["vlan"], d=c["desc"], k=[k for k in dict.fromkeys(keys) if k in nodes], check=bool(c["breaks"]),
                        p=sorted({"|".join(sorted(p)) for p in pairs if p[0] in nodes and p[1] in nodes})))
    return out


def ip_records():
    """The records of ipam.py as they are now, if it is in use."""
    if not (HERE / "ipam.json").exists():
        return None
    import ipam
    return ipam.map_data(ipam.load(HERE / "ipam.json"))


def write_page(path, topo, plan, circuits, notes, title, network):
    pos, edges = base_map(plan)
    colours = lldp.region_colours(topo)
    wanted = set(pos) | {x["k"] for c in circuits for x in c["items"]} | {e["k"] for c in circuits for e in c["ends"] if "k" in e}
    nodes = {k: dict(name=n["name"], role=n["role"], polled=n["polled"], w=lldp.box_width(n["name"]), sub=n["model"] or n["ip"],
                     fill=lldp.node_fill(n, colours)) for k, n in topo["nodes"].items() if k in wanted}
    data = dict(nodes=nodes, edges=edges, pos=pos, circuits=circuits, notes=notes, network=network)
    blob = json.dumps(data, ensure_ascii=True).replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
    path.write_text(PAGE.replace("__TITLE__", html.escape(title)).replace("__DATA__", blob), encoding="utf-8")


PAGE = r"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>__TITLE__</title>
<style>
*{box-sizing:border-box}
[hidden]{display:none!important}
html,body{margin:0;height:100%;font:14px/1.45 "Segoe UI",system-ui,-apple-system,Arial,sans-serif;color:#1f2933;background:#fff}
body{display:grid;grid-template:auto minmax(0,1fr) auto/340px minmax(0,1fr);grid-template-areas:"head head" "list map" "list path"}
header{grid-area:head;display:flex;flex-wrap:wrap;gap:8px 14px;align-items:center;padding:10px 16px;border-bottom:1px solid #d5dbe1}
h1{font-size:16px;margin:0;font-weight:600}
.grow{flex:1}
button,select,input[type=search]{font:inherit;padding:6px 10px;border:1px solid #9aa5b1;border-radius:6px;background:#fff;color:inherit}
a.btn{padding:6px 12px;border:1px solid #0b4f8a;border-radius:6px;color:#0b4f8a;text-decoration:none;white-space:nowrap}
a.btn:hover{background:#e6f0f9}
.box a{color:inherit;text-decoration:none}.box a:hover{text-decoration:underline}
#path .top{display:flex;gap:12px;justify-content:space-between;align-items:flex-start}
#where{flex-wrap:wrap}#where a{color:#0b4f8a}
button{cursor:pointer}button:hover{background:#eef2f6}
:focus-visible{outline:2px solid #0b4f8a;outline-offset:1px}
nav{grid-area:list;border-right:1px solid #d5dbe1;display:flex;flex-direction:column;min-height:0}
.tools{padding:12px;display:grid;gap:8px;border-bottom:1px solid #d5dbe1}
.tools input[type=search]{width:100%}
.tools div{display:flex;gap:8px;align-items:center;justify-content:space-between}
.tools label{display:flex;gap:6px;align-items:center;cursor:pointer}
#where{background:#e6f0f9;border-radius:6px;padding:6px 10px;font-size:13px}
#where button{padding:2px 8px;margin-left:8px;font-size:12px}
#count{color:#52606d;font-size:13px;padding:8px 12px 4px}
#items{overflow:auto;flex:1;padding-bottom:8px}
.item{display:grid;grid-template-columns:62px 1fr;gap:2px 8px;width:100%;text-align:left;border:0;border-radius:0;border-bottom:1px solid #edf0f3;padding:8px 12px;font-size:12.5px;line-height:1.35}
.item b{font-size:14px;font-variant-numeric:tabular-nums}
.item span{overflow-wrap:anywhere}.item small{grid-column:2;color:#52606d;font-size:12px}
.item small.bad{color:#b03a06}
.item[aria-current=true]{background:#e6f0f9}
#map{grid-area:map;width:100%;height:100%;touch-action:none;cursor:grab;display:block;min-height:0}
#path{grid-area:path;border-top:1px solid #d5dbe1;padding:12px 16px;max-height:44vh;overflow:auto}
#path h2{font-size:15px;margin:0;overflow-wrap:anywhere}
#path p{margin:2px 0 8px;color:#52606d;font-size:13px}
#path ul{margin:8px 0 0;padding-left:18px;font-size:13px}
#path li.bad{color:#b03a06}
.chain{display:flex;flex-wrap:wrap;align-items:center;gap:8px 0;margin:8px 0}
.box{flex:none;border:1.5px solid #7b8794;border-radius:7px;padding:6px 10px;font-size:12px;line-height:1.35;background:#fff;text-align:center;max-width:220px;overflow-wrap:anywhere}
.box b{display:block;font-size:12.5px}
.box.core{color:#fff;border-color:transparent}
.box.end{border-style:solid;border-color:#cbd2d9;background:#f1f3f5}
.box.bad{border:1.5px dashed #c2410c;color:#b03a06}
.box.guess{border-style:dashed}
.wire{flex:none;display:grid;grid-template-columns:auto auto;gap:0 14px;font-size:11.5px;color:#1f2933;padding:0 5px;min-width:60px;justify-content:space-between;font-variant-numeric:tabular-nums}
.wire::after{content:"";grid-column:1/-1;border-top:3px solid #0b7fd0;margin:2px -5px 0}
.wire i{font-style:normal;min-height:17px}
.wire em{grid-column:1/-1;font-style:normal;text-align:center;color:#52606d;order:3}
.wire.soft::after{border-top-style:dotted}
.wire.bad::after{border-top:3px dashed #c2410c}
.rel{display:flex;flex-wrap:wrap;gap:6px;align-items:center;font-size:13px;margin-top:8px}
.rel button{padding:2px 9px;font-size:12.5px}
@media(max-width:820px){body{grid-template:auto auto 46vh auto/minmax(0,1fr);grid-template-areas:"head" "list" "map" "path";height:auto}nav{border-right:0;max-height:46vh}#path{max-height:none}}
</style></head><body>
<header><h1>__TITLE__</h1><span class="grow"></span>
<a class="btn" href="Network_home.html">Home</a><a class="btn" id="ihome" href="/" hidden>IPAM</a><a class="btn" id="net" target="net_network">Open network map</a><button id="clear">Show whole network</button><button id="fit">Fit</button><button id="png">Save PNG</button></header>
<nav><div class="tools">
<input type="search" id="find" placeholder="VLAN, customer, order ID, node or port" aria-label="Find VLAN, customer, order ID, node or port">
<div><select id="op" aria-label="Operator"></select><label><input type="checkbox" id="bad"> To check</label></div>
<div id="where" hidden></div></div>
<div id="count"></div><div id="items"></div></nav>
<svg id="map" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="Network map"></svg>
<section id="path" aria-live="polite"></section>
<script>
const D=__DATA__,NS="http://www.w3.org/2000/svg",BH=46,BLUE="#0b7fd0",BAD="#c2410c",FONT='"Segoe UI",system-ui,Arial,sans-serif';
const $=i=>document.getElementById(i),map=$("map");
const el=(n,a,p,t)=>{const e=document.createElementNS(NS,n);for(const k in a)e.setAttribute(k,a[k]);if(t!=null)e.textContent=t;if(p)p.append(e);return e};
const h=(n,p,t,c)=>{const e=document.createElement(n);if(t!=null)e.textContent=t;if(c)e.className=c;if(p)p.append(e);return e};
const C=D.circuits,pos=D.pos;const net=x=>encodeURIComponent(D.network)+(x?"#"+x:"");window.name="net_vlan";$("ihome").hidden=!location.protocol.startsWith("http");$("net").href=net();
let cur=null,place=null,view={x:0,y:0,k:1},root,extra={};
// ---- lookups
const pair=(a,b)=>a<b?a+"|"+b:b+"|"+a,onLink={},onNode={};
C.forEach((c,n)=>{c.n=n;c.text=[c.vlan,c.desc,...c.items.map(x=>D.nodes[x.k].name+" "+x.saps.join(" ")+" "+x.desc),...c.ends.map(e=>e.name)].join(" ").toLowerCase();
  new Set(c.items.filter(x=>!x.guess).map(x=>x.k)).forEach(k=>(onNode[k]??=[]).push(n));
  new Set([...c.joins.map(j=>pair(c.items[j.a].k,c.items[j.b].k)),...c.ends.filter(e=>e.kind==="outside").map(e=>pair(c.items[e.a].k,e.name.toUpperCase()))]).forEach(k=>(onLink[k]??=[]).push(n))});
// ---- list
const ops=[...new Set(C.map(c=>c.op))].sort((a,b)=>(a==="Other")-(b==="Other")||a.localeCompare(b));
h("option",$("op"),"All operators").value="";ops.forEach(o=>h("option",$("op"),o+" ("+C.filter(c=>c.op===o).length+")").value=o);
function list(){const q=$("find").value.trim().toLowerCase(),op=$("op").value,bad=$("bad").checked,only=place&&new Set(place.ids);
  const words=q.split(/\s+/).filter(Boolean),num=/^\d+$/.test(q);
  let r=C.filter(c=>(!op||c.op===op)&&(!bad||c.breaks.length)&&(!only||only.has(c.n))&&words.every(w=>c.text.includes(w)));
  if(num){const exact=r.filter(c=>c.vlan.split(", ").includes(q));r=[...exact,...r.filter(c=>!exact.includes(c))]}
  $("count").textContent=r.length+" of "+C.length+" circuits";const box=$("items");box.replaceChildren();
  r.forEach(c=>{const b=h("button",box,null,"item");b.setAttribute("aria-current",cur===c);h("b",b,c.vlan);h("span",b,c.desc);
    const n=new Set(c.items.map(x=>x.k)).size;h("small",b,(n<3?[...new Set(c.items.map(x=>D.nodes[x.k].name))].join(", "):n+" nodes")+(c.breaks.length?", to check":""),c.breaks.length?"bad":"");
    b.onclick=()=>select(c)});
  $("where").hidden=!place;if(place){$("where").replaceChildren(place.label);if(place.hash){const a=h("a",$("where"),"Show in network map");a.href=net(place.hash);a.target="net_network"}h("button",$("where"),"Clear").onclick=()=>{place=null;list();draw()}}
  return r}
// ---- map
function side(k){return D.nodes[k]||extra[k]}
function edgePoint(a,b,w){const dx=b[0]-a[0],dy=b[1]-a[1];if(!dx&&!dy)return a;const t=Math.min(dx?w/2/Math.abs(dx):1e9,dy?BH/2/Math.abs(dy):1e9);return[a[0]+dx*t,a[1]+dy*t]}
const ruler=document.createElement("canvas").getContext("2d");
function tag(g,x,y,text,size,col,weight){if(!text)return;ruler.font=(weight||400)+" "+size+"px "+FONT;const w=ruler.measureText(text).width+8;
  el("rect",{x:x-w/2,y:y-size*.8,width:w,height:size*1.6,rx:3,fill:"#fff"},g);el("text",{x,y:y+size*.35,"font-size":size,"text-anchor":"middle",fill:col,"font-weight":weight||400},g,text)}
function endTag(g,p,q,text){if(!text)return;const dx=q[0]-p[0],dy=q[1]-p[1],L=Math.hypot(dx,dy)||1,w=text.length*6.6+10,
  d=Math.min(L*.42,Math.min(Math.abs(dx/L)>.01?(w/2+4)/Math.abs(dx/L):1e9,Math.abs(dy/L)>.01?13/Math.abs(dy/L):1e9));tag(g,p[0]+dx/L*d,p[1]+dy/L*d,text,11.5,"#1f2933",600)}
const cross=(a,b,c,d)=>{const s=(p,q,r)=>(q[0]-p[0])*(r[1]-p[1])-(q[1]-p[1])*(r[0]-p[0]);return s(a,b,c)*s(a,b,d)<0&&s(c,d,a)*s(c,d,b)<0};
// nodes that are not on the base map get a free spot beside the node they hang on
function spots(c){const at={},W=k=>side(k).w,wire=[];extra={};
  c.items.forEach(x=>{if(pos[x.k])at[x.k]=pos[x.k]});
  const room=(a,b)=>(a.length+b.length)*6.6+34,need=c.joins.map(j=>[c.items[j.a].k,c.items[j.b].k,room(j.sa,j.sb)]);
  c.ends.forEach((e,i)=>{if(e.kind==="port")return;const k=e.k||"end"+i;e.key=k;if(!D.nodes[k])extra[k]={name:e.name,role:"other",fill:"#f1f3f5",w:Math.max(150,8.2*e.name.length+26),sub:"outside the nodes that were read"};
    if(pos[k])at[k]=pos[k];need.push([c.items[e.a].k,k,room(e.sap,e.port)])});
  if(!Object.keys(at).length&&c.joins.length)at[c.items[0].k]=[-400,-200];
  need.forEach(([a,b])=>{if(at[a]&&at[b])wire.push([at[a],at[b]])});
  for(let go=true;go;){go=false;for(const[a,b,lab]of need){const[hub,leaf]=at[a]&&!at[b]?[a,b]:at[b]&&!at[a]?[b,a]:[];if(!hub)continue;let best=null;
    for(const r of[150,190,230,280,340,430,540])for(let n=0;n<24;n++){const t=n*Math.PI/12,p=[at[hub][0]+Math.cos(t)*r*1.35,at[hub][1]+Math.sin(t)*r*.72];let cost=r*.12;const u0=edgePoint(at[hub],p,W(hub)),v0=edgePoint(p,at[hub],W(leaf)),gx=Math.abs(u0[0]-v0[0]),gy=Math.abs(u0[1]-v0[1]);if(gx<lab&&gy<52)cost+=Math.min(lab-gx,(52-gy)*3);
      const all={...pos,...at};for(const k in all){const ox=(W(k)+W(leaf))/2+26-Math.abs(all[k][0]-p[0]),oy=BH+24-Math.abs(all[k][1]-p[1]);if(ox>0&&oy>0)cost+=400;
        if(k!==hub){const dx=p[0]-at[hub][0],dy=p[1]-at[hub][1],u=((all[k][0]-at[hub][0])*dx+(all[k][1]-at[hub][1])*dy)/(dx*dx+dy*dy);if(u>0&&u<1&&Math.abs(at[hub][0]+u*dx-all[k][0])<W(k)/2+6&&Math.abs(at[hub][1]+u*dy-all[k][1])<BH/2+6)cost+=160}}
      wire.forEach(([u,v])=>{if(cross(at[hub],p,u,v))cost+=90});
      D.edges.forEach(e=>{if(cross(at[hub],p,pos[e.a],pos[e.b]))cost+=14});
      if(wire.some(([u,v])=>(u===at[hub]||v===at[hub])&&(()=>{const o=u===at[hub]?v:u,A=Math.atan2(o[1]-at[hub][1],o[0]-at[hub][0]),B=Math.atan2(p[1]-at[hub][1],p[0]-at[hub][0]);return Math.abs(Math.atan2(Math.sin(A-B),Math.cos(A-B)))<.45})()))cost+=70;
      if(!best||cost<best[0])best=[cost,p]}
    at[leaf]=best[1];wire.push([at[hub],best[1]]);go=true}}
  return at}
function box(g,k,p,o){const n=side(k),dark=n.role==="aggr"&&!o.plain,b=el("g",{opacity:o.dim?.22:1,style:D.nodes[k]?"cursor:pointer":""},g);
  el("rect",{x:p[0]-n.w/2,y:p[1]-BH/2,width:n.w,height:BH,rx:7,fill:o.bad?"#fff":n.fill,stroke:o.bad?BAD:o.on?BLUE:dark?"none":"#7b8794","stroke-width":o.on?3:1.5,...(o.bad||o.guess?{"stroke-dasharray":"6 4",stroke:o.bad?BAD:"#1f2933"}:{})},b);
  const ink=o.bad?"#b03a06":dark?"#fff":"#1f2933",sub=o.sub??n.sub;
  el("text",{x:p[0],y:p[1]+(sub?-2:5),"text-anchor":"middle","font-size":13,"font-weight":600,fill:ink},b,n.name);
  if(sub)el("text",{x:p[0],y:p[1]+14,"text-anchor":"middle","font-size":10.5,fill:ink},b,sub);
  if(D.nodes[k])b.addEventListener("click",ev=>{ev.stopPropagation();if(moved)return;show("VLANs on "+n.name,onNode[k]||[],"node="+encodeURIComponent(k))})}
function draw(){map.replaceChildren();root=el("g",{"font-family":FONT},map);move();const lines=el("g",{},root),boxes=el("g",{},root),tags=el("g",{"pointer-events":"none"},root);
  const at=cur?spots(cur):{},faint=!!cur;
  for(const e of D.edges){const a=pos[e.a],b=pos[e.b],p=edgePoint(a,b,side(e.a).w),q=edgePoint(b,a,side(e.b).w),ids=onLink[pair(e.a,e.b)]||[];
    const g=el("g",{opacity:faint?.18:1,style:"cursor:pointer"},lines);el("line",{x1:p[0],y1:p[1],x2:q[0],y2:q[1],stroke:"transparent","stroke-width":18},g);
    el("line",{x1:p[0],y1:p[1],x2:q[0],y2:q[1],stroke:"#52606d","stroke-width":e.width},g);
    g.addEventListener("click",ev=>{ev.stopPropagation();if(!moved)show("VLANs on the link "+side(e.a).name+" \u2013 "+side(e.b).name,ids,"link="+encodeURIComponent(pair(e.a,e.b)))});
    if(!faint)tag(tags,(p[0]+q[0])/2,(p[1]+q[1])/2,ids.length+(ids.length===1?" VLAN":" VLANs"),11,"#1f2933",600)}
  for(const k in pos)if(!at[k])box(boxes,k,pos[k],{dim:faint,sub:faint?undefined:onNode[k]?onNode[k].length+" VLANs":"not in the VLAN list"});
  if(cur){const c=cur,wire=(ka,kb,sa,sb,style)=>{const a=at[ka],b=at[kb];if(!a||!b||ka===kb)return;const p=edgePoint(a,b,side(ka).w),q=edgePoint(b,a,side(kb).w);
      el("line",{x1:p[0],y1:p[1],x2:q[0],y2:q[1],stroke:style==="break"?BAD:BLUE,"stroke-width":5,"stroke-linecap":style==="lldp"?"butt":"round",...(style==="break"?{"stroke-dasharray":"10 8"}:style==="lldp"?{}:{"stroke-dasharray":"1 9"})},lines);endTag(tags,p,q,sa);endTag(tags,q,p,sb)};
    c.joins.forEach(j=>wire(c.items[j.a].k,c.items[j.b].k,j.sa,j.sb,j.how));
    c.ends.forEach(e=>{if(e.key)wire(c.items[e.a].k,e.key,e.sap,e.port,e.kind==="break"?"break":"lldp")});
    const guess=new Set(c.items.filter(x=>x.guess).map(x=>x.k)),bad=new Set(c.ends.filter(e=>e.kind==="break").map(e=>e.key));
    for(const k in at)box(boxes,k,at[k],{on:true,guess:guess.has(k),bad:bad.has(k)&&!c.items.some(x=>x.k===k)});return at}
}
function move(){root.setAttribute("transform",`translate(${view.x} ${view.y}) scale(${view.k})`)}
function fit(all){const r=map.getBoundingClientRect();let b=root.getBBox();
  if(cur&&all!==true){const at=spots(cur),v=Object.entries(at);if(v.length){const x=v.map(([k,p])=>[p[0]-side(k).w/2,p[0]+side(k).w/2]).flat(),y=v.map(([,p])=>[p[1]-BH/2,p[1]+BH/2]).flat();
    b={x:Math.min(...x)-60,y:Math.min(...y)-50,width:Math.max(...x)-Math.min(...x)+120,height:Math.max(...y)-Math.min(...y)+100}}}
  view.k=Math.min(1.15,r.width/(b.width+30),r.height/(b.height+30));view.x=(r.width-b.width*view.k)/2-b.x*view.k;view.y=(r.height-b.height*view.k)/2-b.y*view.k;move()}
let moved=false;
map.addEventListener("pointerdown",ev=>{const s=[ev.clientX-view.x,ev.clientY-view.y],o=[ev.clientX,ev.clientY];moved=false;
  const mv=e=>{if(Math.hypot(e.clientX-o[0],e.clientY-o[1])>4)moved=true;if(moved){view.x=e.clientX-s[0];view.y=e.clientY-s[1];move()}};
  const up=()=>{removeEventListener("pointermove",mv);removeEventListener("pointerup",up)};addEventListener("pointermove",mv);addEventListener("pointerup",up)});
map.addEventListener("wheel",ev=>{ev.preventDefault();const r=map.getBoundingClientRect(),x=ev.clientX-r.left,y=ev.clientY-r.top,k=Math.min(4,Math.max(.05,view.k*Math.exp(-ev.deltaY*.0014)));
  view.x=x-(x-view.x)*k/view.k;view.y=y-(y-view.y)*k/view.k;view.k=k;move()},{passive:false});
// ---- path below the map
function chain(c,row,first){const w=h("div",$("path"),null,"chain");row.forEach((s,i)=>{const[t,n]=s;
  if(i%2===0){if(t==="n"){const x=c.items[n],N=D.nodes[x.k],b=h("div",w,null,"box"+(N.role==="aggr"?" core":"")+(x.guess?" guess":""));if(N.role==="aggr")b.style.background=N.fill;const a=h("a",h("b",b),N.name);a.href=net("node="+encodeURIComponent(x.k));a.target="net_network";a.title="Show in the network map";
      h("span",b,x.guess?"not in the VLAN list":x.bw!=null?"BW "+x.bw+" Mbps":x.saps.length?"":"no SAP listed")}
    else{const e=c.ends[n],b=h("div",w,null,"box "+(e.kind==="break"?"bad":"end"));h("b",b,e.kind==="port"?"Port "+e.sap.split(":")[0]:e.name);h("span",b,e.kind==="port"?(D.nodes[c.items[e.a].k].polled?"no LLDP neighbour":"neighbour not known"):e.kind==="break"?(e.other?"VLAN is "+e.other+" here":"VLAN missing here"):e.port||"other side")}return}
  const left=row[i-1],b=h("div",w,null,"wire");let sa,sb,note="";
  if(t==="j"){const j=c.joins[n],fw=left[0]==="n"&&left[1]===j.a;sa=fw?j.sa:j.sb;sb=fw?j.sb:j.sa;if(j.how!=="lldp"){b.classList.add("soft");note="assumed"}}
  else{const e=c.ends[n];if(e.kind==="break")b.classList.add("bad");const fw=left[0]==="n";sa=fw?e.sap:"";sb=fw?"":e.sap}
  h("i",b,sa);h("i",b,sb);if(note)h("em",b,note)})}
function details(){const p=$("path");p.replaceChildren();p.scrollTop=0;
  if(!cur){h("h2",p,"Pick a VLAN on the left to see its path");h("p",p,"Or click a node or a line on the map to list the VLANs that use it. The number on each line is how many VLANs cross it.");
    if(D.notes.length){const u=h("ul",p);D.notes.forEach(n=>h("li",u,n))}return}
  const c=cur,top=h("div",p,null,"top");h("h2",top,"VLAN "+c.vlan+": "+c.desc);const go=h("a",top,"Show path in network map","btn");go.href=net("circuit="+c.n);go.target="net_network";const n=new Set(c.items.map(x=>x.k)).size;
  const mgmt=!c.joins.length&&!c.ends.length;h("p",p,c.op+", "+n+(n===1?" node":" nodes")+(mgmt?". The list gives no SAP for this VLAN, so no path can be drawn.":""));
  if(mgmt)h("p",p,c.items.map(x=>D.nodes[x.k].name).join(", "));else c.chains.forEach((r,i)=>{if(i===1)h("p",p,c.chains.length>2?"Branches":"Branch");chain(c,r)});
  if(c.breaks.length||c.notes.length){const u=h("ul",p);c.breaks.forEach(t=>h("li",u,t,"bad"));c.notes.forEach(t=>h("li",u,t))}
  const rel=C.filter(x=>x!==c&&((c.order&&x.order===c.order)||x.vlan===c.vlan));
  if(rel.length){const same=rel.filter(x=>c.order&&x.order===c.order),dup=rel.filter(x=>!same.includes(x));
    [[same,"Other VLANs of "+c.order+":"],[dup,"VLAN "+c.vlan+" is also used by:"]].forEach(([l,t])=>{if(!l.length)return;const d=h("div",p,null,"rel");h("span",d,t);
      l.slice(0,14).forEach(x=>{const b=h("button",d,t.startsWith("Other")?x.vlan:x.desc.slice(0,60));b.title=x.desc;b.onclick=()=>select(x)})})}}
function select(c){cur=c;list();details();draw();fit()}
function show(label,ids,hash){place={label,ids,hash};cur=null;$("find").value="";$("op").value="";$("bad").checked=false;list();details();draw();$("items").scrollTop=0}
$("find").oninput=()=>list();$("op").onchange=list;$("bad").onchange=list;
$("find").onkeydown=e=>{if(e.key==="Enter"){const r=list();if(r.length)select(r[0])}};
$("clear").onclick=()=>{cur=null;place=null;list();details();draw();fit()};$("fit").onclick=()=>fit();
$("png").onclick=()=>{const b=root.getBBox(),c=map.cloneNode(true),m=24;c.firstChild.removeAttribute("transform");c.setAttribute("viewBox",[b.x-m,b.y-m,b.width+2*m,b.height+2*m].join(" "));
  c.setAttribute("width",b.width+2*m);c.setAttribute("height",b.height+2*m);c.prepend(el("rect",{x:b.x-m,y:b.y-m,width:b.width+2*m,height:b.height+2*m,fill:"#fff"}));
  const i=new Image(),k=Math.min(2,10000/Math.max(b.width,b.height));i.onload=()=>{const v=document.createElement("canvas");v.width=(b.width+2*m)*k;v.height=(b.height+2*m)*k;v.getContext("2d").drawImage(i,0,0,v.width,v.height);
    v.toBlob(x=>{const a=document.createElement("a");a.href=URL.createObjectURL(x);a.download=cur?"VLAN_"+cur.vlan.replace(/\W+/g,"_")+".png":"VLAN_map.png";a.click();setTimeout(()=>URL.revokeObjectURL(a.href),5000)})};
  i.src="data:image/svg+xml;charset=utf-8,"+encodeURIComponent(new XMLSerializer().serializeToString(c))};
// links from the network map: #node=, #link=, #circuit=
function arrive(){const m=/^#(node|link|circuit)=(.*)$/.exec(location.hash);if(!m)return;const x=decodeURIComponent(m[2]),name=k=>side(k)?side(k).name:k;
  $("find").value="";$("op").value="";$("bad").checked=false;
  if(m[1]==="circuit"){if(C[+x]){place=null;select(C[+x]);const b=document.querySelector(".item[aria-current=true]");if(b)b.scrollIntoView({block:"center"})}}
  else if(m[1]==="node")show("VLANs on "+name(x),onNode[x]||C.filter(c=>c.ends.some(e=>e.name.toUpperCase()===x)).map(c=>c.n),"node="+encodeURIComponent(x));
  else show("VLANs on the link "+x.split("|").map(name).join(" \u2013 "),onLink[x]||[],"link="+encodeURIComponent(x));
  if(m[1]!=="circuit")fit();try{history.replaceState(null,"",location.pathname)}catch(e){}}
addEventListener("resize",()=>fit());list();details();draw();fit();arrive();addEventListener("hashchange",arrive);
</script></body></html>
"""

HOME = r"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Network</title>
<style>
*{box-sizing:border-box}
[hidden]{display:none!important}
body{margin:0;font:15px/1.5 "Segoe UI",system-ui,-apple-system,Arial,sans-serif;color:#1f2933;background:#fff}
main{max-width:860px;margin:0 auto;padding:40px 24px 56px}
h1{font-size:26px;font-weight:600;margin:0}
.made{color:#52606d;margin:2px 0 26px}
.go{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:2px 20px;align-items:center;padding:18px 20px;border:1px solid #d5dbe1;border-left:6px solid #0b4f8a;border-radius:8px;margin-bottom:12px;color:inherit;text-decoration:none}
.go:hover{background:#f0f6fb;border-color:#0b4f8a}
.go b{font-size:18px;font-weight:600;color:#0b4f8a}
.go span{color:#52606d}
.go i{grid-column:2;grid-row:1/3;font-style:normal;color:#1f2933;text-align:right;font-variant-numeric:tabular-nums}
.go.ip{border-left-color:#1b7f5c}.go.ip b{color:#1b7f5c}
.go.ip:hover{background:#eef7f3;border-color:#1b7f5c}
a:focus-visible{outline:2px solid #0b4f8a;outline-offset:2px}
h2{font-size:16px;font-weight:600;margin:32px 0 8px}
p{margin:0 0 10px;color:#52606d;max-width:68ch}
ul{margin:0;padding-left:20px}li{margin:3px 0}li a{color:#0b4f8a}
table{border-collapse:collapse;width:100%}
td{padding:8px 14px 8px 0;border-bottom:1px solid #e4e8ec;vertical-align:top}
td:first-child{white-space:nowrap;color:#52606d;width:1%}
code{font:13px/1.5 Consolas,ui-monospace,Menlo,monospace;overflow-wrap:anywhere;user-select:all}
.note{font-size:13.5px;margin:-4px 0 12px 26px}
@media(max-width:560px){main{padding:24px 16px}.go{grid-template-columns:1fr}.go i{grid-column:1;grid-row:auto;text-align:left}td{display:block;border:0;padding:4px 0}td:last-child{border-bottom:1px solid #e4e8ec;padding-bottom:10px}}
</style></head><body><main>
<h1>Network</h1><p class="made" id="made"></p>
<nav aria-label="Pages">
<a class="go" id="network"><b>Network map</b><span>LLDP links, ports, LAGs and speeds</span><i id="n1"></i></a>
<a class="go" id="vlan"><b>VLAN map</b><span>Path of every VLAN, hop by hop</span><i id="n2"></i></a>
<a class="go ip" id="ipam"><b>IPAM</b><span>P2P and node IPs, assign the next free one</span><i id="n3"></i></a>
</nav>
<p class="note" id="start">The IPAM opens only while <code>ipam.py</code> is running. The command is below.</p>
<section id="old"><h2>LLDP runs</h2><p>The plain map of each run, without VLANs and IPs.</p><ul id="runs"></ul></section>
<h2>Update the pages</h2><p>Run in a terminal. The first command does all the steps; the others are the single steps.</p>
<table id="cmd"></table>
</main><script>
const D=__DATA__,$=i=>document.getElementById(i),web=location.protocol.startsWith("http"),IPAM="http://127.0.0.1:8765/";window.name="net_home";
$("made").textContent="Updated "+D.made;
$("network").href=encodeURIComponent(D.network);$("vlan").href=encodeURIComponent(D.vlan);$("ipam").href=web?"/":IPAM;
$("network").target="net_network";$("vlan").target="net_vlan";$("ipam").target="net_ipam";
$("n1").textContent=D.aggr+" AGGR, "+D.nodes+" nodes in all";$("n2").textContent=D.vlans+" VLANs, "+D.check+" circuits to check";
const on=()=>{$("n3").textContent="Running now";$("start").hidden=true};
if(web)on();else fetch(IPAM+"api/hello",{mode:"no-cors"}).then(on).catch(()=>{});
D.runs.forEach(r=>{const l=document.createElement("li"),a=document.createElement("a");a.href=r.href.split("/").map(encodeURIComponent).join("/");a.textContent=r.when;l.append(a);$("runs").append(l)});$("old").hidden=!D.runs.length;
[["Everything in one go","run_all.py"],["Read the network","lldp_map.py"],["Make the maps","vlan_map.py"],["Open the IPAM","ipam.py"]].forEach(([t,f])=>{const r=$("cmd").insertRow();r.insertCell().textContent=t;const c=document.createElement("code");c.textContent='python "'+D.folder+"\\"+f+'"';r.insertCell().append(c)});
</script></body></html>
"""


def main():
    ap = argparse.ArgumentParser(description="Show the path of every VLAN on the network map")
    ap.add_argument("vlans", nargs="?", help="VLAN list (.xlsx)")
    ap.add_argument("lldp", nargs="?", help="results of lldp_map.py")
    ap.add_argument("output", nargs="?", help="page to write (.html)")
    ap.add_argument("--nodes", help="node list (default: nodes.csv next to the script)")
    ap.add_argument("--title", default="VLAN map")
    args = ap.parse_args()
    if "ipam" not in inspect.signature(lldp.write_html).parameters:
        sys.exit("lldp_map.py is an older version. Replace it with the one that came with this vlan_map.py.")
    source, results, output = ((x or "").strip().rstrip('"') for x in (args.vlans, args.lldp, args.output))
    if not source:
        near = sorted(p for p in HERE.glob("*.xlsx") if re.search("vlan", p.name, re.I) and not p.name.startswith("~$"))
        if not near:
            sys.exit(f"No VLAN list (*vlan*.xlsx) next to the script ({HERE}).")
        source = near[0]
    source = Path(source)
    if not source.exists():
        sys.exit(f"VLAN list not found: {source}")
    folder = raw_folder(results)
    rows = read_vlans(source)
    print(f"VLAN list    {source.name}: {len({r['vlan'] for r in rows})} VLANs on {len({r['node'] for r in rows})} nodes")
    topo = read_topology(folder, lldp.find_node_list(args.nodes))
    print(f"LLDP results {folder}: {sum(n['polled'] for n in topo['nodes'].values())} nodes")
    if not topo["links"]:
        sys.exit("The LLDP results hold no links.")
    print("Drawing ...")
    plan = lldp.place(topo)
    before = dict(topo, nodes=dict(topo["nodes"]), seen=len(topo["nodes"]))
    traced = trace(rows, topo)
    circuits = make_circuits(rows, topo, traced)
    out = Path(output) if output else HERE / "VLAN_map.html"
    if out.suffix.lower() not in (".html", ".htm"):
        out = out / "VLAN_map.html"
    out.parent.mkdir(parents=True, exist_ok=True)
    network = out.with_name(f"{out.stem}_network{out.suffix}")
    day = f"{dt.datetime.now():%d %b %Y}"
    book = next((p for p in (folder.parent / "links.xlsx", folder.parent / f"{folder.name[:-4]}.xlsx") if p.exists()), None)
    lldp.write_html(network, before, plan, f"Network map \u2013 {day}", book.name if book else "",
                    dict(page=out.name, circuits=for_network(circuits, before["nodes"])), ip_records())
    before["nodes"].update({k: n for k, n in topo["nodes"].items() if k not in before["nodes"]})
    write_page(out, before, plan, circuits, traced[5], f"{args.title} \u2013 {day}", network.name)
    for note in traced[5]:
        print("  note       " + note)
    broken = sum(bool(c["breaks"]) for c in circuits)
    print(f"\n{len(circuits)} circuits traced, {broken} to check")
    home = write_home(out.parent.resolve(), out.name, network.name, circuits, before)
    print(f"Open {home}")


if __name__ == "__main__":
    main()
