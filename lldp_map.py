#!/usr/bin/env python3
"""
lldp_map.py - draw the network from the LLDP tables of Nokia SR OS nodes
             (7250 IXR, 7750 SR, 7210 SAS; classic CLI and MD-CLI)

INSTALL (once)
    pip install netmiko openpyxl

RUN
    python "<path>\\lldp_map.py" "<node list>" "<output>"
        node list   the file, or the folder that holds nodes.csv / nodes.xlsx / nodes.txt
        output      a folder, or a file name such as "...\\network_map.html" (the .drawio and .xlsx get the same name)
    Both can be left out:
    python lldp_map.py                      log in to every node in nodes.csv (asks the password once)
    python lldp_map.py --user admin         same, with the user name given
    python lldp_map.py --only NOR      only nodes whose name contains this text (good first test)
    python lldp_map.py --from-logs FOLDER   no login: read saved PuTTY / SecureCRT logs (.txt / .log)

NODE LIST   nodes.csv, nodes.xlsx or nodes.txt next to the script, with the IP plan table as it is:
                IP Address | Subnet Mask | Status | Router Name | MAC Address
            Rows with status "Available" or without a router name are skipped. A "Region" column is
            optional; without it the region comes from the name (REGION_RULES below).
            Every node listed is drawn as a backbone node, whatever its name.

OUTPUT      folder lldp_<date>_<time>, next to the script
    topology.html      interactive map: drag, zoom, search, click for ports, save as PNG / SVG
    topology.drawio    editable drawing, page 1 = all nodes, page 2 = backbone only
    links.xlsx         Links, Nodes, and a Check sheet (missing LLDP, one-sided links, failed logins)
    raw/               what each node answered; can be used again with --from-logs

The script sends only the "show" commands listed below, plus the "environment" commands that
switch off paging for its own session. It never enters configuration mode.
The password is asked once at every start, used for all nodes, and kept in memory only.
"""
import argparse
import csv
import datetime as dt
import getpass
import html
import json
import math
import random
import re
import socket
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

# --------------------------------------------------------------------------- settings
AGGR_PATTERN = r"\.AGGR\."      # system names that belong to the backbone
ACCS_PATTERN = r"\.ACCS\."      # customer / access switches
REGION_RULES = [                # only for the colour of the backbone nodes
    (r"^C", "Central"),
    (r"^W", "West"),
    (r"^E", "East"),
]
SSH_USER = ""                   # put the program's user name here, and only the password is asked
HERE = Path(__file__).resolve().parent      # node list and results stay next to the script
WORKERS = 6                     # nodes polled at the same time

BASE_COMMANDS = [
    "show system information",
    "show chassis",
    "show port",
    "show system lldp neighbor",
]
PORT_COMMANDS = [               # sent for each port that has an LLDP neighbour
    "show port {port}",
    "show port {port} ethernet lldp remote-info detail",
]

IP_COMMANDS = [                 # interface IPs, for ipam.py; then "show router <id> interface" for each VPRN
    "show router interface",
    "show service service-using vprn",
]

PORT = r"(?:esat-)?\d+/(?:x\d+/)?\d+/(?:c\d+/)?(?:u\d+/)?\d+"
MAC = r"(?:[0-9A-Fa-f]{2}[:-]){5}[0-9A-Fa-f]{2}"


# --------------------------------------------------------------------------- collection
def send(conn, command):
    if not command.startswith("show "):
        raise ValueError("only show commands are allowed: " + command)
    return conn.send_command(command, read_timeout=90, strip_prompt=True, strip_command=True)


def poll(node, user, password, port):
    """Log in to one node and return its output as text that parse_text() can read."""
    from netmiko import ConnectHandler
    conn = ConnectHandler(device_type="nokia_sros", host=node["ip"], port=port,
                          username=user, password=password, conn_timeout=20,
                          auth_timeout=30, banner_timeout=30)
    try:
        prompt = conn.base_prompt.strip()
        out = []

        def run(command):
            text = send(conn, command)
            out.append(f"{prompt}# {command}\n{text}\n")
            return text

        for command in BASE_COMMANDS:
            text = run(command)
        ports = list(dict.fromkeys(r["port"] for r in parse_neighbor_table(text.splitlines())))
        for p in ports:
            for command in PORT_COMMANDS:
                run(command.format(port=p))
        for command in IP_COMMANDS:
            text = run(command)
        for service in re.findall(r"^\s*(\d+)\s+VPRN\b", text, re.M):
            run(f"show router {service} interface")
        return "\n".join(out)
    finally:
        conn.disconnect()


def short_error(err):
    name = type(err).__name__
    if "Authentication" in name:
        return "login refused (user name or password)"
    if "Timeout" in name or isinstance(err, OSError):
        return "not reachable on SSH"
    lines = str(err).strip().splitlines()
    return f"{name}: {lines[0] if lines else ''}"


# --------------------------------------------------------------------------- parsing
PROMPT = re.compile(r"^\s*\*?(?:\([a-z]+\))?[A-D]:(?:[^@\s#>]+@)?([^#>\s]+)(?:>[^#]*)?#\s?(.*)$")


def clean(text):
    text = re.sub(r"\x1b\[[0-9;?]*[A-Za-z]", "", text)
    text = re.sub(r"Press any key to continue \(Q to quit\)[ \x08]*", "", text)
    lines = []
    for line in text.replace("\r\n", "\n").split("\n"):
        if "\r" in line:                       # pager overwrites the line
            line = line.rstrip("\r").split("\r")[-1]
        lines.append(line.rstrip())
    return lines


def split_by_host(text, default):
    """A log can hold several nodes. The prompt tells which node each line belongs to."""
    hosts, host = {}, None
    for line in clean(text):
        m = PROMPT.match(line)
        if m:
            host = m.group(1)
            hosts.setdefault(host, [])
            continue
        hosts.setdefault(host or default, []).append(line)
    if len(hosts) > 1 and default in hosts and not any(x.strip() for x in hosts[default]):
        del hosts[default]
    return hosts


def parse_neighbor_table(lines):
    """show system lldp neighbor"""
    rows, col_port, col_name = [], None, None
    for line in lines:
        if "Remote Chassis ID" in line and "Lcl Port" in line:
            col_port, col_name = line.find("Remote Port"), line.find("Remote Sys")
            continue
        m = re.match(rf"^\s*({PORT}|[A-D]/\d+)\s+(NB|NTPMR|NC)\s+(\S+)\s+(\d+)\s*(.*)$", line)
        if not m:
            continue
        port, scope, chassis, _, rest = m.groups()
        if col_name and col_name > 0 and (len(line) <= col_name or line[col_name - 1] == " "):
            rport, rname = line[col_port:col_name].strip(), line[col_name:].strip()
        else:
            parts = rest.rsplit(None, 1)
            rport, rname = (parts + ["", ""])[:2]
        rows.append(dict(port=port, scope=scope, chassis=norm_mac(chassis),
                         rport=rport, rname=blank(rname)))
    return rows


def blank(value):
    value = (value or "").strip()
    return "" if value.lower() in ("n/a", "(not specified)", "-", "none") else value


def norm_mac(value):
    value = (value or "").strip()
    return value.upper().replace("-", ":") if re.fullmatch(MAC, value) else value


def pairs(line):
    """'A : 1      B : 2' -> [('A','1'), ('B','2')]"""
    return re.findall(r"([A-Z][A-Za-z0-9 /_.-]*?)\s*:\s(.*?)(?=\s{2,}[A-Z][A-Za-z0-9 /_.-]*?\s*:\s|$)", line)


def parse_host(name, lines):
    node = dict(name=name, model="", mac="", ports={}, detail={}, table=[], remote=[], ifs=[])
    node["table"] = parse_neighbor_table(lines)
    cur_port = None          # port of the current "show port X" block
    peer = None              # remote peer being read
    in_mgmt = want_quoted = False
    vrf = iface = None       # router instance and interface of the current interface table
    for line in lines:
        s = line.strip()
        # ---- show router interface
        m = re.match(r"^Interface Table \((?:Router|Service): (.+?)\)", s)
        if m:
            vrf, iface = m.group(1), None
            continue
        if vrf is not None:
            m = re.match(r"^(\S.*?)\s+(Up|Down)(?:/\S+)?\s+(Up|Down)(?:/\S+)?\s+(\S+)\s+(\S+)$", s)
            if m:
                iface = dict(name=m.group(1), port=m.group(5), up=m.group(3) == "Up")
                continue
            m = re.match(r"^(\d{1,3}(?:\.\d{1,3}){3}/\d{1,2})\b", s)
            if m and iface:
                node["ifs"].append(dict(iface, vrf=vrf, ip=m.group(1)))
                continue
            if s.startswith("Interfaces :") or PROMPT.match(line):
                vrf = None
            continue
        # ---- show port X ethernet lldp remote-info
        m = re.match(rf"^Port ({PORT}|[A-D]/\d+) Bridge (\S+) Remote Peer Information", s)
        if m:
            lldp_port, scope = m.groups()
            scope = {"nearest-bridge": "NB", "nearest-non-tpmr": "NTPMR"}.get(scope, "NC")
            cur_port, peer, in_mgmt = None, None, False
            continue
        m = re.match(r"^Remote Peer Index (\d+) (at timestamp|management addresses)", s)
        if m:
            in_mgmt = m.group(2) != "at timestamp"
            if not in_mgmt:
                peer = dict(port=lldp_port, scope=scope, chassis="", pid="", pid_text="",
                            pdesc="", rname="", sysdesc="", mgmt="")
                node["remote"].append(peer)
            continue
        if peer is not None:
            if re.match(r"^[=]{10,}", s):
                peer = None
                continue
            if in_mgmt:
                ip = re.search(r"\b(\d{1,3}(?:\.\d{1,3}){3})\b", s)
                if ip and not peer["mgmt"]:
                    peer["mgmt"] = ip.group(1)
                continue
            quoted = re.match(r'^"(.*)"$', s)
            if quoted and want_quoted:
                peer["pid_text"], want_quoted = quoted.group(1), False
                continue
            m = re.match(r"^(Chassis Id|Port ?Id|Port Description|System Name|System Description)\s*:\s*(.*)$", s)
            if m:
                key, value = m.group(1).replace(" ", ""), blank(m.group(2))
                want_quoted = key == "PortId"
                if key == "PortId":
                    q = re.search(r'"(.*)"', value)
                    if q:
                        peer["pid_text"] = q.group(1)
                    peer["pid"] = value.split('"')[0].strip()
                elif key == "ChassisId":
                    peer["chassis"] = norm_mac(value.split()[0] if value else "")
                else:
                    peer[{"PortDescription": "pdesc", "SystemName": "rname",
                          "SystemDescription": "sysdesc"}[key]] = value
            continue
        # ---- show system information / show chassis
        m = re.match(r"^System Name\s*:\s*(\S+)", s)
        if m:
            node["name"] = m.group(1)
        m = re.match(r"^(?:System Type|Type)\s*:\s*(7\S.*)$", s)
        if m and not node["model"]:
            node["model"] = m.group(1).strip()
        m = re.match(rf"^Base MAC address\s*:\s*({MAC})", s)
        if m and not node["mac"]:
            node["mac"] = norm_mac(m.group(1))
        # ---- show port (summary)
        m = re.match(rf"^({PORT}|[A-D]/\d+)\s+(Up|Down)\s+(Yes|No)\s+(\S+(?: Up)?)\s+(\d+)\s+(\d+)\s+(\d+|-)"
                     r"\s+(\S+)\s+(\S+)\s+(\S+)\s*(.*)$", s)
        if m:
            node["ports"][m.group(1)] = dict(up=m.group(4) == "Up", lag="" if m.group(7) == "-" else m.group(7))
            continue
        # ---- show port X
        if re.match(r"^Ethernet Interface\s*$", s):
            cur_port, desc = "?", ""
            continue
        if cur_port:
            if cur_port == "?" and s.startswith("Description"):
                desc = blank(s.split(":", 1)[1]) if ":" in s else ""
                continue
            for key, value in pairs(s):
                key, value = key.strip(), value.strip()
                if key == "Interface" and cur_port == "?":
                    cur_port = value
                    node["detail"][cur_port] = dict(desc=desc, speed="", ifindex="")
                elif cur_port in node["detail"]:
                    if key == "Oper Speed":
                        node["detail"][cur_port]["speed"] = short_speed(value)
                    elif key == "IfIndex":
                        node["detail"][cur_port]["ifindex"] = value.split()[0]
                        cur_port = None
                        break
    return node


def short_speed(value):
    m = re.match(r"([\d.]+)\s*([GgMm])", value)
    if not m:
        return ""
    number = float(m.group(1))
    if m.group(2) in "Mm" and number >= 1000:
        number, unit = number / 1000, "G"
    else:
        unit = m.group(2).upper()
    return f"{number:g}{unit}"


def port_speed(node, port):
    return node["detail"].get(port, {}).get("speed", "")


def legacy_ifindex(value):
    """Older SR OS ifIndex numbers contain slot/mda/port (71532544 = 2/2/7)."""
    n = int(value)
    if 0x02000000 <= n < 0x20000000 and n & 0x7FFF == 0:
        slot, mda, port = n >> 25, (n >> 21) & 0xF, (n >> 15) & 0x3F
        if slot and mda and port:
            return f"{slot}/{mda}/{port}"
    return ""


# --------------------------------------------------------------------------- topology
def build(nodes, inventory, show_unseen=True):
    """nodes: parsed nodes. Returns dict(nodes, links, checks)."""
    polled = {n["name"].upper(): n for n in nodes}
    by_mac = {i["mac"]: i["name"] for i in inventory if i["mac"]}
    by_mac.update({n["mac"]: n["name"] for n in nodes if n["mac"]})
    listed = {i["name"].upper(): i for i in inventory}
    checks, info = [], {}

    def role(name, is_mac=False):
        if name.upper() in polled or name.upper() in listed or re.search(AGGR_PATTERN, name, re.I):
            return "aggr"
        if re.search(ACCS_PATTERN, name, re.I):
            return "accs"
        return "unknown" if is_mac else "other"

    def add_node(name, chassis="", mgmt="", model="", is_mac=False):
        key = name.upper()
        inv = listed.get(key, {})
        kind = role(name, is_mac)
        rec = info.setdefault(key, dict(name=name, role=kind,
                                        region=inv.get("region", "") or (region_of(name) if kind == "aggr" else ""),
                                        ip=inv.get("ip", ""), model="", mac=chassis, polled=key in polled))
        rec["ip"] = rec["ip"] or mgmt
        rec["model"] = rec["model"] or model
        return key

    full_names = {n["name"] for n in nodes} | {i["name"] for i in inventory}
    full_names |= {r["rname"] for n in nodes for r in n["remote"] if r["rname"]}

    def resolve_name(rname, chassis):
        if rname.endswith("*"):
            hits = {x.upper(): x for x in full_names if x.upper().startswith(rname[:-1].upper())}
            if len(hits) == 1:
                rname = next(iter(hits.values()))
        return rname or by_mac.get(chassis, "")

    # ---- one record for each neighbour on each port
    records = []
    for n in nodes:                      # the node's own answer about its model comes first
        add_node(n["name"], n["mac"], model=n["model"])
    for n in nodes:
        a = n["name"].upper()
        best = {}
        rank = {"NB": 0, "NTPMR": 1, "NC": 2}
        detailed = {(r["port"], r["scope"]) for r in n["remote"]}
        rows = n["remote"] + [dict(r, pid="", pid_text="", pdesc=r["rport"], sysdesc="", mgmt="")
                              for r in n["table"] if (r["port"], r["scope"]) not in detailed]
        for r in sorted(rows, key=lambda r: rank[r["scope"]]):
            name = resolve_name(r["rname"], r["chassis"])
            best.setdefault((r["port"], (name or r["chassis"]).upper()), dict(r, name=name))
        per_port = {}
        for r in best.values():
            label = r["name"] or f"no name ({r['chassis'] or 'unknown'})"
            model = re.search(r"\b7\d{3}\s+\S+(?:[ -][A-Za-z]*\d\S*)?", r["sysdesc"])
            b = add_node(label, r["chassis"], r["mgmt"], model.group(0) if model else "", not r["name"])
            if a == b:
                checks.append(("Loop", n["name"], r["port"], "Port receives this node's own LLDP frames"))
                continue
            per_port.setdefault(r["port"], []).append(label)
            records.append(dict(a=a, pa=r["port"], b=b, raw=r, pb="", used=False))
        for p, names in per_port.items():
            if len(names) > 1:
                checks.append(("Several neighbours", n["name"], p, "Port sees " + ", ".join(names)))

    # ---- remote port as a readable port ID
    ifindex = {k: {d["ifindex"]: p for p, d in n["detail"].items() if d["ifindex"]} for k, n in polled.items()}
    for rec in records:
        r = rec["raw"]
        ids = [r["pid_text"], r["pid"], r["pdesc"].split(",")[0].strip()]
        number = next((x for x in ids if re.fullmatch(r"\d{6,}", x or "")), "")
        port = next((x for x in ids if re.fullmatch(PORT, x or "")), "")
        if not port:
            m = re.match(rf"({PORT})\b", r["pdesc"])
            port = m.group(1) if m else ""
        if not port and number:
            port = ifindex.get(rec["b"], {}).get(number, "")
            if not port and ("TiMOS" in r["sysdesc"] or info[rec["b"]]["role"] in ("aggr", "accs")):
                port = legacy_ifindex(number)
        if not port and r["pid_text"] and not r["pid_text"].isdigit():
            port = r["pid_text"]
        rec["pb"] = port
        rec["number"] = int(number or 0)
        rec["shown"] = port or (f"ifIndex {number}" if number else "?")

    # ---- join the two directions of each link
    links = []

    def make(x, y=None):
        na, nb = polled.get(x["a"]), polled.get(x["b"])
        x["used"] = True
        pb = x["shown"]
        if y:
            y["used"] = True
            pb = y["pa"]
        links.append(dict(
            a=x["a"], b=x["b"], pa=x["pa"], pb=pb, both=bool(y),
            speed=port_speed(na, x["pa"]) or (port_speed(nb, pb) if nb else ""),
            laga=na["ports"].get(x["pa"], {}).get("lag", ""),
            lagb=nb["ports"].get(pb, {}).get("lag", "") if nb else "",
            desca=na["detail"].get(x["pa"], {}).get("desc", ""),
            descb=nb["detail"].get(pb, {}).get("desc", "") if nb else ""))

    index = {}
    for rec in records:
        index.setdefault((rec["a"], rec["b"]), []).append(rec)
    for exact in (True, False):
        for rec in records:
            if rec["used"]:
                continue
            back = [y for y in index.get((rec["b"], rec["a"]), []) if not y["used"]]
            if exact:
                # either end may name the other's port; neither may contradict it
                match = [y for y in back
                         if (rec["pb"] == y["pa"] or y["pb"] == rec["pa"])
                         and rec["pb"] in ("", y["pa"]) and y["pb"] in ("", rec["pa"])]
            else:
                mine = [y for y in index[(rec["a"], rec["b"])] if not y["used"]]
                match = []
                if len(back) == len(mine) and not any(x["pb"] for x in mine + back):
                    # only ifIndex numbers on both ends: they rise in the same order as the ports
                    def by_port(items):
                        return sorted(items, key=lambda x: natural(x["pa"]))

                    def by_number(items):
                        return sorted(items, key=lambda x: x["number"])
                    y = by_port(back)[by_number(mine).index(rec)]
                    x = by_port(mine)[by_number(back).index(y)]
                    match = [y] if x is rec else []
                elif len(back) == 1 and len(mine) == 1 and not (rec["pb"] and back[0]["pb"]):
                    match = back
            if match:
                make(rec, match[0])
    for rec in records:
        if not rec["used"]:
            make(rec)
            if rec["b"] in polled:
                checks.append(("One-sided link", info[rec["a"]]["name"], rec["pa"],
                               f"Sees {info[rec['b']]['name']} {rec['shown']}, but that node does not report this link back"))

    # ---- LAG numbers may differ between the two ends, but the member ports must agree
    bundles = {}
    for l in links:
        if l["both"]:
            for me, lag, other, far in ((l["a"], l["laga"], l["b"], l["lagb"]), (l["b"], l["lagb"], l["a"], l["laga"])):
                if lag:
                    bundles.setdefault((me, lag, other), set()).add(far)
    for (me, lag, other), far in bundles.items():
        name = info[other]["name"]
        if far == {""}:
            checks.append(("LAG mismatch", info[me]["name"], f"LAG {lag}", f"The ports at {name} are not in a LAG"))
        elif len(far) > 1:
            ends = ", ".join(f"LAG {x}" if x else "no LAG" for x in sorted(far, key=natural))
            checks.append(("LAG mismatch", info[me]["name"], f"LAG {lag}", f"Its ports end in different places at {name}: {ends}"))

    # ---- things to check
    seen_ports = {(l["a"], l["pa"]) for l in links} | {(l["b"], l["pb"]) for l in links}
    for key, n in polled.items():
        if not n["table"] and not n["remote"]:
            checks.append(("No LLDP data", n["name"], "", "Node answered, but has no LLDP neighbour on any port"))
        for p, d in n["ports"].items():
            if d["up"] and re.fullmatch(PORT, p) and (key, p) not in seen_ports:
                checks.append(("Up, no neighbour", n["name"], p,
                               "Port is up but shows no LLDP neighbour (LLDP off at one end, or not a switch)"))
    for key, rec in info.items():
        if rec["role"] == "aggr" and not rec["polled"] and key not in listed:
            checks.append(("Not in node list", rec["name"], "",
                           "Seen by LLDP but not polled" + (f"; management IP {rec['ip']}" if rec["ip"] else "")))
    for key, inv in listed.items():
        if key not in info and show_unseen:
            add_node(inv["name"])
    order = ["Login failed", "Not in node list", "No LLDP data", "One-sided link", "LAG mismatch", "Several neighbours", "Loop",
             "Up, no neighbour"]
    checks.sort(key=lambda c: (order.index(c[0]), c[1], natural(c[2])))
    links.sort(key=lambda l: (info[l["b"]]["role"] != "aggr", info[l["a"]]["name"], natural(l["pa"])))
    return dict(nodes=info, links=links, checks=checks)


def natural(text):
    return [(0, int(x), "") if x.isdigit() else (1, 0, x) for x in re.findall(r"\d+|\D+", text)]


# --------------------------------------------------------------------------- layout
BOX_H, ROW_H = 46, 22


def summarise(topo):
    """Group parallel links, and split the nodes into backbone boxes and access rows."""
    nodes, groups = topo["nodes"], {}
    for l in topo["links"]:
        key = tuple(sorted((l["a"], l["b"])))
        side = l if l["a"] == key[0] else dict(l, a=l["b"], b=l["a"], pa=l["pb"], pb=l["pa"], laga=l["lagb"],
                                               lagb=l["laga"], desca=l["descb"], descb=l["desca"])
        groups.setdefault(key, []).append(side)
    peers = {}
    for a, b in groups:
        peers.setdefault(a, set()).add(b)
        peers.setdefault(b, set()).add(a)
    main = [k for k, n in nodes.items() if n["role"] == "aggr" or len(peers.get(k, ())) > 1]
    main_set, edges, rows = set(main), [], {k: [] for k in main}
    for (a, b), members in groups.items():
        speeds = {}
        for l in members:
            speeds[l["speed"] or "?"] = speeds.get(l["speed"] or "?", 0) + 1
        text = " + ".join((f"{n}\u00d7{s}" if n > 1 else s) for s, n in speeds.items() if s != "?")
        gone = any(not l["both"] and nodes[l["a"]]["polled"] and nodes[l["b"]]["polled"] for l in members)
        edge = dict(a=a, b=b, text=text, warn=gone, links=members,
                    pa=join_ports([(l["laga"], l["pa"]) for l in members]),
                    pb=join_ports([(l["lagb"], l["pb"]) for l in members]),
                    fast=max((speed_value(l["speed"]) for l in members), default=0))
        if a in main_set and b in main_set:
            edges.append(edge)
        else:
            hub, leaf = (a, b) if a in main_set else (b, a)
            ph, pl = (edge["pa"], edge["pb"]) if hub == a else (edge["pb"], edge["pa"])
            row = dict(id=leaf, hub=hub, ph=ph, pl=pl, text=text, links=members, role=nodes[leaf]["role"])
            ph, pl = (re.sub(r"^(LAG \d+), ", r"\1: ", x.replace("\n", ", ")) for x in (ph, pl))
            row.update(ph=ph, pl=pl, first=(edge["links"][0]["pa"] if hub == a else edge["links"][0]["pb"]), text=text.replace("\n", " "))
            row["label"] = "  ".join(x for x in (row["ph"], nodes[leaf]["name"], f"({row['pl']})" if pl != "?" else "",
                                                 row["text"]) if x)
            rows[hub].append(row)
    for r in rows.values():
        r.sort(key=lambda x: natural(x["first"]))
    return main, edges, rows


def join_ports(ports):
    """Text for one end of a line. ports = [(LAG number on this node, port)]; the other end has its own."""
    lags = {}
    for lag, port in sorted(ports, key=lambda x: natural(x[1])):
        lags.setdefault(lag, []).append(port)
    if len(lags) > 1:                      # several LAGs, or LAG and single ports, to the same neighbour
        return "\n".join(f"LAG {lag} ({len(p)} port{'s' * (len(p) > 1)})" if lag else ", ".join(p)
                         for lag, p in lags.items())
    (lag, names), = lags.items()
    names = names if len(names) <= 3 else names[:2] + [f"+{len(names) - 2} more"]
    return "\n".join(([f"LAG {lag}"] if lag else []) + names)


def speed_value(text):
    m = re.match(r"([\d.]+)([GM])", text or "")
    return float(m.group(1)) * (1 if m.group(2) == "G" else 0.001) if m else 0


def box_width(name):
    return max(150, 8.2 * len(name) + 26)


def row_width(row):
    return 6.5 * len(row["label"]) + 20


def hits(p, q, rect):
    """Does the line p-q touch the rectangle (x0, y0, x1, y1)?"""
    t0, t1 = 0.0, 1.0
    for a, d, lo, hi in ((p[0], q[0] - p[0], rect[0], rect[2]), (p[1], q[1] - p[1], rect[1], rect[3])):
        if abs(d) < 1e-9:
            if a < lo or a > hi:
                return False
            continue
        u, v = (lo - a) / d, (hi - a) / d
        if u > v:
            u, v = v, u
        t0, t1 = max(t0, u), min(t1, v)
        if t0 > t1:
            return False
    return True


def crossed(a, b, c, d):
    def side(p, q, r):
        return (q[0] - p[0]) * (r[1] - p[1]) - (q[1] - p[1]) * (r[0] - p[0])
    return side(a, b, c) * side(a, b, d) < 0 and side(c, d, a) * side(c, d, b) < 0


def layout_component(keys, edges, width, lists):
    """
    Place one connected part of the network. Distance follows the number of hops; crossings, lines
    through boxes and overlaps cost extra. lists[k] = (width, height) of the access rows under a node.
    Returns {node: (x, y, rows are above)}.
    """
    if len(keys) == 1:
        return {keys[0]: (0.0, 0.0, False)}
    near = {k: set() for k in keys}
    for e in edges:
        near[e["a"]].add(e["b"])
        near[e["b"]].add(e["a"])
    dist = {}
    for s in keys:
        seen, todo = {s: 0}, [s]
        for k in todo:
            for j in sorted(near[k]):
                if j not in seen:
                    seen[j] = seen[k] + 1
                    todo.append(j)
        dist[s] = seen
    n, pairs_ = len(keys), [(e["a"], e["b"]) for e in edges]
    mine = {k: [e for e in pairs_ if k in e] for k in keys}
    tall = sum(h for _, h in lists.values()) / n
    hop_x, hop_y = 400.0, 210.0 + min(260.0, tall * 1.2)

    def rects(k, st):
        x, y, up = st[k]
        w = width[k]
        out = [(x - w / 2, y - BOX_H / 2, x + w / 2, y + BOX_H / 2)]
        if k in lists:
            lw, lh = lists[k]
            top = y - BOX_H / 2 - lh if up else y + BOX_H / 2
            out.append((x - w / 2, top, x - w / 2 + 22 + lw, top + lh))
        return out

    def cost(k, st):
        """Everything in the drawing that depends on where node k is."""
        x, y, _ = st[k]
        total, box = 0.0, rects(k, st)
        for j in keys:
            if j == k:
                continue
            hops = dist[k][j]
            dx, dy = (x - st[j][0]) / hop_x, (y - st[j][1]) / hop_y
            total += 9.0 * (math.hypot(dx, dy) - hops) ** 2 / (hops * hops)
            gx, gy = (150, 104) if j in near[k] else (36, 26)
            other = rects(j, st)
            for i, a in enumerate(box):
                for m, b in enumerate(other):
                    mx, my = (gx, gy) if i == m == 0 else (30, 22)
                    ox = min(a[2], b[2]) - max(a[0], b[0]) + mx
                    oy = min(a[3], b[3]) - max(a[1], b[1]) + my
                    if ox > 0 and oy > 0:
                        total += 25 + min(ox, oy)
        for a, b in mine[k]:
            pa, pb = st[a], st[b]
            for c, d in pairs_:
                if a not in (c, d) and b not in (c, d) and crossed(pa, pb, st[c], st[d]):
                    total += 9
            for j in keys:
                if j != k:
                    for i, r in enumerate(rects(j, st)):
                        if (i or j not in (a, b)) and hits(pa, pb, (r[0] - 12, r[1] - 10, r[2] + 12, r[3] + 10)):
                            total += 16
        for i, r in enumerate(box):
            wide = (r[0] - 12, r[1] - 10, r[2] + 12, r[3] + 10)
            for a, b in pairs_:
                if (i or k not in (a, b)) and hits(st[a], st[b], wide):
                    total += 16
        return total

    best = None
    starts = 4 if n <= 30 else 2
    moves = min(9000, 450 * n) if n <= 60 else 5000
    for seed in range(starts):
        rnd = random.Random(seed)
        order, pos = keys[:], {}
        if seed:
            rnd.shuffle(order)
        for i, k in enumerate(order):
            pos[k] = (n * 0.25 * math.cos(2 * math.pi * i / n), n * 0.25 * math.sin(2 * math.pi * i / n))
        for _ in range(120 if n <= 40 else 50):              # rough shape from the hop counts
            for i in keys:
                sx = sy = sw = 0.0
                for j in keys:
                    if i != j:
                        hops = dist[i][j]
                        w, dx, dy = 1.0 / (hops * hops), pos[i][0] - pos[j][0], pos[i][1] - pos[j][1]
                        gap = math.hypot(dx, dy) or 1e-6
                        sx += w * (pos[j][0] + dx * hops / gap)
                        sy += w * (pos[j][1] + dy * hops / gap)
                        sw += w
                pos[i] = (sx / sw, sy / sw)
        cx, cy = sum(p[0] for p in pos.values()) / n, sum(p[1] for p in pos.values()) / n
        xx, yy = sum((p[0] - cx) ** 2 for p in pos.values()), sum((p[1] - cy) ** 2 for p in pos.values())
        xy = sum((p[0] - cx) * (p[1] - cy) for p in pos.values())
        angle = -0.5 * math.atan2(2 * xy, xx - yy)           # long side horizontal
        c, s = math.cos(angle), math.sin(angle)
        st = {}
        for k, (x, y) in pos.items():
            x, y = x - cx, y - cy
            st[k] = (round((x * c - y * s) * hop_x / 40) * 40, round((x * s + y * c) * hop_y / 40) * 40, False)
        for step in range(moves):                            # then improve it node by node
            heat = 14.0 * (1 - step / moves) ** 2 + 0.01
            reach = 0.25 + 1.3 * (1 - step / moves)
            k = rnd.choice(keys)
            old, before = st[k], cost(k, st)
            up = not old[2] if k in lists and rnd.random() < 0.3 else old[2]
            st[k] = (round((old[0] + rnd.gauss(0, hop_x * reach)) / 40) * 40,
                     round((old[1] + rnd.gauss(0, hop_y * reach)) / 40) * 40, up)
            if rnd.random() < 0.25 and near[k]:              # line up with a neighbour
                j = rnd.choice(sorted(near[k]))
                st[k] = (st[k][0], st[j][1], up) if rnd.random() < 0.6 else (st[j][0], st[k][1], up)
            change = cost(k, st) - before
            if change > 0 and rnd.random() >= math.exp(-change / heat):
                st[k] = old
        score = sum(cost(k, st) for k in keys)
        if best is None or score < best[0]:
            best = (score, dict(st))
    return best[1]


def place(topo):
    """Two sets of coordinates: backbone only, and backbone with access rows."""
    main, edges, rows = summarise(topo)
    near = {k: set() for k in main}
    for e in edges:
        near[e["a"]].add(e["b"])
        near[e["b"]].add(e["a"])
    left, comps = set(main), []
    for k in main:
        if k in left:
            comp, todo = [], [k]
            left.discard(k)
            for x in todo:
                comp.append(x)
                for y in sorted(near[x]):
                    if y in left:
                        left.discard(y)
                        todo.append(y)
            comps.append(comp)
    comps.sort(key=len, reverse=True)
    width = {k: box_width(topo["nodes"][k]["name"]) for k in main}
    views = []
    for full in (False, True):
        lists = {k: (max(row_width(r) for r in rows[k]), ROW_H * len(rows[k]) + 12)
                 for k in main if full and rows[k]}
        final, up, ox, oy, line_h, limit = {}, {}, 0.0, 0.0, 0.0, None
        for comp in comps:                                   # separate parts side by side
            inside = set(comp)
            st = layout_component(comp, [e for e in edges if e["a"] in inside], width,
                                  {k: v for k, v in lists.items() if k in inside})
            box = []
            for k in comp:
                x, y, u = st[k]
                lw, lh = lists.get(k, (0, 0))
                box.append((x - width[k] / 2, y - BOX_H / 2 - (lh if u else 0),
                            max(x + width[k] / 2, x - width[k] / 2 + 22 + lw), y + BOX_H / 2 + (0 if u else lh)))
            x0, y0 = min(b[0] for b in box), min(b[1] for b in box)
            x1, y1 = max(b[2] for b in box), max(b[3] for b in box)
            limit = limit or max(1400, x1 - x0)
            if ox and ox + x1 - x0 > limit:
                ox, oy, line_h = 0.0, oy + line_h + 80, 0.0
            for k in comp:
                final[k] = (round(st[k][0] - x0 + ox, 1), round(st[k][1] - y0 + oy, 1))
                up[k] = st[k][2]
            ox += x1 - x0 + 80
            line_h = max(line_h, y1 - y0)
        views.append((final, up))
    return dict(main=main, edges=edges, rows=rows, plain=views[0][0], full=views[1][0], up=views[1][1])


def attach(plan, pos, width):
    """Spread the links of a node along the side of its box, so that port labels do not collide."""
    ends = {}
    for i, e in enumerate(plan["edges"]):
        for end, k, j in ((0, e["a"], e["b"]), (1, e["b"], e["a"])):
            dx, dy = pos[j][0] - pos[k][0], pos[j][1] - pos[k][1]
            flat = abs(dy) * width[k] <= abs(dx) * BOX_H * 1.6
            side = ("R" if dx > 0 else "L") if flat else ("B" if dy > 0 else "T")
            ends.setdefault((k, side), []).append((dy if flat else dx / abs(dy), i, end))
    out = {}
    for (k, side), items in ends.items():
        for n, (_, i, end) in enumerate(sorted(items), 1):
            f = n / (len(items) + 1)
            out[i, end] = {"L": (0, f), "R": (1, f), "T": (f, 0), "B": (f, 1)}[side]
    return out


# --------------------------------------------------------------------------- colours
ROLE_FILL = {"aggr": "#0B4F8A", "accs": "#FFFFFF", "other": "#F1F3F5", "unknown": "#F1F3F5"}
REGION_COLOURS = ["#0B4F8A", "#1B7F5C", "#9A4B12", "#6B3FA0", "#A3245B", "#4B5B6B"]


def region_colours(topo):
    regions = sorted({n["region"] for n in topo["nodes"].values() if n["region"]})
    return {r: REGION_COLOURS[i % len(REGION_COLOURS)] for i, r in enumerate(regions)}


def node_fill(n, colours):
    return colours.get(n["region"], ROLE_FILL["aggr"]) if n["role"] == "aggr" else ROLE_FILL[n["role"]]


# --------------------------------------------------------------------------- draw.io
def write_drawio(path, topo, plan):
    colours = region_colours(topo)

    def attr(text):
        return html.escape(str(text), quote=True)

    def lines(text):
        return html.escape(text).replace("\n", "<br>")

    def page(name, pos, full):
        cells, ids = [], {}

        def vertex(cid, text, x, y, w, h, style):
            cells.append(f'<mxCell id="{cid}" value="{attr(text)}" style="{style}" vertex="1" parent="1">'
                         f'<mxGeometry x="{x:.0f}" y="{y:.0f}" width="{w:.0f}" height="{h:.0f}" as="geometry"/></mxCell>')

        for i, k in enumerate(plan["main"]):
            n, (x, y) = topo["nodes"][k], pos[k]
            ids[k], w, dark = f"n{i}", box_width(n["name"]), n["role"] == "aggr"
            sub = " \u00b7 ".join(v for v in (n["model"], n["ip"]) if v)
            text = f"<b>{html.escape(n['name'])}</b>" + (f"<br><font style='font-size:9px'>{html.escape(sub)}</font>" if sub else "")
            vertex(ids[k], text, x - w / 2 + 40, y - BOX_H / 2 + 40, w, BOX_H,
                   f"rounded=1;html=1;arcSize=12;fontSize=12;fillColor={node_fill(n, colours)};"
                   f"fontColor={'#FFFFFF' if dark else '#1F2933'};strokeColor={'none' if dark else '#7B8794'};")
        ends = attach(plan, pos, {k: box_width(topo["nodes"][k]["name"]) for k in plan["main"]})
        for i, e in enumerate(plan["edges"]):
            eid, (ax, ay), (bx, by) = f"e{i}", ends[i, 0], ends[i, 1]
            cells.append(
                f'<mxCell id="{eid}" value="{attr(lines(e["text"]))}" style="exitX={ax:.3f};exitY={ay:.3f};entryX={bx:.3f};entryY={by:.3f};endArrow=none;html=1;fontSize=10;labelBackgroundColor=#FFFFFF;'
                f'strokeColor={"#C2410C" if e["warn"] else "#52606D"};strokeWidth={line_width(e)};{"dashed=1;" if e["warn"] else ""}"'
                f' edge="1" parent="1" source="{ids[e["a"]]}" target="{ids[e["b"]]}"><mxGeometry relative="1" as="geometry"/></mxCell>')
            for tag, where, text in (("a", -0.62, e["pa"]), ("b", 0.62, e["pb"])):
                cells.append(f'<mxCell id="{eid}{tag}" value="{attr(lines(text))}" style="edgeLabel;html=1;fontSize=9;'
                             f'fontColor=#52606D;labelBackgroundColor=#FFFFFF;align=center;verticalAlign=middle;" vertex="1" connectable="0" '
                             f'parent="{eid}"><mxGeometry x="{where}" relative="1" as="geometry"/></mxCell>')
        if full:
            for i, k in enumerate(plan["main"]):
                x, y = pos[k]
                x0, up = x - box_width(topo["nodes"][k]["name"]) / 2, plan["up"].get(k)
                for j, r in enumerate(plan["rows"][k]):
                    top = y - BOX_H / 2 - 10 - ROW_H * (j + 1) if up else y + BOX_H / 2 + 12 + ROW_H * j
                    cid = f"r{i}_{j}"
                    vertex(cid, html.escape(r["label"]), x0 + 22 + 40, top + 40, row_width(r), ROW_H - 4,
                           "rounded=1;html=1;fontSize=10;align=left;spacingLeft=6;fillColor=#FFFFFF;strokeColor=#9AA5B1;fontColor=#1F2933;")
                    cells.append(f'<mxCell id="{cid}e" style="edgeStyle=orthogonalEdgeStyle;rounded=0;endArrow=none;strokeColor=#9AA5B1;'
                                 f'exitX={10 / box_width(topo["nodes"][k]["name"]):.3f};exitY={0 if up else 1};entryX=0;entryY=0.5;" edge="1" parent="1" '
                                 f'source="{ids[k]}" target="{cid}"><mxGeometry relative="1" as="geometry"/></mxCell>')
        return (f'<diagram name="{attr(name)}" id="{"p2" if full else "p1"}"><mxGraphModel grid="0" page="0" background="#FFFFFF"><root>'
                f'<mxCell id="0"/><mxCell id="1" parent="0"/>{"".join(cells)}</root></mxGraphModel></diagram>')

    path.write_text('<mxfile host="lldp_map">' + page("All nodes", plan["full"], True)
                    + page("Backbone only", plan["plain"], False) + "</mxfile>", encoding="utf-8")


def line_width(edge):
    return 4 if edge["fast"] >= 100 else 2.5 if edge["fast"] >= 10 else 1.5


# --------------------------------------------------------------------------- Excel
def write_xlsx(path, topo):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    nodes, book = topo["nodes"], Workbook()

    def sheet(ws, head, rows, widths):
        ws.append(head)
        for row in rows:
            ws.append(list(row))
        for line in ws.iter_rows(min_row=2):
            for cell in line:                 # text from the network is never a formula
                if isinstance(cell.value, str):
                    cell.data_type = "s"
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="0B4F8A")
            cell.alignment = Alignment(vertical="center")
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    ws = book.active
    ws.title = "Links"
    kind = {"aggr": "Backbone", "accs": "Access", "other": "Other", "unknown": "No name"}
    sheet(ws, ["Type", "Node A", "Port A", "LAG A", "Node B", "Port B", "LAG B", "Speed", "Seen from",
               "Description A", "Description B"],
          [(kind[nodes[l["b"]]["role"]], nodes[l["a"]]["name"], l["pa"], l["laga"], nodes[l["b"]]["name"], l["pb"],
            l["lagb"], l["speed"], "both ends" if l["both"] else "A only", l["desca"], l["descb"])
           for l in topo["links"]], [11, 24, 13, 8, 28, 16, 8, 8, 11, 44, 44])
    sheet(book.create_sheet("Nodes"), ["Name", "Type", "Region", "IP", "Model", "Chassis MAC", "Polled"],
          [(n["name"], kind[n["role"]], n["region"], n["ip"], n["model"], n["mac"], "yes" if n["polled"] else "no")
           for n in sorted(nodes.values(), key=lambda n: (n["role"] != "aggr", n["name"]))],
          [30, 11, 12, 17, 22, 20, 9])
    sheet(book.create_sheet("Check"), ["Check", "Node", "Port", "Detail"], topo["checks"], [20, 26, 13, 95])
    book.save(path)


# --------------------------------------------------------------------------- HTML
def write_html(path, topo, plan, title, book, vlans=None, ipam=None):
    """vlans: added by vlan_map.py, dict(page=file name of the VLAN map, circuits=[...]). ipam: records of ipam.py."""
    colours = region_colours(topo)
    nodes = {k: dict(n, fill=node_fill(n, colours), w=box_width(n["name"]), main=k in plan["plain"],
                     up=bool(plan["up"].get(k)), rows=len(plan["rows"].get(k, []))) for k, n in topo["nodes"].items()}
    rows = {k: [dict(r, w=row_width(r)) for r in v] for k, v in plan["rows"].items()}
    edges = [dict(e, width=line_width(e)) for e in plan["edges"]]
    count = {}
    for c in topo["checks"]:
        count[c[0]] = count.get(c[0], 0) + 1
    data = dict(title=title, nodes=nodes, edges=edges, rows=rows, plain=plan["plain"], full=plan["full"],
                regions=colours, checks=count, book=book, links=len(topo["links"]), vlans=vlans, ipam=ipam)
    # LLDP text comes from other devices, so it must not be able to close the script tag
    blob = json.dumps(data, ensure_ascii=True).replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
    path.write_text(PAGE.replace("__TITLE__", html.escape(title)).replace("__DATA__", blob), encoding="utf-8")


PAGE = r"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>__TITLE__</title>
<style>
*{box-sizing:border-box}
html,body{margin:0;height:100%;font:14px/1.45 "Segoe UI",system-ui,-apple-system,Arial,sans-serif;color:#1f2933;background:#fff}
body{display:flex;flex-direction:column}
header{display:flex;flex-wrap:wrap;gap:8px 14px;align-items:center;padding:10px 16px;border-bottom:1px solid #d5dbe1}
h1{font-size:16px;margin:0 8px 0 0;font-weight:600}
header .grow{flex:1}
input[type=search]{font:inherit;padding:6px 10px;border:1px solid #9aa5b1;border-radius:6px;width:260px;max-width:100%}
button{font:inherit;padding:6px 12px;border:1px solid #9aa5b1;border-radius:6px;background:#fff;color:inherit;cursor:pointer}
button:hover{background:#eef2f6}
button:focus-visible,input:focus-visible{outline:2px solid #0b4f8a;outline-offset:1px}
label{display:flex;gap:6px;align-items:center;cursor:pointer}
main{flex:1;display:flex;min-height:0}
#map{flex:1;min-width:0;touch-action:none;cursor:grab;display:block}
#map.drag{cursor:grabbing}
aside{width:340px;border-left:1px solid #d5dbe1;padding:14px 16px;overflow:auto}
aside h2{font-size:15px;margin:0 0 4px;overflow-wrap:anywhere}
aside p{margin:0 0 10px;color:#52606d}
aside table{width:100%;border-collapse:collapse;font-size:12.5px;margin-bottom:14px}
aside td,aside th{padding:5px 6px 5px 0;border-bottom:1px solid #e4e8ec;text-align:left;vertical-align:top;overflow-wrap:anywhere}
aside td:last-child,aside th:last-child{white-space:nowrap;overflow-wrap:normal}
aside th{color:#52606d;font-weight:600}
.key{display:flex;gap:8px;align-items:center;margin:4px 0;font-size:13px}
.key i{width:22px;height:12px;border-radius:3px;display:inline-block;flex:none}
[hidden]{display:none!important}
a.btn{display:inline-block;padding:6px 12px;border:1px solid #0b4f8a;border-radius:6px;color:#0b4f8a;text-decoration:none;margin:0 6px 10px 0}
a.btn:hover{background:#e6f0f9}a.btn:focus-visible{outline:2px solid #0b4f8a;outline-offset:1px}header a.btn{margin:0}
.chips{display:flex;flex-wrap:wrap;gap:5px;margin:0 0 14px}
.chips button{padding:2px 8px;font-size:12.5px;font-variant-numeric:tabular-nums}
@media(max-width:760px){main{flex-direction:column}aside{width:auto;border-left:0;border-top:1px solid #d5dbe1;max-height:38%}}
</style></head><body>
<header><h1>__TITLE__</h1>
<input type="search" id="find" placeholder="Find node or port, press Enter" aria-label="Find node, port or text">
<label><input type="checkbox" id="acc" checked> <span id="acclabel"></span></label>
<span class="grow"></span>
<label id="iplabel" hidden><input type="checkbox" id="ips"> Show P2P IPs</label><a class="btn" id="home" hidden href="Network_home.html">Home</a><a class="btn" id="ihome" hidden href="/">IPAM</a><a class="btn" id="vmap" target="net_vlan" hidden>Open VLAN map</a><button id="fit">Fit</button><button id="png">Save PNG</button><button id="svg">Save SVG</button></header>
<main><svg id="map" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="Network map"></svg><aside id="side"></aside></main>
<script>
const D=__DATA__,NS="http://www.w3.org/2000/svg",BH=46,RH=22;
const map=document.getElementById("map"),side=document.getElementById("side"),acc=document.getElementById("acc");
const hidden=Object.values(D.rows).reduce((n,r)=>n+r.length,0);
document.getElementById("acclabel").textContent="Show customer switches and other neighbours ("+hidden+")";acc.checked=hidden>0;
let full=acc.checked,pos=structuredClone(full?D.full:D.plain),saved={},view={x:0,y:0,k:1},pick=null,query="";
const el=(n,a,p,t)=>{const e=document.createElementNS(NS,n);for(const k in a)e.setAttribute(k,a[k]);if(t!=null)e.textContent=t;if(p)p.append(e);return e};
const FONT='"Segoe UI",system-ui,Arial,sans-serif';
let root,focus=null;
// ---- VLANs, when vlan_map.py made this page
const V=D.vlans,pair=(a,b)=>a<b?a+"|"+b:b+"|"+a,vurl=x=>encodeURIComponent(V.page)+(x?"#"+x:"");
const onNode=k=>V.circuits.map((c,i)=>i).filter(i=>V.circuits[i].k.includes(k)),onPair=(a,b)=>V.circuits.map((c,i)=>i).filter(i=>V.circuits[i].p.includes(pair(a,b)));
if(V){window.name="net_network";const a=document.getElementById("vmap");a.hidden=false;a.href=vurl();document.getElementById("home").hidden=false}
// ---- IP addresses: live from ipam.py when it serves this page, else as they were when the page was made
let I=D.ipam,ips=false;const LIVE=location.protocol.startsWith("http"),GREEN="#1b7f5c";
const ipsOf=(a,b)=>(I||[]).filter(r=>r.k==="p2p"&&r.e.length===2&&pair(r.e[0][0],r.e[1][0])===pair(a,b));
const drawn=new Set(D.edges.map(e=>pair(e.a,e.b)));for(const k in D.rows)D.rows[k].forEach(r=>drawn.add(pair(k,r.id)));
let planned=[];
// links that have an IP but that LLDP does not see: a dotted line, or a dashed row for a node that is not on the map yet
function plan(){for(const k in D.rows)D.rows[k]=D.rows[k].filter(r=>!r.planned);planned=[];(I||[]).forEach(r=>{if(r.k!=="p2p"||r.e.length!==2)return;const[a,b]=r.e;if(!a[0]||!b[0]||drawn.has(pair(a[0],b[0])))return;
    if(D.plain[a[0]]&&D.plain[b[0]])return planned.push(r);const[hub,leaf]=D.plain[a[0]]?[a,b]:D.plain[b[0]]?[b,a]:[];if(!hub||D.nodes[leaf[0]]&&!D.nodes[leaf[0]].planned)return;
    D.nodes[leaf[0]]={name:leaf[1],role:"accs",ip:"",model:"",region:"",polled:false,planned:true,w:150,fill:"#fff"};
    const text=r.s+" "+r.st;(D.rows[hub[0]]??=[]).push({id:leaf[0],hub:hub[0],ph:hub[3]||"",pl:"",text,links:[],role:"accs",planned:true,w:6.5*((hub[3]||"")+leaf[1]+text).length+44})})}
const rowY=(k,j)=>pos[k][1]+(D.nodes[k].up?-1:1)*(BH/2+(D.nodes[k].up?10+RH-(RH-4)/2:12+(RH-4)/2)+RH*j);
const away=k=>focus&&!focus.k.includes(k),offPath=(a,b)=>focus&&!focus.p.includes(pair(a,b));
// spread the links of a node along the side of its box, so that port labels do not collide
function attach(){const m={},out=D.edges.map(()=>[]);D.edges.forEach((e,i)=>[[0,e.a,e.b],[1,e.b,e.a]].forEach(([n,k,j])=>{
    const w=D.nodes[k].w,dx=pos[j][0]-pos[k][0],dy=pos[j][1]-pos[k][1],flat=Math.abs(dy)*w<=Math.abs(dx)*BH*1.6;
    const s=flat?(dx>0?"R":"L"):(dy>0?"B":"T");(m[k+" "+s]??=[]).push({o:flat?dy:dx/Math.abs(dy),i,n,k,s})}));
  for(const q in m)m[q].sort((a,b)=>a.o-b.o||a.i-b.i).forEach((t,j,l)=>{const f=(j+1)/(l.length+1),[x,y]=pos[t.k],w=D.nodes[t.k].w;
    out[t.i][t.n]={s:t.s,p:t.s==="L"?[x-w/2,y-BH/2+BH*f]:t.s==="R"?[x+w/2,y-BH/2+BH*f]:[x-w/2+w*f,t.s==="T"?y-BH/2:y+BH/2]}});
  return out}
const ruler=document.createElement("canvas").getContext("2d");
function tag(g,x,y,text,size,col,weight){if(!text)return;const L=text.split("\n"),lh=size*1.25;ruler.font=(weight||400)+" "+size+"px "+FONT;
  const w=Math.max(...L.map(t=>ruler.measureText(t).width))+6;
  el("rect",{x:x-w/2,y:y-lh*L.length/2-1,width:w,height:lh*L.length+2,rx:3,fill:"#fff"},g);
  L.forEach((t,i)=>el("text",{x,y:y+(i-(L.length-1)/2)*lh+size*.35,"font-size":size,"text-anchor":"middle",fill:col,"font-weight":weight||400},g,t))}
// a port label sits on its line, just outside the box
function portTag(g,end,far,text){if(!text)return;const p=end.p,L=text.split("\n"),dx=far[0]-p[0],dy=far[1]-p[1],len=Math.hypot(dx,dy)||1;
  const wide=Math.max(...L.map(t=>t.length))*5.6+6,need=end.s==="L"||end.s==="R"?(wide/2+7)/Math.abs(dx/len||1e-6):(L.length*6.3+7)/Math.abs(dy/len||1e-6);
  const d=Math.min(need,len*.4);tag(g,p[0]+dx/len*d,p[1]+dy/len*d,text,10,"#52606d")}
const hitNode=k=>{const n=D.nodes[k];return[n.name,n.ip,n.model,n.region].join(" ").toLowerCase().includes(query)};
const hitLinks=l=>l.some(x=>[x.pa,x.pb,x.desca,x.descb].join(" ").toLowerCase().includes(query));
function draw(){
  map.replaceChildren();root=el("g",{"font-family":FONT},map);move();
  const lines=el("g",{},root),tags=el("g",{},root),boxes=el("g",{},root);
  const ends=attach();
  D.edges.forEach((e,i)=>{const[u,v]=ends[i],p=u.p,q=v.p,dim=offPath(e.a,e.b)||query&&!(hitNode(e.a)||hitNode(e.b)||hitLinks(e.links)),on=pick===e||(focus&&!dim);
    const g=el("g",{opacity:dim?.15:1,style:"cursor:pointer"},lines);
    el("line",{x1:p[0],y1:p[1],x2:q[0],y2:q[1],stroke:"transparent","stroke-width":16},g);
    el("line",{x1:p[0],y1:p[1],x2:q[0],y2:q[1],stroke:on?"#0b7fd0":e.warn?"#c2410c":"#52606d","stroke-width":e.width+(on?2:0),...(e.warn?{"stroke-dasharray":"8 6"}:{})},g);
    g.addEventListener("click",ev=>{ev.stopPropagation();pick=e;focus=null;draw();showLink(e)});
    const t=el("g",{opacity:dim?.15:1,"pointer-events":"none"},tags);
    const ip=ips?ipsOf(e.a,e.b).map(r=>r.s).slice(0,4).join("\n"):"";tag(t,(p[0]+q[0])/2,(p[1]+q[1])/2,ip||e.text,11,ip?GREEN:"#1f2933",600);
    portTag(t,u,q,e.pa);portTag(t,v,p,e.pb)});
  if(ips)planned.forEach(r=>{const a=pos[r.e[0][0]],b=pos[r.e[1][0]];if(!a||!b)return;el("line",{x1:a[0],y1:a[1],x2:b[0],y2:b[1],stroke:GREEN,"stroke-width":2.5,"stroke-linecap":"round","stroke-dasharray":"1 7",opacity:focus?.2:1},lines);
    tag(tags,(a[0]+b[0])/2,(a[1]+b[1])/2,r.s+"\n"+r.st,11,GREEN,600)});
  for(const k in pos){const n=D.nodes[k],[x,y]=pos[k],dark=n.role==="aggr",rs=D.rows[k]||[];
    const g=el("g",{},boxes);
    if(full&&rs.length){const x0=x-n.w/2+10,y0=n.up?y-BH/2:y+BH/2,at=j=>n.up?y0-10-RH*(j+1)+(RH-4)/2:y0+12+RH*j+(RH-4)/2;
      el("path",{d:`M${x0} ${y0}V${at(rs.length-1)}`+rs.map((_,j)=>`M${x0} ${at(j)}H${x0+12}`).join(""),stroke:"#9aa5b1",fill:"none"},g);
      rs.forEach((r,j)=>{const dim=offPath(k,r.id)||query&&!(hitNode(k)||hitNode(r.id)||hitLinks(r.links)),c=el("g",{opacity:dim?.15:1,style:"cursor:pointer"},g);
        el("rect",{x:x0+12,y:at(j)-(RH-4)/2,width:r.w,height:RH-4,rx:4,fill:r.role==="accs"?"#fff":"#f1f3f5",stroke:pick===r||(focus&&!dim)?"#0b7fd0":"#9aa5b1","stroke-width":pick===r||(focus&&!dim)?2:1,...(r.planned?{"stroke-dasharray":"5 4"}:{})},c);
        const t=el("text",{x:x0+19,y:at(j)+3.6,"font-size":10.5,fill:"#1f2933"},c);
        el("tspan",{fill:"#52606d"},t,r.ph+"  ");el("tspan",{"font-weight":600},t,D.nodes[r.id].name);
        const ip=ips&&!r.planned?ipsOf(k,r.id).map(x=>x.s).join(", "):"";
        el("tspan",{fill:r.planned||ip?GREEN:"#52606d"},t,(ip?"  "+ip:(r.pl&&r.pl!=="?"?"  ("+r.pl+")":"")+(r.text?"  "+r.text:"")));
        c.addEventListener("click",ev=>{ev.stopPropagation();pick=r;focus=null;draw();showNode(r.id)})})}
    const dim=away(k)||query&&!hitNode(k)&&!(full&&rs.some(r=>hitNode(r.id)||hitLinks(r.links))),b=el("g",{opacity:dim?.2:1,style:"cursor:move"},g);
    el("rect",{x:x-n.w/2,y:y-BH/2,width:n.w,height:BH,rx:7,fill:n.fill,stroke:pick===k||(focus&&!dim)?"#0b7fd0":dark?(n.polled?"none":"#1f2933"):"#7b8794","stroke-width":pick===k?4:1.5,...(dark&&!n.polled?{"stroke-dasharray":"5 4"}:{})},b);
    const sub=[n.model||n.ip,!full&&rs.length?rs.length+" access":""].filter(Boolean).join(" \u00b7 "),ink=dark?"#fff":"#1f2933";
    el("text",{x,y:y+(sub?-2:5),"text-anchor":"middle","font-size":13,"font-weight":600,fill:ink},b,n.name);
    if(sub)el("text",{x,y:y+14,"text-anchor":"middle","font-size":10.5,fill:ink,opacity:.9},b,sub);
    b.addEventListener("pointerdown",ev=>grab(ev,k))}
}
function move(){root.setAttribute("transform",`translate(${view.x} ${view.y}) scale(${view.k})`)}
function grab(ev,k){ev.stopPropagation();const s=[ev.clientX,ev.clientY],p=[...pos[k]];let far=false;
  const mv=e=>{const dx=e.clientX-s[0],dy=e.clientY-s[1];if(!far&&Math.hypot(dx,dy)<4)return;far=true;pos[k]=[p[0]+dx/view.k,p[1]+dy/view.k];draw()};
  const up=()=>{removeEventListener("pointermove",mv);removeEventListener("pointerup",up);if(!far){pick=k;focus=null;draw();showNode(k)}};
  addEventListener("pointermove",mv);addEventListener("pointerup",up)}
map.addEventListener("pointerdown",ev=>{const s=[ev.clientX-view.x,ev.clientY-view.y],o=[ev.clientX,ev.clientY];let far=false;map.classList.add("drag");
  const mv=e=>{far=far||Math.hypot(e.clientX-o[0],e.clientY-o[1])>4;view.x=e.clientX-s[0];view.y=e.clientY-s[1];move()};
  const up=e=>{removeEventListener("pointermove",mv);removeEventListener("pointerup",up);map.classList.remove("drag");
    if(!far&&(e.target===map)){pick=null;focus=null;draw();home()}};
  addEventListener("pointermove",mv);addEventListener("pointerup",up)});
map.addEventListener("wheel",ev=>{ev.preventDefault();const r=map.getBoundingClientRect(),mx=ev.clientX-r.left,my=ev.clientY-r.top;
  const k=Math.min(4,Math.max(.05,view.k*Math.exp(-ev.deltaY*.0014)));view.x=mx-(mx-view.x)*k/view.k;view.y=my-(my-view.y)*k/view.k;view.k=k;move()},{passive:false});
function bounds(){const b=root.getBBox();return{x:b.x-24,y:b.y-24,w:b.width+48,h:b.height+48}}
function fit(){const b=bounds(),r=map.getBoundingClientRect();view.k=Math.min(1.6,r.width/b.w,r.height/b.h);
  view.x=(r.width-b.w*view.k)/2-b.x*view.k;view.y=(r.height-b.h*view.k)/2-b.y*view.k;move()}
function fitPath(){const x=[],y=[],r=map.getBoundingClientRect();focus.k.forEach(k=>{if(pos[k]){x.push(pos[k][0]-D.nodes[k].w/2,pos[k][0]+D.nodes[k].w/2);y.push(pos[k][1]-BH/2,pos[k][1]+BH/2)}});
  for(const k in D.rows)D.rows[k].forEach((q,j)=>{if(focus.p.includes(pair(k,q.id))){const x0=pos[k][0]-D.nodes[k].w/2;x.push(x0,x0+22+q.w);y.push(rowY(k,j)-12,rowY(k,j)+12)}});
  if(!x.length)return fit();const X=Math.min(...x)-50,Y=Math.min(...y)-50,w=Math.max(...x)-X+50,H=Math.max(...y)-Y+50;
  view.k=Math.min(1.3,r.width/w,r.height/H);view.x=(r.width-w*view.k)/2-X*view.k;view.y=(r.height-H*view.k)/2-Y*view.k;move()}
function centre(k){const r=map.getBoundingClientRect();let at=pos[k];if(!at)for(const q in D.rows){const j=D.rows[q].findIndex(x=>x.id===k);if(j>=0)at=[pos[q][0]+80,rowY(q,j)]}
  if(!at)return;view.k=1.1;view.x=r.width/2-at[0]*view.k;view.y=r.height/2-at[1]*view.k;move()}
function clearFind(){document.getElementById("find").value="";query=""}
function needRows(){if(!full&&hidden){acc.checked=true;acc.dispatchEvent(new Event("change"))}}
function showCircuit(i){const c=V.circuits[i];if(!c)return;clearFind();if(c.k.some(k=>!D.plain[k]))needRows();pick=null;focus=c;draw();side.replaceChildren();
  h("h2","VLAN "+c.v+": "+c.d,side);h("p",c.k.length+(c.k.length===1?" node":" nodes")+" on this map, shown in blue."+(c.check?" The VLAN map lists something to check here.":""),side);link("Open this path in the VLAN map","circuit="+i);
  const b=h("button","Show whole network",side);b.style.marginBottom="14px";b.onclick=()=>{focus=null;draw();fit();home()};
  table(["Node","IP"],c.k.map(k=>[D.nodes[k].name,D.nodes[k].ip||""]));fitPath()}
function link(t,x){const a=h("a",t,side);a.className="btn";a.target="net_vlan";a.href=vurl(x)}
function vlanList(ids,x,what){if(!V)return;if(!ids.length){h("p","No VLAN in the VLAN list uses this "+what+".",side);return}
  link(ids.length+(ids.length===1?" VLAN":" VLANs")+" on this "+what+": open in the VLAN map",x);h("p","Or click a VLAN to see its path here:",side);const d=h("div",null,side);d.className="chips";
  ids.forEach(i=>{const b=h("button",V.circuits[i].v,d);b.title=V.circuits[i].d;b.onclick=()=>showCircuit(i)})}
function ipTable(l,assign){if(!I)return;h("h2","IP addresses",side);
  if(l.length)table(["Subnet","Ends","Status"],l.map(r=>[r.s,r.e.map(e=>(e[1]||"?")+(r.k==="node"?"":" "+(e[2]||"?"))).join("\n"),r.st]));else h("p","None in the IPAM.",side);
  side.querySelectorAll("table:last-of-type td:nth-child(2)").forEach(t=>t.style.whiteSpace="pre-line");
  if(LIVE){const a=h("a","Assign an IP",side);a.className="btn";a.href="/#assign="+encodeURIComponent(assign)}}
// links from the VLAN map: #node=, #link=, #circuit=
function arrive(){const m=/^#(node|link|circuit)=(.*)$/.exec(location.hash);if(!m||!V&&!I)return;const x=decodeURIComponent(m[2]);
  if(m[1]==="circuit")showCircuit(+x);else{clearFind();focus=null;const ks=m[1]==="node"?[x]:x.split("|");if(!ks.every(k=>D.nodes[k]))return;if(ks.some(k=>!D.plain[k]))needRows();
    const e=m[1]==="link"&&D.edges.find(e=>pair(e.a,e.b)===x);if(e){pick=e;focus=null;draw();showLink(e);focus={k:ks,p:[]};fitPath();focus=null}
    else{const leaf=ks.find(k=>!pos[k])||ks[0];pick=leaf;for(const q in D.rows)D.rows[q].forEach(r=>{if(r.id===leaf)pick=r});draw();showNode(leaf);centre(leaf)}}
  try{history.replaceState(null,"",location.pathname)}catch(e){}}
// ---- side panel
const h=(n,t,p)=>{const e=document.createElement(n);if(t!=null)e.textContent=t;if(p)p.append(e);return e};
function table(head,rows){const t=h("table",null,side),r=h("tr",null,t);head.forEach(x=>h("th",x,r));
  rows.forEach(c=>{const r=h("tr",null,t);c.forEach(x=>h("td",x,r))})}
function showLink(e){side.replaceChildren();h("h2",D.nodes[e.a].name+" \u2194 "+D.nodes[e.b].name,side);
  h("p",(e.text.replace("\n","  ")||"Speed not known")+(e.warn?". Only one end reports at least one of these ports.":""),side);
  if(V)vlanList(onPair(e.a,e.b),"link="+encodeURIComponent(pair(e.a,e.b)),"link");
  table([D.nodes[e.a].name,D.nodes[e.b].name,"Speed"],e.links.map(l=>[port(l.pa,l.laga,l.desca),port(l.pb,l.lagb,l.descb),l.speed||"?"]));ipTable(ipsOf(e.a,e.b),e.a+"|"+e.b)}
const port=(p,lag,d)=>p+(lag?" (LAG "+lag+")":"")+(d?" \u2013 "+d:"");
function showNode(k){const n=D.nodes[k];side.replaceChildren();h("h2",n.name,side);
  h("p",[n.model,n.ip,n.region,n.polled?"":n.planned?"planned in the IPAM, not on the network yet":"not polled, seen through its neighbours"].filter(Boolean).join(" \u00b7 "),side);
  if(V)vlanList(onNode(k),"node="+encodeURIComponent(k),"node");
  const out=[];const add=l=>{const m=l.a===k;out.push([m?port(l.pa,l.laga,l.desca):port(l.pb,l.lagb,l.descb),D.nodes[m?l.b:l.a].name+" "+(m?l.pb:l.pa),l.speed||"?"])};
  D.edges.forEach(e=>{if(e.a===k||e.b===k)e.links.forEach(add)});
  for(const q in D.rows)D.rows[q].forEach(r=>{if(q===k||r.id===k)r.links.forEach(add)});
  if(out.length||!n.planned)table(["Port","Neighbour","Speed"],out);ipTable((I||[]).filter(r=>r.e.some(e=>e[0]===k)),k)}
function home(){side.replaceChildren();const v=Object.values(D.nodes);h("h2","Summary",side);
  h("p",v.filter(n=>n.role==="aggr").length+" backbone nodes, "+v.filter(n=>n.role!=="aggr").length+" other neighbours, "+D.links+" links. Click a node or a line for its ports. Turn the mouse wheel to zoom in, drag to move.",side);
  const key=(c,t,s)=>{const d=h("div",null,side);d.className="key";const i=h("i",null,d);i.style.cssText=s||"background:"+c;h("span",t,d)};
  const reg=Object.entries(D.regions);if(reg.length)reg.forEach(([r,c])=>key(c,r));else key("#0b4f8a","Backbone node");
  key("","Backbone node that was not polled","border:2px dashed #1f2933");
  key("","Link reported by one end only","height:0;border-radius:0;border-top:3px dashed #c2410c");
  key("","100G or more","height:4px;border-radius:0;background:#52606d");key("","10G to under 100G","height:2.5px;border-radius:0;background:#52606d");key("","Under 10G","height:1.5px;border-radius:0;background:#52606d");
  const c=Object.entries(D.checks);if(c.length){h("h2","To check",side).style.marginTop="18px";if(D.book)h("p","Details are in "+D.book+", sheet Check.",side);table(["Check","Count"],c)}}
// ---- controls
acc.addEventListener("change",()=>{saved[full]=pos;full=acc.checked;pos=saved[full]||structuredClone(full?D.full:D.plain);pick=null;focus=null;draw();fit();home()});
const find=document.getElementById("find");
// where the first match is drawn: a box, or a row in the list of a box
function match(){for(const k in pos)if(hitNode(k))return{k,at:pos[k]};
  for(const k in D.rows){const j=D.rows[k].findIndex(r=>hitNode(r.id)||hitLinks(r.links));
    if(j>=0)return{k:D.rows[k][j].id,row:true,at:[pos[k][0]+80,pos[k][1]+(D.nodes[k].up?-1:1)*(BH/2+12+RH*j)]}}
  const e=D.edges.find(e=>hitLinks(e.links));return e&&{k:e.a,at:[(pos[e.a][0]+pos[e.b][0])/2,(pos[e.a][1]+pos[e.b][1])/2]}}
find.addEventListener("input",()=>{query=find.value.trim().toLowerCase();focus=null;
  if(query&&!full){const m=match();if(m&&m.row){acc.checked=true;acc.dispatchEvent(new Event("change"))}}draw()});
find.addEventListener("keydown",e=>{if(e.key!=="Enter"||!query)return;const m=match();if(!m)return;const r=map.getBoundingClientRect();
  view.k=1.2;view.x=r.width/2-m.at[0]*1.2;view.y=r.height/2-m.at[1]*1.2;move();showNode(m.k)});
document.getElementById("fit").onclick=fit;
function source(){const b=bounds(),c=map.cloneNode(true);c.firstChild.removeAttribute("transform");c.removeAttribute("id");
  c.setAttribute("viewBox",[b.x,b.y,b.w,b.h].join(" "));c.setAttribute("width",b.w);c.setAttribute("height",b.h);
  const bg=el("rect",{x:b.x,y:b.y,width:b.w,height:b.h,fill:"#fff"});c.prepend(bg);return[new XMLSerializer().serializeToString(c),b]}
function save(blob,name){const a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),5000)}
document.getElementById("svg").onclick=()=>save(new Blob([source()[0]],{type:"image/svg+xml"}),"topology.svg");
document.getElementById("png").onclick=()=>{const[s,b]=source(),i=new Image(),k=Math.min(3,12000/Math.max(b.w,b.h));
  i.onload=()=>{const c=document.createElement("canvas");c.width=b.w*k;c.height=b.h*k;c.getContext("2d").drawImage(i,0,0,c.width,c.height);c.toBlob(x=>save(x,"topology.png"))};
  i.src="data:image/svg+xml;charset=utf-8,"+encodeURIComponent(s)};
addEventListener("resize",()=>focus?fitPath():fit());async function start(){if(LIVE)try{const r=await fetch("/api/map");if(r.ok){I=await r.json();const a=document.getElementById("ihome");a.hidden=false}}catch(e){}
  if(I){plan();ips=LIVE&&I.some(r=>r.k==="p2p");document.getElementById("ips").checked=ips;document.getElementById("iplabel").hidden=false;document.getElementById("ips").onchange=e=>{ips=e.target.checked;draw()}}
  draw();home();fit();arrive();addEventListener("hashchange",arrive)}
if(LIVE)addEventListener("focus",async()=>{try{const r=await fetch("/api/map");if(r.ok){I=await r.json();plan();draw()}}catch(e){}});
start();
</script></body></html>
"""


# --------------------------------------------------------------------------- main
COLUMNS = {
    "name": ("router name", "name", "node name", "system name", "node", "hostname"),
    "ip": ("ip address", "ip", "management ip", "system ip"),
    "status": ("status",),
    "mac": ("mac address", "mac"),
    "region": ("region",),
}


def ask_password(user):
    """Hidden prompt in a terminal. The Run window of PyCharm is no terminal, so a small window asks there."""
    text = f"Password for {user} (asked once, used for all nodes): "
    if sys.stdin is not None and sys.stdin.isatty():
        return getpass.getpass(text)
    try:
        import tkinter
        from tkinter import simpledialog
        root = tkinter.Tk()
    except Exception:                       # no window possible: ask in the console
        return input("(the password will be visible) " + text).strip()
    print("Type the password in the small window that has opened (it may be behind PyCharm).", flush=True)
    root.withdraw()
    root.attributes("-topmost", True)
    password = simpledialog.askstring("LLDP map", f"Password for {user}:", show="*", parent=root)
    root.destroy()
    return password or ""


def find_node_list(given):
    if given and not Path(given).exists():
        sys.exit(f"Node list not found: {given}")
    if given and Path(given).is_file():
        return Path(given)
    for folder in [Path(given)] if given else dict.fromkeys((HERE, Path.cwd())):
        for name in ("nodes.csv", "nodes.xlsx", "nodes.txt"):
            if (folder / name).exists():
                return folder / name
    if given:
        sys.exit(f"No nodes.csv, nodes.xlsx or nodes.txt in {given}")
    return None


def output_paths(given, stamp):
    """Where the results go: {html, drawio, xlsx, raw}."""
    path = Path(given) if given else HERE / f"lldp_{stamp:%Y-%m-%d_%H%M}"
    if path.suffix.lower() in (".html", ".htm", ".xlsx", ".drawio"):
        folder, stem = path.parent, path.stem
        names = dict(html=f"{stem}.html", drawio=f"{stem}.drawio", xlsx=f"{stem}.xlsx", raw=f"{stem}_raw")
    else:
        folder = path
        names = dict(html="topology.html", drawio="topology.drawio", xlsx="links.xlsx", raw="raw")
    folder.mkdir(parents=True, exist_ok=True)
    return {k: folder / v for k, v in names.items()}


def save(write, path, stamp):
    """If the old file is open in Excel, Windows refuses to replace it: use another name."""
    try:
        write(path)
    except PermissionError:
        path = path.with_stem(f"{path.stem}_{stamp:%H%M%S}")
        write(path)
        print(f"  note     the old file is open, so the new one is {path.name}")
    return path


def read_cells(path):
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        book = load_workbook(path, read_only=True, data_only=True)
        rows = [["" if v is None else str(v) for v in row] for row in book.worksheets[0].iter_rows(values_only=True)]
        book.close()
        return rows
    data = path.read_bytes()
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        text = data.decode("utf-16")
    else:
        try:
            text = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = data.decode("cp1252", errors="replace")
    lines = [x for x in text.splitlines() if x.strip()]
    delimiter = max("\t,;", key=lambda d: lines[0].count(d)) if lines else ","
    return list(csv.reader(lines, delimiter=delimiter))


def read_inventory(path):
    """Read the node list. Returns the nodes that are in use."""
    where, nodes, seen = None, [], set()
    for row in read_cells(path):
        cells = [c.strip() for c in row]
        if where is None:
            low = [c.lower() for c in cells]
            found = {k: next((low.index(n) for n in names if n in low), None) for k, names in COLUMNS.items()}
            if found["name"] is not None and found["ip"] is not None:
                where = found
            continue
        rec = {k: cells[i] if i is not None and i < len(cells) else "" for k, i in where.items()}
        if not rec["name"] or rec["name"].startswith("#") or rec["status"].lower() in ("available", "free"):
            continue
        if rec["name"].upper() in seen:
            print(f"  note     {rec['name']} is in the list twice; the first line is used")
            continue
        seen.add(rec["name"].upper())
        rec["ip"] = rec["ip"].split("/")[0]
        rec["mac"] = norm_mac(rec["mac"])
        nodes.append(rec)
    if where is None:
        sys.exit(f'{path}: no heading line with "IP Address" and "Router Name" was found')
    return nodes


def region_of(name):
    return next((region for rule, region in REGION_RULES if re.search(rule, name, re.I)), "")


def answers(node, port):
    """Is the SSH port open? A quick test before any login."""
    try:
        socket.create_connection((node["ip"], port), timeout=8).close()
        return True
    except OSError:
        return False


def main():
    ap = argparse.ArgumentParser(description="Draw the network from LLDP on Nokia SR OS nodes")
    ap.add_argument("input", nargs="?", help="node list file, or the folder that holds it")
    ap.add_argument("output", nargs="?", help="output folder, or a file name such as network_map.html")
    ap.add_argument("--nodes", help="node list (default: nodes.csv, nodes.xlsx or nodes.txt)")
    ap.add_argument("--user", help="SSH user name")
    ap.add_argument("--port", type=int, default=22, help="SSH port (default 22)")
    ap.add_argument("--only", help="poll only nodes whose name contains this text")
    ap.add_argument("--from-logs", metavar="FOLDER", help="read saved session logs instead of logging in")
    ap.add_argument("--out", help="output folder")
    ap.add_argument("--title", default="LLDP network map")
    args = ap.parse_args()

    given_in, given_out = ((x or "").strip().rstrip('"') for x in (args.input or args.nodes, args.output or args.out))
    source = find_node_list(given_in)
    inventory = read_inventory(source) if source else []
    if source:
        print(f"Node list {source.name}: {len(inventory)} nodes in use")
    elif not args.from_logs:
        sys.exit("No node list found. Put nodes.csv, nodes.xlsx or nodes.txt next to the script.")
    stamp = dt.datetime.now()
    texts, failed = [], []

    if args.from_logs:
        files = sorted(p for p in Path(args.from_logs).iterdir() if p.suffix.lower() in (".txt", ".log"))
        if not files:
            sys.exit(f"No .txt or .log files in {args.from_logs}")
        texts = [(p.stem, p.read_text(encoding="utf-8", errors="replace")) for p in files]
        out = output_paths(given_out, stamp)
    else:
        todo = [n for n in inventory if not args.only or args.only.lower() in n["name"].lower()]
        for n in todo:
            if not n["ip"]:
                print(f"  skipped  {n['name']}: no IP in {source.name}")
        todo = [n for n in todo if n["ip"]]
        if not todo:
            sys.exit(f"No node to poll in {source.name}")
        user = args.user or SSH_USER or input("User name: ").strip()
        password = ask_password(user)
        if not password:
            sys.exit("No password entered.")
        out = output_paths(given_out, stamp)
        out["raw"].mkdir(exist_ok=True)
        print(f"Polling {len(todo)} nodes ...")

        def one(n):
            return poll(n, user, password, args.port)

        results = []
        with ThreadPoolExecutor(20) as pool:
            is_open = list(pool.map(lambda n: answers(n, args.port), todo))
        for n, ok in zip(todo, is_open):
            if not ok:
                failed.append((n, "not reachable on SSH"))
                print(f"  FAILED   {n['name']}: not reachable on SSH ({n['ip']})")
        todo = [n for n, ok in zip(todo, is_open) if ok]
        if not todo:
            sys.exit("No node answered on SSH. Check that this PC can reach these IP addresses.")
        # first node alone: a wrong password must not lock the account by failing on every node
        first, rest = todo[0], todo[1:]

        def collect(n, get):
            try:
                text = get()
            except Exception as err:            # one bad node must not stop the others
                failed.append((n, short_error(err)))
                print(f"  FAILED   {n['name']}: {short_error(err)}")
                return "Authentication" in type(err).__name__
            results.append((n["name"], text))
            safe = re.sub(r"[^A-Za-z0-9._-]", "_", n["name"])
            (out["raw"] / f"{safe}.txt").write_text(text, encoding="utf-8")
            print(f"  ok       {n['name']}")
            return False

        if collect(first, lambda: one(first)):
            sys.exit("Stopped after the first refused login, so the account is not locked on the other nodes.")
        with ThreadPoolExecutor(WORKERS) as pool:
            jobs = {pool.submit(one, n): n for n in rest}
            for job in as_completed(jobs):
                collect(jobs[job], job.result)
        texts = results

    parsed = {}
    for name, text in texts:
        for host, lines in split_by_host(text, name).items():
            node = parse_host(host, lines)
            if not (node["ports"] or node["table"] or node["remote"] or node["mac"]):
                continue
            old = parsed.get(node["name"].upper())
            if old:                             # same node in two logs
                for key in ("ports", "detail"):
                    old[key].update(node[key])
                for key in ("table", "remote", "ifs"):
                    old[key] += node[key]
                old["model"], old["mac"] = old["model"] or node["model"], old["mac"] or node["mac"]
            else:
                parsed[node["name"].upper()] = node
    if not parsed:
        sys.exit("No SR OS output was found, so there is nothing to draw.")

    topo = build(sorted(parsed.values(), key=lambda n: n["name"]), inventory, show_unseen=not args.only)
    topo["checks"] = [("Login failed", n["name"], "", f"{n['ip']}: {why}") for n, why in failed] + topo["checks"]
    print("Drawing ...")
    plan = place(topo)
    title = f"{args.title} \u2013 {stamp:%d %b %Y}"
    book = save(lambda path: write_xlsx(path, topo), out["xlsx"], stamp)
    save(lambda path: write_drawio(path, topo, plan), out["drawio"], stamp)
    page = save(lambda path: write_html(path, topo, plan, title, book.name), out["html"], stamp)

    backbone = sum(n["role"] == "aggr" for n in topo["nodes"].values())
    print(f"\n{len(parsed)} nodes read, {backbone} backbone nodes and {len(topo['links'])} links drawn, "
          f"{len(topo['checks'])} points to check")
    print(f"Open {page.resolve()}")


if __name__ == "__main__":
    main()
