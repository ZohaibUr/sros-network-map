#!/usr/bin/env python3
"""
ipam.py - the source of truth for the P2P and node IP addresses, linked to the network map

Needs lldp_map.py and vlan_map.py in the same folder.

RUN
    python "<path>\\ipam.py"         opens the IPAM page in your browser; stop it with Ctrl+C

WHAT IT DOES
    1. Reads the IP addresses from the last lldp_map.py results and adds the new ones.
    2. Shows them, and gives out the next free IP from the pools that you define.
    3. Shows each IP on the network map (VLAN_map_network.html).
    4. Reads your IP plan, if there is one next to this script: any .csv, .xlsx or .txt with the columns
       IP Address, Status, Switch Name (or Router Name), MAC Address, Serial Number.
       Where the plan and the network differ, both are shown under "To check".
    5. Updates that file when you ask for it: tab "IP plan" shows every change, and only the ticked rows
       are written. A copy of the file as it was is saved next to it first (name.backup_<date>_<time>).

NOTHING IS DELETED BY ITSELF
    Everything is kept in ipam.json next to this script. Reading the network only adds. If the network
    differs from a record, the record stays and the difference is shown under "To check".
    A record leaves the list only when you release it, and even then it stays under "Released".
    A copy of ipam.json is kept in ipam_backup for each day with a change.

The page is served on this PC only (127.0.0.1). It never changes anything on the nodes.
"""
import argparse
import csv
import datetime as dt
import getpass
import io
import ipaddress
import json
import os
import re
import secrets
import shutil
import subprocess
import sys
import threading
import urllib.request
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import lldp_map as lldp
import vlan_map as vm

HERE = Path(__file__).resolve().parent
PORT = 8765
ACTIVE = ("in use", "reserved")


class Refused(Exception):
    """A request that cannot be done; the text is shown to the user."""

    def __init__(self, text, **extra):
        super().__init__(text)
        self.extra = extra


def now():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M")


# --------------------------------------------------------------------------- the file
def load(path):
    if not path.exists():
        return dict(version=1, next_id=1, last_read="", pools=[], records=[], history=[])
    try:
        store = json.loads(path.read_text(encoding="utf-8"))
        store["records"], store["pools"], store["history"], store["next_id"]
    except (ValueError, KeyError, TypeError) as err:
        sys.exit(f"{path} cannot be read ({err}). It was not changed. Restore it from the ipam_backup folder.")
    return store


def save(path, store):
    """Keep one copy of the old file for each day, then replace the file in one step."""
    if path.exists():
        folder = path.with_name("ipam_backup")
        folder.mkdir(exist_ok=True)
        copy = folder / f"ipam_{dt.date.today():%Y-%m-%d}.json"
        if not copy.exists():
            shutil.copy2(path, copy)
    temp = path.with_name(path.name + ".tmp")
    with temp.open("w", encoding="utf-8") as f:
        json.dump(store, f, indent=1, ensure_ascii=False)
        f.flush()
        os.fsync(f.fileno())
    os.replace(temp, path)


def log(store, action, record, detail=""):
    store["history"].append(dict(time=now(), user=getpass.getuser(), action=action, id=record.get("id"),
                                 subnet=record.get("subnet", ""), detail=detail))


def add_record(store, **fields):
    record = dict(id=store["next_id"], key="", kind="p2p", subnet="", vrf="Base", status="in use", ends=[], purpose="",
                  source="", created=now(), last_seen="", observed=None, mac="", serial="", plan=None)
    record.update(fields)
    record["key"] = record["key"] or record["subnet"]
    store["next_id"] += 1
    store["records"].append(record)
    return record


# --------------------------------------------------------------------------- reading the network
def end(node="", ip="", port="", name="", seen=True):
    return dict(node=node, ip=ip, port=port, name=name, seen=seen)


def discover(topo):
    """IP addresses in the LLDP results: {key: dict(kind, subnet, vrf, ends, source)}."""
    nodes, near = topo["nodes"], {}
    for l in topo["links"]:
        for a, pa, la, b in ((l["a"], l["pa"], l["laga"], l["b"]), (l["b"], l["pb"], l["lagb"], l["a"])):
            for port in {pa.lower(), f"lag-{la}" if la else pa.lower()}:
                near.setdefault((a, port), set()).add(b)
    groups, found = {}, {}
    for key, n in topo["parsed"].items():
        for i in n["ifs"]:
            try:
                ip = ipaddress.ip_interface(i["ip"])
            except ValueError:
                continue
            groups.setdefault(ip.network, []).append((i["vrf"], key, i, ip))
    for net, members in groups.items():
        kind = {32: "node", 31: "p2p", 30: "p2p"}.get(net.prefixlen, "network")
        parts = [members]
        if kind == "p2p" and len(members) > 2:          # the same subnet used again in another VRF
            by_vrf = {}
            for m in members:
                by_vrf.setdefault(m[0], []).append(m)
            parts = list(by_vrf.values())
        for part in parts:
            vrf = "/".join(sorted({m[0] for m in part}))
            ends = [end(nodes[k]["name"], str(ip.ip), i["port"], i["name"]) for _, k, i, ip in part]
            if kind == "p2p" and len(ends) == 1:        # the far end was not read: its IP follows, LLDP gives its name
                _, k, i, ip = part[0]
                far = near.get((k, i["port"].split(":")[0].lower()), set())
                other = next((str(h) for h in net.hosts() if h != ip.ip), "")
                ends.append(end(nodes[next(iter(far))]["name"] if len(far) == 1 else "", other, seen=False))
            ends.sort(key=lambda e: ipaddress.ip_address(e["ip"]))
            found[str(net) if len(parts) == 1 else f"{net} {vrf}"] = dict(kind=kind, subnet=str(net), vrf=vrf, ends=ends,
                                                                         source="interface")
    for n in nodes.values():                            # node list and LLDP management address
        if n["ip"] and n["role"] in ("aggr", "accs"):
            try:
                net = str(ipaddress.ip_network(n["ip"]))
            except ValueError:
                continue
            old = found.setdefault(net, dict(kind="node", subnet=net, vrf="Base", ends=[], source="LLDP or node list"))
            if old["kind"] == "node" and all(e["node"] != n["name"] for e in old["ends"]):
                old["ends"].append(end(n["name"], n["ip"]))
    return found


def same_end(a, b):
    return a["ip"] == b["ip"] and (not a["node"] or not b["node"] or a["node"].upper() == b["node"].upper())


def differs(record, seen_ends):
    """What the network shows that the record does not say."""
    return [e for e in seen_ends if e["seen"] and not any(same_end(x, e) for x in record["ends"])]


def sync(store, found, when, had_interfaces):
    """Bring in what the network shows. Only adds and confirms; never removes or overwrites."""
    added = confirmed = 0
    active = {r["key"]: r for r in store["records"] if r["status"] in ACTIVE}
    released = {r["key"]: r for r in store["records"] if r["status"] == "released"}
    for key, f in found.items():
        r = active.get(key)
        if r is None:
            old = released.get(key)
            if old and old.get("released", "") >= when:
                continue                                # released after this reading
            r = add_record(store, key=key, kind=f["kind"], subnet=f["subnet"], vrf=f["vrf"], source=f["source"],
                           ends=[dict(e) for e in f["ends"]], last_seen=when)
            r["observed"] = dict(time=when, ends=f["ends"])
            log(store, "found on the network again" if old else "found on the network", r)
            added += 1
            continue
        if f["source"] != "interface" and r["source"] == "interface" and not had_interfaces:
            continue
        r["observed"], r["last_seen"] = dict(time=when, ends=f["ends"]), when
        if differs(r, f["ends"]):
            continue
        for e in f["ends"]:                             # fill in what the record leaves open
            mine = next((x for x in r["ends"] if x["ip"] == e["ip"]), None)
            if mine is None:
                r["ends"].append(dict(e))
                continue
            for field in ("node", "port", "name"):
                mine[field] = mine[field] or e[field]
            mine["seen"] = mine["seen"] or e["seen"]
        if r["status"] == "reserved" and any(e["seen"] for e in f["ends"]):
            r["status"] = "in use"
            log(store, "now in use", r, "seen on the network")
            confirmed += 1
    store["last_read"] = when
    store["interfaces_read"] = store.get("interfaces_read", False) or had_interfaces
    # what the last reading showed stays blocked, even when a record was released
    store["seen_now"] = sorted({f["subnet"] for f in found.values()})
    return added, confirmed


# --------------------------------------------------------------------------- the IP plan
PLAN_COLUMNS = {
    "ip": ("ip address", "ip"),
    "name": ("switch name", "router name", "node name", "name", "hostname"),
    "status": ("status",),
    "mac": ("mac address", "mac"),
    "serial": ("serial number", "serial", "serial no"),
}
FREE = ("available", "free")


def read_plans(folder, skip=()):
    """Every IP plan in the folder: [dict(ip, name, status, mac, serial, file)]."""
    out = []
    for path in sorted(folder.iterdir()):
        if path.suffix.lower() not in (".csv", ".xlsx", ".txt") or path.name.startswith("~$") \
                or ".backup_" in path.name or path.resolve() in skip:
            continue
        try:
            rows = lldp.read_cells(path)
        except Exception as err:                        # a damaged or locked file must not stop the IPAM
            print(f"  note  {path.name} could not be read: {err}")
            continue
        where = None
        for row in rows:
            cells = [str(c).strip() for c in row]
            if where is None:
                low = [c.lower() for c in cells]
                where = {k: next((low.index(n) for n in names if n in low), None) for k, names in PLAN_COLUMNS.items()}
                if where["ip"] is None or where["name"] is None or where["status"] is None:
                    where = None
                continue
            rec = {k: cells[i] if i is not None and i < len(cells) else "" for k, i in where.items()}
            try:
                rec["ip"] = str(ipaddress.IPv4Address(rec["ip"].split("/")[0]))
            except ValueError:
                continue
            out.append(dict(rec, mac=lldp.norm_mac(rec["mac"]), file=path.name))
    return out


def number_rule(store, plan):
    """
    Two ranges that are numbered in step, such as 10.1.0.X and 10.2.0.(X+31).
    Returns (range of the plan, other range, difference) when nearly all nodes with both IPs follow it.
    """
    mine = {p["name"].upper(): ipaddress.ip_address(p["ip"]) for p in plan if p["name"]}
    count, total = {}, {}
    for r in store["records"]:
        if r["kind"] == "node" and r["status"] in ACTIVE and len(r["ends"]) == 1:
            a, b = mine.get(r["ends"][0]["node"].upper()), ipaddress.ip_address(r["ends"][0]["ip"])
            if a and a != b:
                nets = (int(a) >> 8, int(b) >> 8)
                total[nets] = total.get(nets, 0) + 1
                key = (*nets, int(a) - int(b))
                count[key] = count.get(key, 0) + 1
    best = max(count, key=count.get, default=None)
    return best if best and count[best] >= 20 and count[best] >= 0.9 * total[best[:2]] else None


def sync_plan(store, plan, when):
    """Add what the plan holds and note where it differs. Records are not overwritten."""
    active = {r["key"]: r for r in store["records"] if r["status"] in ACTIVE}
    known, added = {r["key"] for r in store["records"]}, 0
    for r in store["records"]:
        r["plan"] = None
    for p in plan:
        key, free = f"{p['ip']}/32", p["status"].lower() in FREE
        r = active.get(key)
        if r is None:
            if free or key in known:                    # free, or released by the user
                continue
            r = add_record(store, kind="node", subnet=key, source="IP plan", ends=[end(p["name"], p["ip"], seen=False)],
                           status="reserved" if p["status"].lower() == "reserved" else "in use",
                           purpose="" if p["status"].lower() in ("used", "in use", "reserved", "") else f"IP plan: {p['status']}")
            log(store, "taken from the IP plan", r, p["file"])
            active[key] = r
            known.add(key)
            added += 1
        r["plan"] = {k: p[k] for k in ("name", "status", "mac", "serial", "file")}
        same = p["name"] and any(e["node"].upper() == p["name"].upper() for e in r["ends"])
        if p["name"] and r["ends"] and not r["ends"][0]["node"]:
            r["ends"][0]["node"], same = p["name"], True
        if same:
            r["serial"] = r.get("serial") or p["serial"]
    if not plan:
        return 0
    lowest = min(ipaddress.ip_address(p["ip"]) for p in plan)
    rule = number_rule(store, plan)
    store["held"], store["rule"] = [], list(rule) if rule else None
    if rule:                                            # keep the partner IP of nodes that the network does not show
        taken_now = {r["subnet"] for r in store["records"] if r["status"] in ACTIVE}
        for p in plan:
            if p["status"].lower() not in FREE and int(ipaddress.ip_address(p["ip"])) >> 8 == rule[0]:
                other = ipaddress.ip_address(int(ipaddress.ip_address(p["ip"])) - rule[2])
                if int(other) >> 8 == rule[1] and f"{other}/32" not in taken_now and int(other) & 255:
                    store["held"].append(dict(subnet=f"{other}/32", node=p["name"], ip=p["ip"]))
    # one pool for the range of the plan, from its first line on
    if any(p["status"].lower() in FREE for p in plan):
        net = ipaddress.ip_network(f"{lowest}/24", strict=False)
        if all(ipaddress.ip_address(p["ip"]) in net for p in plan) and not any(
                q["prefix"] == 32 and ipaddress.ip_network(q["range"]).overlaps(net) for q in store["pools"]):
            pool = dict(id=store["next_id"], name="Switch IPs", range=str(net), prefix=32, first=str(lowest))
            store["next_id"] += 1
            store["pools"].append(pool)
            log(store, "pool added", dict(subnet=str(net)), f"from the IP plan, starting at {lowest}")
    return added


def plan_changes(store, plan):
    """What the plan file would need to match the IPAM: [dict(ip, file, changes, fill, note)]. Only lines that it has."""
    active = {r["key"]: r for r in store["records"] if r["status"] in ACTIVE}
    released = {r["key"] for r in store["records"] if r["status"] == "released"}
    named, out = {}, []
    for r in active.values():
        for e in r["ends"]:
            if r["kind"] == "node" and e["node"]:
                named.setdefault(e["node"].upper(), []).append(r["key"])
    for p in plan:
        key, free = f"{p['ip']}/32", p["status"].lower() in FREE
        r, new, note = active.get(key), {}, ""
        if r is None:
            if key not in released or (free and not p["name"]):
                continue
            new = dict(status="Available", name="", mac="", serial="")
            note = "Released in the IPAM."
        elif len(r["ends"]) == 1:
            node = r["ends"][0]["node"]
            if r["status"] == "reserved":
                new["status"] = "Reserved"
            elif free or p["status"].lower() in ("reserved", ""):
                new["status"] = "Used"
            if node:
                other = node.upper() != p["name"].upper()
                new["name"] = node if other else p["name"]
                for field in ("mac", "serial"):         # details of another switch must not stay in the line
                    if r.get(field) or other:
                        new[field] = r.get(field, "")
                if other and p["name"] and not (p["serial"] and p["serial"] == r.get("serial")) and named.get(p["name"].upper(), []) in ([], [key]):
                    note = f"{p['name']} then has no IP in the file."
        changes = [dict(field=k, old=p[k], new=v) for k, v in new.items() if v.upper() != p[k].upper()]
        if changes:
            out.append(dict(ip=p["ip"], file=p["file"], changes=changes, note=note, fill=all(not c["old"] for c in changes)))
    return out


def write_plan(path, wanted):
    """
    Change single cells of the plan file; every other line stays exactly as it is.
    wanted: {ip: {field: new value}}. Returns the name of the backup.
    """
    def columns(cells):
        low = [str(c or "").strip().lower() for c in cells]
        where = {k: next((low.index(n) for n in names if n in low), None) for k, names in PLAN_COLUMNS.items()}
        return where if None not in (where["ip"], where["name"], where["status"]) else None

    def ip_of(value):
        return str(value or "").strip().split("/")[0]
    if any(v[:1] in ("=", "+", "-", "@") for cells in wanted.values() for v in cells.values()):
        raise Refused("A value starts with = + - or @, which Excel would run as a formula. Correct it in the IPAM first.")
    done, temp = set(), path.with_name(path.name + ".tmp")
    if path.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook
        book = load_workbook(path)
        where = None
        for row in book.worksheets[0].iter_rows():
            if where is None:
                where = columns([c.value for c in row])
            elif ip_of(row[where["ip"]].value) in wanted:
                ip = ip_of(row[where["ip"]].value)
                for field, value in wanted[ip].items():
                    if where[field] is not None:
                        row[where[field]].value = value or None
                        if value:
                            row[where[field]].data_type = "s"
                done.add(ip)

        def store_to(target):
            with target.open("wb") as f:
                book.save(f)
    else:
        data = path.read_bytes()
        if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
            code, mark = ("utf-16-le", b"\xff\xfe") if data[:2] == b"\xff\xfe" else ("utf-16-be", b"\xfe\xff")
        else:
            code, mark = "utf-8", b"\xef\xbb\xbf" if data[:3] == b"\xef\xbb\xbf" else b""
            try:
                data.decode("utf-8")
            except UnicodeDecodeError:
                code = "cp1252"
        lines = re.findall(r"[^\r\n]*(?:\r\n|\n|\r)|[^\r\n]+", data[len(mark):].decode(code))
        first = next((x for x in lines if x.strip()), "")
        cut, where = max("\t,;", key=first.count), None
        macs = re.findall(lldp.MAC, "".join(lines))      # write MACs the way the file writes them
        lower = sum(m == m.lower() for m in macs) * 2 >= len(macs)
        for n, line in enumerate(lines):
            body = line.rstrip("\r\n")
            if body.count('"') % 2:
                raise Refused(f"{path.name} has a cell with a line break, so it cannot be updated safely. Nothing was changed.")
            cells = next(csv.reader([body], delimiter=cut), [])
            if where is None:
                where = columns(cells)
                continue
            ip = ip_of(cells[where["ip"]]) if where["ip"] < len(cells) else ""
            if ip in wanted:
                for field, value in wanted[ip].items():
                    if where[field] is not None:
                        cells += [""] * (where[field] + 1 - len(cells))
                        cells[where[field]] = value.lower() if field == "mac" and lower else value
                text = io.StringIO()
                csv.writer(text, delimiter=cut, lineterminator="").writerow(cells)
                lines[n] = text.getvalue() + line[len(body):]
                done.add(ip)
        new = mark + "".join(lines).encode(code, errors="strict" if code != "cp1252" else "replace")

        def store_to(target):
            target.write_bytes(new)
    if done != set(wanted):
        raise Refused(f"{', '.join(sorted(set(wanted) - done))} is no longer in {path.name}. Nothing was changed.")
    backup = path.with_name(f"{path.stem}.backup_{dt.datetime.now():%Y-%m-%d_%H%M%S}{path.suffix}")
    while backup.exists():                              # never replace an earlier copy
        backup = backup.with_name(f"{backup.stem}a{backup.suffix}")
    try:
        store_to(temp)
        shutil.copy2(path, backup)
        os.replace(temp, path)
    except PermissionError:
        temp.unlink(missing_ok=True)
        backup.unlink(missing_ok=True)
        raise Refused(f"{path.name} is open in another program, probably Excel. Close it there and try again. "
                      "Nothing was changed.") from None
    return backup.name


def suggestions(store):
    """{record id: [name]}: names that the plan or the numbering gives for a record, to take over with one click."""
    out, rule = {}, store.get("rule")
    active = {r["key"]: r for r in store["records"] if r["status"] in ACTIVE and r["kind"] == "node"}
    listed = {r["plan"]["name"].upper() for r in active.values() if r.get("plan")}
    for key, r in active.items():
        node, names = r["ends"][0]["node"] if r["ends"] else "", []
        if r.get("plan") and r["plan"]["name"] and r["plan"]["name"].upper() != node.upper():
            names.append(r["plan"]["name"])
        n = int(ipaddress.ip_network(key.split(" ")[0]).network_address)
        if rule and n >> 8 == rule[0] and r.get("plan") and not r["last_seen"]:
            other = active.get(f"{ipaddress.ip_address(n - rule[2])}/32")
            owner = other["ends"][0]["node"] if other and other["ends"] else ""
            if owner and owner.upper() not in listed and owner.upper() != node.upper():
                names.append(owner)
        if names:
            out[r["id"]] = names
    return out


def plan_checks(store, macs, note):
    """Where the IP plan and the network do not agree."""
    active = [r for r in store["records"] if r["status"] in ACTIVE and r["kind"] == "node"]
    if not any(r.get("plan") for r in active):
        return
    names = {r["plan"]["name"].upper() for r in active if r.get("plan")}
    by_ip, rule = {r["subnet"]: r for r in active}, store.get("rule")

    def partner(r, sign):
        n = int(ipaddress.ip_network(r["subnet"]).network_address)
        if rule and n >> 8 == rule[0 if sign < 0 else 1]:
            return by_ip.get(f"{ipaddress.ip_address(n + sign * rule[2])}/32")
        return None
    for r in active:
        p, node = r.get("plan"), next((e["node"] for e in r["ends"] if e["node"]), "")
        seen = bool(r["last_seen"])
        if p:
            if p["status"].lower() in FREE:
                note(r, "The IP plan still has this IP as available." if r["status"] == "in use" else
                     "Reserved here; the IP plan still has it as available.")
            elif p["name"] and node and p["name"].upper() != node.upper():
                note(r, f"The IP plan has this IP for {p['name']}" + (f", the network shows {node}." if seen else "."))
            elif not p["name"]:
                note(r, "The IP plan has no name for this IP" + (f"; it is {node}." if node else "."))
            real = macs.get(node.upper(), "")
            if p["mac"] and real and p["mac"].upper() != real.upper() and p["name"].upper() == node.upper():
                note(r, f"The IP plan has MAC {p['mac'].upper()}, the network shows {real.upper()}.")
            if macs and p["name"] and p["name"].upper() not in macs and node.upper() == p["name"].upper():      # macs: every node that LLDP sees
                other = partner(r, -1)
                owner = other and next((e["node"] for e in other["ends"]), "")
                note(r, "LLDP does not see this switch." + (
                    f" By its number this IP belongs to {owner}; check the name in the IP plan."
                    if owner and owner.upper() != p["name"].upper() else ""))
        elif seen and node and rule and int(ipaddress.ip_network(r["subnet"]).network_address) >> 8 == rule[1] \
                and node.upper() not in names:
            other = partner(r, 1)
            note(r, f"{node} is not in the IP plan." + (
                f" By its number it should be {other['subnet'][:-3]}, where the plan has {other['plan']['name']}."
                if other and other.get("plan") and other["plan"]["name"] else ""))


def checks(store, polled, had_interfaces, macs=None):
    """{record id: [text]}"""
    out, active = {}, [r for r in store["records"] if r["status"] in ACTIVE]

    def note(r, text):
        out.setdefault(r["id"], []).append(text)
    for r in active:
        seen = r["observed"]
        if seen and seen["time"] == store["last_read"]:
            for e in differs(r, seen["ends"]):
                note(r, f"The network shows {e['ip']} on {e['node']} {e['port']}".rstrip() + ", which is not in this record.")
            if r["kind"] != "network":
                ips = [e["ip"] for e in seen["ends"] if e["seen"]]
                for ip in sorted({x for x in ips if ips.count(x) > 1}):
                    note(r, f"{ip} is on more than one node: " + ", ".join(e["node"] for e in seen["ends"] if e["ip"] == ip) + ".")
        elif r["last_seen"] and r["status"] == "in use" and (r["source"] != "interface" or had_interfaces):
            where = [e["node"] for e in r["ends"] if e["node"]]
            if r["source"] != "interface" or any(n.upper() in polled for n in where):
                note(r, f"Not seen in the last reading. Last seen {r['last_seen']}.")
    nets = sorted(((ipaddress.ip_network(r["subnet"]), r) for r in active),
                  key=lambda x: (int(x[0].network_address), x[0].prefixlen))
    wide = []
    for net, r in nets:                                 # subnets that overlap
        wide = [(n, o) for n, o in wide if n.broadcast_address >= net.network_address]
        for n, o in wide:
            if r["kind"] == "node" and o["kind"] != "node":
                continue                                # an interface IP inside its own subnet
            if n != net or o["vrf"] == r["vrf"]:
                note(r, f"Overlaps {n}.")
                note(o, f"Overlaps {net}.")
        wide.append((net, r))
    plan_checks(store, macs or {}, note)
    return out


# --------------------------------------------------------------------------- giving out addresses
def taken(store):
    """Merged address ranges that must not be given out."""
    nets = [ipaddress.ip_network(r["subnet"]) for r in store["records"] if r["status"] in ACTIVE]
    nets += [ipaddress.ip_network(s) for s in store.get("seen_now", [])]
    nets += [ipaddress.ip_network(h["subnet"]) for h in store.get("held", [])]
    out = []
    for lo, hi in sorted((int(n.network_address), int(n.broadcast_address)) for n in nets):
        if out and lo <= out[-1][1] + 1:
            out[-1][1] = max(out[-1][1], hi)
        else:
            out.append([lo, hi])
    return out


def next_free(store, pool):
    net, size = ipaddress.ip_network(pool["range"]), 2 ** (32 - pool["prefix"])
    at, last = int(net.network_address), int(net.broadcast_address)
    edge = pool["prefix"] == 32 and net.prefixlen < 31  # .0 and .255 are no node addresses
    if edge:
        at, last = at + 1, last - 1
    if pool.get("first"):
        at = max(at, int(ipaddress.ip_address(pool["first"])))
    for lo, hi in taken(store):
        if hi < at:
            continue
        if lo > at + size - 1:
            break
        at = (hi // size + 1) * size
    if at + size - 1 > last:
        raise Refused(f"The pool {pool['name']} ({pool['range']}) has no free /{pool['prefix']} left.")
    return ipaddress.ip_network((at, pool["prefix"]))


def pool_use(store, pool):
    net, size, used = ipaddress.ip_network(pool["range"]), 2 ** (32 - pool["prefix"]), 0
    edge = pool["prefix"] == 32 and net.prefixlen < 31
    start, stop = int(net.network_address) + edge, int(net.broadcast_address) - edge
    if pool.get("first"):
        start = max(start, int(ipaddress.ip_address(pool["first"])))
    for lo, hi in taken(store):
        lo, hi = max(lo, start), min(hi, stop)
        if lo <= hi:
            used += hi // size - lo // size + 1
    total = (stop - start + 1) // size
    return dict(used=min(used, total), total=total)


def suggested_pools(store):
    """Ranges that the network already uses in this way. The user decides."""
    count, out = {}, []
    for r in store["records"]:
        if r["status"] in ACTIVE and r["kind"] in ("p2p", "node"):
            net = ipaddress.ip_network(r["subnet"])
            key = (str(net.supernet(new_prefix=24)), net.prefixlen)
            count[key] = count.get(key, 0) + 1
    have = [(ipaddress.ip_network(p["range"]), p["prefix"]) for p in store["pools"]]
    for (net, prefix), n in sorted(count.items(), key=lambda x: -x[1]):
        if n >= 3 and not any(p == prefix and ipaddress.ip_network(net).subnet_of(h) for h, p in have):
            out.append(dict(range=net, prefix=prefix, count=n))
    return out[:8]


def ping(ip):
    """True when the address answers. False proves nothing."""
    command = ["ping", "-n", "1", "-w", "800", ip] if os.name == "nt" else ["ping", "-c", "1", "-W", "1", ip]
    try:
        done = subprocess.run(command, capture_output=True, text=True, timeout=4, errors="replace",
                              creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except (OSError, subprocess.SubprocessError):
        return False
    return "ttl=" in done.stdout.lower()


def text_of(body, key, longest=120):
    value = body.get(key) or ""
    if not isinstance(value, str) or len(value) > longest:
        raise Refused(f"The value of {key} is not valid.")
    return re.sub(r"[\x00-\x1f]", " ", value).strip()


def find(store, body):
    r = next((r for r in store["records"] if r["id"] == body.get("id")), None)
    if r is None:
        raise Refused("This record no longer exists. Reload the page.")
    return r


def do_pool(store, body):
    try:
        net = ipaddress.ip_network(text_of(body, "range"))
    except ValueError as err:
        raise Refused(f"This is not a valid range: {err}.") from None
    prefix = body.get("prefix")
    if net.version != 4 or prefix not in (30, 31, 32) or net.prefixlen > prefix:
        raise Refused(f"The range {net} is too small for this type, or it is not IPv4.")
    for p in store["pools"]:
        if p["prefix"] == prefix and ipaddress.ip_network(p["range"]).overlaps(net):
            raise Refused(f"This range overlaps the pool {p['name']} ({p['range']}).")
    pool = dict(id=store["next_id"], name=text_of(body, "name", 60) or str(net), range=str(net), prefix=prefix)
    store["next_id"] += 1
    store["pools"].append(pool)
    log(store, "pool added", dict(subnet=str(net)), f"{pool['name']}, /{prefix}")
    return pool


def do_assign(store, body, probe=ping):
    pool = next((p for p in store["pools"] if p["id"] == body.get("pool")), None)
    wish = text_of(body, "subnet")
    if wish:
        try:
            net = ipaddress.ip_network(wish)
        except ValueError as err:
            raise Refused(f"This is not a valid subnet: {err}.") from None
        if net.version != 4 or net.prefixlen < 30:
            raise Refused("Give an IPv4 /30 or /31 for a P2P link, or a /32 for a node.")
        lo, hi = int(net.network_address), int(net.broadcast_address)
        if any(a <= hi and lo <= b for a, b in taken(store)):
            who = next((r for r in store["records"] if r["status"] in ACTIVE
                        and ipaddress.ip_network(r["subnet"]).overlaps(net)), None)
            held = next((h for h in store.get("held", []) if ipaddress.ip_network(h["subnet"]).overlaps(net)), None)
            if held and not who:
                raise Refused(f"{net} is kept back: by its number it belongs to {held['node'] or 'the switch'} ({held['ip']}).")
            raise Refused(f"{net} is not free: " + (f"{who['subnet']} is {who['status']} for "
                          + (" and ".join(e["node"] for e in who["ends"] if e["node"]) or who["purpose"] or "an unknown node")
                          if who else "the network still showed it in the last reading") + ".")
    elif pool:
        net = next_free(store, pool)
    else:
        raise Refused("Choose a pool, or type the subnet.")
    kind = "node" if net.prefixlen == 32 else "p2p"
    status = "in use" if body.get("status") == "in use" else "reserved"
    names = [(text_of(body, "a", 64), text_of(body, "port_a", 40)), (text_of(body, "b", 64), text_of(body, "port_b", 40))]
    purpose = text_of(body, "purpose", 200)
    if not names[0][0] and not purpose:
        raise Refused("Say which node it is for, or give a purpose.")
    if kind == "p2p" and names[0][0] and names[0][0].upper() == names[1][0].upper():
        raise Refused("Both ends are the same node.")
    ips = [str(h) for h in net.hosts()]
    if status == "reserved" and not body.get("force"):
        busy = [ip for ip in ips if probe(ip)]
        if busy:
            raise Refused(f"{' and '.join(busy)} already answers to ping, so {net} is used by something that is not in this list.",
                          busy=str(net))
    ends = [end(n, ip, p, seen=False) for (n, p), ip in zip(names, ips)]
    r = add_record(store, kind=kind, subnet=str(net), status=status, ends=ends, purpose=purpose, source="you")
    log(store, "reserved" if status == "reserved" else "added as in use", r,
        ", ".join(f"{e['node'] or '?'} {e['ip']}" for e in ends))
    return r


def do_edit(store, body):
    r = find(store, body)
    if r["status"] not in ACTIVE:
        raise Refused("A released record cannot be changed.")
    changes = []
    purpose = text_of(body, "purpose", 200)
    if purpose != r["purpose"]:
        changes.append(f"purpose: {r['purpose'] or 'empty'} to {purpose or 'empty'}")
        r["purpose"] = purpose
    for field, title in (("mac", "MAC"), ("serial", "serial number")):
        if field in body:
            value = text_of(body, field, 40)
            if value != r.get(field, ""):
                changes.append(f"{title}: {r.get(field) or 'empty'} to {value or 'empty'}")
                r[field] = value
    given = body.get("ends")
    if isinstance(given, list) and len(given) == len(r["ends"]):
        for mine, e in zip(r["ends"], given):
            for field in ("node", "port"):
                value = text_of(e, field, 64)
                if value != mine[field]:
                    changes.append(f"{mine['ip']} {field}: {mine[field] or 'empty'} to {value or 'empty'}")
                    mine[field] = value
    if body.get("status") in ACTIVE and body["status"] != r["status"]:
        changes.append(f"status: {r['status']} to {body['status']}")
        r["status"] = body["status"]
    if changes:
        log(store, "changed", r, "; ".join(changes))
    return r


def do_accept(store, body):
    r = find(store, body)
    if not r["observed"] or r["status"] not in ACTIVE:
        raise Refused("The network shows nothing for this record.")
    old = ", ".join(f"{e['node'] or '?'} {e['ip']}" for e in r["ends"])
    r["ends"] = [dict(e) for e in r["observed"]["ends"]]
    r["status"] = "in use"
    log(store, "network values taken over", r, f"before: {old}")
    return r


def do_release(store, body):
    r = find(store, body)
    if r["status"] not in ACTIVE:
        raise Refused("This record is already released.")
    if body.get("confirm") != r["subnet"]:
        raise Refused("The release was not confirmed.")
    r["status"], r["released"] = "released", now()
    log(store, "released", r, ", ".join(f"{e['node'] or '?'} {e['ip']}" for e in r["ends"]))
    return r


ACTIONS = dict(pool=do_pool, assign=do_assign, edit=do_edit, accept=do_accept, release=do_release)


# --------------------------------------------------------------------------- output
def map_data(store):
    """Records in the short form that the network map uses."""
    return [dict(k=r["kind"], s=r["subnet"], st=r["status"], p=r["purpose"],
                 e=[[e["node"].upper(), e["node"], e["ip"], e["port"]] for e in r["ends"]])
            for r in store["records"] if r["status"] in ACTIVE and r["kind"] != "network"]


def excel(store, notes):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    book = Workbook()

    def sheet(ws, head, rows, widths):
        ws.append(head)
        for row in rows:
            ws.append(row)
        for line in ws.iter_rows(min_row=2):
            for cell in line:
                if isinstance(cell.value, str):
                    cell.data_type = "s"
        for cell, w in zip(ws[1], widths):
            cell.font, cell.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="0B4F8A")
            ws.column_dimensions[get_column_letter(cell.column)].width = w
        ws.freeze_panes, ws.auto_filter.ref = "A2", ws.dimensions

    def order(rows):
        return sorted(rows, key=lambda r: ipaddress.ip_network(r["subnet"]))
    active = [r for r in store["records"] if r["status"] in ACTIVE]

    def p2p(rows):
        for r in order(rows):
            a, b = (r["ends"] + [end(), end()])[:2]
            yield [r["subnet"], r["status"], a["node"], a["port"], a["ip"], b["node"], b["port"], b["ip"], r["purpose"],
                   r["vrf"], r["source"], r["created"], r["last_seen"], " ".join(notes.get(r["id"], []))]
    head = ["Subnet", "Status", "Node A", "Port A", "IP A", "Node B", "Port B", "IP B", "Purpose", "Router instance", "Source",
            "Added", "Last seen", "To check"]
    widths = [19, 10, 26, 14, 16, 26, 14, 16, 36, 15, 18, 17, 17, 60]
    ws = book.active
    ws.title = "P2P links"
    sheet(ws, head, p2p(r for r in active if r["kind"] == "p2p"), widths)
    sheet(book.create_sheet("Node IPs"), ["IP Address", "Subnet Mask", "Status", "Switch Name", "MAC Address", "Serial Number", "Purpose", "Added", "Last seen", "To check"],
          [[r["subnet"].split("/")[0], "255.255.255.255", "Used" if r["status"] == "in use" else "Reserved",
            ", ".join(e["node"] for e in r["ends"] if e["node"]), r.get("mac", ""), r.get("serial", ""), r["purpose"], r["created"], r["last_seen"],
            " ".join(notes.get(r["id"], []))] for r in order(r for r in active if r["kind"] == "node")],
          [17, 17, 11, 30, 20, 16, 30, 17, 17, 90])
    sheet(book.create_sheet("Other networks"), ["Subnet", "Router instance", "Interfaces", "Purpose", "Last seen"],
          [[r["subnet"], r["vrf"], ", ".join(f"{e['node']} {e['name']} {e['ip']}" for e in r["ends"]), r["purpose"], r["last_seen"]]
           for r in order(r for r in active if r["kind"] == "network")], [19, 15, 80, 36, 17])
    sheet(book.create_sheet("Released"), head[:-1] + ["Released"],
          [row[:-1] + [r["released"]] for r in order(r for r in store["records"] if r["status"] == "released")
           for row in p2p([r])], widths[:-1] + [17])
    sheet(book.create_sheet("History"), ["Time", "User", "Action", "Subnet", "Detail"],
          [[h["time"], h["user"], h["action"], h["subnet"], h["detail"]] for h in reversed(store["history"])], [17, 16, 28, 19, 90])
    out = io.BytesIO()
    book.save(out)
    return out.getvalue()


# --------------------------------------------------------------------------- the page and its server
class App:
    def __init__(self, path, results, node_list):
        self.path, self.results, self.node_list = path, results, node_list
        self.lock, self.token, self.store = threading.RLock(), secrets.token_urlsafe(24), load(path)
        self.nodes, self.ports, self.polled, self.had, self.message, self.macs = [], {}, set(), False, "", {}
        self.plan, self.rows = [], []

    def read_network(self):
        with self.lock:
            try:
                folder = vm.raw_folder(self.results)
            except SystemExit as err:               # vlan_map.py stops here; this page can work without results
                self.message = str(err)
                return 0, 0, self.read_plan(json.loads(json.dumps(self.store)))
            topo = vm.read_topology(folder, lldp.find_node_list(self.node_list))
            when = dt.datetime.fromtimestamp(max(p.stat().st_mtime for p in folder.glob("*.txt"))).strftime("%Y-%m-%d %H:%M")
            self.had = any(n["ifs"] for n in topo["parsed"].values())
            self.polled = set(topo["parsed"])
            self.nodes = sorted(n["name"] for n in topo["nodes"].values() if n["role"] in ("aggr", "accs"))
            self.macs = {k: n["mac"] for k, n in topo["nodes"].items() if n["mac"]}
            self.ports = {}
            for l in topo["links"]:
                a, b = topo["nodes"][l["a"]]["name"], topo["nodes"][l["b"]]["name"]
                self.ports.setdefault(a, {}).setdefault(b, f"lag-{l['laga']}" if l["laga"] else l["pa"])
                self.ports.setdefault(b, {}).setdefault(a, f"lag-{l['lagb']}" if l["lagb"] else l["pb"])
            self.message = "" if self.had else (
                "The last LLDP results hold no interface IPs, so the current P2P links are not here yet. "
                "Run the new lldp_map.py, then click Read network.")
            page = HERE / "VLAN_map_network.html"
            if not page.exists() or page.stat().st_mtime < max(p.stat().st_mtime for p in folder.glob("*.txt")):
                self.message = (self.message + " The maps are missing or older than the last LLDP run: run vlan_map.py.").strip()
            store = json.loads(json.dumps(self.store))
            added, confirmed = sync(store, discover(topo), when, self.had)
            return added, confirmed, self.read_plan(store)

    def read_plan(self, store):
        """Bring in the IP plan, then save when anything changed."""
        nodes = lldp.find_node_list(self.node_list)
        plan = read_plans(HERE, {nodes.resolve()} if nodes else set())
        added = sync_plan(store, plan, now()) if plan or any(r.get("plan") for r in store["records"]) else 0
        self.plan, self.rows = sorted({p["file"] for p in plan}), plan
        for r in store["records"]:                      # the MAC that the network shows, else the one in the plan
            if r["kind"] == "node" and r["status"] in ACTIVE and len(r["ends"]) == 1 and not r.get("mac"):
                node, p = r["ends"][0]["node"].upper(), r.get("plan") or {}
                r["mac"] = self.macs.get(node, "") or (p.get("mac", "") if p.get("name", "").upper() == node else "")
        if store != self.store:
            save(self.path, store)
            self.store = store
        return added

    def update_file(self, body):
        """Write the rows that the user ticked. What he saw must still be what the file needs."""
        items = body.get("items")
        if not isinstance(items, list) or not items:
            raise Refused("Tick at least one row.")
        with self.lock:
            store = json.loads(json.dumps(self.store))
            nodes = lldp.find_node_list(self.node_list)
            need = {(c["file"], c["ip"]): c["changes"] for c in plan_changes(store, read_plans(HERE, {nodes.resolve()} if nodes else set()))}
            files = {}
            for i in items:
                key = (i.get("file"), i.get("ip")) if isinstance(i, dict) else None
                if key not in need or need[key] != i.get("changes"):
                    self.read_plan(store)
                    raise Refused("The file or the IPAM changed in the meantime. Nothing was written; look at the list again.")
                files.setdefault(key[0], {})[key[1]] = {c["field"]: c["new"] for c in need[key]}
            backups = []
            for name, wanted in files.items():
                backups.append(write_plan(HERE / name, wanted))
                for ip, cells in wanted.items():
                    r = next((r for r in store["records"] if r["key"] == f"{ip}/32" and r["status"] in ACTIVE), dict(subnet=f"{ip}/32"))
                    log(store, "written to the IP plan", r, f"{name}: " + "; ".join(
                        f"{c['field']}: {c['old'] or 'empty'} to {c['new'] or 'empty'}" for c in need[name, ip]))
            self.read_plan(store)
            return dict(rows=len(items), files=sorted(files), backups=backups)

    def data(self):
        with self.lock:
            s = self.store
            return dict(records=s["records"], history=s["history"][-400:], last_read=s["last_read"], message=self.message,
                        p2p_known=bool(s.get("interfaces_read")),
                        checks=checks(s, self.polled, self.had, self.macs), held=s.get("held", []), plan=self.plan,
                        pending=plan_changes(s, self.rows), names=suggestions(s), nodes=self.nodes, ports=self.ports,
                        pools=[dict(p, **pool_use(s, p)) for p in s["pools"]], suggested=suggested_pools(s),
                        maps=[p for p in ("Network_home.html", "VLAN_map_network.html", "VLAN_map.html") if (HERE / p).exists()])

    def act(self, name, body):
        if name == "read":
            added, confirmed, planned = self.read_network()
            return dict(added=added, confirmed=confirmed, planned=planned)
        if name == "update":
            return self.update_file(body)
        if name == "next":
            with self.lock:
                pool = next((p for p in self.store["pools"] if p["id"] == body.get("pool")), None)
                if not pool:
                    raise Refused("Choose a pool.")
                net = next_free(self.store, pool)
                return dict(subnet=str(net), ips=[str(h) for h in net.hosts()])
        with self.lock:                             # work on a copy, so that a refusal or a full disk changes nothing
            store = json.loads(json.dumps(self.store))
            result = ACTIONS[name](store, body)
            save(self.path, store)
            self.store = store
            return result


def handler(app, port):
    class Handler(BaseHTTPRequestHandler):
        def answer(self, code, body, kind="application/json; charset=utf-8", **headers):
            data = body if isinstance(body, bytes) else (body if isinstance(body, str) else json.dumps(body)).encode("utf-8")
            self.send_response(code)
            self.send_header("Content-Type", kind)
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.send_header("X-Frame-Options", "DENY")
            for k, v in headers.items():
                self.send_header(k.replace("_", "-"), v)
            self.end_headers()
            self.wfile.write(data)

        def local(self):
            """Only this PC, and only under its own name: other web sites cannot reach the page."""
            if self.headers.get("Host") in (f"127.0.0.1:{port}", f"localhost:{port}"):
                return True
            self.answer(403, dict(error="Not allowed"))
            return False

        def do_GET(self):
            if not self.local():
                return
            path = self.path.split("?")[0]
            if path == "/":
                self.answer(200, PAGE.replace("__TOKEN__", app.token), "text/html; charset=utf-8")
            elif path == "/api/hello":
                self.answer(200, dict(app="net-ipam", file=str(app.path)))
            elif path == "/api/data":
                self.answer(200, app.data())
            elif path == "/api/map":
                with app.lock:
                    self.answer(200, map_data(app.store))
            elif path == "/IPAM.xlsx":
                with app.lock:
                    book = excel(app.store, checks(app.store, app.polled, app.had, app.macs))
                self.answer(200, book, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            Content_Disposition=f'attachment; filename="IPAM_{dt.date.today():%Y-%m-%d}.xlsx"')
            elif (path in ("/Network_home.html", "/VLAN_map.html", "/VLAN_map_network.html")
                  or re.fullmatch(r"/\w[\w.-]*/topology\.html", path)) and (HERE / path[1:]).is_file():
                self.answer(200, (HERE / path[1:]).read_bytes(), "text/html; charset=utf-8")
            else:
                self.answer(404, "This page does not exist. For the maps, run vlan_map.py first.", "text/plain; charset=utf-8")

        def do_POST(self):
            if not self.local():
                return
            name, size = self.path.removeprefix("/api/"), int(self.headers.get("Content-Length") or 0)
            if not secrets.compare_digest(self.headers.get("X-Token", ""), app.token):
                return self.answer(403, dict(error="IPAM was started again. Reload this page."))
            if name not in (*ACTIONS, "read", "next", "update") or size > 1_000_000:
                return self.answer(404, dict(error="Unknown request"))
            try:
                body = json.loads(self.rfile.read(size) or b"{}")
                if not isinstance(body, dict):
                    raise Refused("Unknown request")
                self.answer(200, dict(result=app.act(name, body)))
            except Refused as err:
                self.answer(409, dict(error=str(err), **err.extra))
            except ValueError:
                self.answer(400, dict(error="Unknown request"))
            except OSError as err:
                self.answer(500, dict(error=f"The file could not be saved, so nothing was changed: {err}"))

        def log_message(self, *args):
            pass
    return Handler


def main():
    ap = argparse.ArgumentParser(description="IPAM linked to the network map")
    ap.add_argument("lldp", nargs="?", help="results of lldp_map.py (default: the newest next to the script)")
    ap.add_argument("--nodes", help="node list (default: nodes.csv next to the script)")
    ap.add_argument("--port", type=int, default=PORT)
    ap.add_argument("--no-browser", action="store_true")
    args = ap.parse_args()
    path = HERE / "ipam.json"
    address = f"http://127.0.0.1:{args.port}/"
    try:                                            # already running?
        with urllib.request.build_opener(urllib.request.ProxyHandler({})).open(address + "api/hello", timeout=2) as r:
            if json.load(r).get("app") == "net-ipam":
                print(f"IPAM is already running: {address}")
                if not args.no_browser:
                    webbrowser.open(address)
                return
    except (OSError, ValueError):
        pass
    app = App(path, (args.lldp or "").strip().rstrip('"'), args.nodes)
    print("Reading the last LLDP results ...")
    added, confirmed, planned = app.read_network()
    print(f"{len([r for r in app.store['records'] if r['status'] in ACTIVE])} records, {added} new, {confirmed} reserved ones now in use")
    if app.plan:
        print(f"IP plan {', '.join(app.plan)}: {planned} more records")
    if app.message:
        print("  note  " + app.message)
    ThreadingHTTPServer.allow_reuse_address = os.name != "nt"
    try:
        server = ThreadingHTTPServer(("127.0.0.1", args.port), handler(app, args.port))
    except OSError:
        sys.exit(f"Port {args.port} is used by another program. Start with another one: --port {args.port + 1}")
    server.daemon_threads = True
    print(f"\nIPAM is open at {address}\nKeep this window open while you use it. Stop with Ctrl+C.", flush=True)
    if not args.no_browser:
        webbrowser.open(address)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("Stopped. Everything is saved in " + str(path))


PAGE = r"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>IPAM</title>
<style>
*{box-sizing:border-box}
[hidden]{display:none!important}
html,body{margin:0;height:100%;font:14px/1.45 "Segoe UI",system-ui,-apple-system,Arial,sans-serif;color:#1f2933;background:#fff}
body{display:grid;grid-template:auto auto minmax(0,1fr)/minmax(0,1fr) 370px;grid-template-areas:"head head" "bar side" "list side"}
header{grid-area:head;display:flex;flex-wrap:wrap;gap:8px 12px;align-items:center;padding:10px 16px;border-bottom:1px solid #d5dbe1}
h1{font-size:16px;margin:0;font-weight:600}.grow{flex:1}
#read{color:#52606d;font-size:13px}
button,select,input,a.btn{font:inherit;padding:6px 10px;border:1px solid #9aa5b1;border-radius:6px;background:#fff;color:inherit}
button{cursor:pointer}button:hover{background:#eef2f6}button:disabled{opacity:.5;cursor:default}
button.main{background:#0b4f8a;border-color:#0b4f8a;color:#fff}button.main:hover{background:#083d6b}
button.warn{border-color:#c2410c;color:#b03a06}
a.btn{border-color:#0b4f8a;color:#0b4f8a;text-decoration:none}a.btn:hover{background:#e6f0f9}
:focus-visible{outline:2px solid #0b4f8a;outline-offset:1px}
#bar{grid-area:bar;padding:12px 16px 8px;display:grid;gap:10px}
#msg{background:#fff4e5;border-radius:6px;padding:8px 12px;font-size:13px}
.row{display:flex;flex-wrap:wrap;gap:8px 12px;align-items:center}
[role=tablist]{display:flex;flex-wrap:wrap;gap:4px}
[role=tab]{border-color:transparent;border-radius:6px}[role=tab][aria-selected=true]{background:#e6f0f9;color:#0b4f8a;font-weight:600}
#find{width:270px;max-width:100%}
label.tick{display:flex;gap:6px;align-items:center;cursor:pointer}label.tick input{padding:0}
#list{grid-area:list;overflow:auto;padding:0 16px 16px}
table{border-collapse:collapse;width:100%;font-size:13px}
th{position:sticky;top:0;background:#fff;text-align:left;color:#52606d;font-weight:600;padding:7px 10px 7px 0;border-bottom:1px solid #9aa5b1}
td{padding:7px 10px 7px 0;border-bottom:1px solid #edf0f3;vertical-align:top;overflow-wrap:anywhere}
td.n{white-space:nowrap;font-variant-numeric:tabular-nums}td small{display:block;color:#52606d}
tr.rec{cursor:pointer}tr.rec:hover{background:#f6f8fa}tr[aria-selected=true]{background:#e6f0f9!important}
.check{color:#b03a06;font-size:12.5px}
.st{white-space:nowrap}.st::before{content:"";display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:6px;background:#0b4f8a}
.st.reserved::before{background:#fff;border:2px solid #1b7f5c}.st.released::before{background:#cbd2d9}
aside{grid-area:side;border-left:1px solid #d5dbe1;padding:14px 16px;overflow:auto}
aside h2{font-size:15px;margin:0 0 8px;overflow-wrap:anywhere}aside p{margin:0 0 10px;color:#52606d;font-size:13px}
form{display:grid;gap:9px;margin-bottom:20px}
form label{display:grid;gap:3px;font-size:13px;color:#52606d}form input,form select{width:100%;color:#1f2933}
.two{display:grid;grid-template-columns:minmax(0,1.7fr) minmax(0,1fr);gap:8px}
.next{background:#e8f4ef;border-radius:6px;padding:8px 12px;font-size:13px;overflow-wrap:anywhere}.next b{font-size:15px;font-variant-numeric:tabular-nums}
.err{background:#fdece4;color:#8f2f05;border-radius:6px;padding:8px 12px;font-size:13px}
.ok{background:#e8f4ef;border-radius:6px;padding:8px 12px;font-size:13px;margin-bottom:12px}
.empty{color:#52606d;padding:24px 0;max-width:62ch}
@media(max-width:900px){body{grid-template:auto auto auto auto/minmax(0,1fr);grid-template-areas:"head" "bar" "side" "list";height:auto}aside{border-left:0;border-bottom:1px solid #d5dbe1}}
</style></head><body>
<header><h1>IPAM</h1><span id="read"></span><span class="grow"></span>
<a class="btn" id="home" hidden>Home</a><a class="btn" id="net" hidden>Network map</a><a class="btn" id="vlan" hidden>VLAN map</a>
<button id="again">Read network</button><a class="btn" href="/IPAM.xlsx">Export Excel</a></header>
<div id="bar"><div id="msg" role="status" hidden></div><div role="tablist" id="tabs"></div>
<div class="row"><input type="search" id="find" placeholder="IP, node, port or purpose" aria-label="Find IP, node, port or purpose">
<select id="status" aria-label="Status"><option value="">In use and reserved</option><option value="in use">In use</option><option value="reserved">Reserved</option></select>
<label class="tick"><input type="checkbox" id="bad"> <span id="badn">To check</span></label></div></div>
<div id="list"></div><aside id="side"></aside>
<datalist id="nodes"></datalist>
<script>
const TOKEN="__TOKEN__",$=i=>document.getElementById(i);window.name="net_ipam";
const h=(n,p,t,c)=>{const e=document.createElement(n);if(t!=null)e.textContent=t;if(c)e.className=c;if(p)p.append(e);return e};
let D=null,tab="p2p",cur=null,form={};
async function load(){const r=await fetch("/api/data");D=await r.json();$("nodes").replaceChildren(...D.nodes.map(n=>{const o=document.createElement("option");o.value=n;return o}));draw()}
async function post(name,body){let r;try{r=await fetch("/api/"+name,{method:"POST",headers:{"Content-Type":"application/json","X-Token":TOKEN},body:JSON.stringify(body||{})})}
  catch(e){throw{error:"IPAM is not running. Start ipam.py again, then reload this page."}}const j=await r.json();if(!r.ok)throw j;return j.result}
const num=s=>s.split("/")[0].split(".").reduce((a,b)=>a*256+ +b,0),live=r=>r.status!=="released";
const names=r=>r.ends.map(e=>e.node).filter(Boolean);
const text=r=>[r.mac,r.serial,(r.plan||{}).name,r.subnet,r.purpose,r.status,r.vrf,...r.ends.flatMap(e=>[e.node,e.ip,e.port,e.name])].join(" ").toLowerCase();
const mapUrl=r=>{const k=names(r).map(n=>n.toUpperCase()).sort();return"/VLAN_map_network.html#"+(r.kind==="p2p"&&k.length===2?"link="+encodeURIComponent(k.join("|")):"node="+encodeURIComponent(k[0]||""))};
// ---- list
const TABS=[["p2p","P2P links"],["node","Node IPs"],["network","Other networks"],["pools","Pools"],["plan","IP plan"],["released","Released"],["history","History"]];
function draw(){const n=k=>k==="pools"?D.pools.length:k==="plan"?D.pending.length:k==="released"?D.records.filter(r=>!live(r)).length:k==="history"?null:D.records.filter(r=>r.kind===k&&live(r)).length;
  $("tabs").replaceChildren(...TABS.map(([k,t])=>{const b=h("button",null,t+(n(k)==null?"":" ("+n(k)+")"));b.setAttribute("role","tab");b.setAttribute("aria-selected",tab===k);b.onclick=()=>{tab=k;said="";fail=null;cur=null;draw()};return b}));
  $("read").textContent=(D.last_read?"Network read on "+D.last_read:"Network not read yet")+(D.plan.length?". IP plan: "+D.plan.join(", "):"");$("msg").hidden=!D.message;$("msg").textContent=D.message;
  for(const[i,p]of[["home","Network_home.html"],["net","VLAN_map_network.html"],["vlan","VLAN_map.html"]]){$(i).hidden=!D.maps.includes(p);$(i).href="/"+p}
  $("badn").textContent="To check ("+Object.keys(D.checks).length+")";list();side()}
function list(){const L=$("list");L.replaceChildren();if(tab==="pools")return pools(L);if(tab==="plan")return planTab(L);const q=$("find").value.trim().toLowerCase().split(/\s+/).filter(Boolean);
  if(tab==="history"){const T=h("table",L),r=h("tr",T);["Time","User","Action","Subnet","Detail"].forEach(x=>h("th",r,x));
    D.history.slice().reverse().filter(x=>q.every(w=>Object.values(x).join(" ").toLowerCase().includes(w))).forEach(x=>{const r=h("tr",T);h("td",r,x.time,"n");h("td",r,x.user);h("td",r,x.action);h("td",r,x.subnet,"n");h("td",r,x.detail)});return}
  const st=$("status").value,bad=$("bad").checked;
  let R=D.records.filter(r=>tab==="released"?!live(r):r.kind===tab&&live(r)&&(!st||r.status===st)&&(!bad||D.checks[r.id])).filter(r=>{const t=text(r);return q.every(w=>t.includes(w))}).sort((a,b)=>num(a.subnet)-num(b.subnet));
  if(!R.length){h("p",L,tab==="p2p"&&!D.records.some(r=>r.kind==="p2p")?"No P2P links yet. They come from the interface IPs of the nodes, or from the links that you assign on the right.":"Nothing matches.","empty");return}
  const T=h("table",L),H=h("tr",T),two=tab==="p2p"||tab==="released";(two?["Subnet","End A","End B","Status","Purpose"]:tab==="node"?["IP","Node","MAC and serial number","Status","Purpose"]:["Subnet","Interfaces","Status","Purpose"]).forEach(x=>h("th",H,x));
  R.forEach(r=>{const t=h("tr",T,null,"rec");t.tabIndex=0;t.setAttribute("aria-selected",cur===r.id);const open=()=>{cur=r.id;said="";fail=null;list();side()};t.onclick=open;t.onkeydown=e=>{if(e.key==="Enter")open()};
    h("td",t,tab==="node"?r.subnet.split("/")[0]:r.subnet,"n");const cell=e=>{const c=h("td",t,e?e.node||"not known":"");if(e)h("small",c,[e.ip,e.port].filter(Boolean).join("  "))};
    if(two){cell(r.ends[0]);cell(r.ends[1])}else if(tab==="node"){h("td",t,names(r).join(", ")||"not known");const c=h("td",t,r.mac||"");if(r.serial)h("small",c,r.serial)}else{const c=h("td",t);r.ends.forEach(e=>h("div",c,e.node+"  "+e.name+"  "+e.ip))}
    h("td",t).append(h("span",null,r.status,"st "+r.status.replace(" ","")));const c=h("td",t,r.purpose);(D.checks[r.id]||[]).forEach(x=>h("div",c,x,"check"))})}
// ---- the IP plan file: every change is shown, only ticked rows are written
const WORD={status:"Status",name:"Switch name",mac:"MAC",serial:"Serial number"};let ticked=new Set();
const pend=ip=>D.pending.find(p=>p.ip===ip);
function changeList(c,p){p.changes.forEach(x=>{const d=h("div",c);h("span",d,WORD[x.field]+": ").style.color="#52606d";if(x.old){h("s",d,x.old).style.color="#b03a06";d.append(" ")}h("b",d,x.new||"empty")});if(p.note)h("div",c,p.note,"check")}
async function writePlan(P){return act("update",{items:P.map(p=>({ip:p.ip,file:p.file,changes:p.changes}))},r=>r.files.join(", ")+" is updated: "+r.rows+(r.rows===1?" row":" rows")+". The file as it was is saved as "+r.backups.join(", ")+".")}
function planTab(L){if(!D.plan.length){h("p",L,"There is no IP plan next to ipam.py. Put the file with the columns IP Address, Status and Switch Name there, then click Read network.","empty");return}
  if(!D.pending.length){h("p",L,D.plan.join(", ")+" matches the IPAM. When you assign, change or release a switch IP, the change for the file appears here.","empty");return}
  const q=$("find").value.trim().toLowerCase(),A=D.pending.filter(p=>!q||JSON.stringify(p).toLowerCase().includes(q));ticked=new Set([...ticked].filter(ip=>pend(ip)));
  const bar=h("div",L,null,"row");bar.style.cssText="position:sticky;top:0;background:#fff;padding:6px 0 10px;z-index:1";const b=h("button",bar,"","main"),show=()=>{b.textContent="Write "+ticked.size+(ticked.size===1?" row":" rows")+" to the file";b.disabled=!ticked.size};
  b.onclick=async()=>{b.disabled=true;said="";const r=await writePlan(D.pending.filter(p=>ticked.has(p.ip)));if(r)ticked.clear();else{await load()}draw()};h("span",bar,"Nothing is written until you click this.").style.color="#52606d";show();
  [[false,"Differences"],[true,"Empty cells that can be filled in"]].forEach(([f,t])=>{const P=A.filter(p=>p.fill===f);if(!P.length)return;const T=h("table",L),H=h("tr",T),c0=h("th",H),all=h("input",c0);all.type="checkbox";all.setAttribute("aria-label","Tick all: "+t);
    h("th",H,"IP");h("th",H,t+" ("+P.length+")");const boxes=[];const sync=()=>{all.checked=P.every(p=>ticked.has(p.ip));show()};all.onchange=()=>{P.forEach((p,i)=>{all.checked?ticked.add(p.ip):ticked.delete(p.ip);boxes[i].checked=all.checked});show()};
    P.forEach(p=>{const r=h("tr",T),c=h("td",r),x=h("input",c);c.style.width="34px";x.type="checkbox";x.checked=ticked.has(p.ip);x.setAttribute("aria-label","Write "+p.ip);boxes.push(x);x.onchange=()=>{x.checked?ticked.add(p.ip):ticked.delete(p.ip);sync()};h("td",r,p.ip,"n").style.width="130px";changeList(h("td",r),p)});sync();T.style.marginBottom="22px"})}
function pools(L){const T=h("table",L),H=h("tr",T);["Pool","Range","Gives out","Used"].forEach(x=>h("th",H,x));
  D.pools.forEach(p=>{const r=h("tr",T);h("td",r,p.name);const c=h("td",r,p.range,"n");if(p.first)h("small",c,"from "+p.first);h("td",r,kinds[p.prefix]);h("td",r,p.used+" of "+p.total,"n")});
  if(!D.pools.length){T.remove();h("p",L,"No pools yet. A pool is a range from which IPAM gives out the next free IP. Add one on the right, or take one that your network already uses.","empty")}
  if(D.held.length){h("p",L,"Kept back. These are not given out, because by their number they belong to a switch in the IP plan:","empty").style.paddingBottom="4px";const T=h("table",L);
    D.held.forEach(x=>{const r=h("tr",T);h("td",r,x.subnet.split("/")[0],"n");h("td",r,x.node||"no name");h("td",r,x.ip,"n")})}
  if(D.suggested.length){h("p",L,"Ranges that your network already uses:","empty").style.paddingBottom="4px";const T=h("table",L);
    D.suggested.forEach(s=>{const r=h("tr",T);h("td",r,s.range,"n");h("td",r,s.count+" found as "+kinds[s.prefix]);const b=h("button",h("td",r),"Add as pool");
      b.onclick=()=>{const n=(s.prefix===32?"Node IPs ":"P2P ")+s.range;act("pool",{range:s.range,prefix:s.prefix,name:n},"Pool added: "+n)}})}}
const kinds={30:"/30 for P2P links",31:"/31 for P2P links",32:"/32 for nodes"};
// ---- right side
let said="",fail=null;
async function act(name,body,ok){fail=null;try{const r=await post(name,body);said=typeof ok==="function"?ok(r):ok||"";await load();return r}catch(e){fail=e;side();return null}}
function side(){const S=$("side");S.replaceChildren();if(said)h("div",S,said,"ok").setAttribute("role","status");
  const r=cur&&D.records.find(r=>r.id===cur);if(r)details(S,r);else if(tab==="pools")poolForm(S);else if(tab==="plan"){error(S);h("h2",S,"IP plan file");h("p",S,D.plan.join(", ")||"None found");h("p",S,"Tick the rows that you want in the file, then click Write. Only those lines change. A copy of the file as it was is saved next to it each time.");h("p",S,"Close the file in Excel first.")}else assign(S)}
function field(f,t,v,key,o){const l=h("label",f,t),i=h("input",l);i.value=v||"";for(const x in o||{})i.setAttribute(x,o[x]);i.oninput=()=>{key(i.value)};return i}
function error(S,again){if(!fail)return;const e=h("div",S,fail.error||"This did not work.","err");e.setAttribute("role","alert");
  if(fail.busy&&again){const w=h("div",e,null,"row");w.style.marginTop="8px";const busy=fail.busy;
    h("button",w,"Record it as used, take the next").onclick=async()=>{if(await act("assign",{subnet:busy,status:"in use",purpose:"Answers to ping, owner not known"},""))again({})};
    h("button",w,"Assign it anyway").onclick=()=>again({subnet:busy,force:true})}}
function assign(S){h("h2",S,"Assign a new IP");if(!D.pools.length&&!form.own){h("p",S,"First add a pool, the range from which new IPs are taken.");h("button",S,"Go to pools","main").onclick=()=>{tab="pools";said="";draw()};
    const b=h("button",S,"Type a subnet myself");b.style.marginLeft="8px";b.onclick=()=>{form.own=true;side()};return}
  const f=h("form",S);f.autocomplete="off";const l=h("label",f,"Take it from"),s=h("select",l);
  D.pools.forEach(p=>{const o=h("option",s,p.name+", "+kinds[p.prefix]);o.value=p.id});h("option",s,"A subnet that I type").value="own";
  if(form.own||!D.pools.length)s.value="own";else s.value=form.pool||(D.pools.find(p=>p.used<p.total)||D.pools[0]).id;const pool=()=>D.pools.find(p=>p.id===+s.value),node=()=>s.value==="own"?/\/32$/.test(form.subnet||""):pool().prefix===32;
  s.onchange=()=>{form.own=s.value==="own";form.pool=form.own?null:+s.value;fail=null;side()};
  if(s.value==="own")field(f,"Subnet",form.subnet,v=>{const w=node();form.subnet=v.trim();if(w!==node())side()},{placeholder:"192.168.2.16/30, or a /32 for a node",id:"own"});
  const fill=()=>{const a=(form.a||"").trim(),b=(form.b||"").trim(),P=(D.ports[a]||{})[b],Q=(D.ports[b]||{})[a];if(P&&!form.pa){form.pa=P;pa.value=P}if(Q&&!form.pb){form.pb=Q;pb.value=Q}show()};
  let pa,pb;const one=node(),w1=h("div",f,null,one?"":"two");const a=field(w1,one?"Node":"Node A (first IP)",form.a,v=>{form.a=v;fill()},{list:"nodes"});
  if(!one){pa=field(w1,"Port or LAG",form.pa,v=>form.pa=v);const w2=h("div",f,null,"two");field(w2,"Node B (second IP)",form.b,v=>{form.b=v;fill()},{list:"nodes"});pb=field(w2,"Port or LAG",form.pb,v=>form.pb=v);
    const x=h("button",f,"Swap A and B");x.type="button";x.onclick=()=>{form={...form,a:form.b,b:form.a,pa:form.pb,pb:form.pa};side()}}
  field(f,"Purpose or order ID",form.purpose,v=>form.purpose=v,{placeholder:one?"System IP":"Management P2P, ORD-158"});
  const box=h("div",f,null,"next"),known=n=>!n||D.nodes.some(x=>x.toUpperCase()===n.trim().toUpperCase());let next=null;
  function show(){box.replaceChildren();if(!next){box.hidden=true;return}box.hidden=false;h("div",box,"Next free: ").append(h("b",null,next.subnet));
    if(!one){h("div",box,(form.a||"Node A")+" gets "+next.ips[0]);h("div",box,(form.b||"Node B")+" gets "+next.ips[1])}
    [form.a,one?"":form.b].filter(n=>!known(n)).forEach(n=>h("div",box,n.trim()+" is not on the network yet; it will be shown as planned."))}
  show();if(s.value!=="own")post("next",{pool:+s.value}).then(r=>{next=r;if(one)next.ips=r.ips;show()}).catch(e=>{fail=e;error(f)});
  if(!one&&!D.p2p_known)h("div",f,"The P2P links on your nodes have not been read yet, so IPAM cannot know which ones are taken. Check this subnet on the node before you configure it.","err");
  const go=async x=>{const own=s.value==="own";b.disabled=true;b.textContent="Checking with ping ...";const keep={own:form.own,pool:form.pool};
    const r=await act("assign",{pool:own?null:+s.value,subnet:own?form.subnet:"",a:form.a,b:one?"":form.b,port_a:one?"":form.pa,port_b:one?"":form.pb,purpose:form.purpose,...x},r=>r.subnet+" is reserved. "+r.ends.map(e=>(e.node||"?")+": "+e.ip).join(", ")+".");
    if(r){form=keep;tab=r.kind;cur=r.id;const p=pend(r.subnet.split("/")[0]);if(toFile&&p){const s=said;if(await writePlan([p]))said=s+" "+said}toFile=false;draw()}};
  let toFile=false;const b=h("button",f,"Assign","main");if(one&&D.plan.length){const w=h("button",f,"Assign and write to the IP plan file");w.type="button";w.onclick=()=>{toFile=true;said="";w.disabled=true;go({})}}f.onsubmit=e=>{e.preventDefault();said="";go({})};error(f,go);
  h("p",S,"The IP is saved as reserved. When the network shows it, it changes to in use by itself.")}
function poolForm(S){h("h2",S,"Add a pool");const f=h("form",S),v={prefix:30};f.autocomplete="off";field(f,"Name",v.name,x=>v.name=x,{placeholder:"Management P2P"});field(f,"Range",v.range,x=>v.range=x,{placeholder:"192.168.2.0/24"});
  const s=h("select",h("label",f,"Gives out"));for(const k in kinds)h("option",s,kinds[k]).value=k;s.onchange=()=>v.prefix=+s.value;h("button",f,"Add pool","main");
  f.onsubmit=e=>{e.preventDefault();act("pool",v,r=>"Pool added: "+r.name)};error(f)}
function details(S,r){const top=h("div",S,null,"row");h("h2",top,r.subnet).style.margin="0";h("span",top,r.status,"st "+r.status.replace(" ",""));h("span",top,null,"grow");
  h("button",top,"Close").onclick=()=>{cur=null;said="";fail=null;draw()};S.append(document.createElement("br"));
  (D.checks[r.id]||[]).forEach(x=>h("p",S,x,"check"));
  if(live(r))(D.names[r.id]||[]).forEach(x=>{const b=h("button",S,"Rename to "+x);b.style.cssText="margin:0 8px 12px 0;overflow-wrap:anywhere";b.onclick=()=>act("edit",{id:r.id,purpose:r.purpose,ends:r.ends.map((e,i)=>({node:i?e.node:x,port:e.port}))},"Renamed to "+x+".")});
  if(live(r)){const differ=(D.checks[r.id]||[]).some(x=>x.startsWith("The network shows"));if(differ){const b=h("button",S,"Use what the network shows");b.style.marginBottom="12px";b.onclick=()=>act("accept",{id:r.id},"The record now follows the network.")}
    const f=h("form",S),v={purpose:r.purpose,ends:r.ends.map(e=>({node:e.node,port:e.port})),status:r.status};f.autocomplete="off";
    r.ends.forEach((e,i)=>{const w=h("div",f,null,"two");field(w,(r.kind==="node"?"Node":e.ip)+(e.seen||!r.last_seen?"":" (not read from this node)"),e.node,x=>v.ends[i].node=x,{list:"nodes"});field(w,"Port or LAG",e.port,x=>v.ends[i].port=x)});
    if(r.kind==="node"){const w=h("div",f,null,"two");v.mac=r.mac||"";v.serial=r.serial||"";field(w,"MAC address",v.mac,x=>v.mac=x);field(w,"Serial number",v.serial,x=>v.serial=x)}
    field(f,"Purpose or order ID",r.purpose,x=>v.purpose=x);const s=h("select",h("label",f,"Status"));["in use","reserved"].forEach(x=>h("option",s,x));s.value=r.status;s.onchange=()=>v.status=s.value;
    h("button",f,"Save changes","main");f.onsubmit=e=>{e.preventDefault();act("edit",{id:r.id,...v},"Saved.")};error(f)}
  const p=live(r)&&r.kind==="node"&&pend(r.subnet.split("/")[0]);if(p){h("h2",S,"IP plan file");const c=h("div",S);c.style.cssText="font-size:13px;margin-bottom:10px;overflow-wrap:anywhere";changeList(c,p);const b=h("button",S,"Write this row to the file");b.style.marginBottom="14px";b.onclick=()=>{b.disabled=true;writePlan([p])}}
  const n=names(r);if(n.length&&D.maps.includes("VLAN_map_network.html")){const a=h("a",S,"Show on network map","btn");a.href=mapUrl(r);a.style.display="inline-block";a.style.marginBottom="14px"}
  h("p",S,[r.vrf&&"Router instance "+r.vrf,"Source: "+r.source,"Added "+r.created,r.last_seen&&"Last seen "+r.last_seen,r.plan&&"IP plan: "+[r.plan.status,r.plan.name].filter(Boolean).join(", "),r.released&&"Released "+r.released].filter(Boolean).join(". ")+".");
  const H=D.history.filter(x=>x.id===r.id);if(H.length){h("h2",S,"History");H.slice().reverse().forEach(x=>h("p",S,x.time+"  "+x.action+(x.detail?": "+x.detail:"")))}
  if(live(r)){const b=h("button",S,"Release this IP","warn");b.onclick=()=>{b.hidden=true;const w=h("div",S,null,"err"),now=r.observed&&r.observed.time===D.last_read;
      h("div",w,"Release "+r.subnet+"? It leaves this list and moves to Released."+(now?" The network still showed it in the last reading, so it is not given out again until a new reading no longer shows it.":" It can then be given out again."));
      const q=h("div",w,null,"row");q.style.marginTop="8px";h("button",q,"Yes, release it","warn").onclick=async()=>{const x=await act("release",{id:r.id,confirm:r.subnet},r.subnet+" is released.");if(x){cur=null;draw()}};h("button",q,"Keep it").onclick=()=>{w.remove();b.hidden=false}}}}
$("find").oninput=()=>D&&list();$("status").onchange=()=>D&&list();$("bad").onchange=()=>D&&list();
$("again").onclick=async()=>{const b=$("again");b.disabled=true;b.textContent="Reading ...";cur=null;await act("read",{},r=>"Network read: "+r.added+" new, "+r.confirmed+" reserved now in use"+(D.plan.length?", "+r.planned+" more from the IP plan":"")+".");b.disabled=false;b.textContent="Read network"};
function arrive(){const m=/^#assign=(.*)$/.exec(location.hash);if(!m)return;const[a,b]=decodeURIComponent(m[1]).split("|"),N=k=>D.nodes.find(n=>n.toUpperCase()===k)||k||"";
  cur=null;tab="p2p";said="";form={pool:(D.pools.find(p=>p.prefix!==32&&p.used<p.total)||D.pools.find(p=>p.prefix!==32)||{}).id,a:N(a),b:N(b),pa:(D.ports[N(a)]||{})[N(b)],pb:(D.ports[N(b)]||{})[N(a)]};history.replaceState(null,"","/");draw()}
load().then(()=>{arrive();addEventListener("hashchange",arrive)});
</script></body></html>
"""

if __name__ == "__main__":
    main()
