#!/usr/bin/env python3
"""
run_all.py - runs everything in the right order and opens the start page

    1. lldp_map.py   reads the network over SSH (asks user name and password)
    2. vlan_map.py   makes the network map, the VLAN map and the start page
    3. ipam.py       starts the IPAM and keeps it running

RUN
    python "<path>\\run_all.py"             asks whether to read the network, if the nodes answer on SSH
    python "<path>\\run_all.py" --read      reads the network without asking
    python "<path>\\run_all.py" --no-read   uses the last results

If the nodes cannot be reached, or a step fails, it goes on with the last results.
Keep the window open while you use the IPAM. Stop with Ctrl+C, or with the Stop button in PyCharm.
"""
import argparse
import importlib.util
import json
import os
import subprocess
import sys
import threading
import time
import urllib.request
import webbrowser
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

HERE = Path(__file__).resolve().parent
SITE = "http://127.0.0.1:8765/"


def say(text=""):
    print(text, flush=True)


def check_setup():
    missing = [f for f in ("lldp_map.py", "vlan_map.py", "ipam.py") if not (HERE / f).exists()]
    if missing:
        sys.exit(f"Missing in {HERE}: {', '.join(missing)}")
    missing = [m for m in ("netmiko", "openpyxl") if importlib.util.find_spec(m) is None]
    if missing:
        sys.exit(f'Install first:\n    "{sys.executable}" -m pip install {" ".join(missing)}')


def run(name):
    """Run one script in its own process. True when it finished without an error."""
    done = subprocess.run([sys.executable, str(HERE / name)], cwd=HERE, env=dict(os.environ, PYTHONUNBUFFERED="1"))
    return done.returncode == 0


def nodes_that_answer(lldp):
    path = lldp.find_node_list(None)
    nodes = [n for n in lldp.read_inventory(path) if n["ip"]] if path else []
    if not nodes:
        return 0, 0
    with ThreadPoolExecutor(20) as pool:
        return sum(pool.map(lambda n: lldp.answers(n, 22), nodes)), len(nodes)


def ipam_is_running():
    try:
        with urllib.request.build_opener(urllib.request.ProxyHandler({})).open(SITE + "api/hello", timeout=2) as r:
            return json.load(r).get("app") == "net-ipam"
    except (OSError, ValueError):
        return False


def open_start_page():
    webbrowser.open(SITE + ("Network_home.html" if (HERE / "Network_home.html").exists() else ""))


def open_when_ready():
    for _ in range(240):
        if ipam_is_running():
            return open_start_page()
        time.sleep(0.5)


def main():
    ap = argparse.ArgumentParser(description="Read the network, make the maps, start the IPAM")
    choice = ap.add_mutually_exclusive_group()
    choice.add_argument("--read", action="store_true", help="read the network without asking")
    choice.add_argument("--no-read", action="store_true", help="use the last results")
    args = ap.parse_args()
    check_setup()
    sys.path.insert(0, str(HERE))
    import lldp_map as lldp

    say("Step 1 of 3: read the network")
    if args.no_read:
        say("  Skipped. The last results are used.")
    else:
        up, total = nodes_that_answer(lldp)
        if not total:
            say("  No node list with IP addresses was found (nodes.csv). The last results are used.")
        elif not up:
            say(f"  None of the {total} nodes answers on SSH. The last results are used.")
        else:
            say(f"  {up} of {total} nodes answer on SSH.")
            try:
                yes = args.read or input("  Read the network now? [Y/n] ").strip().lower() in ("", "y", "yes")
            except EOFError:
                yes = False
            if not yes:
                say("  Skipped. The last results are used.")
            elif not run("lldp_map.py"):
                say("  The network was not read. The last results are used.")

    say("\nStep 2 of 3: make the maps (about half a minute)")
    if not run("vlan_map.py"):
        say("  The maps were not renewed; see the message above.")

    say("\nStep 3 of 3: start the IPAM")
    if ipam_is_running():
        say(f"  The IPAM is already running in another window: {SITE}")
        say("  Click Read network there to bring in new results.")
        open_start_page()
        return
    import ipam                                 # in this process, so that Stop ends everything
    threading.Thread(target=open_when_ready, daemon=True).start()
    sys.argv = ["ipam.py", "--no-browser"]
    ipam.main()


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        say("\nStopped.")
