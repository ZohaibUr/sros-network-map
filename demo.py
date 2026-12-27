#!/usr/bin/env python3
"""
demo.py - try the tools without a router

Copies the scripts and the invented demo network to a temporary folder, makes the maps there and
opens the start page. Nothing in this folder is changed. Stop with Ctrl+C.
"""
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent


def main():
    work = Path(tempfile.mkdtemp(prefix="network_demo_"))
    shutil.copytree(HERE / "demo", work, dirs_exist_ok=True)
    for name in ("lldp_map.py", "vlan_map.py", "ipam.py", "run_all.py"):
        shutil.copy(HERE / name, work)
    print(f"Demo folder: {work}", flush=True)
    try:
        subprocess.run([sys.executable, str(work / "run_all.py"), "--no-read"], cwd=work)
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
