# SR OS network map, VLAN map and IPAM

Python tools that read a Nokia SR OS aggregation network over SSH and turn the answers into three linked web pages: a network map, a path for every VLAN, and an IPAM.

![Network map with P2P IPs and a reserved link](docs/network_map.png)

[Watch the 1-minute demo](docs/demo.mp4). All node names, customers, operators, IPs and VLANs in this repository are invented.

## Try it without a router

```
pip install -r requirements.txt
python demo.py
```

The demo makes the maps from saved output of 12 simulated nodes and opens the start page in your browser.

## What it does

| Page | What you see | Where it comes from |
|---|---|---|
| Network map | Nodes, links, ports, LAGs, speeds, P2P IPs | LLDP and interface tables, read over SSH |
| VLAN map | The path of each VLAN, hop by hop, and the node where a VLAN is missing | A VLAN list in Excel, joined with LLDP |
| IPAM | P2P and node IPs, the next free subnet, differences from your IP plan | The last network read, and your IP plan file |

![A VLAN that is missing on one node](docs/vlan_map.png)

![The IP plan compared with the network](docs/ipam.png)

## Use it on your own network

Put these files next to the scripts:

| File | Columns |
|---|---|
| `nodes.csv` | IP Address, Subnet Mask, Status, Router Name, MAC Address, Region (optional) |
| `Vlan_list.xlsx` | VLAN, Description, SAP1, SAP2, BW, SheetName (the node name) |
| IP plan, any `.csv` or `.xlsx` (optional) | IP Address, Subnet Mask, Status, Switch Name, MAC Address, Serial Number |

Then run:

```
python run_all.py
```

It asks for a user name and password once, reads the nodes, makes the maps and starts the IPAM on `http://127.0.0.1:8765/`. The files in `demo/` show the format of each input.

Settings to adapt, at the top of the scripts:

- `AGGR_PATTERN`, `ACCS_PATTERN` and `REGION_RULES` in `lldp_map.py`: your naming rules
- `OPERATORS` in `vlan_map.py`: the operator names in your VLAN descriptions
- `order_id()` in `vlan_map.py`: the format of your order IDs, `ORD-157` in the demo

## Safety

- The scripts send only `show` commands, plus the commands that switch off paging for their own session. They never enter configuration mode.
- The password is kept in memory only.
- The IPAM page is served on your own PC only.
- The IP plan file changes only when you click, and a copy is saved first.
- An IP record leaves the list only when you release it, and stays visible under "Released".

`.gitignore` keeps your node list, IP plan, VLAN list, router output and maps out of git. Check `git status` before each commit anyway.

## Limits

- The maps show the network as it was at the last read. This is not live monitoring.
- LLDP must be enabled on the links.
- It is written for the SR OS classic CLI output of 7250 IXR nodes. Other platforms may need changes in the parsing.
- The IPAM is made for one user on one PC.

Built with the help of an AI assistant. This is a personal project and is not affiliated with or endorsed by Nokia.
