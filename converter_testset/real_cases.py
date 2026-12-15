"""
Cases built from REAL client files. The files stay where they are (never copied into the project, never committed);
a case is generated only if its file exists on this machine. Expected numbers below are counts and device types only.

31  network device list  (one sheet, 68 rows, 16 spellings of device type)
32  server list          (two sheets PDC and DRC, 137 rows, 9 spellings of OS)
"""
from __future__ import annotations

from pathlib import Path

from lib import Case, answer, cl, confirm, exact, part, sc   # noqa: F401
from cases import derived

NETWORK_FILE = r"D:\DC-DR-VAPT_Network-device.xlsx"
SERVER_FILE = r"D:\DC-DR VAPT SERVERS LIST.xlsx"

# How the person said device types are grouped (15 Dec 2026): all router kinds count as Core Routers,
# all switch kinds as Managed Switches, all firewall kinds (incl. management consoles) as Firewalls.
# Types with no row in our sheet are not guessed: they are listed for a person to place.
NETWORK_GROUPS = {
    "D4": ["Router", "ARRAY", "LLB", "SDN Controller", "RADIUS Server"],        # routers + core network appliances
    "D5": ["Switch", "Leaf Switch", "SPINE Switch", "Management Switch", "HP-Aruba"],
    "D6": ["Firewall", "Firewall Management", "PA PANORAMA", "DDoS", "WAF", "NGIPS Appliance"],
}


def c31() -> Case:
    S = "Sheet1"
    return Case(
        "31", "real_network_devices", "H. Real client files (local only)",
        "A real client list of 68 network devices with 16 spellings of device type. The AI places every kind in the "
        "Internal Infrastructure block: routers and core appliances (load balancers, SDN controller, RADIUS) -> Core "
        "Routers 17; switches of every kind -> Managed Switches 25; firewalls, their consoles, DDoS, WAF and IPS -> "
        "Firewalls 26. Total 68 = every row of the list. Because pricing Quantity is the sum of the whole block, "
        "the row chosen changes the label, not the price; each grouping is flagged 'please check'. "
        "Four hostnames and three IPs appear twice.",
        None, source=NETWORK_FILE,
        in_scope={"internal_network_pt": derived()},
        quantities={"D4": confirm(17, ["AI_UNSURE"]), "D5": confirm(25, ["AI_UNSURE"]),
                    "D6": confirm(26, ["AI_UNSURE"])},
        repeated_ids={f"{S}!D": {"names": 4}, f"{S}!I": {"names": 3}},
        notes="The client sent network devices and servers as two files. Each file is converted on its own; a "
              "person adds the two Quantities by hand (decision 15 Dec 2026). No kind is dropped: the three rows "
              "add up to the 68 rows of the list.",
        ai=answer(used=[S],
                  in_scope=[sc("internal_network_pt", "from_quantity", [(S, "E3")])],
                  partitions=[part(S, "E3:E70", NETWORK_GROUPS, likely=("D4", "D5", "D6"),
                                   note="network and security appliances grouped into the three network rows")]))


def c32() -> Case:
    P, D = "PDC", "DRC"
    return Case(
        "32", "real_server_list_two_sheets", "H. Real client files (local only)",
        "A real client list of 137 servers on two sheets (PDC 86, DRC 51). Windows Server = 16, Linux = 120 "
        "(RHEL and SUSE spelled several ways, all counted). Three DRC rows repeat another row exactly, so Linux is "
        "120 as listed but 117 distinct. One 'Windows 10' row is a desktop: the AI places it in Endpoints / "
        "Desktops (same block, so it still counts toward Quantity) and flags it 'please check'. Total 137 = every row.",
        None, source=SERVER_FILE,
        in_scope={"internal_network_pt": derived()},
        quantities={"D9": exact(16), "D10": confirm(120, ["DUPLICATES"], unique_rows=117),
                    "D13": confirm(1, ["AI_UNSURE"])},
        repeated_ids={f"{P}!B": {"names": 1}, f"{D}!B": {"names": 3}, f"{D}!C": {"names": 3}},
        notes="Quantity for cost = Windows 16 + Linux 120 + Endpoints 1 = 137, the number of rows in the lists.",
        ai=answer(used=[P, D],
                  in_scope=[sc("internal_network_pt", "from_quantity", [(P, "D2")])],
                  partitions=[
                      part(P, "D2:D87", {"D9": ["Win 2016 Std."],
                                         "D10": ["RHEL 7.7", "RHEL7.7", "RHEL 9.4", "Suse", "suse"],
                                         "D13": ["Windows 10"]}, likely=("D13",)),
                      part(D, "D2:D52", {"D9": ["Win 2016 Std."], "D10": ["RHEL 7.7", "SUSE"]})]))


def local_cases() -> list[Case]:
    return [c for c in (c31(), c32()) if Path(c.source).is_file()]
