"""Create the live GNS3 project and record Step 2 normal-state measurements."""

import argparse
import json
import re
import shutil
import subprocess
import time
from datetime import datetime, timezone
from pathlib import Path

from lab_runtime import API, Console, create_project, parallel, write_json
from lab import write_csv
from pcap import udp_flows
from topology import HOSTS, LEAVES, SPINES
from traffic import host_ip, iperf_flow, measure_workloads

ROUTERS = SPINES + LEAVES


def router_json(console, command):
    return json.loads(console.run(f"VTYSH_PAGER=cat vtysh -c '{command}'"))


def check_peers(consoles):
    deadline = time.monotonic() + 70
    while True:
        status = parallel(ROUTERS, lambda name: router_json(consoles[name], "show bgp ipv4 unicast summary json"))
        ready = True
        for name, summary in status.items():
            peers = summary.get("peers", {})
            expected = 4 if name in SPINES else 2
            ready &= len(peers) == expected and all(peer.get("state") == "Established" for peer in peers.values())
        if ready:
            return status
        if time.monotonic() >= deadline:
            raise RuntimeError(f"eBGP did not fully converge: {status}")
        time.sleep(2)


def route_evidence(consoles, output):
    def collect(name):
        console = consoles[name]
        result = {
            "bgp_summary": router_json(console, "show bgp ipv4 unicast summary json"),
            "bgp_rib": router_json(console, "show bgp ipv4 unicast json"),
            "frr_rib": router_json(console, "show ip route json"),
            "linux_fib": json.loads(console.run("/sbin/ip -j -4 route show")),
            "linux_nexthops": json.loads(console.run("/sbin/ip -j -4 nexthop show")),
            "addresses": json.loads(console.run("/sbin/ip -j -4 addr show")),
        }
        write_json(output / f"{name}.json", result)
        return result

    records = parallel(ROUTERS, collect)
    peer_rows, paths = [], []
    for node, record in records.items():
        for address, peer in record["bgp_summary"]["peers"].items():
            peer_rows.append({
                "router": node, "peer": address, "remote_as": peer["remoteAs"],
                "state": peer["state"], "received_prefixes": peer["pfxRcd"],
            })
        index = int(node[-1])
        local = index if node in LEAVES else None
        expected_loopback = f"10.255.{int(node in LEAVES)}.{index}"
        loopback = next(item for item in record["addresses"] if item["ifname"] == "lo")
        if (expected_loopback, 32) not in {
            (address["local"], address["prefixlen"]) for address in loopback["addr_info"]
        }:
            raise RuntimeError(f"{node} missing {expected_loopback}/32 loopback")
        for remote in range(1, 5):
            if remote == local:
                continue
            subnet = f"192.168.{remote}.0/24"
            if subnet not in record["bgp_rib"].get("routes", {}) or not any(
                route.get("protocol") == "bgp" for route in record["frr_rib"].get(subnet, [])
            ):
                raise RuntimeError(f"{node} missing {subnet} in BGP or FRR RIB")
        if local is None:
            continue
        fib = {route["dst"]: route for route in record["linux_fib"]}
        groups = {row["id"]: row for row in record["linux_nexthops"]}
        for remote in range(1, 5):
            if remote == local:
                continue
            subnet = f"192.168.{remote}.0/24"
            route = fib[subnet]
            hops = route.get("nexthops") or route.get("multipath")
            if not hops:
                group = groups.get(route.get("nhid"), {})
                hops = [groups[child["id"]] for child in group.get("group", [])]
            actual = sorted(hop.get("gateway") or hop["via"] for hop in hops)
            expected = [f"10.{spine}.{local}.1" for spine in (1, 2)]
            if actual != expected:
                raise RuntimeError(f"{node}/{subnet} Linux FIB expected {expected}, got {route} / {hops}")
            paths.append({"leaf": node, "remote_subnet": subnet, "linux_fib_nexthops": "|".join(actual)})
    return peer_rows, paths


def connectivity(consoles, output):
    def collect(node):
        source = int(node[-1])
        results = []
        for target in range(1, 5):
            if source != target:
                addr = host_ip(target)
                ping = consoles[node].run(f"ping -c 3 -W 2 {addr}")
                trace = consoles[node].run(f"traceroute -n -q 1 -w 2 -m 5 {addr}")
                if not re.search(r"3 packets transmitted, 3 (?:packets )?received", ping) or not re.search(rf"(?m)^\s*4\s+{re.escape(addr)}\b", trace):
                    raise RuntimeError(f"Bad ping or traceroute {node}→{addr}: {ping} / {trace}")
                (output / f"host-{source}-to-{target}.txt").write_text(
                    f"$ ping -c 3 -W 2 {addr}\n{ping}\n\n$ traceroute -n -q 1 -w 2 -m 5 {addr}\n{trace}\n",
                    encoding="utf-8",
                )
                rtt = re.search(r"= [\d.]+/([\d.]+)/[\d./]+ ms", ping)
                results.append({"source": host_ip(source), "target": addr, "sent": 3,
                                "received": 3, "mean_rtt_ms": rtt.group(1) if rtt else "",
                                "hops": " → ".join(re.findall(r"(?m)^\s*\d+\s+([\d.]+)\s+", trace))})
        return results

    return [row for result in parallel(HOSTS, collect).values() for row in result]


def ecmp_capture(api, prefix, links, consoles, output):
    captured = {}
    try:
        for key in ("S1L1", "S2L1"):
            link = f"{prefix}/links/{links[key]}"
            response = api.call("POST", f"{link}/start_capture", {"capture_file_name": f"{key}.pcap"})
            captured[key] = (link, Path(response["capture_file_path"]))
        plan = [(1, 3, 5201)]
        results = iperf_flow(consoles, plan, output, duration=2, pace="16K", streams=12, packet_size=512)
    finally:
        for link, _ in captured.values():
            api.call("POST", f"{link}/stop_capture")
    counts = {}
    for key, (_, source) in captured.items():
        saved = output / f"{key}.pcap"
        shutil.copyfile(source, saved)
        counts[key] = udp_flows(saved, host_ip(1), host_ip(3), 5201)
    expected = {item["local_port"] for item in results[5201]["start"]["connected"]}
    sets = [set(counter) for counter in counts.values()]
    if any(not ports for ports in sets) or set.union(*sets) != expected or set.intersection(*sets):
        raise RuntimeError(f"UDP flow splits did not demonstrate two disjoint path sets: {counts}; expected {expected}")
    write_csv(output / "path_flow_counts.csv", [
        {"logical_link": link, "source_port": port, "packets_in_pcap": count}
        for link, counter in counts.items() for port, count in sorted(counter.items())
    ])
    return {link: len(counter) for link, counter in counts.items()}


def run(args):
    started = datetime.now(timezone.utc)
    args.output.mkdir(parents=True, exist_ok=False)
    output = args.output.resolve()
    for directory in ("routing", "connectivity", "ecmp", "traffic"):
        (output / directory).mkdir()
    api = API(args.server)
    prefix, nodes, links = create_project(api, args.name, args.images.resolve(), args.qemu.resolve(), output)
    consoles = {}
    try:
        api.call("POST", f"{prefix}/nodes/start")
        consoles = parallel(nodes, lambda name: Console(nodes[name]).open())
        print(f"GNS3: {len(nodes)} nodes and {len(links)} links running", flush=True)
        check_peers(consoles)
        peers, paths = route_evidence(consoles, output / "routing")
        write_csv(output / "routing" / "peer_status.csv", peers)
        write_csv(output / "routing" / "ecmp_fib.csv", paths)
        reachability = connectivity(consoles, output / "connectivity")
        write_csv(output / "connectivity" / "results.csv", reachability)
        observed_paths = ecmp_capture(api, prefix, links, consoles, output / "ecmp")
        traffic = measure_workloads(consoles, output / "traffic")
        write_csv(output / "traffic" / "summary.csv", traffic)
        state = json.loads((output / "project_state.json").read_text())
        summary = {
            "started_at_utc": started.isoformat(),
            "finished_at_utc": datetime.now(timezone.utc).isoformat(),
            "gns3_version": state["gns3_version"], "project_id": state["project_id"],
            "qemu_version": subprocess.check_output([args.qemu, "--version"], text=True).splitlines()[0],
            "guest_kernel": consoles["Leaf-1"].run("uname -r"),
            "frr_version": consoles["Leaf-1"].run("vtysh -c 'show version'").splitlines()[0],
            "iperf3_version": consoles["Host-1"].run("iperf3 --version").splitlines()[0],
            "project_nodes": len(nodes), "project_links": len(links),
            "established_neighbor_views": sum(row["state"] == "Established" for row in peers),
            "linux_fib_dual_next_hop_prefixes": len(paths),
            "ping_traceroute_directed_pairs": len(reachability),
            "ecmp_capture_flows_by_link": observed_paths,
            "workload_flow_count": len(traffic),
            "total_workload_udp_packets": sum(row["packets"] for row in traffic),
            "total_workload_udp_lost": sum(row["lost"] for row in traffic),
        }
        write_json(output / "summary.json", summary)
        print(json.dumps(summary, indent=2), flush=True)
    finally:
        for console in consoles.values():
            console.close()
        api.call("POST", f"{prefix}/nodes/stop")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--server", default="http://127.0.0.1:3080")
    parser.add_argument("--images", type=Path, required=True)
    parser.add_argument("--qemu", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--name", default="MPO-400G-Step2")
    run(parser.parse_args())


if __name__ == "__main__":
    main()
