"""Planned UDP workloads and iperf3 capture for the four Linux end hosts."""

import itertools
import json
import time
from collections import defaultdict
from threading import Barrier

from lab_runtime import parallel

HOSTS = range(1, 5)
BASE_PORT = 5300


def host_ip(index):
    return f"192.168.{index}.10"


def workloads():
    return {
        "one_to_one": [[(1, 2)]],
        "one_to_many": [[(1, target) for target in (2, 3, 4)]],
        "all_to_all": [list(itertools.permutations(HOSTS, 2))],
        "many_to_one": [[(source, 4) for source in (1, 2, 3)]],
        "incast": [[(source, 4) for source in (1, 2, 3)]],
        "ai_sync_ring": [[(1, 2), (2, 3), (3, 4), (4, 1)] for _ in range(3)],
    }


def iperf_flow(consoles, plan, output, duration, pace, streams=1, packet_size=1200):
    servers, clients = defaultdict(list), defaultdict(list)
    for source, target, port in plan:
        servers[target].append(port)
        clients[source].append((target, port))

    def command(index, cmd, timeout=35):
        return consoles[f"Host-{index}"].run(cmd, timeout=timeout)

    def start_servers(index):
        return command(index, " ".join(
            f"iperf3 -s -1 --idle-timeout 25 -p {port} > /tmp/server-{port}.log 2>&1 &"
            for port in servers[index]
        ) + " true")

    parallel(servers, start_servers)
    time.sleep(0.45)

    release = Barrier(len(clients), timeout=5)

    def run_clients(index):
        launches = []
        for target, port in clients[index]:
            launches.append(
                f"iperf3 -c {host_ip(target)} -p {port} -u -b {pace} -l {packet_size} "
                f"-t {duration} -P {streams} --connect-timeout 6000 -J "
                f'> /tmp/client-{port}.json 2> /tmp/client-{port}.err & pids="$pids $!";'
            )
        release.wait()
        command(index, "pids=''; " + " ".join(launches) + " wait $pids || true", timeout=duration + 28)
        return {port: command(index, f"cat /tmp/client-{port}.json") for _, port in clients[index]}

    documents = parallel(clients, run_clients)
    evaluated = {}
    for source, target, port in plan:
        text = documents[source][port]
        (output / f"{source}-{target}-{port}.json").write_text(text + "\n", encoding="utf-8")
        try:
            result = json.loads(text)
        except json.JSONDecodeError as error:
            stderr = command(source, f"cat /tmp/client-{port}.err", timeout=5)
            server_log = command(target, f"cat /tmp/server-{port}.log", timeout=5)
            raise RuntimeError(
                f"iperf3 {source}→{target} port {port}: stdout={text!r}, stderr={stderr!r}, server={server_log!r}"
            ) from error
        if "error" in result or not result.get("end"):
            raise RuntimeError(f"iperf3 {source}→{target} port {port}: {result.get('error', result)}")
        evaluated[port] = result
    return evaluated


def summarize(result):
    end = result["end"]
    receiver = end.get("sum_received") or end["sum"]
    return {
        "receiver_Mbps": round(receiver["bits_per_second"] / 1e6, 6),
        "jitter_ms": receiver["jitter_ms"], "packets": receiver["packets"],
        "lost": receiver["lost_packets"], "loss_percent": receiver["lost_percent"],
        "receiver_seconds": receiver["seconds"],
    }


def measure_workloads(consoles, output):
    rows = []
    for index, (name, rounds) in enumerate(workloads().items()):
        for repetition, links in enumerate(rounds, 1):
            destination = output / name / f"round-{repetition}"
            destination.mkdir(parents=True)
            plan = [(source, target, BASE_PORT + index * 100 + repetition * 20 + flow)
                    for flow, (source, target) in enumerate(links, 1)]
            duration = 1 if name == "incast" else 2
            pace = "3M" if name == "incast" else "1M"
            results = iperf_flow(consoles, plan, destination, duration, pace)
            print(f"{name} round {repetition}: {len(results)} flows", flush=True)
            rows.extend({
                "workload": name, "round": repetition, "source": host_ip(source),
                "target": host_ip(target), "port": port, "requested_rate": pace,
                "duration_s": duration, **summarize(results[port]),
            } for source, target, port in plan)
    return rows
