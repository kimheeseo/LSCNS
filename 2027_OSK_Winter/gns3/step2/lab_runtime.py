"""GNS3 API and QEMU serial console support for the Step 2 lab."""

import re
import sys
import telnetlib
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from uuid import uuid4

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from lab import API, LINKS, NODES, link_spec, node_spec, write_json
from topology import HOSTS


def parallel(keys, action):
    keys = list(keys)
    if not keys:
        return {}
    with ThreadPoolExecutor(max_workers=len(keys)) as executor:
        return dict(zip(keys, executor.map(action, keys)))


def create_project(api, name, images, qemu, output, replicate_carrier=True):
    version = api.call("GET", "/v2/version")["version"]
    if not version.startswith("2.2."):
        raise RuntimeError(f"GNS3 2.2 required, found {version}")
    project = api.call("POST", "/v2/projects", {"name": name})
    prefix = f'/v2/projects/{project["project_id"]}'
    if project.get("status") != "opened":
        api.call("POST", f"{prefix}/open")
    nodes, links = {}, {}
    state = {"gns3_version": version, "project_id": project["project_id"], "nodes": nodes, "links": links}
    try:
        for name in NODES:
            spec = node_spec(name, "local", "")
            spec["node_type"] = "qemu"
            spec["properties"] = {
                "qemu_path": str(qemu), "ram": 256, "cpus": 1, "platform": "x86_64",
                "kernel_image": str(images / "vmlinuz"), "initrd": str(images / "guest.cpio"),
                "kernel_command_line": f"console=ttyS0 net.ifnames=0 quiet mpo_node={name}",
                "options": "-no-reboot -global e1000.romfile=",
                "adapters": 1 if name in HOSTS else spec["properties"]["adapters"],
                "adapter_type": "e1000",
                "replicate_network_connection_state": replicate_carrier,
            }
            nodes[name] = api.call("POST", f"{prefix}/nodes", spec)
        ids = {name: node["node_id"] for name, node in nodes.items()}
        for link, spec in LINKS.items():
            links[link] = api.call("POST", f"{prefix}/links", link_spec(ids, spec))["link_id"]
    finally:
        manifest = {**state, "nodes": {
            name: {key: node[key] for key in ("name", "node_id", "console", "console_host")}
            for name, node in nodes.items()
        }}
        write_json(output / "project_state.json", manifest)
    return prefix, nodes, links


class Console:
    def __init__(self, node):
        self.node = node
        self.connection = None

    def open(self):
        self.connection = telnetlib.Telnet(self.node["console_host"], self.node["console"], timeout=8)
        try:
            # Connecting after guest boot can miss its original prompt.
            deadline = time.monotonic() + 120
            while time.monotonic() < deadline:
                self.connection.write(b"\n")
                prompt = self.connection.read_until(b"mpo# ", timeout=3)
                if b"mpo# " in prompt:
                    return self
        except Exception:
            self.close()
            raise
        self.close()
        raise RuntimeError(f'{self.node["name"]} did not reach its console prompt')

    def close(self):
        if self.connection is not None:
            self.connection.close()

    def run(self, command, timeout=35, check=True):
        marker = f"MPO_DONE_{uuid4().hex}"
        line = f'{command}; printf "\\n{marker}:%s\\n" "$?"\n'
        self.connection.write(line.encode())
        raw = self.connection.read_until(marker.encode(), timeout=timeout)
        raw += self.connection.read_until(b"mpo# ", timeout=2)
        text = raw.decode(errors="replace").replace("\r", "")
        match = re.search(rf"(?m)^{marker}:(\d+)$", text)
        if not match:
            raise RuntimeError(f'{self.node["name"]}: no command marker for {command}: {text[-1000:]}')
        value = re.sub(r"^(?:mpo#\s*)+", "", text[:match.start()].strip())
        if check and int(match.group(1)):
            raise RuntimeError(f'{self.node["name"]}: {command} exited {match.group(1)}: {value}')
        return value
