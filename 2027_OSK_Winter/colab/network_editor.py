"""Colab HTML network editor and validated topology exchange."""
import importlib.util
import json
from pathlib import Path
import sys
import uuid

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent


def research_model():
    nodes = []
    for index in (1, 2):
        nodes.append(dict(id=f"Spine-{index}", label=f"Spine-{index}", role="spine",
                          ports=4, x=300 + (index-1)*580, y=90, enabled=True))
    for index in range(1, 5):
        x = 90 + (index-1)*290
        nodes.append(dict(id=f"Leaf-{index}", label=f"Leaf-{index}", role="leaf",
                          ports=3, x=x, y=330, enabled=True))
        nodes.append(dict(id=f"Host-{index}", label=f"Host-{index}", role="server",
                          ports=1, x=x, y=580, enabled=True))
    links = []
    for spine in (1, 2):
        for leaf in range(1, 5):
            links.append(dict(id=f"S{spine}L{leaf}", source=f"Spine-{spine}",
                              source_port=leaf-1, target=f"Leaf-{leaf}", target_port=spine-1,
                              rate_gbps=400, cable=f"T{leaf}", srlgs=["TRAY-W" if leaf<3 else "TRAY-E"],
                              enabled=True))
    for leaf in range(1, 5):
        links.append(dict(id=f"ACCESS{leaf}", source=f"Leaf-{leaf}", source_port=2,
                          target=f"Host-{leaf}", target_port=0, rate_gbps=100,
                          cable=f"ACCESS{leaf}", srlgs=[], enabled=True))
    return dict(schema_version="network-editor-1", routing_mode="leaf_spine", nodes=nodes, links=links)


def validate_model(value):
    if not isinstance(value, dict):
        raise ValueError("Topology must be a JSON object")
    nodes, links = value.get("nodes"), value.get("links")
    if not isinstance(nodes, list) or not isinstance(links, list) or not 1 <= len(nodes) <= 100 or len(links)>800:
        raise ValueError("Use 1–100 nodes and at most 800 links")
    ids = set()
    roles = {"spine", "leaf", "router", "switch", "server", "nat"}
    cleaned_nodes = []
    for node in nodes:
        key = node["id"]
        if not isinstance(key, str) or not key or len(key)>80 or key in ids:
            raise ValueError("Node IDs must be unique strings")
        if node.get("role") not in roles or type(node.get("ports")) is not int or not 1 <= node["ports"] <= 16:
            raise ValueError("Each node needs a role and 1–16 ports")
        if not all(type(node.get(axis)) in (int,float) and 0 <= node[axis] <= limit
                   for axis,limit in (("x",1050),("y",650))):
            raise ValueError("Node coordinates are outside the drawing")
        if node["x"] + max(150,node["ports"]*13+18) > 1200:
            raise ValueError("Node ports extend outside the drawing")
        label = node.get("label", key)
        if not isinstance(label,str) or len(label)>160 or type(node.get("enabled",True)) is not bool:
            raise ValueError("Invalid node label or enabled flag")
        ids.add(key)
        cleaned_nodes.append(dict(id=key,label=label,role=node["role"],ports=node["ports"],
                                  x=node["x"],y=node["y"],enabled=node.get("enabled",True)))
    by_id = {node["id"]:node for node in cleaned_nodes}
    used, link_ids, cleaned_links = set(),set(),[]
    for link in links:
        key = link["id"]
        if not isinstance(key,str) or not key or len(key)>80 or key in link_ids:
            raise ValueError("Link IDs must be unique strings")
        endpoints=[]
        for side in ("source","target"):
            node, port=link[side],link[f"{side}_port"]
            if node not in by_id or type(port) is not int or not 0 <= port < by_id[node]["ports"]:
                raise ValueError("Unknown endpoint or port")
            endpoint=(node,port)
            if endpoint in used:
                raise ValueError("A physical port can have one cable")
            endpoints.append(endpoint)
            used.add(endpoint)
        if endpoints[0][0]==endpoints[1][0]:
            raise ValueError("Self connections are unsupported")
        rate=link.get("rate_gbps",400)
        if isinstance(rate,bool) or not isinstance(rate,(float,int)) or not 0<rate<=1600:
            raise ValueError("Link rate must be in (0,1600]")
        cable=link.get("cable",key)
        srlgs=link.get("srlgs",[])
        if not isinstance(cable,str) or len(cable)>160 or not isinstance(srlgs,list) or len(srlgs)>32 or any(
            not isinstance(group,str) or not group or len(group)>80 for group in srlgs):
            raise ValueError("Invalid cable or SRLG names")
        if type(link.get("enabled",True)) is not bool:
            raise ValueError("Invalid link enabled flag")
        cleaned_links.append(dict(id=key,source=endpoints[0][0],source_port=endpoints[0][1],
            target=endpoints[1][0],target_port=endpoints[1][1],rate_gbps=rate,cable=cable,
            srlgs=list(dict.fromkeys(srlgs)),enabled=link.get("enabled",True)))
        link_ids.add(key)
    mode=value.get("routing_mode","graph")
    if mode not in ("graph","leaf_spine"):
        raise ValueError("Unknown routing mode")
    return dict(schema_version="network-editor-1",routing_mode=mode,nodes=cleaned_nodes,links=cleaned_links)


def editor_html(model=None, callback=None):
    model=validate_model(model or research_model())
    widget_id="mpo-editor-"+uuid.uuid4().hex
    root=(HERE/"editor/body.html").read_text()
    style=(HERE/"editor/style.css").read_text()
    script=(HERE/"editor/editor.js").read_text()
    initial=json.dumps(dict(model=model,callback=callback),ensure_ascii=False).replace("<","\\u003c")
    return (f'<div id="{widget_id}" class="mpo-editor"><style>{style}</style>{root}</div>'
            f'<script>(function(root,initial){{{script}\n}})'
            f'(document.getElementById("{widget_id}"),{initial});</script>')


def display_editor(output_directory, model=None):
    from IPython.display import HTML,JSON,display
    output_directory=Path(output_directory)
    output_directory.mkdir(parents=True,exist_ok=True)
    model=validate_model(model or research_model())
    destination=output_directory/f"network-{uuid.uuid4().hex[:10]}.json"
    destination.write_text(json.dumps(model,ensure_ascii=False,indent=2)+"\n")
    callback_name=None
    try:
        from google.colab import output
    except ImportError:
        output=None
    if output is not None:
        callback_name="mpo.editor."+uuid.uuid4().hex
        def save(value):
            validated=validate_model(value)
            temporary=destination.with_suffix(".tmp")
            temporary.write_text(json.dumps(validated,ensure_ascii=False,indent=2)+"\n")
            temporary.replace(destination)
            return JSON(dict(saved=True,nodes=len(validated["nodes"]),links=len(validated["links"])))
        output.register_callback(callback_name,save)
    display(HTML(editor_html(model,callback_name)))
    return destination


def export_research_gns3(value, destination):
    model=validate_model(value)
    spec=importlib.util.spec_from_file_location("mpo_editor_lab",ROOT/"lab.py")
    module=importlib.util.module_from_spec(spec)
    original_path=sys.path.copy()
    try:
        sys.path.insert(0,str(ROOT))
        spec.loader.exec_module(module)
    finally:
        sys.path[:]=original_path
    if {node["id"] for node in model["nodes"]} != set(module.NODES):
        raise ValueError("The configured GNS3 profile requires the S01 research node IDs")
    required={node["id"]:(node["role"],node["ports"]) for node in research_model()["nodes"]}
    if any((node["role"],node["ports"])!=required[node["id"]] for node in model["nodes"]):
        raise ValueError("The configured S01 profile requires its original roles and port counts")
    actual={frozenset(((link["source"],link["source_port"]),(link["target"],link["target_port"])))
            for link in model["links"]}
    expected={frozenset(((a,ap),(b,bp))) for a,ap,b,bp,*_ in module.LINKS.values()}
    if actual!=expected:
        raise ValueError("S01 GNS3 configuration requires its original endpoint/port wiring")
    if any(not item["enabled"] for item in model["nodes"]+model["links"]):
        raise ValueError("Restore nodes and links before exporting the configured S01 project")
    project=module.native_project(name="MPO-Colab-Editor")
    positions={node["id"]:node for node in model["nodes"]}
    for node in project["topology"]["nodes"]:
        placement=positions[node["name"]]
        node["x"]=placement["x"]-600
        node["y"]=placement["y"]-350
    destination=Path(destination)
    destination.write_text(json.dumps(project,ensure_ascii=False,indent=2)+"\n")
    return destination


def connectivity(value):
    """Count server pairs under the same endpoint-leaf rule used by the editor."""
    from collections import deque
    from itertools import combinations
    model=validate_model(value)
    nodes={node["id"]:node for node in model["nodes"]}
    adjacency={key:set() for key in nodes}
    neighbors={key:set() for key in nodes}
    for link in model["links"]:
        a,b=link["source"],link["target"]
        neighbors[a].add(b)
        neighbors[b].add(a)
        if link["enabled"] and nodes[a]["enabled"] and nodes[b]["enabled"]:
            adjacency[a].add(b)
            adjacency[b].add(a)
    def connected(source,target):
        if not nodes[source]["enabled"] or not nodes[target]["enabled"]:
            return False
        endpoint_neighbors=neighbors[source]|neighbors[target]
        queue=deque([source])
        seen={source}
        while queue:
            current=queue.popleft()
            if current==target:
                return True
            for neighbor in adjacency[current]-seen:
                role=nodes[neighbor]["role"]
                allowed=neighbor in (source,target) or (
                    role!="server" and (model["routing_mode"]=="graph" or role=="spine" or neighbor in endpoint_neighbors))
                if allowed:
                    seen.add(neighbor)
                    queue.append(neighbor)
        return False
    servers=[key for key,node in nodes.items() if node["role"]=="server"]
    pairs=list(combinations(servers,2))
    return dict(result_type="graph_model",nodes=len(nodes),links=len(model["links"]),
                servers=len(servers),connected_pairs=sum(connected(a,b) for a,b in pairs),
                total_pairs=len(pairs),enabled_links=sum(link["enabled"] for link in model["links"]))


def write_preview(destination=None):
    destination=Path(destination or HERE/"editor/index.html")
    destination.write_text('<!doctype html><html lang="ko"><meta charset="utf-8">'
                          '<meta name="viewport" content="width=device-width,initial-scale=1">'
                          '<title>Colab 네트워크 편집기</title><body style="margin:0;padding:16px">'
                          +editor_html()+'</body></html>')
    return destination
