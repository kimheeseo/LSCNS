"use strict";

let model;
let previews = {};
const get = id => document.getElementById(id);
const layout = get("layout");
const risk = get("risk");
const cableSelect = get("cable");
const source = get("source");
const target = get("target");
const downColor = "#b82232";
const rack = {
  "Spine-1": [190, 44], "Spine-2": [460, 44],
  "Leaf-1": [70, 216], "Leaf-2": [240, 216], "Leaf-3": [410, 216], "Leaf-4": [580, 216],
  "Host-1": [70, 305], "Host-2": [240, 305], "Host-3": [410, 305], "Host-4": [580, 305]
};

function currentCase() {
  return model.cases[layout.value];
}

function svg(parent, tag, attrs, text) {
  const element = document.createElementNS("http://www.w3.org/2000/svg", tag);
  for (const [attr, value] of Object.entries(attrs)) element.setAttribute(attr, value);
  if (text !== undefined) element.textContent = text;
  parent.append(element);
  return element;
}

function row(parent, values, className = "") {
  const tr = document.createElement("tr");
  tr.className = className;
  for (const value of values) {
    const td = document.createElement("td");
    td.textContent = value;
    tr.append(td);
  }
  parent.append(tr);
}

function setup() {
  const { cables, risks } = currentCase();
  const scenarioOptions = document.createElement("optgroup");
  scenarioOptions.label = "STEP 3 장애 시나리오";
  for (const [id, plan] of Object.entries(previews[layout.value] ?? {})) {
    scenarioOptions.append(new Option(`${id} · ${plan.label}`, `SCENARIO:${id}`));
  }
  const physicalOptions = document.createElement("optgroup");
  physicalOptions.label = "개별 물리 자원";
  physicalOptions.append(...Object.keys(risks).map(id => new Option(id, id)));
  risk.replaceChildren(new Option("정상 상태", ""), scenarioOptions, physicalOptions);
  cableSelect.replaceChildren(...cables.map(cable => new Option(cable.id, cable.id)));
  render();
}

function paths(first, second, failed) {
  if (first === second) return [];
  return [1, 2].filter(spine => !failed.has(`S${spine}L${first}`) && !failed.has(`S${spine}L${second}`));
}

function render() {
  const { cables, risks } = currentCase();
  const selectedScenario = risk.value.startsWith("SCENARIO:") ? risk.value.slice(9) : null;
  const plan = previews[layout.value]?.[selectedScenario];
  const failed = new Set(plan?.fabric_links ?? risks[risk.value] ?? []);
  const detail = get("fault-detail");
  detail.hidden = !plan;
  if (plan) {
    const optical = Object.entries(plan.optics).map(([link, reading]) =>
      `${link} ${reading.loss_db.toFixed(4)} dB · 여유 ${reading.margins_db.channel.toFixed(4)} dB · ${reading.passing ? "유지" : "단절"}`);
    detail.textContent = `대상 ${plan.targets.join(", ")}${plan.seed === null ? "" : ` · 난수 시드 ${plan.seed}`}${optical.length ? ` · ${optical.join(" / ")}` : ""}`;
  }
  const available = paths(source.value, target.value, failed);
  const total = Object.keys(model.fabric).length;
  const pathLabels = available.map(spine => spine === 1 ? "Spine 1 (기준)" : "Spine 2 (대체)").join(" · ");
  const pairs = [1, 2, 3, 4].flatMap(a => [1, 2, 3, 4].filter(b => a < b).map(b => [a, b]));
  const connected = pairs.filter(([a, b]) => paths(a, b, failed).length).length;
  const pathStatus = source.value === target.value ? "서로 다른 Leaf를 선택하세요" : pathLabels || "가용 경로 없음";
  get("summary").textContent = `잔여 정격 합계 ${(total - failed.size) * model.rateGbps} Gb/s · 단절 ${failed.size}개 · 공통 Spine이 있는 서버 쌍 ${connected}/6 · ${pathStatus}`;
  drawTopology(cables, failed, available, plan);
  const physical = !plan || ["F01", "F02", "F03", "F04", "F05", "F09", "F10"].includes(plan.scenario);
  drawRoutes(cables, physical ? failed : new Set());
  renderFibers();
}

function drawTopology(cables, failed, available, plan) {
  const graph = get("graph");
  const ports = get("ports");
  graph.replaceChildren();
  ports.replaceChildren();
  const byLink = Object.fromEntries(cables.flatMap(cable => cable.links.map(id => [id, cable])));
  for (const [id, [leaf, , host]] of Object.entries(model.access)) {
    const accessDown = plan?.access_links.includes(id);
    svg(graph, "line", {x1: rack[leaf][0], y1: rack[leaf][1], x2: rack[host][0], y2: rack[host][1],
      stroke: accessDown ? downColor : "#778b9a", "stroke-width": accessDown ? 4 : 2,
      "stroke-dasharray": accessDown ? "10 6" : "none"});
  }
  for (const [id, [spine, sp, leaf, lp]] of Object.entries(model.fabric)) {
    const cable = byLink[id];
    const [x1, y1] = rack[spine];
    const [x2, y2] = rack[leaf];
    const isDown = failed.has(id);
    const selected = available.includes(Number(spine.at(-1))) && [source.value, target.value].includes(leaf.at(-1));
    const dashed = isDown || (selected && spine.endsWith("2"));
    const line = svg(graph, "line", { x1, y1, x2, y2, stroke: isDown ? downColor : cable.color,
      "stroke-width": selected || isDown ? 5 : 2.6, "stroke-dasharray": dashed ? "10 6" : "none",
      opacity: selected || isDown ? 1 : .65 });
    svg(line, "title", {}, `${id} · ${cable.id} · ${isDown ? "단절" : "정상"}`);
    row(ports, [id, `${spine}:P${sp + 1} (eth${sp})`, `${leaf}:P${lp + 1} (eth${lp})`,
      cable.id, cable.trays.join(" → "), isDown ? "단절" : "정상"], isDown ? "down" : "");
  }
  for (const [node, [x, y]] of Object.entries(rack)) {
    const isHost = node.startsWith("Host");
    svg(graph, "rect", {x: x - 51, y: y - 17, width: 102, height: 34, rx: 5,
      fill: plan?.nodes.includes(node) ? downColor : isHost ? "#edf2f7" : "#173953"});
    svg(graph, "text", {x, y: y + 5, "text-anchor": "middle", "font-size": 15,
      fill: isHost ? "#173953" : "#fff"}, node);
  }
}

function drawRoutes(cables, failed) {
  const graph = get("routes");
  const legend = get("legend");
  graph.replaceChildren();
  legend.replaceChildren();
  const slots = {
    WEST: [105, 105, 315, 105], W1: [315, 105, 545, 42], W2: [315, 105, 545, 163],
    E1: [105, 237, 545, 237], E2: [105, 310, 545, 310]
  };
  const labels = {WEST: [170, 78], W1: [425, 30], W2: [425, 175], E1: [260, 213], E2: [260, 286]};
  for (const [id, coords] of Object.entries(slots)) {
    const [x1, y1, x2, y2] = coords;
    const [tx, ty] = labels[id];
    const segment = model.segments[id];
    svg(graph, "line", {x1, y1, x2, y2, stroke: "#e3ebf0", "stroke-width": 27,
      "stroke-linecap": "round"});
    svg(graph, "text", {x: tx, y: ty, "font-size": 13, fill: "#173953"},
      `${segment.tray} · ${segment.length_m} m`);
  }
  svg(graph, "text", {x: 12, y: 185, "font-size": 14, fill: "#173953"}, "Spine");
  svg(graph, "text", {x: 570, y: 185, "font-size": 14, fill: "#173953"}, "Leaf");
  let lanes = {};
  for (const cable of cables) {
    const affected = cable.links.filter(link => failed.has(link)).length;
    const color = affected === cable.links.length ? downColor : affected ? "#9a5016" : cable.color;
    const laneSlot = cable.segments.includes("WEST") ? "WEST" : cable.segments[0];
    const lane = lanes[laneSlot] ?? 0;
    lanes[laneSlot] = lane + 1;
    const offset = (lane - 1.5) * 5;
    for (const segment of cable.segments) {
      const [x1, y1, x2, y2] = slots[segment];
      const edge = svg(graph, "line", {x1, y1: y1 + offset, x2, y2: y2 + offset, stroke: color,
        "stroke-width": 3.6, "stroke-dasharray": affected ? "9 5" : "none"});
      svg(edge, "title", {}, `${cable.id} · ${segment} · 영향 ${affected}/${cable.links.length} 링크`);
    }
    const label = document.createElement("span");
    label.style.borderColor = color;
    label.textContent = affected ? `${cable.id} (${affected}/${cable.links.length})` : cable.id;
    legend.append(label);
  }
}

function renderFibers() {
  const {cables, fibers} = currentCase();
  const cable = cables.find(item => item.id === cableSelect.value);
  const table = get("fibers");
  table.replaceChildren();
  get("cable-info").textContent = `${cable.connector} · ${cable.length_m} m(가정) · ${cable.active_fibers}심 활성 / ${cable.inactive_fibers}심 미사용 · 패널 ${cable.panels.join(" → ") || "직결"}`;
  for (const fiber of fibers.filter(item => item.cable_id === cable.id)) {
    row(table, [fiber.fiber_id, fiber.logical_link_id, fiber.spine_mpo_position,
      fiber.trunk_a_position, fiber.trunk_b_position, fiber.leaf_mpo_position,
      fiber.direction || "미사용", fiber.lane || "—"], fiber.active ? "" : "inactive");
  }
}

async function init() {
  try {
    const [response, faults] = await Promise.all([
      fetch("optical_cabling/model.json"),
      fetch("failure_models/preview.json").catch(() => null)
    ]);
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    model = await response.json();
    if (faults?.ok) previews = await faults.json();
    layout.addEventListener("change", setup);
    risk.addEventListener("change", render);
    source.addEventListener("change", render);
    target.addEventListener("change", render);
    cableSelect.addEventListener("change", renderFibers);
    setup();
  } catch (error) {
    get("summary").textContent = "배선 데이터를 불러오지 못했습니다. GitHub Pages 또는 로컬 HTTP 서버에서 열어 주세요.";
    console.error(error);
  }
}

init();
