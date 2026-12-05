"""Scale-specific tray loading sensitivity, with explicit geometry/evidence labels."""
from __future__ import annotations

import csv
import math
from pathlib import Path

from constraints import bend_ok, link_loss, load_specs, tray_check
from scale_opt import generate_layout, group_links, parameters, prepare_paths, route_and_evaluate

INPUT = Path(__file__).resolve().parent / "inputs"
TRAYS = frozenset(("tray_backbone", "tray_zone"))
IN_TO_MM = 25.4


def dump(out, name, values):
    with (out / name).open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(values[0]))
        writer.writeheader()
        writer.writerows(values)


def _table():
    with (INPUT / "tray_sweep_assumptions.csv").open(newline="", encoding="utf-8") as handle:
        for row in csv.DictReader(handle):
            for factor in row["free_area_factors_assumed"].split("|"):
                yield dict(row, free_area_factor_assumed=factor)


def _loading(s, l, graph, paths, p, banks, rule, seed, policy):
    # The original scale model traverses trunks on the backbone and only single
    # 12F branch legs on zonal tray edges. Confirm that each aggregate area
    # matches its jacket cross-section count before recovering its diameter list.
    groups = group_links(s, l, (banks,) * (s * l // banks), rule, seed)
    _, _, _, loads, counts = route_and_evaluate(groups, s, l, paths, p, policy)
    segments = []
    for edge in graph:
        edge_id, kind = edge["edge_id"], edge["kind"]
        if kind not in TRAYS or counts.get(edge_id, 0) == 0:
            continue
        dia = p[f"diameter_{12 * banks}"] if kind == "tray_backbone" else p["diameter_12"]
        count = counts[edge_id]
        area = count * math.pi * dia ** 2 / 4
        if not math.isclose(loads[edge_id], area, rel_tol=1e-10):
            raise AssertionError(f"Mixed/revised loading model at {edge_id}; review diameter inference")
        segments.append(dict(edge=edge_id, kind=kind, area=area,
                             od_sum=count * dia, count=count, diameter=dia))
    return segments


def _summary(cases, segments, catalog):
    rows, thresholds = [], []
    largest_area = max(segments, key=lambda x: x["area"])
    largest_width = max(segments, key=lambda x: x["od_sum"])
    for geom in catalog:
        width = float(geom["width_nominal_in"]) * IN_TO_MM
        depth = float(geom["depth_nominal_in"]) * IN_TO_MM
        factor = float(geom["free_area_factor_assumed"])
        available = width * depth * factor
        for limit in map(float, geom["fill_limit_pct_assumed"].split("|")):
            vals = [tray_check([e["diameter"]] * e["count"], available, limit, width) for e in segments]
            fail_area = sum(not x["area_feasible"] for x in vals)
            fail_width = sum(not x["width_feasible"] for x in vals)
            fail_both_policy = sum(not x["feasible"] for x in vals)
            rows.append(dict(**cases, catalog_id=geom["catalog_id"],
                width_nominal_mm=width, depth_nominal_mm=depth, free_area_factor_assumed=factor,
                usable_area_mm2_calc=available, fill_limit_pct_assumed=limit,
                evaluated_tray_edges=len(segments), worst_area_edge=largest_area["edge"],
                worst_area_edge_count_calc=largest_area["count"],
                max_fill_pct_calc=max(x["fill_pct"] for x in vals),
                worst_width_edge=largest_width["edge"], max_od_sum_mm_calc=largest_width["od_sum"],
                n_area_fail=fail_area, n_single_layer_width_fail=fail_width,
                n_either_fail=fail_both_policy, area_only_pass=int(fail_area == 0),
                area_and_single_layer_pass=int(fail_both_policy == 0),
                geometry_basis=geom["geometry_basis"], manufacturer_source_url=geom["manufacturer_source_url"],
                policy_basis=geom["policy_basis"]))
    for depth_in, factor, limit in sorted({(float(r["depth_nominal_in"]),
                                              float(r["free_area_factor_assumed"]),
                                              float(i))
                                             for r in catalog for i in r["fill_limit_pct_assumed"].split("|")}):
        depth = depth_in * IN_TO_MM
        min_a = largest_area["area"] / (depth * factor * limit / 100)
        min_w = max(min_a, largest_width["od_sum"])
        # Verify pass/fail on opposite sides without mixing nominal dimensions
        # with the optional single-layer width model.
        area_pass = lambda w: 100 * largest_area["area"] / (w * depth * factor) <= limit
        both_pass = lambda w: area_pass(w) and largest_width["od_sum"] <= w
        eps = 0.001
        assert not area_pass(min_a - eps) and area_pass(min_a + eps)
        assert not both_pass(min_w - eps) and both_pass(min_w + eps)
        matching = [r for r in rows if math.isclose(r["depth_nominal_mm"], depth)
                    and r["free_area_factor_assumed"] == factor and r["fill_limit_pct_assumed"] == limit]
        min_catalog = lambda col: next((r["catalog_id"] for r in sorted(
            matching, key=lambda x: x["width_nominal_mm"]) if r[col]), "none_in_tested_catalog_set")
        thresholds.append(dict(**cases, depth_nominal_mm=depth, free_area_factor_assumed=factor,
            fill_limit_pct_assumed=limit, continuous_min_width_area_mm_calc=min_a,
            continuous_min_width_area_and_od_mm_calc=min_w,
            catalog_first_area_pass=min_catalog("area_only_pass"),
            catalog_first_area_and_od_pass=min_catalog("area_and_single_layer_pass"),
            boundary_verified_at_delta_mm=eps, basis="synthetic loads; continuous width not a product"))
    for i, row in enumerate(rows):
        for other in rows[i+1:]:
            if all(row[k] == other[k] for k in ("depth_nominal_mm", "free_area_factor_assumed",
                                               "fill_limit_pct_assumed")) and row["width_nominal_mm"] < other["width_nominal_mm"]:
                assert row["area_only_pass"] <= other["area_only_pass"]
                assert row["area_and_single_layer_pass"] <= other["area_and_single_layer_pass"]
    return rows, thresholds


def _controls():
    spec = load_specs()[48]
    rad = spec.outside_diameter_mm * spec.min_bend_multiplier
    loss = link_loss(spec, 100, 4, 1)
    loss_high = link_loss(spec, 100, 12, 1)
    results = [
        ("bend_below_bound", rad-1, "available_bend_radius_mm", 0, int(bend_ok(rad-1, spec.outside_diameter_mm, spec.min_bend_multiplier))),
        ("bend_above_bound", rad+1, "available_bend_radius_mm", 1, int(bend_ok(rad+1, spec.outside_diameter_mm, spec.min_bend_multiplier))),
        ("loss_within_budget", loss["total_with_margin_db"], "modeled_loss_including_margin_db", 1, int(loss["feasible"])),
        ("loss_over_budget", loss_high["total_with_margin_db"], "modeled_loss_including_margin_db", 0, int(loss_high["feasible"])),
    ]
    assert all(expect == observed for _, _, _, expect, observed in results)
    return [dict(control=n, value=v, measure=m, expected_feasible=e, calculated_feasible=c,
                 basis="synthetic negative/positive control; not an installed path")
            for n,v,m,e,c in results]


def _figure(out, summary):
    import matplotlib.pyplot as plt
    chosen = [r for r in summary if r["rule"] == "spine" and r["route_policy"] == "spine_parity"
              and r["layout"] == "separate_zone" and r["free_area_factor_assumed"] == 1
              and r["fill_limit_pct_assumed"] == 40 and math.isclose(r["depth_nominal_mm"], 50.8)]
    plt.rcParams["svg.hashsalt"] = "ver5-tray-sweep"
    fig, (a0,a1) = plt.subplots(1, 2, figsize=(10, 4), layout="constrained")
    for fiber in (12, 24, 48, 96):
        rows = sorted([r for r in chosen if r["fibers"] == fiber], key=lambda x: x["width_nominal_mm"])
        x = [r["width_nominal_mm"] for r in rows]
        a0.plot(x, [r["max_fill_pct_calc"] for r in rows], marker="o", label=f"{fiber}F")
        a1.plot(x, [r["max_od_sum_mm_calc"] / r["width_nominal_mm"] for r in rows],
                marker="o", label=f"{fiber}F")
    a0.axhline(40, ls="--", color="k", lw=1, label="assumed cutoff")
    a1.axhline(1, ls="--", color="k", lw=1)
    a0.set(xlabel="Catalog nominal width (mm)", ylabel="Maximum modeled area fill (%)", title="Circular cross-section screen")
    a1.set(xlabel="Catalog nominal width (mm)", ylabel="Summed OD / nominal width", title="Optional one-layer screen")
    a0.legend()
    fig.suptitle("8 Spine × 64 Leaf | Fixed routing | 2-in depth | Not a product qualification")
    fig.savefig(out / "tray_sweep_sensitivity.svg", metadata={"Date": None})
    plt.close(fig)


def run(out):
    out = Path(out)
    out.mkdir(exist_ok=True, parents=True)
    p = parameters("scale_layout_assumptions.csv")
    catalog = list(_table())
    s, l = 8, 64
    summary, thresholds = [], []
    for layout in ("separate_zone", "shared_zone"):
        graph, lookup = generate_layout(s,l,layout,p)
        paths = prepare_paths(s,l,lookup,p)
        for banks in (1,2,4,8):
            for rule in ("leaf", "spine", "random"):
                seed = int(p["random_seed_base"])
                for policy in ("balanced", "spine_parity"):
                    segments = _loading(s,l,graph,paths,p,banks,rule,seed,policy)
                    cases = dict(spines=s,leaves=l,layout=layout,fibers=banks*12,rule=rule,seed=seed,route_policy=policy)
                    a,b = _summary(cases,segments,catalog)
                    summary.extend(a)
                    thresholds.extend(b)
    controls = _controls()
    dump(out, "tray_catalog_sweep.csv", summary)
    dump(out, "tray_width_thresholds.csv", thresholds)
    dump(out, "tray_optical_bend_controls.csv", controls)
    _figure(out, summary)
    print(f"7 supplement | {len(summary)} catalog screens, {len(thresholds)} verified threshold rows; {len(controls)} bend/loss controls passed.")


if __name__ == "__main__":
    run(Path(__file__).resolve().parent / "results")
