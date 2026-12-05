"""Input-driven, assumption-only optical and mechanical feasibility checks."""

from __future__ import annotations

import csv
import math
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable


@dataclass(frozen=True)
class OpticalSpec:
    fiber_count: int
    wavelength_nm: float
    attenuation_db_per_km: float
    connector_loss_db_per_pair: float
    splice_loss_db_each: float
    engineering_margin_db: float
    budget_db: float
    outside_diameter_mm: float
    min_bend_multiplier: float
    evidence: str
    source: str


def _number(value: float, name: str, *, positive: bool = False) -> float:
    result = float(value)
    if not math.isfinite(result) or result < 0 or (positive and result == 0):
        raise ValueError(f"{name} must be finite and {'positive' if positive else 'nonnegative'}")
    return result


def _count(value: int, name: str) -> int:
    result = _number(value, name)
    if result != int(result) or isinstance(value, bool):
        raise ValueError(f"{name} must be a nonnegative integer")
    return int(result)


def load_specs(path: str | Path | None = None) -> dict[int, OpticalSpec]:
    """Load numeric modeled parameters, failing explicitly on missing/TBD inputs."""
    path = Path(path) if path is not None else Path(__file__).resolve().parent / "inputs" / "optical_specs.csv"
    specs = {}
    with path.open(encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            n = _count(row["fiber_count"], "fiber_count")
            if n <= 0 or n % 12 or n in specs:
                raise ValueError(f"Duplicate or invalid bank-based fiber count: {n}")
            if not row["evidence"].strip() or not row["source"].strip():
                raise ValueError(f"{n}F requires both evidence and source")
            spec = OpticalSpec(
                n, _number(row["wavelength_nm"], "wavelength_nm", positive=True),
                _number(row["attenuation_db_per_km"], "attenuation_db_per_km"),
                _number(row["connector_loss_db_per_pair"], "connector_loss_db_per_pair"),
                _number(row["splice_loss_db_each"], "splice_loss_db_each"),
                _number(row["engineering_margin_db"], "engineering_margin_db"),
                _number(row["budget_db"], "budget_db", positive=True),
                _number(row["outside_diameter_mm"], "outside_diameter_mm", positive=True),
                _number(row["min_bend_multiplier"], "min_bend_multiplier", positive=True),
                row["evidence"], row["source"],
            )
            specs[n] = spec
    if not specs:
        raise ValueError("No optical profiles supplied")
    return specs


def link_loss(spec: OpticalSpec, length_m: float, connector_pairs: int, splices: int = 0) -> dict:
    """Loss on one optical lane, using total end-to-end fiber length in metres.

    Count one pair per mated interface, not one per connector ferrule. Adapter
    shells, cassette housings and unspliced passive fanout are not by themselves
    added as losses: count actual mated pairs/splices through those assemblies.
    A feasibility pass is conditional on the supplied input profile.
    """
    length_m = _number(length_m, "length_m")
    connector_pairs = _count(connector_pairs, "connector_pairs")
    splices = _count(splices, "splices")
    fiber = length_m / 1000.0 * spec.attenuation_db_per_km
    connectors = connector_pairs * spec.connector_loss_db_per_pair
    splice = splices * spec.splice_loss_db_each
    total = fiber + connectors + splice + spec.engineering_margin_db
    headroom = spec.budget_db - total
    return dict(
        fiber_loss_db=fiber, connector_loss_db=connectors, splice_loss_db=splice,
        engineering_margin_db=spec.engineering_margin_db, total_with_margin_db=total,
        budget_db=spec.budget_db, headroom_db=headroom, feasible=headroom >= -1e-12,
        wavelength_nm=spec.wavelength_nm, evidence=spec.evidence, source=spec.source,
    )


def tray_check(cables_od_mm: Iterable[float], usable_area_mm2: float,
               max_fill_pct: float, inside_width_mm: float | None = None) -> dict:
    """Screen circular cross sections and optionally a single-layer width limit.

    OD elongation, deformation, clearance, stacking, bundled cable rules,
    fire stopping and raceway engineering compliance are not predicted.
    """
    ods = [_number(x, "cable_od_mm", positive=True) for x in cables_od_mm]
    area = _number(usable_area_mm2, "usable_area_mm2", positive=True)
    limit = _number(max_fill_pct, "max_fill_pct")
    if limit > 100:
        raise ValueError("max_fill_pct must not exceed 100")
    width = None if inside_width_mm is None else _number(inside_width_mm, "inside_width_mm", positive=True)
    used = sum(math.pi * (od / 2) ** 2 for od in ods)
    pct = 100 * used / area
    od_sum = sum(ods)
    width_pass = None if width is None else od_sum <= width + 1e-12
    area_pass = pct <= limit + 1e-12
    return dict(cable_count=len(ods), cable_area_mm2=used, fill_pct=pct,
                od_sum_mm=od_sum, width_feasible=width_pass,
                area_feasible=area_pass, feasible=area_pass and width_pass is not False)


def bend_ok(bend_radius_mm: float, cable_od_mm: float, multiplier: float) -> bool:
    """Return whether available radius reaches the assumed OD multiple."""
    return _number(bend_radius_mm, "bend_radius_mm") + 1e-12 >= (
        _number(cable_od_mm, "cable_od_mm", positive=True)
        * _number(multiplier, "multiplier", positive=True)
    )


def run(out: Path) -> None:
    """Reproducible sanity checks and transparent numeric stage-7 example."""
    specs = load_specs()
    nominal = link_loss(specs[48], 100, 4, 1)
    assert math.isclose(nominal["total_with_margin_db"], 1.935)
    blocked = link_loss(specs[48], 100, 12, 1)
    assert not blocked["feasible"]
    tray = tray_check([specs[48].outside_diameter_mm] * 2, 350, 40, 30)
    assert 20 < tray["fill_pct"] < 23 and tray["feasible"]
    assert not tray_check([specs[48].outside_diameter_mm] * 2, 350, 40, 10)["feasible"]
    assert not tray_check([specs[48].outside_diameter_mm] * 2, 100, 40, 30)["feasible"]
    assert bend_ok(84, 7, 12) and not bend_ok(83.9, 7, 12)
    try:
        link_loss(specs[48], 100, 4.5)
    except ValueError:
        pass
    else:
        raise AssertionError("fractional connector count accepted")
    out.mkdir(exist_ok=True, parents=True)
    with (out / "constraints_checks.csv").open("w", encoding="utf-8", newline="") as f:
        rows = [dict(test=name, fiber_count=48, end_to_end_m_assumed=100,
                     connector_pairs_assumed=pairs, splice_count_assumed=1, **result)
                for name, pairs, result in [("within_budget", 4, nominal), ("over_budget", 12, blocked)]]
        w = csv.DictWriter(f, fieldnames=list(rows[0]))
        w.writeheader()
        w.writerows(rows)
    print("7 | Loss/area/OD/bend checks passed; e.g. 1.935 dB vs 3.000 dB at 100 m; input assumptions only.")


if __name__ == "__main__":
    run(Path(__file__).resolve().parent / "results")
