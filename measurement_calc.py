import math
from typing import Any

STEEL_UNIT_WEIGHT_FACTOR = 162.2  # kg/m = d(mm)^2 / 162.2

SUPPORTED_FORMULA_TYPES = {
    "volume", "area", "running_metre", "pipe", "rm",
    "plastering", "painting", "tiles", "count",
    "steel", "steel_weight", "average_depth", "avg_depth", "deduction",
}


def _finite(val: float | None) -> bool:
    return val is None or (isinstance(val, (int, float)) and not isinstance(val, bool) and math.isfinite(float(val)))


def calculate_measurement(
    formula_type: str,
    nos_1: float | None = 1.0,
    nos_2: float | None = 1.0,
    length: float | None = None,
    breadth: float | None = None,
    depth: float | None = None,
    depths: list[float] | None = None,
    diameter_mm: float | None = None,
    is_deduction: bool = False,
) -> dict[str, Any]:
    """Deterministic civil measurement calculator. Rejects unknown types, non-finite inputs, and missing dims."""
    ft = str(formula_type or "").strip().lower()
    if ft not in SUPPORTED_FORMULA_TYPES:
        return {"ok": False, "clarification": f"Unsupported formula type: '{formula_type}'."}

    for name, v in (("nos_1", nos_1), ("nos_2", nos_2), ("length", length), ("breadth", breadth), ("depth", depth), ("diameter_mm", diameter_mm)):
        if not _finite(v):
            return {"ok": False, "clarification": f"Invalid non-finite number for {name}."}
    if depths and any(not _finite(d) for d in depths):
        return {"ok": False, "clarification": "Invalid non-finite number in depths."}

    n1 = float(nos_1 if nos_1 is not None else 1.0)
    n2 = float(nos_2 if nos_2 is not None else 1.0)
    if (is_deduction or ft == "deduction") and n1 > 0:
        n1 = -n1
    nos_prod = n1 * n2

    if ft == "deduction":
        if length is not None and breadth is not None and depth is not None:
            qty = nos_prod * float(length) * float(breadth) * float(depth)
            return {"ok": True, "formula_type": "deduction", "quantity": round(qty, 4), "unit_hint": "M3"}
        if length is not None and breadth is not None:
            qty = nos_prod * float(length) * float(breadth)
            return {"ok": True, "formula_type": "deduction", "quantity": round(qty, 4), "unit_hint": "M2"}
        if length is not None:
            qty = nos_prod * float(length)
            return {"ok": True, "formula_type": "deduction", "quantity": round(qty, 4), "unit_hint": "M"}
        return {"ok": False, "clarification": "Deduction requires at least Length (L) or L, B, D dimensions."}

    if ft == "count":
        return {"ok": True, "formula_type": ft, "quantity": round(nos_prod, 4), "unit_hint": "Nos"}

    if ft in ("running_metre", "pipe", "rm"):
        if length is None:
            return {"ok": False, "clarification": "Running metre requires Length (L)."}
        return {"ok": True, "formula_type": "running_metre", "quantity": round(nos_prod * float(length), 4), "unit_hint": "M"}

    if ft in ("area", "plastering", "painting", "tiles"):
        if length is None or breadth is None:
            return {"ok": False, "clarification": "Area calculation requires both Length (L) and Breadth/Height (B)."}
        return {"ok": True, "formula_type": "area", "quantity": round(nos_prod * float(length) * float(breadth), 4), "unit_hint": "M2"}

    if ft in ("average_depth", "avg_depth"):
        if length is None or breadth is None or not depths:
            return {"ok": False, "clarification": "Average depth requires Length, Breadth, and a list of depth readings."}
        avg_d = sum(float(d) for d in depths) / len(depths)
        qty = nos_prod * float(length) * float(breadth) * avg_d
        return {"ok": True, "formula_type": "average_depth", "avg_depth": round(avg_d, 4), "quantity": round(qty, 4), "unit_hint": "M3"}

    if ft in ("steel", "steel_weight"):
        if length is None or diameter_mm is None or float(diameter_mm) <= 0:
            return {"ok": False, "clarification": "Steel weight requires Length (m) and positive Bar Diameter (mm)."}
        unit_wt = (float(diameter_mm) ** 2) / STEEL_UNIT_WEIGHT_FACTOR
        qty = nos_prod * float(length) * unit_wt
        return {"ok": True, "formula_type": "steel_weight", "unit_weight_kg_per_m": round(unit_wt, 4), "quantity": round(qty, 4), "unit_hint": "Kg"}

    # volume
    if length is None or breadth is None or depth is None:
        return {"ok": False, "clarification": "Volume calculation requires Length (L), Breadth (B), and Depth (D)."}
    return {"ok": True, "formula_type": "volume", "quantity": round(nos_prod * float(length) * float(breadth) * float(depth), 4), "unit_hint": "M3"}
