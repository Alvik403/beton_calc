from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal
from typing import Any, Callable, Optional


@dataclass(frozen=True)
class Recipe:
    name: str
    materials: dict[str, float]
    group: str = ""


def calculate_recipe_diagnostics(
    recipe: Recipe, balances: dict[str, float]
) -> tuple[Decimal, dict[str, Decimal], list[dict[str, Any]], list[dict[str, Any]]]:
    diagnostics: list[dict[str, Any]] = []
    limits = []
    for material, per_m3 in recipe.materials.items():
        per_m3_d = Decimal(str(per_m3))
        if per_m3_d <= 0:
            continue
        available_d = Decimal(str(balances.get(material, 0.0)))
        possible_output = available_d / per_m3_d
        diagnostics.append(
            {
                "material": material,
                "available": available_d,
                "required_per_unit": per_m3_d,
                "possible_output": possible_output,
            }
        )
        limits.append(possible_output)
    if not limits:
        return Decimal("0"), {}, [], []
    max_m3 = min(limits)
    required = {m: max_m3 * Decimal(str(v)) for m, v in recipe.materials.items()}
    limiters = [
        item for item in diagnostics if item.get("possible_output") == max_m3
    ]
    return max_m3, required, limiters, diagnostics


def calculate_max_cubic_meters(
    recipe: Recipe, balances: dict[str, float]
) -> tuple[Decimal, dict[str, Decimal]]:
    max_m3, required, _, _ = calculate_recipe_diagnostics(recipe, balances)
    return max_m3, required


def calculate_materials_for_quantity(
    recipe: Recipe, quantity: float | Decimal
) -> dict[str, Decimal]:
    """Расход материалов (кг) на заданный объём/количество изделий."""
    qty = Decimal(str(quantity))
    if qty <= 0:
        return {}
    required: dict[str, Decimal] = {}
    for material, per_unit in recipe.materials.items():
        per_unit_d = Decimal(str(per_unit))
        if per_unit_d <= 0:
            continue
        required[material] = per_unit_d * qty
    return required


@dataclass(frozen=True)
class MaterialCostLine:
    name: str
    amount: Decimal
    unit_price: Decimal
    cost: Decimal
    source_material: str = ""


def _expand_material_cost_lines(
    material_name: str,
    amount_kg: Decimal,
    material_prices: dict[str, Decimal],
    beton_recipes_by_key: dict[str, Recipe],
    normalize_key: Callable[[str], str],
) -> list[MaterialCostLine]:
    if amount_kg <= 0:
        return []
    key = normalize_key(material_name)
    beton_recipe = beton_recipes_by_key.get(key)
    if beton_recipe and beton_recipe.materials:
        total_per_unit = sum(
            Decimal(str(per)) for per in beton_recipe.materials.values() if per and per > 0
        )
        if total_per_unit <= 0:
            unit_price = material_prices.get(key, Decimal("0"))
            cost = amount_kg * unit_price
            return [
                MaterialCostLine(
                    name=material_name,
                    amount=amount_kg,
                    unit_price=unit_price,
                    cost=cost,
                    source_material=material_name,
                )
            ]
        lines: list[MaterialCostLine] = []
        for sub_name, per_unit in beton_recipe.materials.items():
            per_d = Decimal(str(per_unit))
            if per_d <= 0:
                continue
            sub_amount = amount_kg * per_d / total_per_unit
            sub_key = normalize_key(sub_name)
            unit_price = material_prices.get(sub_key, Decimal("0"))
            lines.append(
                MaterialCostLine(
                    name=sub_name,
                    amount=sub_amount,
                    unit_price=unit_price,
                    cost=sub_amount * unit_price,
                    source_material=material_name,
                )
            )
        return lines

    unit_price = material_prices.get(key, Decimal("0"))
    return [
        MaterialCostLine(
            name=material_name,
            amount=amount_kg,
            unit_price=unit_price,
            cost=amount_kg * unit_price,
            source_material=material_name,
        )
    ]


def calculate_material_costs_for_quantity(
    recipe: Recipe,
    quantity: float | Decimal,
    material_prices: dict[str, Decimal],
    beton_recipes_by_name: Optional[dict[str, Recipe]] = None,
    normalize_key: Optional[Callable[[str], str]] = None,
) -> tuple[list[MaterialCostLine], Decimal]:
    """Себестоимость материалов (руб) на заданное количество позиции."""
    norm = normalize_key or (lambda value: value.strip().lower())
    beton_by_key = {
        norm(name): item for name, item in (beton_recipes_by_name or {}).items()
    }
    required = calculate_materials_for_quantity(recipe, quantity)
    merged: dict[str, MaterialCostLine] = {}
    for material_name, amount in required.items():
        for line in _expand_material_cost_lines(
            material_name, amount, material_prices, beton_by_key, norm
        ):
            key = norm(line.name)
            if key in merged:
                prev = merged[key]
                new_amount = prev.amount + line.amount
                new_cost = prev.cost + line.cost
                unit_price = (
                    new_cost / new_amount if new_amount > 0 else Decimal("0")
                )
                merged[key] = MaterialCostLine(
                    name=line.name,
                    amount=new_amount,
                    unit_price=unit_price,
                    cost=new_cost,
                    source_material=prev.source_material,
                )
            else:
                merged[key] = line
    lines = sorted(merged.values(), key=lambda item: item.name.lower())
    total = sum((line.cost for line in lines), Decimal("0"))
    return lines, total


def format_recipe_materials_kg(required: dict[str, Decimal], recipe: Recipe) -> str:
    """Многострочный текст расхода материалов (кг) для компактного Excel."""
    lines: list[str] = []
    for material in sorted(recipe.materials.keys()):
        val = required.get(material, Decimal("0"))
        if val == 0:
            continue
        num = float(val)
        s = f"{num:,.2f}".replace(",", " ").replace(".", ",")
        lines.append(f"{material}: {s} кг")
    return "\n".join(lines) if lines else "—"
