from __future__ import annotations

import asyncio
import io
import json
import os
import re
import tempfile
import time
from contextlib import asynccontextmanager
from decimal import Decimal, ROUND_FLOOR
from pathlib import Path
from typing import Any, Dict, List, Optional

import pandas as pd
from fastapi import Body, FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import HTMLResponse, StreamingResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from app.calculator import (
    MaterialCostLine,
    Recipe,
    calculate_material_costs_for_quantity,
    calculate_materials_for_quantity,
    calculate_max_cubic_meters,
    calculate_recipe_diagnostics,
)
from app.config import (
    load_materials_config,
    load_prices_config,
    load_recipes_config,
)
from app.directions import get_all_directions, get_direction, validate_scope
from app.excel_parser import MaterialConfig, extract_balances


def _config_password_value() -> str:
    raw = os.environ.get("CONFIG_PASSWORD", "").strip()
    if os.environ.get("TESTING") == "1":
        return raw or "test-config-password"
    if not raw:
        raise RuntimeError(
            "CONFIG_PASSWORD must be set to a non-empty value for the web configurator."
        )
    return raw


def _max_upload_bytes() -> int:
    raw = os.environ.get("MAX_UPLOAD_MB", "20").strip()
    try:
        mb = float(raw)
    except ValueError:
        mb = 20.0
    if mb <= 0:
        mb = 20.0
    return int(mb * 1024 * 1024)


def _cleanup_old_job_files_once() -> None:
    from app.tasks import JOBS_DIR

    try:
        hours_raw = os.environ.get("JOB_FILES_MAX_AGE_HOURS", "24").strip()
        max_age_h = float(hours_raw)
    except ValueError:
        max_age_h = 24.0
    if max_age_h <= 0:
        max_age_h = 24.0
    threshold = time.time() - max_age_h * 3600
    if not JOBS_DIR.exists():
        return
    for path in JOBS_DIR.glob("*.xlsx"):
        try:
            if path.stat().st_mtime < threshold:
                path.unlink(missing_ok=True)
        except OSError:
            pass


async def _cleanup_jobs_loop() -> None:
    try:
        interval = float(os.environ.get("JOB_CLEANUP_INTERVAL_SECONDS", "3600"))
    except ValueError:
        interval = 3600.0
    if interval < 60:
        interval = 60.0
    while True:
        await asyncio.to_thread(_cleanup_old_job_files_once)
        await asyncio.sleep(interval)


@asynccontextmanager
async def lifespan(app: FastAPI):
    _config_password_value()
    cleanup_task: asyncio.Task | None = None
    enabled = os.environ.get("ENABLE_JOB_CLEANUP", "1").strip().lower()
    if enabled not in ("0", "false", "no"):
        cleanup_task = asyncio.create_task(_cleanup_jobs_loop())
    yield
    if cleanup_task is not None:
        cleanup_task.cancel()
        try:
            await cleanup_task
        except asyncio.CancelledError:
            pass


app = FastAPI(title="Бетон калькулятор", lifespan=lifespan)

STATIC_DIR = Path(__file__).resolve().parents[1] / "static"
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")


@app.middleware("http")
async def _security_headers(request: Request, call_next):
    response = await call_next(request)
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["Referrer-Policy"] = "strict-origin-when-cross-origin"
    response.headers["Permissions-Policy"] = "geolocation=(), microphone=(), camera=()"
    if os.environ.get("ENABLE_HSTS") == "1":
        response.headers["Strict-Transport-Security"] = (
            "max-age=31536000; includeSubDomains"
        )
    return response


RATE_LIMIT_SECONDS = 10
_last_request_per_ip: dict[str, float] = {}

BASE_DIR = Path(__file__).resolve().parent.parent
CONFIG_DIR = BASE_DIR / "config"
SINGLE_BASE_PROFILE_NAME = "__base_web__"


def _profiles_path(scope: Optional[str]) -> Path:
    return get_direction(validate_scope(scope)).profiles_path


def _default_config_payload(scope: Optional[str]) -> Dict[str, Any]:
    return get_direction(validate_scope(scope)).get_default_config()


def _build_left_stack_html() -> str:
    """Генерирует левую панель из реестра направлений."""
    directions = get_all_directions()
    parts = []
    legacy_ids = [
        ("cfgBtn", "calcForm", "file", "calcOnlyBtn", "downloadBtn"),
        ("jbiCfgBtn", "jbiForm", "jbiFile", "jbiCalcOnlyBtn", "jbiDownloadBtn"),
    ]
    for i, d in enumerate(directions):
        cfg_id, form_id, file_id, calc_id, dl_id = (
            legacy_ids[i] if i < len(legacy_ids) else
            (f"cfgBtn-{d.id}", f"form-{d.id}", f"file-{d.id}", f"calcBtn-{d.id}", f"downloadBtn-{d.id}")
        )
        dl_style = ' style="display:none"' if not d.supports_excel else ""
        parts.append(
            f'''
                        <div class="stack-section" data-direction-id="{d.id}">
                            <div class="rail-section-title">{d.display_name}</div>
                            <div class="box">
                                <button type="button" class="cfg-btn" id="{cfg_id}" title="Настройки" data-scope="{d.id}">⚙</button>
                                <h1>Загрузка файла</h1>
                                <form id="{form_id}" method="post" action="/upload" enctype="multipart/form-data" data-scope="{d.id}">
                                    <input type="hidden" name="scope" value="{d.id}" />
                                    <input type="hidden" name="profile_name" value="__base__" />
                                    <div class="field">
                                        <label for="{file_id}">Файл .xlsx</label>
                                        <input id="{file_id}" name="file" type="file" accept=".xlsx" required />
                                    </div>
                                    <div class="hp-field">
                                        <label>Ваш сайт</label>
                                        <input type="text" name="website" autocomplete="off" />
                                    </div>
                                    <div class="btn-row">
                                        <button class="btn" type="button" id="{calc_id}">Посчитать</button>
                                        <button class="btn" type="button" id="{dl_id}"{dl_style}>Скачать</button>
                                    </div>
                                </form>
                            </div>
                        </div>'''
        )
    return "\n".join(parts)


def _build_material_calculator_html() -> str:
    """Единый калькулятор материалов под блоками загрузки."""
    return '''
                    <div class="box mat-calc-box" id="matCalcBox">
                        <h1>Калькулятор материалов</h1>
                        <p class="mat-calc-hint">Введите название позиции (бетон или ЖБИ) и укажите количество.</p>
                        <div class="field mat-calc-search-wrap">
                            <label for="matCalcSearch">Позиция</label>
                            <input id="matCalcSearch" type="text" class="mat-calc-search" placeholder="Начните вводить название" autocomplete="off" />
                            <div id="matCalcSuggestions" class="mat-calc-suggestions" style="display:none"></div>
                        </div>
                        <div class="field">
                            <label id="matCalcQtyLabel" for="matCalcQty">Количество</label>
                            <input id="matCalcQty" class="mat-calc-qty" type="number" step="any" min="0" value="1" />
                        </div>
                        <button type="button" class="btn mat-calc-btn" id="matCalcBtn">Посчитать материалы</button>
                        <div id="matCalcResultPanel" class="mat-calc-result-panel" aria-hidden="true">
                            <div class="mat-calc-result-head">
                                <span class="mat-calc-result-title">Материалы</span>
                                <button type="button" class="mat-calc-result-close" id="matCalcResultClose" aria-label="Закрыть">×</button>
                            </div>
                            <div id="matCalcResult" class="mat-calc-result"></div>
                        </div>
                    </div>'''


def _require_config_password(request: Request) -> None:
    if request.headers.get("X-Config-Password") != _config_password_value():
        raise HTTPException(status_code=401, detail="Неверный пароль конфигуратора")


def _load_profiles(scope: Optional[str] = None) -> Dict[str, Any]:
    path = _profiles_path(scope)
    if not path.exists():
        return {"profiles": [], "active": None}
    try:
        with path.open("r", encoding="utf-8") as f:
            data = json.load(f)
            if not isinstance(data, dict):
                return {"profiles": [], "active": None}
            data.setdefault("profiles", [])
            data.setdefault("active", None)
            return data
    except Exception:
        return {"profiles": [], "active": None}


def _save_profiles(data: Dict[str, Any], scope: Optional[str] = None) -> None:
    path = _profiles_path(scope)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def _get_profile(data: Dict[str, Any], name: Optional[str]) -> Optional[Dict[str, Any]]:
    if not name:
        return None
    for p in data.get("profiles", []):
        if p.get("name") == name:
            return p
    return None


def _get_active_profile(data: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    active = _get_profile(data, data.get("active"))
    if active:
        return active
    single_base = _get_profile(data, SINGLE_BASE_PROFILE_NAME)
    if single_base:
        return single_base
    return None


def _client_ip(request: Request) -> str:
    if os.environ.get("TRUSTED_PROXY") == "1":
        forwarded = request.headers.get("X-Forwarded-For")
        if forwarded:
            return forwarded.split(",")[0].strip()
        real_ip = request.headers.get("X-Real-IP")
        if real_ip:
            return real_ip.strip()
    client = request.client
    return client.host if client else "unknown"


def _is_rate_limited(ip: str) -> bool:
    now = time.time()
    last = _last_request_per_ip.get(ip)
    if last is not None and now - last < RATE_LIMIT_SECONDS:
        return True
    _last_request_per_ip[ip] = now
    return False


def _money(volume_m3: Decimal, price_per_m3: float) -> Decimal:
    return Decimal(str(volume_m3)) * Decimal(str(price_per_m3))


def _normalize_name(text: str) -> str:
    text = text.strip().lower().replace("ё", "е")
    text = text.replace("в", "b").replace("з", "3")
    text = re.sub(r"\s+", " ", text)
    return text


def _normalize_alias_for_validation(text: str, collapse_units: bool = True) -> str:
    text = text.strip().lower().replace("ё", "е").replace("\xa0", " ")
    text = text.replace("–", "-")
    if collapse_units:
        text = re.sub(r"\((т|кг|м3|м³)\)", "", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def _to_float(value: Any) -> float:
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value or "").strip().replace(" ", "").replace(",", ".")
    if not text:
        return 0.0
    try:
        return float(text)
    except ValueError as exc:
        raise ValueError("Ожидалось числовое значение") from exc


def _validation_error(field: str, message: str, index: Optional[int] = None) -> Dict[str, Any]:
    error = {"field": field, "message": message}
    if index is not None:
        error["index"] = index
    return error


def _raise_validation_error(errors: List[Dict[str, Any]]) -> None:
    raise HTTPException(
        status_code=400,
        detail={
            "message": "Ошибка валидации конфигурации",
            "errors": errors,
        },
    )


def _validate_and_prepare_profile(
    payload: Dict[str, Any], scope: Optional[str] = None
) -> Dict[str, Any]:
    scope = validate_scope(scope)
    errors: List[Dict[str, Any]] = []
    name = str(payload.get("name") or "").strip()
    if not name:
        errors.append(_validation_error("name", "Имя профиля обязательно"))
    elif name == "__base__":
        errors.append(
            _validation_error("name", 'Имя "__base__" зарезервировано и недоступно для профиля')
        )

    raw_materials = payload.get("materials") or []
    raw_recipes = payload.get("recipes") or []
    raw_prices = payload.get("prices") or []

    if not isinstance(raw_materials, list):
        errors.append(_validation_error("materials", "Материалы должны быть списком"))
        raw_materials = []
    if not isinstance(raw_recipes, list):
        errors.append(_validation_error("recipes", "Составы должны быть списком"))
        raw_recipes = []
    if not isinstance(raw_prices, list):
        errors.append(_validation_error("prices", "Цены должны быть списком"))
        raw_prices = []

    material_names_seen: dict[str, int] = {}
    alias_to_material: dict[str, str] = {}
    materials: List[Dict[str, Any]] = []

    for idx, item in enumerate(raw_materials):
        if not isinstance(item, dict):
            errors.append(_validation_error("materials", "Материал должен быть объектом", idx))
            continue
        material_name = str(item.get("name") or "").strip()
        raw_aliases = item.get("aliases") or []
        if not material_name:
            errors.append(
                _validation_error("materials", "У материала должно быть наименование", idx)
            )
        normalized_material_name = _normalize_name(material_name) if material_name else ""
        if normalized_material_name:
            prev_idx = material_names_seen.get(normalized_material_name)
            if prev_idx is not None:
                errors.append(
                    _validation_error(
                        "materials",
                        f'Дублируется материал "{material_name}"',
                        idx,
                    )
                )
            else:
                material_names_seen[normalized_material_name] = idx

        if not isinstance(raw_aliases, list):
            errors.append(
                _validation_error("materials", "Список алиасов должен быть массивом", idx)
            )
            raw_aliases = []

        aliases: List[str] = []
        aliases_seen: set[str] = set()
        for alias in raw_aliases:
            alias_text = str(alias or "").strip()
            if not alias_text:
                continue
            normalized_alias = _normalize_alias_for_validation(
                alias_text, collapse_units=scope != "jbi"
            )
            if not normalized_alias or normalized_alias in aliases_seen:
                continue
            aliases_seen.add(normalized_alias)
            aliases.append(alias_text)
            owner = alias_to_material.get(normalized_alias)
            if owner is not None and owner != material_name:
                errors.append(
                    _validation_error(
                        "materials",
                        f'Алиас "{alias_text}" конфликтует между "{owner}" и "{material_name}"',
                        idx,
                    )
                )
            elif material_name:
                alias_to_material[normalized_alias] = material_name

        if not aliases:
            errors.append(
                _validation_error(
                    "materials",
                    f'Для материала "{material_name or "без названия"}" нужен хотя бы один алиас',
                    idx,
                )
            )

        materials.append({"name": material_name, "aliases": aliases})

    available_material_names = {item["name"] for item in materials if item.get("name")}
    if scope == "jbi":
        available_material_names.update(
            recipe.name for recipe in _load_recipes(scope="beton")
        )

    recipe_names_seen: dict[str, int] = {}
    recipes: List[Dict[str, Any]] = []
    for idx, item in enumerate(raw_recipes):
        if not isinstance(item, dict):
            errors.append(_validation_error("recipes", "Состав должен быть объектом", idx))
            continue
        recipe_name = str(item.get("name") or "").strip()
        recipe_materials = item.get("materials") or {}
        if not recipe_name:
            errors.append(
                _validation_error("recipes", "У состава должно быть наименование", idx)
            )
        normalized_recipe_name = _normalize_name(recipe_name) if recipe_name else ""
        if normalized_recipe_name:
            prev_idx = recipe_names_seen.get(normalized_recipe_name)
            if prev_idx is not None:
                errors.append(
                    _validation_error(
                        "recipes",
                        f'Дублируется состав "{recipe_name}"',
                        idx,
                    )
                )
            else:
                recipe_names_seen[normalized_recipe_name] = idx
        if not isinstance(recipe_materials, dict):
            errors.append(
                _validation_error("recipes", "Материалы состава должны быть объектом", idx)
            )
            recipe_materials = {}
        recipe_group = str(item.get("group") or "").strip()

        sanitized_recipe_materials: Dict[str, float] = {}
        positive_count = 0
        for material_name, raw_amount in recipe_materials.items():
            mat_name = str(material_name or "").strip()
            if not mat_name:
                errors.append(
                    _validation_error("recipes", "В составе найден пустой материал", idx)
                )
                continue
            if mat_name not in available_material_names:
                errors.append(
                    _validation_error(
                        "recipes",
                        f'Состав "{recipe_name or "без названия"}" ссылается на неизвестный материал "{mat_name}"',
                        idx,
                    )
                )
            try:
                amount = _to_float(raw_amount)
            except ValueError:
                errors.append(
                    _validation_error(
                        "recipes",
                        f'Для материала "{mat_name}" в составе "{recipe_name or "без названия"}" указано нечисловое значение',
                        idx,
                    )
                )
                continue
            if amount < 0:
                errors.append(
                    _validation_error(
                        "recipes",
                        f'Для материала "{mat_name}" в составе "{recipe_name or "без названия"}" нельзя указывать отрицательное значение',
                        idx,
                    )
                )
            if amount > 0:
                positive_count += 1
            sanitized_recipe_materials[mat_name] = amount

        if not sanitized_recipe_materials or positive_count == 0:
            errors.append(
                _validation_error(
                    "recipes",
                    f'Состав "{recipe_name or "без названия"}" должен содержать хотя бы один материал с расходом больше нуля',
                    idx,
                )
            )

        recipes.append(
            {
                "name": recipe_name,
                "group": recipe_group,
                "materials": sanitized_recipe_materials,
            }
        )

    price_names_seen: dict[str, int] = {}
    price_fields = BETON_SALE_PRICE_FIELDS
    recipe_names_for_prices = _recipe_name_set(recipes)
    material_names_for_prices = _material_name_set(materials)
    prices: List[Dict[str, Any]] = []
    for idx, item in enumerate(raw_prices):
        if not isinstance(item, dict):
            errors.append(_validation_error("prices", "Цена должна быть объектом", idx))
            continue
        price_name = str(item.get("name") or "").strip()
        if not price_name:
            errors.append(_validation_error("prices", "У цены должно быть наименование", idx))
        normalized_price_name = _normalize_name(price_name) if price_name else ""
        if normalized_price_name:
            prev_idx = price_names_seen.get(normalized_price_name)
            if prev_idx is not None:
                errors.append(
                    _validation_error(
                        "prices",
                        f'Дублируется цена для "{price_name}"',
                        idx,
                    )
                )
            else:
                price_names_seen[normalized_price_name] = idx

        sanitized_price: Dict[str, Any] = {
            "name": price_name,
            "kind": str(item.get("kind") or "").strip()
            or _infer_price_kind(
                price_name, recipe_names_for_prices, material_names_for_prices
            ),
            "group": str(item.get("group") or "").strip(),
        }
        for field in price_fields:
            try:
                value = _to_float(item.get(field, 0) or 0)
            except ValueError:
                errors.append(
                    _validation_error(
                        "prices",
                        f'Поле "{field}" для "{price_name or "без названия"}" должно быть числом',
                        idx,
                    )
                )
                value = 0.0
            if value < 0:
                errors.append(
                    _validation_error(
                        "prices",
                        f'Поле "{field}" для "{price_name or "без названия"}" не может быть отрицательным',
                        idx,
                    )
                )
            sanitized_price[field] = value
        if sanitized_price.get("kind") != PRICE_KIND_MATERIAL:
            _derive_no_vat_prices_from_vat(sanitized_price, scope)
        prices.append(sanitized_price)

    if errors:
        _raise_validation_error(errors)

    prices = _sync_prices_with_catalog(prices, recipes, materials, scope)

    return {
        "name": name,
        "materials": materials,
        "recipes": recipes,
        "prices": prices,
    }


def _load_materials(
    scope: Optional[str] = None, profile_name: Optional[str] = None
) -> list[MaterialConfig]:
    scope = validate_scope(scope)
    profiles = _load_profiles(scope)
    active = (
        _get_profile(profiles, profile_name)
        if profile_name is not None
        else _get_active_profile(profiles)
    )
    base = _default_config_payload(scope)["materials"]
    raw = active.get("materials") if active and "materials" in active else base
    materials: list[MaterialConfig] = []
    for item in raw:
        name = item.get("name", "").strip()
        aliases = [a for a in item.get("aliases", []) if a]
        if name and aliases:
            materials.append(MaterialConfig(name=name, aliases=aliases))
    return materials


def _load_recipes_config(
    scope: Optional[str] = None, profile_name: Optional[str] = None
) -> List[Dict[str, Any]]:
    """Составы как в конфигураторе (без отсечения пустых materials)."""
    scope = validate_scope(scope)
    profiles = _load_profiles(scope)
    active = (
        _get_profile(profiles, profile_name)
        if profile_name is not None
        else _get_active_profile(profiles)
    )
    base = _default_config_payload(scope)["recipes"]
    raw = active.get("recipes") if active and "recipes" in active else base
    return list(raw or [])


def _recipe_is_calculable(recipe: Recipe) -> bool:
    for amount in recipe.materials.values():
        try:
            if Decimal(str(amount)) > 0:
                return True
        except Exception:
            continue
    return False


def _load_recipes(
    scope: Optional[str] = None, profile_name: Optional[str] = None
) -> list[Recipe]:
    recipes: list[Recipe] = []
    for item in _load_recipes_config(scope=scope, profile_name=profile_name):
        name = item.get("name", "").strip()
        if not name:
            continue
        group = str(item.get("group") or "").strip()
        materials = item.get("materials") or {}
        if not isinstance(materials, dict):
            materials = {}
        recipes.append(Recipe(name=name, materials=materials, group=group))
    return recipes


def _load_prices(
    scope: Optional[str] = None, profile_name: Optional[str] = None
) -> dict[str, dict[str, float]]:
    scope = validate_scope(scope)
    profiles = _load_profiles(scope)
    active = (
        _get_profile(profiles, profile_name)
        if profile_name is not None
        else _get_active_profile(profiles)
    )
    raw_list: List[Dict[str, Any]]
    if active and "prices" in active:
        raw_list = active.get("prices") or []
    else:
        raw_list = _default_config_payload(scope)["prices"]
    prices: dict[str, dict[str, float]] = {}
    for item in raw_list:
        name = item.get("name", "").strip()
        if not name:
            continue
        prices[_normalize_name(name)] = {
            "no_delivery_no_vat": float(item.get("no_delivery_no_vat", 0) or 0),
            "no_delivery_vat_22": float(item.get("no_delivery_vat_22", 0) or 0),
            "pickup_no_vat": float(item.get("pickup_no_vat", 0) or 0),
            "pickup_vat_22": float(item.get("pickup_vat_22", 0) or 0),
        }
    return prices


BETON_SALE_PRICE_FIELDS = (
    "no_delivery_no_vat",
    "no_delivery_vat_22",
    "pickup_no_vat",
    "pickup_vat_22",
)
JBI_SALE_PRICE_FIELDS = ("no_delivery_no_vat", "no_delivery_vat_22")
PRICE_KIND_PRODUCT = "product"
PRICE_KIND_MATERIAL = "material"
VAT_RATE = 1.22
VAT_DERIVED_PRICE_PAIRS = (
    ("no_delivery_no_vat", "no_delivery_vat_22"),
    ("pickup_no_vat", "pickup_vat_22"),
)


def _derive_no_vat_prices_from_vat(
    price_row: Dict[str, Any], scope: Optional[str] = None
) -> None:
    """Цена без НДС считается из цены с НДС 22%."""
    if price_row.get("kind") == PRICE_KIND_MATERIAL:
        return
    pairs: tuple[tuple[str, str], ...] = VAT_DERIVED_PRICE_PAIRS
    if validate_scope(scope) == "jbi":
        pairs = (VAT_DERIVED_PRICE_PAIRS[0],)
    for no_vat_field, vat_field in pairs:
        vat_val = float(price_row.get(vat_field, 0) or 0)
        if vat_val < 0:
            vat_val = 0.0
        price_row[no_vat_field] = round(vat_val / VAT_RATE, 2) if vat_val else 0.0


def _sale_price_fields_for_scope(scope: str) -> tuple[str, ...]:
    return JBI_SALE_PRICE_FIELDS if scope == "jbi" else BETON_SALE_PRICE_FIELDS


def _empty_price_values() -> Dict[str, float]:
    return {field: 0.0 for field in BETON_SALE_PRICE_FIELDS}


def _load_price_rows(
    scope: Optional[str] = None, profile_name: Optional[str] = None
) -> List[Dict[str, Any]]:
    scope = validate_scope(scope)
    profiles = _load_profiles(scope)
    active = (
        _get_profile(profiles, profile_name)
        if profile_name is not None
        else _get_active_profile(profiles)
    )
    if active and "prices" in active:
        return list(active.get("prices") or [])
    return list(_default_config_payload(scope)["prices"])


def _recipe_name_set(recipes: List[Dict[str, Any]]) -> set[str]:
    return {
        _normalize_name(str(item.get("name") or ""))
        for item in recipes
        if str(item.get("name") or "").strip()
    }


def _material_name_set(materials: List[Dict[str, Any]]) -> set[str]:
    return {
        _normalize_name(str(item.get("name") or ""))
        for item in materials
        if str(item.get("name") or "").strip()
    }


def _infer_price_kind(
    name: str,
    recipe_names: set[str],
    material_names: set[str],
) -> str:
    key = _normalize_name(name)
    if key in material_names and key not in recipe_names:
        return PRICE_KIND_MATERIAL
    return PRICE_KIND_PRODUCT


def _sync_prices_with_catalog(
    prices: List[Dict[str, Any]],
    recipes: List[Dict[str, Any]],
    materials: List[Dict[str, Any]],
    scope: str,
) -> List[Dict[str, Any]]:
    """Связывает цены с составами и материалами конфигуратора."""
    scope = validate_scope(scope)
    recipe_names = _recipe_name_set(recipes)
    material_names = _material_name_set(materials)
    by_key: Dict[str, Dict[str, Any]] = {}
    for item in prices or []:
        if not isinstance(item, dict):
            continue
        name = str(item.get("name") or "").strip()
        if not name:
            continue
        key = _normalize_name(name)
        row = dict(item)
        row["name"] = name
        row["kind"] = str(row.get("kind") or "").strip() or _infer_price_kind(
            name, recipe_names, material_names
        )
        row["group"] = str(row.get("group") or "").strip()
        for field in BETON_SALE_PRICE_FIELDS:
            try:
                row[field] = float(row.get(field, 0) or 0)
            except (TypeError, ValueError):
                row[field] = 0.0
        by_key[key] = row

    for recipe in recipes:
        name = str(recipe.get("name") or "").strip()
        if not name:
            continue
        key = _normalize_name(name)
        group = str(recipe.get("group") or "").strip()
        if key not in by_key:
            row = _empty_price_values()
            row["name"] = name
            row["kind"] = PRICE_KIND_PRODUCT
            row["group"] = group
            by_key[key] = row
        else:
            by_key[key]["kind"] = PRICE_KIND_PRODUCT
            if group:
                by_key[key]["group"] = group

    for material in materials:
        name = str(material.get("name") or "").strip()
        if not name:
            continue
        key = _normalize_name(name)
        if key in recipe_names:
            continue
        if key not in by_key:
            row = _empty_price_values()
            row["name"] = name
            row["kind"] = PRICE_KIND_MATERIAL
            row["group"] = ""
            by_key[key] = row
        elif by_key[key].get("kind") != PRICE_KIND_PRODUCT:
            by_key[key]["kind"] = PRICE_KIND_MATERIAL

    products: List[Dict[str, Any]] = []
    materials_rows: List[Dict[str, Any]] = []
    other: List[Dict[str, Any]] = []
    for row in by_key.values():
        kind = row.get("kind") or PRICE_KIND_PRODUCT
        if kind == PRICE_KIND_MATERIAL:
            materials_rows.append(row)
        elif _normalize_name(str(row.get("name") or "")) in recipe_names:
            products.append(row)
        else:
            other.append(row)

    products.sort(
        key=lambda item: (
            str(item.get("group") or "").lower(),
            str(item.get("name") or "").lower(),
        )
    )
    materials_rows.sort(key=lambda item: str(item.get("name") or "").lower())
    other.sort(key=lambda item: str(item.get("name") or "").lower())
    return products + materials_rows + other


def _material_unit_prices_from_rows(
    price_rows: List[Dict[str, Any]],
    recipes: List[Dict[str, Any]],
    materials: List[Dict[str, Any]],
    scope: str,
) -> Dict[str, Decimal]:
    synced = _sync_prices_with_catalog(price_rows, recipes, materials, scope)
    recipe_names = _recipe_name_set(recipes)
    material_names = _material_name_set(materials)
    result: Dict[str, Decimal] = {}
    for item in synced:
        name = str(item.get("name") or "").strip()
        if not name:
            continue
        kind = item.get("kind") or _infer_price_kind(name, recipe_names, material_names)
        if kind != PRICE_KIND_MATERIAL:
            continue
        result[_normalize_name(name)] = Decimal(
            str(item.get("no_delivery_no_vat", 0) or 0)
        )
    return result


def _product_sale_prices_from_rows(
    price_rows: List[Dict[str, Any]],
    scope: str,
) -> Dict[str, Dict[str, float]]:
    fields = _sale_price_fields_for_scope(scope)
    result: Dict[str, Dict[str, float]] = {}
    for item in price_rows:
        if (item.get("kind") or PRICE_KIND_PRODUCT) == PRICE_KIND_MATERIAL:
            continue
        name = str(item.get("name") or "").strip()
        if not name:
            continue
        result[_normalize_name(name)] = {
            field: float(item.get(field, 0) or 0) for field in fields
        }
    return result


def _serialize_cost_lines(lines: List[MaterialCostLine]) -> List[Dict[str, float]]:
    return [
        {
            "name": line.name,
            "amount": float(line.amount),
            "unit_price": float(line.unit_price),
            "cost": float(line.cost),
            "source_material": line.source_material or line.name,
        }
        for line in lines
    ]


def _build_summary_volume_df(
    recipes: list[Recipe], balances: dict[str, float]
) -> pd.DataFrame:
    """Одна строка на рецепт — для сводки на сайте и merge с ценами."""
    rows = []
    for recipe in recipes:
        max_m3, _ = calculate_max_cubic_meters(recipe, balances)
        rows.append({"Наименование": recipe.name, "Максимум, м3": max_m3})
    return pd.DataFrame(rows)


def _build_excel_first_table_beton(
    recipes: list[Recipe], balances: dict[str, float]
) -> tuple[pd.DataFrame, list[tuple[int, int]]]:
    """Первая таблица Excel: материалы по строкам, колонки 1–2 объединяются по рецепту."""
    rows: list[dict[str, Any]] = []
    merge_ranges: list[tuple[int, int]] = []
    for recipe in recipes:
        max_m3, required = calculate_max_cubic_meters(recipe, balances)
        mat_rows: list[tuple[str, Decimal]] = []
        for material in sorted(recipe.materials.keys()):
            val = required.get(material, Decimal("0"))
            if val != 0:
                mat_rows.append((material, val))
        if not mat_rows:
            mat_rows = [("—", Decimal("0"))]
        start_idx = len(rows)
        for i, (mat, val) in enumerate(mat_rows):
            rows.append(
                {
                    "Наименование": recipe.name if i == 0 else "",
                    "Максимум, м3": max_m3 if i == 0 else "",
                    "Материал": mat,
                    "Расход, кг": val,
                }
            )
        merge_ranges.append((start_idx, len(rows) - 1))
    return pd.DataFrame(rows), merge_ranges


def _build_excel_first_table_jbi(
    jbi_recipes: list[Recipe], effective_balances: dict[str, float]
) -> tuple[pd.DataFrame, list[tuple[int, int]]]:
    rows: list[dict[str, Any]] = []
    merge_ranges: list[tuple[int, int]] = []
    for recipe in jbi_recipes:
        max_units_raw, required, _, _ = calculate_recipe_diagnostics(
            recipe, effective_balances
        )
        max_units = int(max_units_raw.to_integral_value(rounding=ROUND_FLOOR))
        mat_rows: list[tuple[str, Decimal]] = []
        for material in sorted(recipe.materials.keys()):
            val = required.get(material, Decimal("0"))
            if val != 0:
                mat_rows.append((material, val))
        if not mat_rows:
            mat_rows = [("—", Decimal("0"))]
        start_idx = len(rows)
        for i, (mat, val) in enumerate(mat_rows):
            rows.append(
                {
                    "Наименование": recipe.name if i == 0 else "",
                    "Максимум, шт": max_units if i == 0 else "",
                    "Материал": mat,
                    "Расход, кг": val,
                }
            )
        merge_ranges.append((start_idx, len(rows) - 1))
    return pd.DataFrame(rows), merge_ranges


def _build_prices_dataframe(
    recipes: list[Recipe], balances: dict[str, float], prices: dict[str, dict[str, float]]
) -> pd.DataFrame:
    rows = []
    for recipe in recipes:
        max_m3, _ = calculate_max_cubic_meters(recipe, balances)
        price = prices.get(_normalize_name(recipe.name), {})
        price_no_delivery_no_vat = price.get("no_delivery_no_vat", 0.0)
        price_no_delivery_vat = price.get("no_delivery_vat_22", 0.0)
        price_pickup_no_vat = price.get("pickup_no_vat", 0.0)
        price_pickup_vat = price.get("pickup_vat_22", 0.0)

        row = {
            "Наименование": recipe.name,
            "Стоимость без доставки без НДС": _money(max_m3, price_no_delivery_no_vat),
            "Стоимость без доставки с НДС 22%": _money(max_m3, price_no_delivery_vat),
            "Стоимость самовывоз без НДС": _money(max_m3, price_pickup_no_vat),
            "Стоимость самовывоз с НДС 22%": _money(max_m3, price_pickup_vat),
            " ": "",
            "Округл. БЕЗ ДОСТАВКИ БЕЗ НДС": price_no_delivery_no_vat,
            "БЕЗ ДОСТАВКИ С НДС 22%": price_no_delivery_vat,
            "САМОВЫВОЗ БЕЗ НДС": price_pickup_no_vat,
            "ОКРУГЛ. САМОВЫВОЗ С НДС 22%": price_pickup_vat,
        }
        rows.append(row)

    df = pd.DataFrame(rows)

    # добавляем по 1 пустой колонке между группами цен и отступ в 1 колонку от левого края
    BLANK_LEFT = "__blank_left__"
    BLANK_COST_1 = "__blank_cost_1__"
    BLANK_COST_2 = "__blank_cost_2__"
    BLANK_ROUND_1 = "__blank_round_1__"
    BLANK_ROUND_2 = "__blank_round_2__"

    df[BLANK_LEFT] = ""
    df[BLANK_COST_1] = ""
    df[BLANK_COST_2] = ""
    df[BLANK_ROUND_1] = ""
    df[BLANK_ROUND_2] = ""

    name_col = "Наименование"
    c1 = "Стоимость без доставки без НДС"
    c2 = "Стоимость без доставки с НДС 22%"
    c3 = "Стоимость самовывоз без НДС"
    c4 = "Стоимость самовывоз с НДС 22%"
    spacer = " "
    r1 = "Округл. БЕЗ ДОСТАВКИ БЕЗ НДС"
    r2 = "БЕЗ ДОСТАВКИ С НДС 22%"
    r3 = "САМОВЫВОЗ БЕЗ НДС"
    r4 = "ОКРУГЛ. САМОВЫВОЗ С НДС 22%"

    ordered = [
        name_col,
        BLANK_LEFT,
        c1,
        c2,
        BLANK_COST_1,
        c3,
        c4,
        spacer,
        r1,
        r2,
        BLANK_ROUND_1,
        BLANK_ROUND_2,
        r3,
        r4,
    ]

    df = df[ordered]
    return df


def _jbi_effective_balances(raw_balances: dict[str, float]) -> dict[str, float]:
    """Остатки ЖБИ + лимиты по бетону (м³ по рецептам), как в _build_jbi_summary."""
    beton_materials = _load_materials(scope="beton")
    beton_recipes = _load_recipes(scope="beton")
    beton_balances = {
        key: value for key, value in raw_balances.items() if key in {m.name for m in beton_materials}
    }
    concrete_limits: dict[str, float] = {}
    for recipe in beton_recipes:
        max_m3, _ = calculate_max_cubic_meters(recipe, beton_balances)
        concrete_limits[recipe.name] = float(max_m3)
    effective = dict(raw_balances)
    effective.update(concrete_limits)
    return effective


def _build_jbi_prices_dataframe(
    jbi_recipes: list[Recipe],
    effective_balances: dict[str, float],
    prices: dict[str, dict[str, float]],
) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []
    for recipe in jbi_recipes:
        max_units_raw, _, _, _ = calculate_recipe_diagnostics(
            recipe, effective_balances
        )
        max_units = int(max_units_raw.to_integral_value(rounding=ROUND_FLOOR))
        price = prices.get(_normalize_name(recipe.name), {})
        pdu = float(price.get("no_delivery_no_vat", 0.0) or 0.0)
        pdv = float(price.get("no_delivery_vat_22", 0.0) or 0.0)
        ppu = float(price.get("pickup_no_vat", 0.0) or 0.0)
        ppv = float(price.get("pickup_vat_22", 0.0) or 0.0)
        mu = Decimal(str(max_units))
        row = {
            "Наименование": recipe.name,
            "Стоимость без доставки без НДС": _money(mu, pdu),
            "Стоимость без доставки с НДС 22%": _money(mu, pdv),
            "Стоимость самовывоз без НДС": _money(mu, ppu),
            "Стоимость самовывоз с НДС 22%": _money(mu, ppv),
            " ": "",
            "Округл. БЕЗ ДОСТАВКИ БЕЗ НДС": pdu,
            "БЕЗ ДОСТАВКИ С НДС 22%": pdv,
            "САМОВЫВОЗ БЕЗ НДС": ppu,
            "ОКРУГЛ. САМОВЫВОЗ С НДС 22%": ppv,
        }
        rows.append(row)
    df = pd.DataFrame(rows)
    BLANK_LEFT = "__blank_left__"
    BLANK_COST_1 = "__blank_cost_1__"
    BLANK_COST_2 = "__blank_cost_2__"
    BLANK_ROUND_1 = "__blank_round_1__"
    BLANK_ROUND_2 = "__blank_round_2__"
    df[BLANK_LEFT] = ""
    df[BLANK_COST_1] = ""
    df[BLANK_COST_2] = ""
    df[BLANK_ROUND_1] = ""
    df[BLANK_ROUND_2] = ""
    name_col = "Наименование"
    c1 = "Стоимость без доставки без НДС"
    c2 = "Стоимость без доставки с НДС 22%"
    c3 = "Стоимость самовывоз без НДС"
    c4 = "Стоимость самовывоз с НДС 22%"
    spacer = " "
    r1 = "Округл. БЕЗ ДОСТАВКИ БЕЗ НДС"
    r2 = "БЕЗ ДОСТАВКИ С НДС 22%"
    r3 = "САМОВЫВОЗ БЕЗ НДС"
    r4 = "ОКРУГЛ. САМОВЫВОЗ С НДС 22%"
    ordered = [
        name_col,
        BLANK_LEFT,
        c1,
        c2,
        BLANK_COST_1,
        c3,
        c4,
        spacer,
        r1,
        r2,
        BLANK_ROUND_1,
        BLANK_ROUND_2,
        r3,
        r4,
    ]
    return df[ordered]


def _workbook_bytes_from_tables(
    output_df: pd.DataFrame,
    prices_df: pd.DataFrame,
    *,
    merge_first_section: Optional[list[tuple[int, int]]] = None,
) -> bytes:
    """Общая разметка листа «Итог» для бетона и ЖБИ. Первая таблица: колонки 1–2 сгруппированы по рецепту."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        output_df.to_excel(writer, index=False, startrow=0, sheet_name="Итог")
        start_row = len(output_df.index) + 5
        prices_df.to_excel(writer, index=False, startrow=start_row, sheet_name="Итог")

        ws = writer.book["Итог"]
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter

        header_font = Font(bold=True)
        header_align = Alignment(horizontal="justify", vertical="center", wrap_text=True)
        body_align = Alignment(horizontal="justify", vertical="center")
        thin = Side(style="thin")
        table_border = Border(left=thin, right=thin, top=thin, bottom=thin)
        spacer_border = Border(left=thin, right=thin)
        palette = [
            "EAF2F8",
            "E8F6F3",
            "FEF9E7",
            "FDEDEC",
            "F4ECF7",
            "FDF2E9",
            "EBF5FB",
            "EAECEE",
        ]
        palette_bright = [
            "BBDFF7",
            "BFEED4",
            "F9E79F",
            "F5B7B1",
            "D7BDE2",
            "F8CFA8",
            "BBDFF7",
            "CCD1D1",
        ]
        highlight_b = PatternFill(start_color="D6EAF8", end_color="D6EAF8", fill_type="solid")
        highlight_b_bright = PatternFill(
            start_color="A9D6F4", end_color="A9D6F4", fill_type="solid"
        )

        highlight_names = {
            _normalize_name(name)
            for name in [
                "БСТ ВЗ0 F150 W6",
                "БСТ В20 F150 W6",
                "БСТ В25 F150 W8",
                "БСТ B7,5 F50 W2",
                "БСТ В20",
                "БСТ В25 F150 W6",
            ]
        }

        output_header_row = 1
        output_start_row = output_header_row + 1
        output_end_row = output_start_row + len(output_df.index) - 1
        output_end_col = output_df.shape[1]

        merges = merge_first_section or []
        for r0, r1 in merges:
            if r1 > r0:
                er1, er2 = r0 + 2, r1 + 2
                ws.merge_cells(start_row=er1, start_column=1, end_row=er2, end_column=1)
                ws.merge_cells(start_row=er1, start_column=2, end_row=er2, end_column=2)

        prices_header_row = start_row + 1
        prices_start_row = prices_header_row + 1
        prices_end_row = prices_start_row + len(prices_df.index) - 1
        prices_end_col = prices_df.shape[1]

        # Заголовок первой таблицы
        for cell in ws.iter_rows(
            min_row=output_header_row, max_row=output_header_row, min_col=1, max_col=output_end_col
        ):
            for c in cell:
                c.font = header_font
                c.alignment = header_align
                c.border = table_border
                c.fill = PatternFill(
                    start_color=palette[(c.column - 1) % len(palette)],
                    end_color=palette[(c.column - 1) % len(palette)],
                    fill_type="solid",
                )

        # Тело первой таблицы: сгруппированные A–B; материал и расход по строкам
        for r0, r1 in merges:
            name_val = str(output_df.iloc[r0, 0] or "")
            is_highlight = _normalize_name(name_val) in highlight_names
            er1, er2 = r0 + 2, r1 + 2
            ca = ws.cell(row=er1, column=1)
            ca.border = table_border
            ca.fill = PatternFill(
                start_color=palette_bright[0] if is_highlight else palette[0],
                end_color=palette_bright[0] if is_highlight else palette[0],
                fill_type="solid",
            )
            ca.alignment = Alignment(horizontal="justify", vertical="center", wrap_text=True)
            cb = ws.cell(row=er1, column=2)
            cb.border = table_border
            cb.fill = highlight_b_bright if is_highlight else highlight_b
            cb.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if isinstance(cb.value, (int, float, Decimal)):
                cb.number_format = "#,##0.00"

            for r in range(r0, r1 + 1):
                er = r + 2
                for col in (3, 4):
                    c = ws.cell(row=er, column=col)
                    c.border = table_border
                    fill_idx = col - 1
                    fill_source = palette_bright if is_highlight else palette
                    fc = fill_source[fill_idx % len(fill_source)]
                    c.fill = PatternFill(start_color=fc, end_color=fc, fill_type="solid")
                    c.alignment = body_align
                    if isinstance(c.value, (int, float, Decimal)):
                        c.number_format = "#,##0.00"

        blank_cols = set()
        for blank_name in [
            "__blank_left__",
            "__blank_cost_1__",
            "__blank_cost_2__",
            "__blank_round_1__",
            "__blank_round_2__",
            " ",
        ]:
            if blank_name in prices_df.columns:
                blank_cols.add(prices_df.columns.get_loc(blank_name) + 1)

        for row_idx in range(prices_header_row, prices_end_row + 1):
            for cell in ws.iter_rows(
                min_row=row_idx, max_row=row_idx, min_col=1, max_col=prices_end_col
            ):
                for c in cell:
                    is_highlight = False
                    if row_idx >= prices_start_row:
                        data_idx = row_idx - prices_start_row
                        if 0 <= data_idx < len(prices_df.index):
                            name = prices_df.iloc[data_idx, 0]
                            is_highlight = _normalize_name(str(name)) in highlight_names
                    if c.column in blank_cols:
                        c.border = Border()
                        c.fill = PatternFill(fill_type=None)
                    elif c.value is None or str(c.value).strip() == "":
                        c.border = spacer_border
                        c.fill = PatternFill(fill_type=None)
                    elif c.column == 2:
                        c.border = table_border
                        c.fill = highlight_b_bright if is_highlight else highlight_b
                    else:
                        c.border = table_border
                        fill_source = palette_bright if is_highlight else palette
                        fill_color = fill_source[(c.column - 1) % len(fill_source)]
                        c.fill = PatternFill(
                            start_color=fill_color,
                            end_color=fill_color,
                            fill_type="solid",
                        )
                    if row_idx == prices_header_row:
                        c.font = header_font
                        c.alignment = header_align
                    else:
                        c.alignment = body_align
                        if isinstance(c.value, (int, float, Decimal)):
                            c.number_format = "#,##0.00"

        price_cols = [
            "Стоимость без доставки без НДС",
            "Стоимость без доставки с НДС 22%",
            "Стоимость самовывоз без НДС",
            "Стоимость самовывоз с НДС 22%",
        ]
        for col_name in price_cols:
            if col_name not in prices_df.columns:
                continue
            col_idx = prices_df.columns.get_loc(col_name) + 1
            try:
                series = prices_df[col_name]
                max_val = series.max()
            except Exception:
                continue
            if pd.isna(max_val):
                continue
            for row_offset, val in enumerate(series, start=0):
                if pd.isna(val):
                    continue
                if abs(Decimal(str(val)) - Decimal(str(max_val))) > Decimal("0.0000001"):
                    continue
                excel_row = prices_start_row + row_offset
                cell = ws.cell(row=excel_row, column=col_idx)
                cell.font = Font(bold=True)

        for blank_name in [
            "__blank_left__",
            "__blank_cost_1__",
            "__blank_cost_2__",
            "__blank_round_1__",
            "__blank_round_2__",
        ]:
            if blank_name in prices_df.columns:
                b_col = prices_df.columns.get_loc(blank_name) + 1
                ws.cell(row=prices_header_row, column=b_col).value = ""

        group_row = prices_header_row - 1
        ws.merge_cells(start_row=group_row, start_column=3, end_row=group_row, end_column=4)
        g1 = ws.cell(row=group_row, column=3, value="для организации А")
        ws.merge_cells(start_row=group_row, start_column=6, end_row=group_row, end_column=7)
        g2 = ws.cell(row=group_row, column=6, value="для иных организаций")
        ws.merge_cells(start_row=group_row, start_column=9, end_row=group_row, end_column=10)
        g3 = ws.cell(row=group_row, column=9, value="для организации А")
        ws.merge_cells(start_row=group_row, start_column=13, end_row=group_row, end_column=14)
        g4 = ws.cell(row=group_row, column=13, value="для иных организаций")

        title_font_size = (header_font.sz or 11) + 1
        for gcell in (g1, g2, g3, g4):
            gcell.font = Font(bold=True, size=title_font_size)
            gcell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for col_idx in range(1, ws.max_column + 1):
            letter = get_column_letter(col_idx)
            max_len = 10
            for cell in ws[letter]:
                if cell.value is None:
                    continue
                v = str(cell.value)
                if "\n" in v:
                    for line in v.split("\n"):
                        max_len = max(max_len, len(line))
                else:
                    max_len = max(max_len, len(v))
            if col_idx == 3:
                auto_width = min(max(max_len + 2, 46), 58)
            else:
                auto_width = min(max_len + 2, 60)
            ws.column_dimensions[letter].width = max(auto_width, 10)

    output.seek(0)
    return output.read()


def _build_summary(
    balances: dict[str, float],
    scope: Optional[str] = None,
    profile_name: Optional[str] = None,
) -> Dict[str, Any]:
    """Построить краткую сводку по объемам и ценам для вывода на сайт."""
    recipes = _load_recipes(scope=scope, profile_name=profile_name)
    prices = _load_prices(scope=scope, profile_name=profile_name)

    output_df = _build_summary_volume_df(recipes, balances)
    prices_df = _build_prices_dataframe(recipes, balances, prices)

    name_col = "Наименование"
    m_col = "Максимум, м3"
    c1 = "Стоимость без доставки без НДС"
    c2 = "Стоимость без доставки с НДС 22%"
    c3 = "Стоимость самовывоз без НДС"
    c4 = "Стоимость самовывоз с НДС 22%"
    r1 = "Округл. БЕЗ ДОСТАВКИ БЕЗ НДС"
    r2 = "БЕЗ ДОСТАВКИ С НДС 22%"
    r3 = "САМОВЫВОЗ БЕЗ НДС"
    r4 = "ОКРУГЛ. САМОВЫВОЗ С НДС 22%"

    merged = pd.merge(
        output_df[[name_col, m_col]],
        prices_df[[name_col, c1, c2, c3, c4, r1, r2, r3, r4]],
        on=name_col,
        how="left",
    )

    items: list[Dict[str, Any]] = []
    total_volume = Decimal("0")
    for _, row in merged.iterrows():
        name = str(row.get(name_col, "") or "")
        max_m3 = Decimal(str(row.get(m_col, 0) or 0))
        total_volume += max_m3
        recipe = next((item for item in recipes if item.name == name), None)
        limiter_data = []
        recipe_materials: list[Dict[str, Any]] = []
        if recipe is not None:
            _, _, limiters, all_diag = calculate_recipe_diagnostics(recipe, balances)
            limiter_data = [
                {
                    "material": limiter["material"],
                    "available": float(limiter["available"]),
                    "required_per_unit": float(limiter["required_per_unit"]),
                    "possible_output": float(limiter["possible_output"]),
                }
                for limiter in limiters
            ]
            recipe_materials = [
                {
                    "material": d["material"],
                    "available": float(d["available"]),
                    "required_per_unit": float(d["required_per_unit"]),
                    "possible_output": float(d["possible_output"]),
                }
                for d in all_diag
            ]

        def _val(col: str) -> Optional[float]:
            v = row.get(col, None)
            if pd.isna(v):
                return None
            try:
                return float(v)
            except Exception:
                return None

        items.append(
            {
                "name": name,
                "group": recipe.group if recipe is not None else "",
                "max_m3": float(max_m3),
                "amounts": {
                    "no_delivery_no_vat": _val(c1),
                    "no_delivery_vat_22": _val(c2),
                    "pickup_no_vat": _val(c3),
                    "pickup_vat_22": _val(c4),
                },
                "unit_prices": {
                    "no_delivery_no_vat": _val(r1),
                    "no_delivery_vat_22": _val(r2),
                    "pickup_no_vat": _val(r3),
                    "pickup_vat_22": _val(r4),
                },
                "limiters": limiter_data,
                "recipe_materials": recipe_materials,
            }
        )

    return {
        "kind": "beton",
        "items": items,
        "total_volume": float(total_volume),
    }


def _build_jbi_summary(
    raw_balances: dict[str, float], profile_name: Optional[str] = None
) -> Dict[str, Any]:
    """Рассчитать максимум изделий ЖБИ с учетом доступного бетона."""
    jbi_recipes = _load_recipes(scope="jbi", profile_name=profile_name)
    jbi_prices = _load_prices(scope="jbi", profile_name=profile_name)

    effective_balances = _jbi_effective_balances(raw_balances)

    items: list[Dict[str, Any]] = []
    for recipe in jbi_recipes:
        max_units_raw, _, limiters, _ = calculate_recipe_diagnostics(
            recipe, effective_balances
        )
        max_units = int(max_units_raw.to_integral_value(rounding=ROUND_FLOOR))
        price = jbi_prices.get(_normalize_name(recipe.name), {})
        unit_price = float(price.get("no_delivery_no_vat", 0.0) or 0.0)
        items.append(
            {
                "name": recipe.name,
                "group": recipe.group,
                "max_units": max_units,
                "unit_price": unit_price,
                "total_price": float(Decimal(str(unit_price)) * Decimal(str(max_units))),
                "limiters": [
                    {
                        "material": limiter["material"],
                        "available": float(limiter["available"]),
                        "required_per_unit": float(limiter["required_per_unit"]),
                        "possible_output": float(limiter["possible_output"]),
                    }
                    for limiter in limiters
                ],
            }
        )

    return {
        "kind": "jbi",
        "items": items,
    }


def _build_jbi_excel(
    raw_balances: dict[str, float], profile_name: Optional[str] = None
) -> bytes:
    """Excel «Итог» для ЖБИ: максимум шт, расход материалов, четыре варианта цен (как у бетона)."""
    jbi_recipes = _load_recipes(scope="jbi", profile_name=profile_name)
    jbi_prices = _load_prices(scope="jbi", profile_name=profile_name)
    effective = _jbi_effective_balances(raw_balances)
    output_df, merge_ranges = _build_excel_first_table_jbi(jbi_recipes, effective)
    prices_df = _build_jbi_prices_dataframe(jbi_recipes, effective, jbi_prices)
    return _workbook_bytes_from_tables(output_df, prices_df, merge_first_section=merge_ranges)


def _build_excel(
    balances: dict[str, float],
    scope: Optional[str] = None,
    profile_name: Optional[str] = None,
) -> bytes:
    recipes = _load_recipes(scope=scope, profile_name=profile_name)
    prices = _load_prices(scope=scope, profile_name=profile_name)

    output_df, merge_ranges = _build_excel_first_table_beton(recipes, balances)
    prices_df = _build_prices_dataframe(recipes, balances, prices)
    return _workbook_bytes_from_tables(output_df, prices_df, merge_first_section=merge_ranges)


@app.get("/", response_class=HTMLResponse)
async def index() -> HTMLResponse:
    html = """
    <!doctype html>
    <html lang="ru">
    <head>
        <meta charset="utf-8" />
        <title>Расчет бетона по остаткам</title>
        <meta name="viewport" content="width=device-width, initial-scale=1" />
        <style>
            * { box-sizing: border-box; }
            body {
                margin: 0;
                min-height: 100vh;
                font-family: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
                background: linear-gradient(180deg, #eef6ff 0%, #f8fbff 55%, #ffffff 100%);
                color: #10233f;
                display: flex;
                justify-content: flex-start;
                align-items: flex-start;
            }
            .wrap {
                width: 100%;
                max-width: 1680px;
                padding: 24px 24px 32px;
            }
            .page-layout {
                display: grid;
                grid-template-columns: 380px minmax(0, 1fr);
                gap: 20px;
                align-items: start;
            }
            .left-rail {
                position: sticky;
                top: 18px;
                align-self: start;
                display: flex;
                flex-direction: column;
                gap: 18px;
            }
            .left-stack {
                display: flex;
                flex-direction: column;
                gap: 18px;
            }
            .mat-calc-box {
                margin-top: 0;
                position: relative;
            }
            .mat-calc-result-panel {
                display: none;
                position: absolute;
                left: calc(100% + 16px);
                top: 0;
                width: min(620px, calc(100vw - 400px));
                height: auto;
                overflow: visible;
                padding: 12px 14px;
                border-radius: 12px;
                border: 1px solid #c7dcf5;
                background: linear-gradient(180deg, #ffffff 0%, #f7fbff 100%);
                box-shadow: 0 12px 28px rgba(33, 93, 168, 0.14);
                z-index: 15;
                box-sizing: border-box;
            }
            .mat-calc-result-panel.is-open {
                display: block;
            }
            .mat-calc-result-head {
                display: flex;
                align-items: center;
                justify-content: space-between;
                gap: 8px;
                margin-bottom: 10px;
                padding-bottom: 8px;
                border-bottom: 1px solid #e7f0fb;
            }
            .mat-calc-result-title {
                font-size: 14px;
                font-weight: 600;
                color: #123c73;
            }
            .mat-calc-result-close {
                border: none;
                background: transparent;
                cursor: pointer;
                font-size: 20px;
                line-height: 1;
                color: #6b7280;
                padding: 0 4px;
            }
            .mat-calc-result-close:hover {
                color: #123c73;
            }
            .rail-section-title {
                font-size: 20px;
                font-weight: 700;
                margin: 0 0 10px;
                color: #123c73;
            }
            .help-btn-wrap {
                position: fixed;
                top: 20px;
                right: 24px;
                z-index: 10;
            }
            .help-btn {
                width: 28px;
                height: 28px;
                border-radius: 50%;
                border: 1px solid #a5c5ea;
                background: #eef6ff;
                color: #1d4ed8;
                font-size: 14px;
                font-weight: 600;
                cursor: pointer;
                display: inline-flex;
                align-items: center;
                justify-content: center;
                padding: 0;
                line-height: 1;
            }
            .help-btn:hover {
                background: #dbeafe;
                color: #123c73;
            }
            .help-panel {
                position: fixed;
                inset: 0;
                background: rgba(18, 60, 115, 0.32);
                display: none;
                align-items: center;
                justify-content: center;
                z-index: 20;
            }
            .help-panel-inner {
                width: 100%;
                max-width: 840px;
                max-height: 90vh;
                background: linear-gradient(180deg, #ffffff 0%, #f7fbff 100%);
                border-radius: 16px;
                padding: 18px 20px;
                box-shadow: 0 20px 40px rgba(33, 93, 168, 0.18);
                display: flex;
                flex-direction: column;
                gap: 12px;
                border: 1px solid #d6e6fb;
                overflow: auto;
            }
            .help-panel h3 { margin: 0 0 6px; font-size: 14px; color: #123c73; }
            .help-panel p, .help-panel li { margin: 0 0 6px; font-size: 13px; line-height: 1.5; color: #334155; }
            .help-panel ul { margin: 0 0 10px; padding-left: 20px; }
            .help-shot-note {
                font-size: 12px;
                color: #64748b;
                margin: 0 0 10px;
                font-style: italic;
            }
            .help-shot-row {
                display: grid;
                grid-template-columns: 1fr;
                gap: 12px;
                margin: 8px 0 18px;
            }
            @media (min-width: 640px) {
                .help-shot-row { grid-template-columns: 1fr 1fr; }
            }
            .help-shot {
                border: 1px solid #cfe1f7;
                border-radius: 10px;
                padding: 10px 10px 12px;
                background: #f8fbff;
            }
            .help-shot-cap {
                font-size: 11px;
                font-weight: 600;
                color: #184a8b;
                margin: 0 0 8px;
            }
            .help-mock {
                border: 1px solid #bfdbfe;
                border-radius: 8px;
                background: #ffffff;
                padding: 8px;
                font-size: 10px;
                color: #64748b;
                line-height: 1.35;
            }
            .help-mock-title {
                font-weight: 600;
                color: #123c73;
                margin-bottom: 6px;
                font-size: 11px;
            }
            .help-mock-sub { font-size: 9px; color: #94a3b8; margin-bottom: 6px; }
            .help-mock-empty {
                min-height: 72px;
                display: flex;
                align-items: center;
                justify-content: center;
                text-align: center;
                border: 1px dashed #cbd5e1;
                border-radius: 6px;
                padding: 8px;
            }
            .help-mock-table {
                width: 100%;
                border-collapse: collapse;
                font-size: 9px;
            }
            .help-mock-table td {
                border-bottom: 1px solid #e2e8f0;
                padding: 3px 2px;
            }
            .help-mock-table td.num { text-align: right; color: #334155; }
            .help-mock-charts {
                display: grid;
                grid-template-columns: 1fr 1fr 1fr;
                gap: 4px;
                margin-top: 8px;
            }
            .help-mock-chart {
                height: 36px;
                background: linear-gradient(180deg, #93c5fd 55%, #e0f2fe 100%);
                border-radius: 4px;
                border: 1px solid #bfdbfe;
            }
            .help-mock-chart.help-mock-chart-alt {
                background: linear-gradient(180deg, #5eead4 50%, #ccfbf1 100%);
                border-color: #99f6e4;
            }
            .help-mock-chart.help-mock-chart-warn {
                background: linear-gradient(180deg, #fca5a5 40%, #fee2e2 100%);
                border-color: #fecaca;
            }
            .help-mock-grid {
                display: grid;
                grid-template-columns: repeat(4, 1fr);
                gap: 2px;
                font-size: 8px;
                text-align: center;
            }
            .help-mock-cell {
                background: #f1f5f9;
                padding: 4px 2px;
                border-radius: 2px;
                min-height: 22px;
                display: flex;
                align-items: center;
                justify-content: center;
            }
            .help-mock-cell.help-mock-hl {
                background: #dbeafe;
                font-weight: 600;
                color: #1e40af;
                border: 1px solid #93c5fd;
            }
            .help-mock-row2 {
                display: grid;
                grid-template-columns: 1fr 1.2fr;
                gap: 4px;
                font-size: 9px;
                margin-top: 4px;
            }
            .help-mock-label { color: #94a3b8; font-size: 8px; }
            .help-mock-input {
                background: #f8fafc;
                border: 1px solid #e2e8f0;
                border-radius: 4px;
                padding: 4px 6px;
                color: #94a3b8;
            }
            .help-mock-input.help-mock-filled {
                background: #eff6ff;
                border-color: #93c5fd;
                color: #1e3a8a;
            }
            .help-mock-arrow {
                text-align: center;
                font-size: 18px;
                color: #94a3b8;
                margin: 4px 0;
            }
            @media (min-width: 640px) {
                .help-mock-arrow { display: none; }
            }
            .layout {
                display: flex;
                gap: 20px;
                align-items: flex-start;
                flex-wrap: wrap;
            }
            .stack-section {
                margin-top: 0;
            }
            .mat-calc-hint {
                font-size: 12px;
                color: #58708f;
                margin: -4px 0 12px;
                line-height: 1.4;
            }
            .mat-calc-result {
                margin-top: 0;
                overflow: visible;
            }
            .mat-calc-msg {
                font-size: 12px;
                color: #58708f;
            }
            .mat-calc-summary {
                display: flex;
                align-items: center;
                justify-content: space-between;
                gap: 8px;
                font-size: 12px;
                font-weight: 600;
                color: #123c73;
                margin-bottom: 8px;
            }
            .mat-calc-summary-text {
                flex: 1 1 auto;
                min-width: 0;
            }
            .mat-calc-copy-btn {
                flex-shrink: 0;
                display: inline-flex;
                align-items: center;
                justify-content: center;
                width: 28px;
                height: 28px;
                border: 1px solid #c7dcf5;
                border-radius: 6px;
                background: #eef6ff;
                color: #1d4ed8;
                padding: 0;
                cursor: pointer;
            }
            .mat-calc-copy-icon {
                display: block;
                width: 16px;
                height: 16px;
                pointer-events: none;
            }
            .mat-calc-copy-btn:hover {
                background: #dbeafe;
                color: #123c73;
            }
            .mat-calc-copy-btn.is-copied {
                background: #dcfce7;
                border-color: #86efac;
                color: #166534;
            }
            .cfg-prices-list {
                display: flex;
                flex-direction: column;
                gap: 12px;
            }
            .cfg-price-section,
            .cfg-price-group {
                border: 1px solid #e7f0fb;
                border-radius: 8px;
                padding: 8px 10px;
                background: #fafcff;
            }
            .cfg-price-section > summary,
            .cfg-price-group > summary {
                cursor: pointer;
                font-weight: 600;
                color: #123c73;
                margin-bottom: 6px;
            }
            .cfg-price-groups {
                display: flex;
                flex-direction: column;
                gap: 8px;
            }
            .cfg-price-empty {
                font-size: 12px;
                color: #58708f;
                margin: 4px 0;
            }
            .price-name-cell {
                font-size: 12px;
                color: #10233f;
                max-width: 220px;
                word-break: break-word;
            }
            .cfg-price-readonly {
                background: #f3f6fa;
                color: #58708f;
                cursor: default;
            }
            .cfg-price-vat-input {
                background: #ffffff;
            }
            .mat-calc-section-title {
                margin: 12px 0 6px;
                font-size: 11px;
                font-weight: 600;
                letter-spacing: 0.04em;
                text-transform: uppercase;
                color: #58708f;
            }
            .mat-calc-table-wrap {
                overflow-x: auto;
                border: 1px solid #e7f0fb;
                border-radius: 8px;
                background: #ffffff;
            }
            .mat-calc-table-wrap .mat-calc-table {
                margin: 0;
            }
            .mat-calc-footer {
                display: grid;
                grid-template-columns: auto minmax(0, 1fr);
                gap: 10px;
                margin-top: 12px;
                align-items: stretch;
            }
            .mat-calc-kpi-card {
                border-radius: 10px;
                padding: 10px 12px;
            }
            .mat-calc-kpi-cost {
                background: linear-gradient(180deg, #f0fdf4 0%, #ecfdf5 100%);
                border: 1px solid #bbf7d0;
                min-width: 7.25rem;
            }
            .mat-calc-kpi-sale {
                background: linear-gradient(180deg, #eff6ff 0%, #f0f9ff 100%);
                border: 1px solid #bfdbfe;
            }
            .mat-calc-kpi-title {
                font-size: 11px;
                font-weight: 600;
                color: #58708f;
                margin-bottom: 6px;
            }
            .mat-calc-kpi-amount {
                font-size: 22px;
                font-weight: 700;
                color: #166534;
                line-height: 1.2;
                font-variant-numeric: tabular-nums;
            }
            .mat-calc-kpi-unit {
                font-size: 13px;
                font-weight: 600;
                color: #15803d;
            }
            .mat-calc-sale-grid {
                display: grid;
                grid-template-columns: repeat(2, 1fr);
                gap: 6px;
            }
            .mat-calc-sale-card {
                background: #ffffff;
                border: 1px solid #dbeafe;
                border-radius: 8px;
                padding: 6px 8px;
                font-size: 10.5px;
                min-width: 0;
            }
            .mat-calc-sale-label {
                font-weight: 600;
                color: #123c73;
                margin-bottom: 4px;
                line-height: 1.25;
                white-space: nowrap;
                font-size: 10.5px;
            }
            .mat-calc-sale-row {
                display: flex;
                justify-content: space-between;
                gap: 6px;
                color: #64748b;
                margin-top: 2px;
            }
            .mat-calc-sale-row strong {
                color: #10233f;
                font-weight: 600;
                font-variant-numeric: tabular-nums;
                white-space: nowrap;
            }
            .mat-calc-table {
                width: 100%;
                border-collapse: collapse;
                font-size: 12px;
            }
            .mat-calc-table th,
            .mat-calc-table td {
                padding: 6px 8px;
                border-bottom: 1px solid #e7f0fb;
                text-align: left;
                vertical-align: top;
            }
            .mat-calc-table th {
                background: #e8f3ff;
                color: #29558d;
                font-weight: 600;
            }
            .mat-calc-num {
                text-align: right;
                white-space: nowrap;
                font-variant-numeric: tabular-nums;
            }
            input.mat-calc-qty,
            input.mat-calc-search {
                width: 100%;
                border-radius: 8px;
                border: 1px solid #c7dcf5;
                padding: 8px 10px;
                font-size: 14px;
                background: #ffffff;
                color: #10233f;
            }
            .mat-calc-search-wrap {
                position: relative;
            }
            .mat-calc-suggestions {
                position: absolute;
                left: 0;
                right: 0;
                top: calc(100% + 4px);
                z-index: 30;
                max-height: min(420px, 50vh);
                overflow-y: auto;
                border: 1px solid #c7dcf5;
                border-radius: 8px;
                background: #ffffff;
                box-shadow: 0 10px 24px rgba(33, 93, 168, 0.12);
            }
            .mat-calc-suggestion {
                display: block;
                width: 100%;
                border: none;
                border-bottom: 1px solid #e7f0fb;
                background: #ffffff;
                text-align: left;
                padding: 8px 10px;
                font-size: 13px;
                color: #10233f;
                cursor: pointer;
            }
            .mat-calc-suggestion:last-child {
                border-bottom: none;
            }
            .mat-calc-suggestion:hover,
            .mat-calc-suggestion:focus {
                background: #eaf4ff;
                outline: none;
            }
            .mat-calc-suggestion:disabled {
                opacity: 0.55;
                cursor: not-allowed;
                background: #f8fafc;
            }
            .mat-calc-suggest-section,
            .mat-calc-suggest-group {
                border-bottom: 1px solid #e7f0fb;
            }
            .mat-calc-suggest-section:last-child,
            .mat-calc-suggest-group:last-child {
                border-bottom: none;
            }
            .mat-calc-suggest-section > summary,
            .mat-calc-suggest-group > summary {
                cursor: pointer;
                list-style: none;
                padding: 8px 10px;
                font-size: 12px;
                font-weight: 600;
                color: #123c73;
                background: #f4f9ff;
                user-select: none;
            }
            .mat-calc-suggest-section > summary::-webkit-details-marker,
            .mat-calc-suggest-group > summary::-webkit-details-marker {
                display: none;
            }
            .mat-calc-suggest-section > summary::before,
            .mat-calc-suggest-group > summary::before {
                content: '▸ ';
                display: inline-block;
                transition: transform 0.15s ease;
                color: #58708f;
            }
            .mat-calc-suggest-section[open] > summary::before,
            .mat-calc-suggest-group[open] > summary::before {
                transform: rotate(90deg);
            }
            .mat-calc-suggest-section-body {
                padding: 2px 0 4px 6px;
            }
            .mat-calc-suggest-group > summary {
                font-size: 11px;
                color: #29558d;
                background: #fafcff;
            }
            .mat-calc-suggest-group-body .mat-calc-suggestion {
                padding-left: 14px;
            }
            .box {
                border-radius: 12px;
                border: 1px solid #cfe1f7;
                background: linear-gradient(180deg, #ffffff 0%, #f7fbff 100%);
                padding: 18px 18px 16px;
                position: relative;
                width: 100%;
                max-width: 380px;
                box-shadow: 0 14px 30px rgba(33, 93, 168, 0.08);
            }
            .result-box {
                flex: 1 1 0;
                min-width: 980px;
                border-radius: 12px;
                border: 1px solid #cfe1f7;
                background: linear-gradient(180deg, #ffffff 0%, #f7fbff 100%);
                padding: 14px 16px;
                font-size: 13px;
                box-shadow: 0 14px 30px rgba(33, 93, 168, 0.08);
                margin-top: 34px;
            }
            .result-box.has-result {
                margin-top: 0;
            }
            .result-title {
                font-size: 14px;
                font-weight: 600;
                margin-bottom: 6px;
            }
            .section-title {
                font-size: 22px;
                font-weight: 700;
                margin: 0 0 14px;
                color: #123c73;
            }
            .result-meta {
                font-size: 12px;
                color: #58708f;
                margin-bottom: 4px;
            }
            .result-ok {
                color: #1859a8;
            }
            .result-empty {
                color: #7f95b2;
            }
            .result-list {
                margin: 6px 0 0;
                padding-left: 16px;
            }
            .result-tables {
                margin-top: 14px;
                display: grid;
                grid-template-columns: repeat(2, minmax(0, 1fr));
                gap: 14px;
                align-items: start;
            }
            .result-table-card {
                border-radius: 20px;
                border: 1px solid #cfe1f7;
                background: linear-gradient(180deg, #ffffff 0%, #f4f9ff 100%);
                box-shadow: 0 16px 34px rgba(33, 93, 168, 0.09);
                padding: 12px;
                min-width: 0;
            }
            .result-table-wrap {
                margin-top: 10px;
                border-radius: 14px;
                overflow: hidden;
                border: 1px solid #d8e8fb;
                background: #ffffff;
            }
            .result-table {
                width: 100%;
                border-collapse: collapse;
                font-size: 12px;
                table-layout: fixed;
            }
            .result-table th,
            .result-table td {
                padding: 9px 10px;
                border-bottom: 1px solid #e7f0fb;
            }
            .result-table th {
                background: linear-gradient(180deg, #e8f3ff 0%, #dcebff 100%);
                text-align: left;
                font-weight: 600;
                white-space: normal;
                color: #29558d;
                font-size: 11px;
                text-transform: uppercase;
                letter-spacing: 0.03em;
            }
            .result-table td {
                background: #ffffff;
                vertical-align: top;
                word-break: break-word;
            }
            .result-table th:nth-child(1),
            .result-table td:nth-child(1) { width: 40%; }
            .result-table th:nth-child(2),
            .result-table td:nth-child(2) { width: 15%; }
            .result-table th:nth-child(3),
            .result-table td:nth-child(3) { width: 22.5%; }
            .result-table th:nth-child(4),
            .result-table td:nth-child(4) { width: 22.5%; }
            .result-table tr:nth-child(even) td {
                background: #f7fbff;
            }
            .result-table tr:last-child td {
                border-bottom: none;
            }
            .result-table tr.row-max td {
                background: #e7f1ff !important;
                font-weight: 600;
            }
            .result-section-title {
                margin-top: 0;
                margin-bottom: 6px;
                font-size: 14px;
                font-weight: 700;
                color: #123c73;
            }
            .result-section-subtitle {
                color: #6580a3;
                font-size: 12px;
                margin-bottom: 2px;
            }
            .result-badge {
                display: inline-flex;
                align-items: center;
                margin-left: 8px;
                padding: 2px 8px;
                border-radius: 999px;
                background: #dbeafe;
                color: #1d4ed8;
                font-size: 11px;
                font-weight: 700;
                white-space: nowrap;
            }
            .result-name {
                font-weight: 600;
                color: #10233f;
            }
            .result-limiter {
                margin-top: 4px;
                font-size: 11px;
                line-height: 1.35;
                color: #5f7593;
            }
            .result-num {
                text-align: center;
                vertical-align: middle;
                white-space: nowrap;
                font-variant-numeric: tabular-nums;
            }
            .future-box {
                margin-top: 20px;
                border-radius: 18px;
                border: 1px solid #e5e7eb;
                background: linear-gradient(180deg, #ffffff 0%, #f8fafc 100%);
                padding: 18px 20px;
                box-shadow: 0 10px 24px rgba(15, 23, 42, 0.05);
            }
            .future-title {
                font-size: 16px;
                font-weight: 700;
                margin-bottom: 6px;
                color: #0f172a;
            }
            .future-text {
                font-size: 13px;
                color: #64748b;
                max-width: 720px;
            }
            @media (max-width: 980px) {
                .page-layout {
                    grid-template-columns: 1fr;
                }
                .left-rail {
                    position: static;
                }
                .mat-calc-result-panel {
                    position: static;
                    left: auto;
                    width: 100%;
                    min-height: 0;
                    margin-top: 12px;
                    box-shadow: none;
                    overflow: visible;
                }
                .result-box {
                    min-width: 0;
                    margin-top: 0;
                }
                .result-tables {
                    grid-template-columns: 1fr;
                }
            }
            h1 {
                font-size: 18px;
                margin: 0 0 12px;
                font-weight: 600;
                color: #123c73;
            }
            .field {
                margin-bottom: 12px;
            }
            label {
                display: block;
                font-size: 12px;
                margin-bottom: 6px;
                color: #5a7696;
            }
            input[type="file"] {
                width: 100%;
                border-radius: 8px;
                border: 1px solid #c7dcf5;
                padding: 8px 10px;
                font-size: 14px;
                background: #ffffff;
            }
            input[type="file"]::file-selector-button {
                border: 1px solid #bfd9f8;
                border-radius: 6px;
                padding: 6px 10px;
                margin-right: 8px;
                background: #eaf4ff;
                color: #1d4ed8;
                font-size: 12px;
                cursor: pointer;
            }
            .btn {
                margin-top: 4px;
                width: 100%;
                border-radius: 8px;
                border: 1px solid #bfd9f8;
                padding: 8px 10px;
                font-weight: 500;
                font-size: 13px;
                color: #184a8b;
                background: #eaf4ff;
                cursor: pointer;
            }
            .btn-row {
                display: flex;
                gap: 8px;
                margin-top: 4px;
            }
            .btn-row .btn {
                margin-top: 0;
            }
            .hp-field {
                position: absolute;
                left: -9999px;
                opacity: 0;
                pointer-events: none;
            }
            .field select {
                width: 100%;
                border-radius: 8px;
                border: 1px solid #c7dcf5;
                padding: 8px 10px;
                font-size: 14px;
                background: #ffffff;
                color: #10233f;
            }
            .cfg-btn {
                position: absolute;
                top: 12px;
                right: 12px;
                width: 44px;
                height: 44px;
                border-radius: 12px;
                border: 1px solid #c7dcf5;
                background: #eff7ff;
                cursor: pointer;
                display: flex;
                align-items: center;
                justify-content: center;
                color: #1d4ed8;
                font-size: 22px;
                line-height: 1;
                z-index: 10;
            }
            .cfg-btn:hover {
                color: #123c73;
                background: #e3f0ff;
            }
            .cfg-panel {
                position: fixed;
                inset: 0;
                background: rgba(18, 60, 115, 0.32);
                display: none;
                align-items: center;
                justify-content: center;
                z-index: 20;
            }
            .cfg-panel-inner {
                width: 100%;
                max-width: 720px;
                max-height: 90vh;
                background: linear-gradient(180deg, #ffffff 0%, #f7fbff 100%);
                border-radius: 16px;
                padding: 16px 18px;
                box-shadow: 0 20px 40px rgba(33, 93, 168, 0.18);
                display: flex;
                flex-direction: column;
                gap: 12px;
                border: 1px solid #d6e6fb;
            }
            .cfg-header {
                display: flex;
                align-items: center;
                justify-content: space-between;
                gap: 8px;
            }
            .cfg-title {
                font-size: 15px;
                font-weight: 600;
            }
            .cfg-close {
                border: none;
                background: transparent;
                cursor: pointer;
                font-size: 18px;
                line-height: 1;
                color: #6b7280;
            }
            .cfg-body {
                font-size: 12px;
                display: flex;
                flex-direction: column;
                gap: 8px;
            }
            .cfg-tabs {
                display: flex;
                gap: 2px;
                border-bottom: 1px solid #e5e7eb;
            }
            .cfg-tab {
                padding: 6px 12px;
                border: none;
                background: transparent;
                cursor: pointer;
                font-size: 12px;
                color: #6b7fa0;
                border-bottom: 2px solid transparent;
                margin-bottom: -1px;
            }
            .cfg-tab:hover { color: #123c73; }
            .cfg-tab.active {
                color: #1d4ed8;
                border-bottom-color: #2563eb;
                font-weight: 500;
            }
            .cfg-pane { display: none; overflow: auto; max-height: 50vh; }
            .cfg-pane.active { display: block; }
            .cfg-section label {
                display: block;
                margin-bottom: 4px;
                font-size: 11px;
                color: #5a7696;
            }
            .cfg-table-wrap { overflow-x: auto; }
            .cfg-table {
                width: 100%;
                border-collapse: collapse;
                font-size: 12px;
            }
            .cfg-table th, .cfg-table td {
                border: 1px solid #dbe8f7;
                padding: 4px 6px;
                text-align: left;
            }
            .cfg-table th { background: #eef6ff; font-weight: 500; color: #29558d; }
            .cfg-table input, .cfg-table select {
                width: 100%;
                border: 1px solid #c7dcf5;
                border-radius: 4px;
                padding: 4px 6px;
                font-size: 12px;
                color: #10233f;
                background: #ffffff;
            }
            .cfg-table .col-del { width: 28px; text-align: center; }
            .cfg-recipe-group {
                border: 1px solid #c7dcf5;
                border-radius: 10px;
                background: #f8fbff;
                margin-bottom: 10px;
                overflow: visible;
            }
            .cfg-recipe-group summary {
                cursor: pointer;
                padding: 8px 10px;
                color: #123c73;
                font-size: 12px;
                font-weight: 600;
                background: #eef6ff;
            }
            .cfg-recipe-group-body {
                padding: 8px;
                overflow: visible;
            }
            .cfg-recipe-block {
                border: 1px solid #d6e6fb;
                border-radius: 8px;
                padding: 8px;
                margin-bottom: 8px;
                background: linear-gradient(180deg, #ffffff 0%, #f4f9ff 100%);
            }
            .cfg-recipe-block h4 { margin: 0 0 6px; font-size: 12px; }
            .cfg-recipe-name {
                display: grid;
                grid-template-columns: minmax(180px, 1.3fr) minmax(140px, 0.9fr);
                gap: 6px;
                margin-bottom: 6px;
            }
            .cfg-recipe-name > label {
                display: flex;
                flex-direction: column;
                gap: 2px;
                min-width: 0;
            }
            .cfg-recipe-name input { width: 100%; padding: 4px 6px; font-size: 12px; border-radius: 4px; border: 1px solid #c7dcf5; color: #10233f; background: #ffffff; box-sizing: border-box; }
            .cfg-rec-group-wrap {
                position: relative;
                width: 100%;
                min-width: 0;
            }
            .cfg-rec-group-suggest {
                display: none;
                position: absolute;
                left: 0;
                right: 0;
                top: 100%;
                margin-top: 2px;
                max-height: 180px;
                overflow-y: auto;
                z-index: 40;
                border: 1px solid #c7dcf5;
                border-radius: 6px;
                background: #ffffff;
                box-shadow: 0 8px 18px rgba(33, 93, 168, 0.14);
            }
            .cfg-rec-group-suggest.is-open {
                display: block;
            }
            .cfg-rec-group-option {
                display: block;
                width: 100%;
                border: none;
                background: transparent;
                text-align: left;
                padding: 6px 8px;
                font-size: 12px;
                color: #10233f;
                cursor: pointer;
            }
            .cfg-rec-group-option:hover,
            .cfg-rec-group-option:focus {
                background: #eef6ff;
                color: #123c73;
            }
            .cfg-add-row { margin-top: 6px; }
            .cfg-btn-sm {
                border: none;
                background: transparent;
                cursor: pointer;
                padding: 2px 6px;
                font-size: 11px;
                color: #6480a1;
            }
            .cfg-btn-sm:hover { color: #dc2626; }
            .cfg-footer {
                display: flex;
                align-items: center;
                justify-content: space-between;
                gap: 8px;
                margin-top: 6px;
            }
            .cfg-footer-left,
            .cfg-footer-right {
                display: flex;
                align-items: center;
                gap: 6px;
                flex-wrap: wrap;
            }
            .cfg-input {
                border-radius: 6px;
                border: 1px solid #c7dcf5;
                padding: 4px 6px;
                font-size: 12px;
                color: #10233f;
                background: #ffffff;
            }
            .cfg-select {
                border-radius: 6px;
                border: 1px solid #c7dcf5;
                padding: 4px 6px;
                font-size: 12px;
                color: #10233f;
                background: #ffffff;
            }
            .cfg-btn-prim,
            .cfg-btn-sec,
            .cfg-btn-danger {
                border-radius: 6px;
                border: none;
                padding: 5px 8px;
                font-size: 11px;
                cursor: pointer;
            }
            .cfg-btn-prim {
                background: #eaf4ff;
                color: #184a8b;
                border: 1px solid #bfd9f8;
            }
            .cfg-btn-sec {
                background: #f3f8fe;
                color: #123c73;
                border: 1px solid #d7e6f8;
            }
            .cfg-btn-danger {
                background: #fff1f2;
                color: #be123c;
                border: 1px solid #fecdd3;
            }
            .cfg-hint {
                font-size: 11px;
                color: #5a7696;
            }
            .cfg-status {
                display: none;
                margin-top: 8px;
                padding: 8px 10px;
                border-radius: 8px;
                border: 1px solid #fecdd3;
                background: #fff1f2;
                color: #9f1239;
                font-size: 12px;
                line-height: 1.45;
                white-space: pre-line;
            }
            .cfg-status.cfg-status-ok {
                border-color: #86efac;
                background: #dcfce7;
                color: #166534;
            }
            .cfg-table tr.cfg-error-row td {
                background: #fff7f7;
            }
            .cfg-table tr.cfg-error-row input,
            .cfg-table tr.cfg-error-row select,
            .cfg-recipe-block.cfg-error-block input,
            .cfg-recipe-block.cfg-error-block select,
            .cfg-error-field,
            .cfg-input.cfg-error-input {
                border-color: #f43f5e;
                background: #fff7f7;
            }
            .cfg-recipe-block.cfg-error-block {
                border-color: #f43f5e;
                box-shadow: inset 0 0 0 1px #fecdd3;
            }
            .chart-preview {
                margin-top: 20px;
                padding: 16px 16px 14px;
                border: 1px solid #cfe1f7;
                border-radius: 14px;
                background: linear-gradient(180deg, #f8fafc 0%, #ffffff 55%);
                box-shadow: 0 10px 28px rgba(33, 93, 168, 0.07);
            }
            .chart-preview-head {
                margin-bottom: 12px;
            }
            .chart-stats {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(148px, 1fr));
                gap: 10px;
                margin-bottom: 12px;
            }
            .chart-stat {
                background: #ffffff;
                border: 1px solid #e2e8f0;
                border-radius: 10px;
                padding: 10px 11px;
                min-height: 72px;
                box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
            }
            .chart-stat-risk {
                border-color: #fecaca;
                background: linear-gradient(180deg, #fffafa 0%, #ffffff 100%);
            }
            .chart-stat-label {
                font-size: 10px;
                text-transform: uppercase;
                letter-spacing: 0.05em;
                color: #64748b;
                font-weight: 700;
            }
            .chart-stat-value {
                font-size: 17px;
                font-weight: 700;
                color: #0f172a;
                margin-top: 5px;
                line-height: 1.25;
                word-break: break-word;
            }
            .chart-stat-note {
                font-size: 11px;
                color: #94a3b8;
                margin-top: 4px;
                line-height: 1.3;
            }
            .chart-def-legend {
                display: flex;
                flex-wrap: wrap;
                align-items: center;
                gap: 10px 16px;
                font-size: 11px;
                color: #64748b;
                margin: 0 0 12px;
                padding: 8px 10px;
                background: #ffffff;
                border: 1px solid #e2e8f0;
                border-radius: 8px;
            }
            .chart-lg {
                display: inline-block;
                width: 12px;
                height: 12px;
                border-radius: 3px;
                vertical-align: middle;
                margin-right: 4px;
            }
            .chart-lg.sw.ok { background: rgba(22, 163, 74, 0.85); }
            .chart-lg.sw.mid { background: rgba(217, 119, 6, 0.85); }
            .chart-lg.sw.bad { background: rgba(220, 38, 38, 0.85); }
            .beton-analytics-strip {
                margin-bottom: 14px;
                display: flex;
                flex-direction: column;
                gap: 10px;
            }
            .beton-leader-block {
                display: flex;
                flex-wrap: wrap;
                align-items: baseline;
                gap: 8px 14px;
                padding: 12px 14px;
                background: #fff;
                border: 1px solid #e2e8f0;
                border-radius: 10px;
            }
            .beton-leader-k {
                font-size: 10px;
                text-transform: uppercase;
                letter-spacing: 0.06em;
                color: #64748b;
                font-weight: 700;
            }
            .beton-leader-name {
                font-weight: 700;
                color: #0f172a;
                flex: 1;
                min-width: 140px;
            }
            .beton-leader-meta {
                font-size: 13px;
                color: #475569;
            }
            .beton-def-top3-label {
                font-size: 11px;
                font-weight: 700;
                text-transform: uppercase;
                letter-spacing: 0.04em;
                color: #64748b;
            }
            .beton-def-details {
                border: 1px solid #e2e8f0;
                border-radius: 10px;
                background: #fff;
                overflow: hidden;
            }
            .beton-def-summary {
                list-style: none;
                cursor: pointer;
                padding: 10px 12px;
                display: flex;
                justify-content: space-between;
                align-items: center;
                gap: 10px;
                font-size: 13px;
                user-select: none;
            }
            .beton-def-summary::-webkit-details-marker { display: none; }
            .beton-def-summary-left {
                display: flex;
                align-items: center;
                gap: 10px;
                min-width: 0;
            }
            .beton-def-rank {
                display: inline-flex;
                align-items: center;
                justify-content: center;
                width: 22px;
                height: 22px;
                border-radius: 6px;
                background: #f1f5f9;
                font-size: 12px;
                font-weight: 800;
                color: #475569;
            }
            .beton-def-name {
                font-weight: 600;
                color: #1e293b;
                word-break: break-word;
            }
            .beton-def-summary-right {
                display: flex;
                align-items: center;
                gap: 8px;
                flex-shrink: 0;
            }
            .beton-def-pct {
                font-weight: 700;
                font-variant-numeric: tabular-nums;
                color: #b45309;
            }
            .beton-def-details[open] .beton-def-pct { color: #c2410c; }
            .beton-def-chev {
                font-size: 10px;
                color: #94a3b8;
                transition: transform 0.15s ease;
            }
            .beton-def-details[open] .beton-def-chev { transform: rotate(-180deg); }
            .beton-mat-panel-inner {
                padding: 0 12px 12px 44px;
                border-top: 1px solid #f1f5f9;
            }
            .beton-mat-name {
                color: #334155;
                word-break: break-word;
            }
            .beton-mat-empty {
                margin: 10px 0 0;
                font-size: 12px;
                color: #94a3b8;
            }
            .beton-mat-table-wrap {
                overflow-x: auto;
                margin-top: 4px;
                border-radius: 8px;
                border: 1px solid #e8eef4;
            }
            .beton-mat-table {
                width: 100%;
                border-collapse: collapse;
                font-size: 12px;
                background: #fff;
            }
            .beton-mat-table th,
            .beton-mat-table td {
                padding: 8px 10px;
                text-align: left;
                border-bottom: 1px solid #f1f5f9;
            }
            .beton-mat-table th {
                font-size: 10px;
                text-transform: uppercase;
                letter-spacing: 0.04em;
                color: #64748b;
                font-weight: 700;
                background: #f8fafc;
            }
            .beton-mat-table tr:last-child td { border-bottom: none; }
            .beton-mat-table .num {
                text-align: right;
                font-variant-numeric: tabular-nums;
                white-space: nowrap;
            }
            .beton-target-calc {
                margin-top: 14px;
                padding-top: 12px;
                border-top: 1px solid #e8eef4;
            }
            .beton-max-now {
                font-size: 13px;
                color: #334155;
                margin: 0 0 12px;
                line-height: 1.45;
            }
            .beton-max-now strong {
                color: #0f172a;
                font-weight: 700;
            }
            .beton-target-row {
                display: flex;
                flex-wrap: wrap;
                align-items: center;
                gap: 10px;
                margin-bottom: 8px;
            }
            .beton-target-label {
                font-size: 12px;
                font-weight: 600;
                color: #334155;
            }
            .beton-target-input {
                padding: 7px 11px;
                border: 1px solid #cbd5e1;
                border-radius: 8px;
                min-width: 130px;
                font-size: 13px;
            }
            .beton-target-btn {
                padding: 7px 14px;
                font-size: 12px;
                font-weight: 600;
                color: #fff;
                background: #2563eb;
                border: none;
                border-radius: 8px;
                cursor: pointer;
            }
            .beton-target-btn:hover { background: #1d4ed8; }
            .beton-target-out { margin-top: 10px; }
            .beton-target-hint {
                font-size: 11px;
                color: #94a3b8;
                margin: 10px 0 0;
                line-height: 1.4;
            }
            .beton-target-ok {
                font-size: 13px;
                color: #166534;
                margin: 0;
                line-height: 1.4;
            }
            .beton-target-warn { color: #b91c1c; font-size: 13px; }
            .beton-extra-head {
                font-size: 12px;
                font-weight: 700;
                margin: 0 0 8px;
                color: #0f172a;
            }
            .beton-extra-list {
                list-style: none;
                margin: 0;
                padding: 0;
            }
            .beton-extra-list li {
                display: flex;
                justify-content: space-between;
                align-items: baseline;
                gap: 12px;
                padding: 8px 10px;
                margin-top: 6px;
                background: #fff7ed;
                border-radius: 8px;
                border: 1px solid #fed7aa;
                font-size: 13px;
            }
            .beton-extra-list li:first-child { margin-top: 0; }
            .beton-extra-qty {
                font-weight: 700;
                color: #c2410c;
                font-variant-numeric: tabular-nums;
                flex-shrink: 0;
            }
            .chart-preview-foot {
                font-size: 11px;
                color: #64748b;
                line-height: 1.45;
                margin-top: 10px;
                padding-top: 10px;
                border-top: 1px dashed #cbd5e1;
            }
            .chart-preview-title {
                font-size: 15px;
                font-weight: 600;
                color: #10233f;
                margin-bottom: 4px;
            }
            .chart-preview-hint {
                font-size: 12px;
                color: #64748b;
                line-height: 1.45;
                max-width: 920px;
            }
            .chart-preview-grid {
                display: grid;
                grid-template-columns: 1fr;
                gap: 14px;
            }
            @media (min-width: 900px) {
                .chart-preview-grid {
                    grid-template-columns: 1fr 1fr;
                }
                .chart-preview-span {
                    grid-column: 1 / -1;
                }
            }
            .chart-preview-separate-block {
                margin-top: 18px;
                padding-top: 16px;
                border-top: 1px dashed #cbd5e1;
            }
            .chart-preview-card {
                background:
                    radial-gradient(circle at top right, rgba(37, 99, 235, 0.08), transparent 36%),
                    linear-gradient(165deg, #f8fbff 0%, #ffffff 58%);
                border: 1px solid #d7e6f8;
                border-radius: 12px;
                padding: 13px 13px 10px;
                box-shadow: 0 8px 24px rgba(33, 93, 168, 0.06);
            }
            .chart-preview-card.danger {
                background:
                    radial-gradient(circle at top right, rgba(248, 113, 113, 0.12), transparent 36%),
                    linear-gradient(165deg, #fffafa 0%, #ffffff 62%);
                border-color: #ffd4d4;
            }
            .chart-preview-cap {
                font-size: 12px;
                font-weight: 600;
                color: #184a8b;
                margin-bottom: 3px;
            }
            .chart-preview-sub {
                font-size: 11px;
                color: #64748b;
                margin-bottom: 8px;
            }
            .chart-preview-canvas {
                position: relative;
                height: 260px;
                cursor: grab;
                touch-action: none;
            }
            .chart-preview-canvas:active {
                cursor: grabbing;
            }
            .chart-preview-canvas.tall {
                height: 310px;
            }
            .chart-preview-hint-tools {
                font-size: 11px;
                color: #64748b;
                margin-top: 6px;
                line-height: 1.45;
            }
        </style>
    </head>
    <body>
        <div class="wrap">
            <div class="help-btn-wrap"><button type="button" class="help-btn" id="helpBtn" title="Справка">?</button></div>
            <div class="page-layout">
                <div class="left-rail">
""" + _build_material_calculator_html() + """
                    <div class="left-stack">
""" + _build_left_stack_html() + """
                    </div>
                </div>
                <div class="result-box result-empty" id="resultBox">
                    <div class="result-title">Результат расчета</div>
                    <div>Справа показывается результат того раздела, который вы посчитали последним: бетон или ЖБИ.</div>
                </div>
            </div>
        </div>
        <div class="cfg-panel" id="cfgPanel">
            <div class="cfg-panel-inner">
                <div class="cfg-header">
                    <div>
                        <div class="cfg-title" id="cfgTitle">Настройки конфигурации</div>
                        <div class="cfg-hint">Всегда используется одна базовая конфигурация. Ее можно редактировать, выгружать и вставлять обратно.</div>
                    </div>
                    <button type="button" class="cfg-close" id="cfgClose" aria-label="Закрыть">×</button>
                </div>
                <div class="cfg-footer">
                    <div class="cfg-footer-left">
                        <button type="button" class="cfg-btn-sec" id="cfgConfigExport">Выгрузить конфиг</button>
                        <button type="button" class="cfg-btn-sec" id="cfgConfigImport">Вставить конфиг</button>
                    </div>
                    <div class="cfg-footer-right">
                        <button type="button" class="cfg-btn-prim" id="cfgProfileSave">Сохранить базовую конфигурацию</button>
                    </div>
                </div>
                <div class="cfg-status" id="cfgStatus"></div>
                <div class="cfg-body">
                    <div class="cfg-tabs">
                        <button type="button" class="cfg-tab active" data-tab="materials">Материалы</button>
                        <button type="button" class="cfg-tab" data-tab="recipes">Составы</button>
                        <button type="button" class="cfg-tab" data-tab="prices">Цены</button>
                    </div>
                    <div id="cfgPaneMaterials" class="cfg-pane active">
                        <div class="cfg-section">
                            <label>Наименование и варианты написания</label>
                            <div class="cfg-table-wrap">
                                <table class="cfg-table" id="cfgMaterialsTable">
                                    <thead><tr><th>Наименование</th><th>Варианты написания (через ||)</th><th class="col-del"></th></tr></thead>
                                    <tbody id="cfgMaterialsBody"></tbody>
                                </table>
                            </div>
                            <button type="button" class="cfg-btn-sec cfg-add-row" id="cfgMaterialsAdd">+ Добавить материал</button>
                        </div>
                    </div>
                    <div id="cfgPaneRecipes" class="cfg-pane">
                        <div class="cfg-section">
                            <label>Позиции и их составляющие (кг на 1 м³)</label>
                            <div id="cfgRecipesList"></div>
                            <button type="button" class="cfg-btn-sec cfg-add-row" id="cfgRecipesAdd">+ Добавить состав</button>
                        </div>
                    </div>
                    <div id="cfgPanePrices" class="cfg-pane">
                        <div class="cfg-section">
                            <label>Цены: готовые изделия и материалы (связаны с составами)</label>
                            <div id="cfgPricesList" class="cfg-prices-list"></div>
                        </div>
                    </div>
                </div>
            </div>
        </div>
        <div class="help-panel" id="helpPanel">
            <div class="help-panel-inner">
                <div class="cfg-header">
                    <div class="cfg-title">Справка</div>
                    <button type="button" class="cfg-close" id="helpClose" aria-label="Закрыть">×</button>
                </div>
                <div class="help-body">
                    <p class="help-shot-note">Ниже — условные схемы экрана (не фотографии), чтобы было видно «где что» до и после действий.</p>

                    <h3>1. Экран: слева формы, справа результат</h3>
                    <p>Слева — калькулятор материалов (расход по одной позиции) и блоки «Бетон» / «ЖБИ» с выбором файла. Справа — <strong>Результат расчёта</strong>: показывается итог того раздела, который вы посчитали последним.</p>
                    <p>До расчёта справа подсказка. Кнопки у каждого раздела:</p>
                    <ul>
                        <li><strong>Посчитать</strong> — таблицы на экране и блок аналитики с графиками;</li>
                        <li><strong>Скачать</strong> — тот же расчёт плюс Excel; на экране обычно тоже появляются таблицы и графики.</li>
                    </ul>
                    <div class="help-shot-row">
                        <div class="help-shot">
                            <div class="help-shot-cap">До: расчёт не запускали</div>
                            <div class="help-mock">
                                <div class="help-mock-title">Результат расчета</div>
                                <div class="help-mock-sub">правая колонка страницы</div>
                                <div class="help-mock-empty">Справа показывается результат того раздела, который вы посчитали последним: бетон или ЖБИ.</div>
                            </div>
                        </div>
                        <div class="help-shot">
                            <div class="help-shot-cap">После: «Посчитать»</div>
                            <div class="help-mock">
                                <div class="help-mock-title">Результат расчета</div>
                                <table class="help-mock-table">
                                    <tr><td>Бетон В25</td><td class="num">12,5</td><td class="num">… ₽</td></tr>
                                    <tr><td>Бетон В30</td><td class="num">8,0</td><td class="num">… ₽</td></tr>
                                </table>
                                <div class="help-mock-sub" style="margin-top:6px;">Аналитика</div>
                                <div class="help-mock-charts">
                                    <div class="help-mock-chart" title="объёмы"></div>
                                    <div class="help-mock-chart help-mock-chart-alt" title="цены"></div>
                                    <div class="help-mock-chart help-mock-chart-warn" title="дефицит"></div>
                                </div>
                            </div>
                        </div>
                    </div>
                    <p>На графиках: масштаб — колёсико мыши, сдвиг — перетаскивание, сброс — двойной щелчок. График «Дефицит» показывает, насколько позиция отстаёт от лидера по выпуску в этом файле (не абсолютный дефицит склада).</p>

                    <h3>2. Файл Excel: сальдо</h3>
                    <p>В ведомости нужен столбец, в заголовке которого есть текст <strong>«Сальдо на конец периода»</strong>. Число из этой колонки (ожидаются килограммы) сопоставляется с материалами из настроек.</p>
                    <div class="help-shot-row">
                        <div class="help-shot">
                            <div class="help-shot-cap">До: неочевидно, какой столбец важен</div>
                            <div class="help-mock">
                                <div class="help-mock-grid">
                                    <div class="help-mock-cell">Наимен.</div>
                                    <div class="help-mock-cell">Дебет</div>
                                    <div class="help-mock-cell">Кредит</div>
                                    <div class="help-mock-cell">Сальдо</div>
                                    <div class="help-mock-cell">Цемент</div>
                                    <div class="help-mock-cell">…</div>
                                    <div class="help-mock-cell">…</div>
                                    <div class="help-mock-cell">1200</div>
                                </div>
                            </div>
                        </div>
                        <div class="help-shot">
                            <div class="help-shot-cap">После: ищем колонку «Сальдо на конец периода»</div>
                            <div class="help-mock">
                                <div class="help-mock-grid">
                                    <div class="help-mock-cell">Наимен.</div>
                                    <div class="help-mock-cell">…</div>
                                    <div class="help-mock-cell help-mock-hl" style="grid-column:span 2;">Сальдо на конец периода</div>
                                    <div class="help-mock-cell">Цемент</div>
                                    <div class="help-mock-cell">…</div>
                                    <div class="help-mock-cell">…</div>
                                    <div class="help-mock-cell help-mock-hl">1200</div>
                                </div>
                                <div class="help-mock-sub" style="margin-top:6px;">Число из ячейки под строкой материала (кг) уходит в расчёт.</div>
                            </div>
                        </div>
                    </div>

                    <h3>3. Настройки (шестерёнка)</h3>
                    <p>Шестерёнка у раздела → пароль из <strong>.env</strong> → вкладки <strong>Материалы</strong>, <strong>Составы</strong>, <strong>Цены</strong>. Конфиг можно выгрузить и вставить обратно.</p>
                    <p>На вкладке «Материалы» в «Вариантах написания» перечислите все строки из Excel для этого материала через <strong>||</strong>. Поле обязательно — без хотя бы одного варианта сохранить нельзя. Обычно в список включают и каноническое имя, например <strong>Цемент||Портландцемент</strong>.</p>
                    <div class="help-shot-row">
                        <div class="help-shot">
                            <div class="help-shot-cap">До: варианты не заполнены</div>
                            <div class="help-mock">
                                <div class="help-mock-row2">
                                    <div>
                                        <div class="help-mock-label">Наименование</div>
                                        <div class="help-mock-input">Цемент</div>
                                    </div>
                                    <div>
                                        <div class="help-mock-label">Варианты (||)</div>
                                        <div class="help-mock-input">— пусто —</div>
                                    </div>
                                </div>
                            </div>
                        </div>
                        <div class="help-shot">
                            <div class="help-shot-cap">После: все строки из файла для этого материала</div>
                            <div class="help-mock">
                                <div class="help-mock-row2">
                                    <div>
                                        <div class="help-mock-label">Наименование</div>
                                        <div class="help-mock-input help-mock-filled">Цемент</div>
                                    </div>
                                    <div>
                                        <div class="help-mock-label">Варианты (||)</div>
                                        <div class="help-mock-input help-mock-filled">Цемент||Портландцемент</div>
                                    </div>
                                </div>
                            </div>
                        </div>
                    </div>

                    <h3>Расчёт бетона</h3>
                    <p>Для каждой марки — <strong>максимум м³</strong> по остаткам: для каждого материала лимит = остаток ÷ расход на 1 м³; по рецепту берётся минимум. Стоимость = max м³ × цена за 1 м³ из настроек.</p>
                    <p>На экране — две таблицы цен (без доставки и самовывоз, с НДС и без). В Excel — те же четыре сценария плюс расход материалов. В аналитике — топ позиций, цены по сценариям, дефицит относительно лидера и расчёт докупки по топ-3.</p>

                    <h3>Расчёт ЖБИ</h3>
                    <p>Сначала из того же файла считается доступный бетон (лимиты по маркам), затем по каждому изделию — <strong>максимум шт</strong>; ограничивает самый «узкий» ресурс (материал или бетон).</p>
                    <p>На экране общая цена = шт × цена «без доставки, без НДС». «Скачать» — Excel с таблицей и четырьмя вариантами цен, как у бетона. Временной динамики нет — только снимок текущего файла.</p>
                </div>
            </div>
        </div>
        <script src="/static/vendor/chart.umd.min.js"></script>
        <script src="/static/vendor/hammer.min.js"></script>
        <script src="/static/vendor/chartjs-plugin-zoom.min.js"></script>
        <script>
        document.addEventListener('DOMContentLoaded', function() {
            function matEscapeHtml(text) {
                return String(text || '').replace(/</g, '&lt;');
            }
            function matFormatNumber(value, digits) {
                if (value == null || isNaN(value)) return '—';
                var fixed = Number(value).toFixed(digits);
                var parts = fixed.split('.');
                parts[0] = parts[0].replace(/\\B(?=(\\d{3})+(?!\\d))/g, ' ');
                return parts.join('.');
            }
            function initMaterialCalculator() {
                var box = document.getElementById('matCalcBox');
                var searchEl = document.getElementById('matCalcSearch');
                var suggestEl = document.getElementById('matCalcSuggestions');
                var qtyLabel = document.getElementById('matCalcQtyLabel');
                var qtyEl = document.getElementById('matCalcQty');
                var btnEl = document.getElementById('matCalcBtn');
                var resultPanel = document.getElementById('matCalcResultPanel');
                var resultClose = document.getElementById('matCalcResultClose');
                var resultEl = document.getElementById('matCalcResult');
                if (!box || !searchEl || !suggestEl || !qtyEl || !btnEl || !resultPanel || !resultEl) return;

                function showResultPanel() {
                    resultPanel.classList.add('is-open');
                    resultPanel.setAttribute('aria-hidden', 'false');
                }
                function hideResultPanel() {
                    resultPanel.classList.remove('is-open');
                    resultPanel.setAttribute('aria-hidden', 'true');
                    resultEl.innerHTML = '';
                    lastCalcClipboard = null;
                }
                function setResultHtml(html) {
                    resultEl.innerHTML = html;
                    showResultPanel();
                }
                if (resultClose) {
                    resultClose.addEventListener('click', function() {
                        hideResultPanel();
                    });
                }

                var sectionNames = { beton: 'Бетон', jbi: 'ЖБИ' };
                var unitByScope = { beton: 'м³', jbi: 'шт' };
                var recipeCache = { beton: null, jbi: null };
                var allRecipes = null;
                var selectedRecipe = null;
                var lastCalcClipboard = null;
                var matCalcCopyIconHtml = '<svg class="mat-calc-copy-icon" viewBox="0 0 16 16" aria-hidden="true">' +
                    '<rect x="5.5" y="5.5" width="8" height="8" rx="1.2" fill="none" stroke="currentColor" stroke-width="1.25"/>' +
                    '<rect x="2.5" y="2.5" width="8" height="8" rx="1.2" fill="none" stroke="currentColor" stroke-width="1.25"/>' +
                    '</svg>';

                var MAT_SALE_LABELS = {
                    no_delivery_no_vat: 'Без доставки,\u00a0без НДС',
                    no_delivery_vat_22: 'Без доставки,\u00a0с НДС\u00a022%',
                    pickup_no_vat: 'Самовывоз,\u00a0без НДС',
                    pickup_vat_22: 'Самовывоз,\u00a0с НДС\u00a022%'
                };
                var JBI_MAT_SALE_LABELS = {
                    no_delivery_no_vat: 'Без НДС',
                    no_delivery_vat_22: 'С НДС 22%'
                };

                function matSaleLabel(field, scope) {
                    var map = scope === 'jbi' ? JBI_MAT_SALE_LABELS : MAT_SALE_LABELS;
                    return map[field] || field;
                }

                function buildMatCalcResultHtml(data, scope) {
                    var html = '<div class="mat-calc-summary">' +
                        '<span class="mat-calc-summary-text">' +
                        matEscapeHtml(data.recipe) + ': ' +
                        matFormatNumber(data.quantity, 3) + ' ' +
                        matEscapeHtml(data.unit || '') +
                        '</span>' +
                        '<button type="button" class="mat-calc-copy-btn" title="Копировать" aria-label="Копировать">' +
                        matCalcCopyIconHtml + '</button>' +
                        '</div>';
                    html += '<div class="mat-calc-section-title">Расход материалов</div>';
                    html += '<div class="mat-calc-table-wrap"><table class="mat-calc-table"><thead><tr>' +
                        '<th>Материал</th><th>кг</th><th>руб/кг</th><th>Себест., руб</th>' +
                        '</tr></thead><tbody>';
                    var mats = data.materials || [];
                    for (var m = 0; m < mats.length; m++) {
                        html += '<tr><td>' + matEscapeHtml(mats[m].name) + '</td><td class="mat-calc-num">' +
                            matFormatNumber(mats[m].amount, 3) + '</td><td class="mat-calc-num">' +
                            matFormatNumber(mats[m].unit_price, 2) + '</td><td class="mat-calc-num">' +
                            matFormatNumber(mats[m].cost, 2) + '</td></tr>';
                    }
                    html += '</tbody></table></div>';
                    html += '<div class="mat-calc-footer">';
                    html += '<div class="mat-calc-kpi-card mat-calc-kpi-cost">' +
                        '<div class="mat-calc-kpi-title">Себестоимость</div>' +
                        '<div class="mat-calc-kpi-amount">' + matFormatNumber(data.total_cost, 2) +
                        ' <span class="mat-calc-kpi-unit">руб</span></div></div>';
                    html += '<div class="mat-calc-kpi-card mat-calc-kpi-sale">' +
                        '<div class="mat-calc-kpi-title">Цена продажи</div>' +
                        '<div class="mat-calc-sale-grid">';
                    var saleFields = data.sale_fields || [];
                    for (var sfi = 0; sfi < saleFields.length; sfi++) {
                        var fld = saleFields[sfi];
                        var unitPrice = data.sale_unit && data.sale_unit[fld];
                        var totalPrice = data.sale_total && data.sale_total[fld];
                        html += '<div class="mat-calc-sale-card">' +
                            '<div class="mat-calc-sale-label">' + matEscapeHtml(matSaleLabel(fld, scope)) + '</div>' +
                            '<div class="mat-calc-sale-row"><span>За ' + matEscapeHtml(data.unit || '') + '</span>' +
                            '<strong>' + matFormatNumber(unitPrice, 2) + ' руб</strong></div>' +
                            '<div class="mat-calc-sale-row"><span>Итого</span>' +
                            '<strong>' + matFormatNumber(totalPrice, 2) + ' руб</strong></div>' +
                            '</div>';
                    }
                    html += '</div></div></div>';
                    return html;
                }

                function buildCalcClipboardText(data) {
                    if (!data) return '';
                    var lines = [];
                    lines.push(
                        String(data.recipe || '') + ': ' +
                        matFormatNumber(data.quantity, 3) + ' ' +
                        String(data.unit || '')
                    );
                    var mats = data.materials || [];
                    for (var i = 0; i < mats.length; i++) {
                        var amount = mats[i].amount;
                        var amountText = (amount == null || isNaN(amount))
                            ? ''
                            : Number(amount).toFixed(3);
                        var costText = (mats[i].cost == null || isNaN(mats[i].cost))
                            ? ''
                            : Number(mats[i].cost).toFixed(2);
                        lines.push(
                            String(mats[i].name || '') + '\t' + amountText + '\t' + costText
                        );
                    }
                    if (data.total_cost != null) {
                        lines.push('Итого себестоимость\t\t' + Number(data.total_cost).toFixed(2));
                    }
                    var saleFields = data.sale_fields || [];
                    for (var sf = 0; sf < saleFields.length; sf++) {
                        var f = saleFields[sf];
                        var unitVal = data.sale_unit && data.sale_unit[f];
                        var totalVal = data.sale_total && data.sale_total[f];
                        if (unitVal != null) {
                            lines.push(
                                'Цена ' + matSaleLabel(f, data.scope) + ' (за ' + (data.unit || '') + ')\t\t' +
                                Number(unitVal).toFixed(2)
                            );
                        }
                        if (totalVal != null) {
                            lines.push(
                                'Цена ' + matSaleLabel(f, data.scope) + ' (итого)\t\t' +
                                Number(totalVal).toFixed(2)
                            );
                        }
                    }
                    return lines.join('\\n');
                }

                function copyCalcToClipboard(btnEl) {
                    if (!lastCalcClipboard) return;
                    var text = buildCalcClipboardText(lastCalcClipboard);
                    function onCopied() {
                        if (!btnEl) return;
                        var prevTitle = btnEl.getAttribute('title') || '';
                        btnEl.setAttribute('title', 'Скопировано');
                        btnEl.classList.add('is-copied');
                        setTimeout(function() {
                            btnEl.setAttribute('title', prevTitle || 'Копировать материалы и количества');
                            btnEl.classList.remove('is-copied');
                        }, 1500);
                    }
                    if (navigator.clipboard && navigator.clipboard.writeText) {
                        navigator.clipboard.writeText(text).then(onCopied).catch(function() {
                            fallbackCopy(text, onCopied);
                        });
                    } else {
                        fallbackCopy(text, onCopied);
                    }
                }

                function fallbackCopy(text, onDone) {
                    var ta = document.createElement('textarea');
                    ta.value = text;
                    ta.setAttribute('readonly', '');
                    ta.style.position = 'fixed';
                    ta.style.left = '-9999px';
                    document.body.appendChild(ta);
                    ta.select();
                    try {
                        document.execCommand('copy');
                        if (onDone) onDone();
                    } catch (eCopy) {}
                    document.body.removeChild(ta);
                }

                resultEl.addEventListener('click', function(e) {
                    var target = e.target;
                    if (!target || !target.closest) return;
                    var copyBtn = target.closest('.mat-calc-copy-btn');
                    if (!copyBtn) return;
                    copyCalcToClipboard(copyBtn);
                });

                function updateQtyLabel(unit) {
                    if (!qtyLabel) return;
                    qtyLabel.textContent = unit ? ('Количество, ' + unit) : 'Количество';
                }

                function hideSuggestions() {
                    suggestEl.style.display = 'none';
                    suggestEl.innerHTML = '';
                }

                function loadRecipes(scope) {
                    if (recipeCache[scope]) {
                        return Promise.resolve(recipeCache[scope]);
                    }
                    return fetch('/api/material-calculator/recipes?scope=' + encodeURIComponent(scope))
                        .then(function(res) { return res.ok ? res.json() : null; })
                        .then(function(data) {
                            if (!data || !data.recipes) {
                                recipeCache[scope] = [];
                                return [];
                            }
                            if (data.unit) unitByScope[scope] = data.unit;
                            recipeCache[scope] = data.recipes;
                            return recipeCache[scope];
                        })
                        .catch(function() {
                            recipeCache[scope] = [];
                            return [];
                        });
                }

                function buildAllRecipes() {
                    var merged = [];
                    var scopes = ['beton', 'jbi'];
                    for (var s = 0; s < scopes.length; s++) {
                        var scope = scopes[s];
                        var list = recipeCache[scope] || [];
                        for (var i = 0; i < list.length; i++) {
                            merged.push({
                                name: list[i].name,
                                group: list[i].group || '',
                                scope: scope,
                                unit: unitByScope[scope] || '',
                                section: sectionNames[scope] || scope,
                                calculable: list[i].calculable !== false
                            });
                        }
                    }
                    merged.sort(function(a, b) {
                        var sa = (a.section + '\\0' + a.group + '\\0' + a.name).toLowerCase();
                        var sb = (b.section + '\\0' + b.group + '\\0' + b.name).toLowerCase();
                        if (sa < sb) return -1;
                        if (sa > sb) return 1;
                        return 0;
                    });
                    allRecipes = merged;
                    return merged;
                }

                function loadAllRecipes() {
                    return Promise.all([loadRecipes('beton'), loadRecipes('jbi')]).then(function() {
                        return buildAllRecipes();
                    });
                }

                function filterRecipes(query) {
                    var list = allRecipes || [];
                    var q = String(query || '').trim().toLowerCase();
                    if (!q) return list;
                    return list.filter(function(item) {
                        return String(item.name || '').toLowerCase().indexOf(q) >= 0;
                    });
                }

                function appendSuggestionButton(parent, item) {
                    var btn = document.createElement('button');
                    btn.type = 'button';
                    btn.className = 'mat-calc-suggestion';
                    btn.textContent = item.name;
                    btn.setAttribute('data-name', item.name);
                    btn.setAttribute('data-scope', item.scope);
                    btn.setAttribute('data-unit', item.unit);
                    if (item.calculable === false) {
                        btn.disabled = true;
                        btn.title = 'Нет состава с расходом — заполните в конфигураторе';
                    }
                    parent.appendChild(btn);
                }

                function renderSuggestions(items) {
                    suggestEl.innerHTML = '';
                    if (!items.length) {
                        hideSuggestions();
                        return;
                    }
                    var hasQuery = String(searchEl.value || '').trim() !== '';
                    var tree = {};
                    var sectionOrder = [];
                    for (var i = 0; i < items.length; i++) {
                        var item = items[i];
                        var sec = item.section || 'Без раздела';
                        var grp = String(item.group || '').trim() || 'Без группы';
                        if (!tree[sec]) {
                            tree[sec] = { order: [], groups: {} };
                            sectionOrder.push(sec);
                        }
                        if (!tree[sec].groups[grp]) {
                            tree[sec].groups[grp] = [];
                            tree[sec].order.push(grp);
                        }
                        tree[sec].groups[grp].push(item);
                    }

                    for (var si = 0; si < sectionOrder.length; si++) {
                        var secName = sectionOrder[si];
                        var secData = tree[secName];
                        var secCount = 0;
                        for (var gc = 0; gc < secData.order.length; gc++) {
                            secCount += secData.groups[secData.order[gc]].length;
                        }

                        var secDetails = document.createElement('details');
                        secDetails.className = 'mat-calc-suggest-section';
                        if (hasQuery) secDetails.open = true;

                        var secSummary = document.createElement('summary');
                        secSummary.className = 'mat-calc-suggest-section-title';
                        secSummary.textContent = secName + ' (' + secCount + ')';
                        secDetails.appendChild(secSummary);

                        var secBody = document.createElement('div');
                        secBody.className = 'mat-calc-suggest-section-body';

                        for (var gi = 0; gi < secData.order.length; gi++) {
                            var groupName = secData.order[gi];
                            var groupItems = secData.groups[groupName];

                            var grpDetails = document.createElement('details');
                            grpDetails.className = 'mat-calc-suggest-group';
                            if (hasQuery) grpDetails.open = true;

                            var grpSummary = document.createElement('summary');
                            grpSummary.className = 'mat-calc-suggest-group-title';
                            grpSummary.textContent = groupName + ' (' + groupItems.length + ')';
                            grpDetails.appendChild(grpSummary);

                            var grpBody = document.createElement('div');
                            grpBody.className = 'mat-calc-suggest-group-body';
                            for (var ii = 0; ii < groupItems.length; ii++) {
                                appendSuggestionButton(grpBody, groupItems[ii]);
                            }
                            grpDetails.appendChild(grpBody);
                            secBody.appendChild(grpDetails);
                        }

                        secDetails.appendChild(secBody);
                        suggestEl.appendChild(secDetails);
                    }
                    suggestEl.style.display = 'block';
                }

                function findRecipesByName(name) {
                    var list = allRecipes || [];
                    var matches = [];
                    for (var i = 0; i < list.length; i++) {
                        if (list[i].name === name) matches.push(list[i]);
                    }
                    return matches;
                }

                function resolveRecipe(text) {
                    var name = String(text || '').trim();
                    if (!name) return null;
                    if (selectedRecipe && selectedRecipe.name === name) return selectedRecipe;

                    var exact = findRecipesByName(name);
                    if (exact.length === 1) return exact[0];

                    var q = name.toLowerCase();
                    var partial = [];
                    for (var j = 0; j < (allRecipes || []).length; j++) {
                        var item = allRecipes[j];
                        var itemName = String(item.name || '');
                        if (itemName.toLowerCase() === q) exact.push(item);
                        else if (itemName.toLowerCase().indexOf(q) >= 0) partial.push(item);
                    }
                    var seen = {};
                    var uniqueExact = [];
                    for (var e = 0; e < exact.length; e++) {
                        var key = exact[e].scope + '\\0' + exact[e].name;
                        if (!seen[key]) {
                            seen[key] = true;
                            uniqueExact.push(exact[e]);
                        }
                    }
                    if (uniqueExact.length === 1) return uniqueExact[0];

                    seen = {};
                    var uniquePartial = [];
                    for (var p = 0; p < partial.length; p++) {
                        var pkey = partial[p].scope + '\\0' + partial[p].name;
                        if (!seen[pkey]) {
                            seen[pkey] = true;
                            uniquePartial.push(partial[p]);
                        }
                    }
                    if (uniquePartial.length === 1) return uniquePartial[0];
                    return null;
                }

                function refreshSuggestions() {
                    return loadAllRecipes().then(function() {
                        renderSuggestions(filterRecipes(searchEl.value));
                    });
                }

                searchEl.addEventListener('input', function() {
                    selectedRecipe = null;
                    updateQtyLabel('');
                    refreshSuggestions();
                });
                searchEl.addEventListener('focus', function() {
                    refreshSuggestions();
                });

                suggestEl.addEventListener('click', function(e) {
                    var target = e.target;
                    if (!target || !target.closest) return;
                    var btn = target.closest('.mat-calc-suggestion');
                    if (!btn || btn.disabled) return;
                    var picked = btn.getAttribute('data-name');
                    var scope = btn.getAttribute('data-scope');
                    var unit = btn.getAttribute('data-unit');
                    if (!picked || !scope) return;
                    searchEl.value = picked;
                    selectedRecipe = { name: picked, scope: scope, unit: unit || unitByScope[scope] || '' };
                    updateQtyLabel(selectedRecipe.unit);
                    hideSuggestions();
                });

                document.addEventListener('click', function(e) {
                    if (!box.contains(e.target)) hideSuggestions();
                });

                btnEl.addEventListener('click', function() {
                    lastCalcClipboard = null;
                    var picked = resolveRecipe(searchEl.value);
                    if (!picked) {
                        setResultHtml('<div class="mat-calc-msg">Укажите или выберите позицию из списка.</div>');
                        return;
                    }
                    selectedRecipe = picked;
                    updateQtyLabel(picked.unit);
                    var recipe = picked.name;
                    var scope = picked.scope;
                    var qty = parseFloat(qtyEl.value);
                    if (!qty || qty <= 0 || isNaN(qty)) {
                        setResultHtml('<div class="mat-calc-msg">Укажите количество больше нуля.</div>');
                        return;
                    }
                    setResultHtml('<div class="mat-calc-msg">Считаем...</div>');
                    fetch(
                        '/api/material-calculator?scope=' + encodeURIComponent(scope) +
                        '&recipe=' + encodeURIComponent(recipe) +
                        '&quantity=' + encodeURIComponent(qty)
                    )
                        .then(function(res) {
                            if (!res.ok) {
                                return res.json().then(function(body) {
                                    var detail = body && body.detail ? body.detail : 'Ошибка расчёта';
                                    throw new Error(typeof detail === 'string' ? detail : JSON.stringify(detail));
                                });
                            }
                            return res.json();
                        })
                        .then(function(data) {
                            searchEl.value = data.recipe || recipe;
                            if (data.unit) picked.unit = data.unit;
                            selectedRecipe = picked;
                            updateQtyLabel(data.unit || picked.unit);
                            lastCalcClipboard = data;
                            setResultHtml(buildMatCalcResultHtml(data, scope));
                        })
                        .catch(function(err) {
                            setResultHtml('<div class="mat-calc-msg">' + matEscapeHtml(err.message || String(err)) + '</div>');
                        });
                });

                loadAllRecipes();
            }
            initMaterialCalculator();



            if (typeof Chart !== 'undefined' && window.ChartZoom) {
                try {
                    Chart.register(window.ChartZoom);
                } catch (eZoomReg) {}
            }

            var cfgBtn = document.getElementById('cfgBtn');
            var jbiCfgBtn = document.getElementById('jbiCfgBtn');
            var cfgPanel = document.getElementById('cfgPanel');

            var cfgClose = document.getElementById('cfgClose');
            var cfgTitle = document.getElementById('cfgTitle');
            var saveBtn = document.getElementById('cfgProfileSave');
            var exportBtn = document.getElementById('cfgConfigExport');
            var importBtn = document.getElementById('cfgConfigImport');
            var cfgStatus = document.getElementById('cfgStatus');
            var cfgMaterialsBody = document.getElementById('cfgMaterialsBody');
            var cfgRecipesList = document.getElementById('cfgRecipesList');
            var cfgPricesList = document.getElementById('cfgPricesList');
            var calcForm = document.getElementById('calcForm');
            var resultBox = document.getElementById('resultBox');
            var calcOnlyBtn = document.getElementById('calcOnlyBtn');
            var downloadBtn = document.getElementById('downloadBtn');
            var jbiForm = document.getElementById('jbiForm');
            var jbiCalcOnlyBtn = document.getElementById('jbiCalcOnlyBtn');
            var jbiDownloadBtn = document.getElementById('jbiDownloadBtn');

            if (!cfgBtn || !cfgPanel) {
                return;
            }

            var currentMaterialNames = [];
            var currentExternalMaterialNames = [];
            var currentConfigScope = 'beton';
            var currentPanelPassword = null;
            var __previewChartInstances = [];

            var configStatusTimer = null;
            function clearConfigStatus() {
                if (!cfgStatus) return;
                if (configStatusTimer) {
                    clearTimeout(configStatusTimer);
                    configStatusTimer = null;
                }
                cfgStatus.style.display = 'none';
                cfgStatus.textContent = '';
                cfgStatus.className = 'cfg-status';
            }
            function showConfigStatus(message) {
                if (!message) {
                    clearConfigStatus();
                    return;
                }
                if (!cfgStatus) {
                    alert(message);
                    return;
                }
                cfgStatus.className = 'cfg-status';
                cfgStatus.textContent = message;
                cfgStatus.style.display = 'block';
            }
            function showConfigSuccess(message) {
                if (!message) {
                    clearConfigStatus();
                    return;
                }
                if (!cfgStatus) {
                    alert(message);
                    return;
                }
                if (configStatusTimer) {
                    clearTimeout(configStatusTimer);
                    configStatusTimer = null;
                }
                cfgStatus.className = 'cfg-status cfg-status-ok';
                cfgStatus.textContent = message;
                cfgStatus.style.display = 'block';
                configStatusTimer = setTimeout(function() {
                    clearConfigStatus();
                }, 3500);
            }
            function clearConfigErrors() {
                clearConfigStatus();
                var fields = cfgPanel.querySelectorAll('.cfg-error-field');
                for (var f = 0; f < fields.length; f++) fields[f].classList.remove('cfg-error-field');
                if (cfgMaterialsBody) {
                    var matRows = cfgMaterialsBody.querySelectorAll('tr');
                    for (var i = 0; i < matRows.length; i++) matRows[i].classList.remove('cfg-error-row');
                }
                if (cfgPricesList) {
                    var priceRows = cfgPricesList.querySelectorAll('tr');
                    for (var j = 0; j < priceRows.length; j++) priceRows[j].classList.remove('cfg-error-row');
                }
                if (cfgRecipesList) {
                    var recipeBlocks = cfgRecipesList.querySelectorAll('.cfg-recipe-block');
                    for (var k = 0; k < recipeBlocks.length; k++) recipeBlocks[k].classList.remove('cfg-error-block');
                }
            }
            function reindexConfigUI() {
                if (cfgMaterialsBody) {
                    var matRows = cfgMaterialsBody.querySelectorAll('tr');
                    for (var i = 0; i < matRows.length; i++) matRows[i].setAttribute('data-idx', String(i));
                }
                if (cfgPricesList) {
                    var priceRows = cfgPricesList.querySelectorAll('tr');
                    for (var j = 0; j < priceRows.length; j++) priceRows[j].setAttribute('data-idx', String(j));
                }
                if (cfgRecipesList) {
                    var recipeBlocks = cfgRecipesList.querySelectorAll('.cfg-recipe-block');
                    for (var k = 0; k < recipeBlocks.length; k++) recipeBlocks[k].setAttribute('data-idx', String(k));
                }
            }
            function humanizeValidationMessage(error) {
                var msg = error && error.message ? String(error.message) : 'Проверьте выделенные поля.';
                msg = msg.replace('нужен хотя бы один алиас', 'нужно указать хотя бы один вариант написания');
                return msg;
            }
            function applyValidationErrors(errors) {
                clearConfigErrors();
                reindexConfigUI();
                if (!errors || !errors.length) return;
                var firstEl = null;
                var firstTab = null;
                var messages = [];
                function markField(el) {
                    if (el) el.classList.add('cfg-error-field');
                }
                function pickFirst(container, selector) {
                    return container && container.querySelector ? container.querySelector(selector) : null;
                }
                for (var i = 0; i < errors.length; i++) {
                    var error = errors[i] || {};
                    var msg = error && error.message ? String(error.message) : '';
                    var idx = typeof error.index === 'number' ? error.index : -1;
                    messages.push('• ' + humanizeValidationMessage(error));
                    if (error.field === 'materials') {
                        if (!firstTab) firstTab = 'materials';
                        if (cfgMaterialsBody && idx >= 0) {
                            var matRow = cfgMaterialsBody.querySelector('tr[data-idx="' + idx + '"]');
                            if (matRow) {
                                matRow.classList.add('cfg-error-row');
                                var materialField = null;
                                if (msg.indexOf('алис') >= 0 || msg.indexOf('алиас') >= 0 || msg.indexOf('вариант') >= 0 || msg.indexOf('конфликтует') >= 0) {
                                    materialField = pickFirst(matRow, '.mat-aliases');
                                } else {
                                    materialField = pickFirst(matRow, '.mat-name');
                                }
                                markField(materialField);
                                if (!firstEl) firstEl = materialField || pickFirst(matRow, 'input');
                            }
                        }
                        continue;
                    }
                    if (error.field === 'recipes') {
                        if (!firstTab) firstTab = 'recipes';
                        if (cfgRecipesList && idx >= 0) {
                            var block = cfgRecipesList.querySelector('.cfg-recipe-block[data-idx="' + idx + '"]');
                            if (block) {
                                block.classList.add('cfg-error-block');
                                var recipeField = null;
                                if (msg.indexOf('Дублируется состав') >= 0 || msg.indexOf('должно быть наименование') >= 0) {
                                    recipeField = pickFirst(block, '.rec-name');
                                    markField(recipeField);
                                } else if (msg.indexOf('неизвестный материал') >= 0 || msg.indexOf('пустой материал') >= 0) {
                                    var materialSelects = block.querySelectorAll('.rec-mat-name');
                                    for (var rs = 0; rs < materialSelects.length; rs++) markField(materialSelects[rs]);
                                    recipeField = materialSelects.length ? materialSelects[0] : null;
                                } else if (msg.indexOf('нечисловое значение') >= 0 || msg.indexOf('отрицательное значение') >= 0 || msg.indexOf('расходом больше нуля') >= 0) {
                                    var kgFields = block.querySelectorAll('.rec-mat-kg');
                                    for (var kgIdx = 0; kgIdx < kgFields.length; kgIdx++) markField(kgFields[kgIdx]);
                                    recipeField = kgFields.length ? kgFields[0] : null;
                                } else {
                                    recipeField = pickFirst(block, '.rec-name');
                                    markField(recipeField);
                                }
                                if (!firstEl) firstEl = recipeField || pickFirst(block, 'input, select');
                            }
                        }
                        continue;
                    }
                    if (error.field === 'prices') {
                        if (!firstTab) firstTab = 'prices';
                        if (cfgPricesList && idx >= 0) {
                            var allPriceRows = cfgPricesList.querySelectorAll('tr.cfg-price-row');
                            var priceRow = idx < allPriceRows.length ? allPriceRows[idx] : null;
                            if (priceRow) {
                                priceRow.classList.add('cfg-error-row');
                                var priceField = null;
                                if (msg.indexOf('no_delivery_no_vat') >= 0) priceField = pickFirst(priceRow, '.price-nd-nv');
                                else if (msg.indexOf('no_delivery_vat_22') >= 0) priceField = pickFirst(priceRow, '.price-nd-v');
                                else if (msg.indexOf('pickup_no_vat') >= 0) priceField = pickFirst(priceRow, '.price-pick-nv');
                                else if (msg.indexOf('pickup_vat_22') >= 0) priceField = pickFirst(priceRow, '.price-pick-v');
                                else if (msg.indexOf('У цены должно быть наименование') >= 0 || msg.indexOf('Дублируется цена') >= 0) priceField = pickFirst(priceRow, '.price-name');
                                else priceField = pickFirst(priceRow, 'input');
                                markField(priceField);
                                if (!firstEl) firstEl = priceField || pickFirst(priceRow, 'input');
                            }
                        }
                    }
                }
                if (firstTab) setActiveTab(firstTab);
                showConfigStatus('Проверьте выделенные строки и исправьте их:\\n' + messages.join('\\n'));
                if (firstEl && firstEl.focus) firstEl.focus();
            }
            function parseResponseError(res, fallbackMessage) {
                return res.text().then(function(text) {
                    var payload = null;
                    try {
                        payload = text ? JSON.parse(text) : null;
                    } catch (e) {}
                    var detail = payload && payload.detail != null ? payload.detail : payload;
                    var message = fallbackMessage || 'Произошла ошибка.';
                    var errors = [];
                    if (detail && typeof detail === 'object') {
                        if (detail.message) message = detail.message;
                        if (detail.errors && detail.errors.length) errors = detail.errors;
                    } else if (typeof detail === 'string' && detail) {
                        message = detail;
                    } else if (text) {
                        message = text;
                    }
                    return { message: message, errors: errors };
                });
            }

            function setActiveTab(tabKey) {
                var tabs = document.querySelectorAll('.cfg-tab');
                var panes = document.querySelectorAll('.cfg-pane');
                for (var i = 0; i < tabs.length; i++) tabs[i].classList.remove('active');
                for (var j = 0; j < panes.length; j++) panes[j].classList.remove('active');
                for (var k = 0; k < tabs.length; k++) {
                    if (tabs[k].getAttribute('data-tab') === tabKey) tabs[k].classList.add('active');
                }
                var paneId = 'cfgPane' + (tabKey ? tabKey.charAt(0).toUpperCase() + tabKey.slice(1) : '');
                var pane = document.getElementById(paneId);
                if (pane) pane.classList.add('active');
            }

            var tabButtons = document.querySelectorAll('.cfg-tab');
            for (var t = 0; t < tabButtons.length; t++) {
                tabButtons[t].addEventListener('click', function() {
                    setActiveTab(this.getAttribute('data-tab'));
                });
            }

            function getScopeTitle(scope) {
                return scope === 'jbi' ? 'Настройки конфигурации ЖБИ' : 'Настройки конфигурации бетона';
            }
            function getProfileLabel(scope) {
                return scope === 'jbi' ? 'Изделия и их составляющие (кг на 1 м³)' : 'Виды бетона и их составляющие (кг на 1 м³)';
            }
            function askConfigPassword() {
                var entered = window.prompt('Введите пароль конфигуратора');
                if (!entered) return null;
                return String(entered);
            }
            function configFetch(url, options, passwordOverride) {
                options = options || {};
                var password = passwordOverride != null ? passwordOverride : currentPanelPassword;
                if (!password) {
                    password = askConfigPassword();
                }
                if (!password) {
                    return Promise.reject(new Error('Пароль не введен'));
                }
                if (/[^\\u0000-\\u00FF]/.test(password)) {
                    return Promise.reject(new Error('Пароль можно вводить только цифрами, латиницей и обычными символами.'));
                }
                options.headers = options.headers || {};
                options.headers['X-Config-Password'] = password;
                return fetch(url, options).then(function(res) {
                    if (res.status === 401) {
                        currentPanelPassword = null;
                    }
                    return res;
                });
            }
            function openPanel(scope) {
                currentConfigScope = scope === 'jbi' ? 'jbi' : 'beton';
                if (cfgTitle) cfgTitle.textContent = getScopeTitle(currentConfigScope);
                var password = askConfigPassword();
                if (!password) return;
                currentPanelPassword = password;
                loadConfig(password);
            }
            function closePanel() {
                currentPanelPassword = null;
                clearConfigErrors();
                cfgPanel.style.display = 'none';
            }

            cfgBtn.addEventListener('click', function() { openPanel('beton'); });
            if (jbiCfgBtn) jbiCfgBtn.addEventListener('click', function() { openPanel('jbi'); });

            if (cfgClose) cfgClose.addEventListener('click', closePanel);
            cfgPanel.addEventListener('click', function(e) {
                if (e.target === cfgPanel) closePanel();
            });

            var helpBtn = document.getElementById('helpBtn');
            var helpPanel = document.getElementById('helpPanel');
            var helpClose = document.getElementById('helpClose');
            if (helpBtn && helpPanel) {
                helpBtn.addEventListener('click', function() { helpPanel.style.display = 'flex'; });
                if (helpClose) helpClose.addEventListener('click', function() { helpPanel.style.display = 'none'; });
                helpPanel.addEventListener('click', function(e) {
                    if (e.target === helpPanel) helpPanel.style.display = 'none';
                });
            }
            cfgPanel.addEventListener('input', function(e) {
                var row = safeClosest(e.target, 'tr');
                var block = safeClosest(e.target, '.cfg-recipe-block');
                if (row) row.classList.remove('cfg-error-row');
                if (block) block.classList.remove('cfg-error-block');
            });

            function escapeAttr(s) {
                return String(s || '').replace(/"/g, '&quot;');
            }
            function escapeHtml(s) {
                return String(s || '').replace(/</g, '&lt;');
            }
            function formatNumber(value, digits) {
                if (value == null || isNaN(value)) return '—';
                var fixed = Number(value).toFixed(digits);
                var parts = fixed.split('.');
                parts[0] = parts[0].replace(/\\B(?=(\\d{3})+(?!\\d))/g, ' ');
                return parts.join('.');
            }
            function setScopeTexts() {
                var lbl = document.querySelector('#cfgPaneRecipes .cfg-section label');
                var btn = document.getElementById('cfgRecipesAdd');
                if (lbl) lbl.textContent = getProfileLabel(currentConfigScope);
                if (btn) btn.textContent = currentConfigScope === 'jbi' ? '+ Добавить состав ЖБИ' : '+ Добавить состав';
            }
            function getAvailableMaterialNames() {
                var all = [];
                var seen = {};
                for (var i = 0; i < currentMaterialNames.length; i++) {
                    if (!seen[currentMaterialNames[i]]) {
                        seen[currentMaterialNames[i]] = true;
                        all.push(currentMaterialNames[i]);
                    }
                }
                for (var j = 0; j < currentExternalMaterialNames.length; j++) {
                    if (!seen[currentExternalMaterialNames[j]]) {
                        seen[currentExternalMaterialNames[j]] = true;
                        all.push(currentExternalMaterialNames[j]);
                    }
                }
                return all;
            }

            function renderMaterials(arr) {
                arr = arr || [];
                currentMaterialNames = [];
                for (var i = 0; i < arr.length; i++) currentMaterialNames.push(arr[i].name || '');
                if (!cfgMaterialsBody) return;
                cfgMaterialsBody.innerHTML = '';
                for (var j = 0; j < arr.length; j++) {
                    var m = arr[j] || {};
                    var tr = document.createElement('tr');
                    tr.setAttribute('data-idx', String(j));
                    var aliases = Array.isArray(m.aliases) ? m.aliases.join(' || ') : '';
                    tr.innerHTML =
                        '<td><input type="text" class="mat-name" value="' +
                        escapeAttr(m.name || '') +
                        '" /></td><td><input type="text" class="mat-aliases" value="' +
                        escapeAttr(aliases) +
                        '" placeholder="через ||" /></td><td class="col-del"><button type="button" class="cfg-btn-sm cfg-del-mat" title="Удалить">✕</button></td>';
                    cfgMaterialsBody.appendChild(tr);
                }
            }

            function collectRecipeGroupNames() {
                var seen = {};
                var out = [];
                function addName(name) {
                    name = String(name || '').trim();
                    if (!name || name === 'Без группы') return;
                    var key = name.toLowerCase();
                    if (seen[key]) return;
                    seen[key] = true;
                    out.push(name);
                }
                if (cfgRecipesList) {
                    var inputs = cfgRecipesList.querySelectorAll('.rec-group');
                    for (var i = 0; i < inputs.length; i++) addName(inputs[i].value);
                }
                out.sort(function(a, b) {
                    return a.localeCompare(b, 'ru');
                });
                return out;
            }

            function filterRecipeGroupNames(query) {
                var q = String(query || '').trim().toLowerCase();
                var all = collectRecipeGroupNames();
                if (!q) return all;
                var filtered = [];
                for (var i = 0; i < all.length; i++) {
                    if (all[i].toLowerCase().indexOf(q) >= 0) filtered.push(all[i]);
                }
                return filtered;
            }

            function hideRecipeGroupSuggest(wrap) {
                if (!wrap) return;
                var box = wrap.querySelector('.cfg-rec-group-suggest');
                if (box) box.classList.remove('is-open');
            }

            function hideAllRecipeGroupSuggests(exceptWrap) {
                if (!cfgRecipesList) return;
                var openBoxes = cfgRecipesList.querySelectorAll('.cfg-rec-group-suggest.is-open');
                for (var i = 0; i < openBoxes.length; i++) {
                    var wrap = safeClosest(openBoxes[i], '.cfg-rec-group-wrap');
                    if (wrap && wrap !== exceptWrap) hideRecipeGroupSuggest(wrap);
                }
            }

            function showRecipeGroupSuggest(input) {
                if (!input) return;
                var wrap = safeClosest(input, '.cfg-rec-group-wrap');
                if (!wrap) return;
                hideAllRecipeGroupSuggests(wrap);
                var box = wrap.querySelector('.cfg-rec-group-suggest');
                if (!box) return;
                var matches = filterRecipeGroupNames(input.value);
                box.innerHTML = '';
                if (!matches.length) {
                    box.classList.remove('is-open');
                    return;
                }
                for (var i = 0; i < matches.length; i++) {
                    var btn = document.createElement('button');
                    btn.type = 'button';
                    btn.className = 'cfg-rec-group-option';
                    btn.textContent = matches[i];
                    btn.setAttribute('data-value', matches[i]);
                    btn.addEventListener('mousedown', function(ev) {
                        ev.preventDefault();
                    });
                    box.appendChild(btn);
                }
                box.classList.add('is-open');
            }

            function recipeGroupFieldHtml(value) {
                return '<label class="cfg-rec-group-label"><span>Группа</span><div class="cfg-rec-group-wrap">' +
                    '<input type="text" class="rec-group" autocomplete="off" spellcheck="false" value="' +
                    escapeAttr(value || '') +
                    '" placeholder="Например: БП 1А" />' +
                    '<div class="cfg-rec-group-suggest"></div></div></label>';
            }

            function bindRecipeGroupInput(input) {
                if (!input || input.getAttribute('data-group-bound') === '1') return;
                input.setAttribute('data-group-bound', '1');
                input.addEventListener('focus', function() {
                    showRecipeGroupSuggest(input);
                });
                input.addEventListener('input', function() {
                    showRecipeGroupSuggest(input);
                });
                input.addEventListener('blur', function() {
                    var wrap = safeClosest(input, '.cfg-rec-group-wrap');
                    setTimeout(function() {
                        hideRecipeGroupSuggest(wrap);
                    }, 150);
                });
            }

            function bindRecipeGroupInputs(root) {
                root = root || cfgRecipesList;
                if (!root) return;
                var inputs = root.querySelectorAll('.rec-group');
                for (var i = 0; i < inputs.length; i++) bindRecipeGroupInput(inputs[i]);
            }

            function renderRecipes(arr, materialNames) {
                arr = arr || [];
                var names = materialNames || getAvailableMaterialNames();
                if (!cfgRecipesList) return;
                cfgRecipesList.innerHTML = '';
                var groupOrder = [];
                var groups = {};
                for (var gi = 0; gi < arr.length; gi++) {
                    var groupName = String((arr[gi] && arr[gi].group) || '').trim();
                    var groupKey = groupName || 'Без группы';
                    if (!groups[groupKey]) {
                        groups[groupKey] = [];
                        groupOrder.push(groupKey);
                    }
                    groups[groupKey].push({ recipe: arr[gi] || {}, idx: gi });
                }
                for (var g = 0; g < groupOrder.length; g++) {
                    var currentGroup = groupOrder[g];
                    var groupItems = groups[currentGroup] || [];
                    var details = document.createElement('details');
                    details.className = 'cfg-recipe-group';
                    var summary = document.createElement('summary');
                    summary.textContent = currentGroup + ' (' + groupItems.length + ')';
                    details.appendChild(summary);
                    var groupBody = document.createElement('div');
                    groupBody.className = 'cfg-recipe-group-body';
                    for (var i = 0; i < groupItems.length; i++) {
                        var rec = groupItems[i].recipe || {};
                        var block = document.createElement('div');
                        block.className = 'cfg-recipe-block';
                        block.setAttribute('data-idx', String(groupItems[i].idx));
                        var matsHtml = '';
                        var mats = rec.materials && typeof rec.materials === 'object' ? rec.materials : {};
                        for (var matName in mats) {
                            if (!Object.prototype.hasOwnProperty.call(mats, matName)) continue;
                            var kg = mats[matName];
                            var opts = '';
                            for (var n = 0; n < names.length; n++) {
                                opts +=
                                    '<option value="' +
                                    escapeAttr(names[n]) +
                                    '"' +
                                    (names[n] === matName ? ' selected' : '') +
                                    '>' +
                                    escapeHtml(names[n]) +
                                    '</option>';
                            }
                            if (names.indexOf(matName) < 0) {
                                opts =
                                    '<option value="' +
                                    escapeAttr(matName) +
                                    '" selected>' +
                                    escapeHtml(matName) +
                                    '</option>' +
                                    opts;
                            }
                            matsHtml +=
                                '<tr><td><select class="rec-mat-name">' +
                                opts +
                                '</select></td><td><input type="number" step="any" class="rec-mat-kg" value="' +
                                Number(kg) +
                                '" /></td><td class="col-del"><button type="button" class="cfg-btn-sm cfg-del-rec-row" title="Удалить">✕</button></td></tr>';
                        }
                        block.innerHTML =
                            '<h4>Состав</h4><div class="cfg-recipe-name"><label>Наименование<input type="text" class="rec-name" value="' +
                            escapeAttr(rec.name || '') +
                            '" placeholder="Наименование позиции" /></label>' +
                            recipeGroupFieldHtml(rec.group || '') +
                            '</div><div class="cfg-table-wrap"><table class="cfg-table"><thead><tr><th>Материал</th><th>кг</th><th class="col-del"></th></tr></thead><tbody>' +
                            matsHtml +
                            '</tbody></table></div><button type="button" class="cfg-btn-sm cfg-add-rec-row">+ Строка</button> <button type="button" class="cfg-btn-sm cfg-del-recipe" title="Удалить состав">Удалить состав</button>';
                        groupBody.appendChild(block);
                    }
                    details.appendChild(groupBody);
                    cfgRecipesList.appendChild(details);
                }
                bindRecipeGroupInputs(cfgRecipesList);
            }

            function getMaterialsFromUI() {
                var out = [];
                if (!cfgMaterialsBody) return out;
                var rows = cfgMaterialsBody.querySelectorAll('tr');
                for (var i = 0; i < rows.length; i++) {
                    var nameEl = rows[i].querySelector('.mat-name');
                    var name = nameEl ? String(nameEl.value || '').trim() : '';
                    var aliasesEl = rows[i].querySelector('.mat-aliases');
                    var aliasesStr = aliasesEl ? String(aliasesEl.value || '').trim() : '';
                    var aliases = [];
                    if (aliasesStr) {
                        var parts = aliasesStr.split('||');
                        for (var j = 0; j < parts.length; j++) {
                            var s = String(parts[j] || '').trim();
                            if (s) aliases.push(s);
                        }
                    }
                    out.push({ name: name, aliases: aliases });
                }
                return out;
            }

            function getRecipesFromUI() {
                var out = [];
                if (!cfgRecipesList) return out;
                var blocks = cfgRecipesList.querySelectorAll('.cfg-recipe-block');
                for (var i = 0; i < blocks.length; i++) {
                    var nmEl = blocks[i].querySelector('.rec-name');
                    var name = nmEl ? String(nmEl.value || '').trim() : '';
                    var groupEl = blocks[i].querySelector('.rec-group');
                    var group = groupEl ? String(groupEl.value || '').trim() : '';
                    var materials = {};
                    var rows = blocks[i].querySelectorAll('tbody tr');
                    for (var r = 0; r < rows.length; r++) {
                        var matEl = rows[r].querySelector('.rec-mat-name');
                        var kgEl = rows[r].querySelector('.rec-mat-kg');
                        var matName = matEl ? String(matEl.value || '').trim() : '';
                        var kg = kgEl ? parseFloat(kgEl.value) : NaN;
                        if (matName && !isNaN(kg)) materials[matName] = kg;
                    }
                    out.push({ name: name, group: group, materials: materials });
                }
                return out;
            }

            var BETON_PRICE_COLS = [
                { cls: 'price-nd-nv', field: 'no_delivery_no_vat', label: 'Без доставки, без НДС', readonly: true, vatField: 'no_delivery_vat_22' },
                { cls: 'price-nd-v', field: 'no_delivery_vat_22', label: 'Без доставки, с НДС 22%', vatInput: true },
                { cls: 'price-pick-nv', field: 'pickup_no_vat', label: 'Самовывоз, без НДС', readonly: true, vatField: 'pickup_vat_22' },
                { cls: 'price-pick-v', field: 'pickup_vat_22', label: 'Самовывоз, с НДС 22%', vatInput: true }
            ];
            var JBI_PRICE_COLS = [
                { cls: 'price-nd-nv', field: 'no_delivery_no_vat', label: 'Без НДС', readonly: true, vatField: 'no_delivery_vat_22' },
                { cls: 'price-nd-v', field: 'no_delivery_vat_22', label: 'С НДС 22%', vatInput: true }
            ];
            var MAT_PRICE_COLS = [
                { cls: 'price-nd-nv', field: 'no_delivery_no_vat', label: 'руб/кг' }
            ];
            var CFG_VAT_MULTIPLIER = 1.22;
            var CFG_VAT_TO_NO_VAT = {
                no_delivery_vat_22: 'no_delivery_no_vat',
                pickup_vat_22: 'pickup_no_vat'
            };

            function cfgPriceNoVatFromVat(vatValue) {
                var v = parseFloat(vatValue);
                if (isNaN(v) || v <= 0) return '';
                return String(Math.round(v / CFG_VAT_MULTIPLIER * 100) / 100);
            }

            function cfgPriceVatFromNoVat(noVatValue) {
                var v = parseFloat(noVatValue);
                if (isNaN(v) || v <= 0) return '';
                return String(Math.round(v * CFG_VAT_MULTIPLIER * 100) / 100);
            }

            function cfgEffectiveVatPrice(p, vatField, noVatField) {
                p = p || {};
                var vat = p[vatField];
                if (vat != null && vat !== '' && !isNaN(parseFloat(vat)) && parseFloat(vat) > 0) {
                    return String(vat);
                }
                if (noVatField) {
                    var noVat = p[noVatField];
                    if (noVat != null && noVat !== '' && !isNaN(parseFloat(noVat)) && parseFloat(noVat) > 0) {
                        return cfgPriceVatFromNoVat(noVat);
                    }
                }
                return '';
            }

            function syncPriceRowNoVat(tr) {
                if (!tr) return;
                var vatInputs = tr.querySelectorAll('.cfg-price-vat-input');
                for (var i = 0; i < vatInputs.length; i++) {
                    var vatIn = vatInputs[i];
                    var vatField = vatIn.getAttribute('data-field');
                    var noVatField = CFG_VAT_TO_NO_VAT[vatField];
                    if (!noVatField) continue;
                    var noVatIn = tr.querySelector('input[data-field="' + noVatField + '"]');
                    if (noVatIn) noVatIn.value = cfgPriceNoVatFromVat(vatIn.value);
                }
            }

            function syncAllPriceRowsNoVat() {
                if (!cfgPricesList) return;
                var rows = cfgPricesList.querySelectorAll('tr.cfg-price-row');
                for (var i = 0; i < rows.length; i++) syncPriceRowNoVat(rows[i]);
            }

            function cfgPriceColumns(kind) {
                if (kind === 'material') return MAT_PRICE_COLS;
                return currentConfigScope === 'jbi' ? JBI_PRICE_COLS : BETON_PRICE_COLS;
            }

            function buildPriceTableHead(cols) {
                var h = '<thead><tr><th>Наименование</th>';
                for (var c = 0; c < cols.length; c++) {
                    h += '<th>' + cols[c].label + '</th>';
                }
                h += '</tr></thead>';
                return h;
            }

            function buildPriceRowHtml(p, cols, kind, group) {
                var tr = '<tr class="cfg-price-row" data-kind="' + escapeAttr(kind || 'product') + '" data-group="' + escapeAttr(group || '') + '">';
                tr += '<td class="price-name-cell">' + escapeHtml(p.name || '') + '</td>';
                for (var c = 0; c < cols.length; c++) {
                    var col = cols[c];
                    var field = col.field;
                    if (kind === 'product' && col.readonly && col.vatField) {
                        var vatVal = cfgEffectiveVatPrice(p, col.vatField, field);
                        var noVatDisplay = cfgPriceNoVatFromVat(vatVal);
                        tr += '<td><input type="text" readonly tabindex="-1" class="' + col.cls +
                            ' cfg-price-readonly" data-field="' + field + '" value="' +
                            escapeAttr(noVatDisplay) + '" /></td>';
                    } else if (kind === 'product' && col.vatInput) {
                        var noVatField = CFG_VAT_TO_NO_VAT[field] || '';
                        var vatVal = cfgEffectiveVatPrice(p, field, noVatField);
                        tr += '<td><input type="number" step="any" class="' + col.cls +
                            ' cfg-price-vat-input" data-field="' + field + '" value="' +
                            escapeAttr(vatVal) + '" /></td>';
                    } else {
                        var val = p[field];
                        tr += '<td><input type="number" step="any" class="' + col.cls + '" data-field="' + field + '" value="' +
                            (val != null && val !== '' ? val : '') + '" /></td>';
                    }
                }
                tr += '</tr>';
                return tr;
            }

            function renderPrices(arr) {
                arr = arr || [];
                if (!cfgPricesList) return;
                cfgPricesList.innerHTML = '';
                var products = [];
                var materials = [];
                for (var i = 0; i < arr.length; i++) {
                    var p = arr[i] || {};
                    if (p.kind === 'material') materials.push(p);
                    else products.push(p);
                }
                var unitLabel = currentConfigScope === 'jbi' ? 'шт' : 'м³';
                var prodCols = cfgPriceColumns('product');

                var prodSection = document.createElement('details');
                prodSection.className = 'cfg-price-section';
                prodSection.innerHTML = '<summary>Готовые изделия — цена с НДС 22% (руб/' + unitLabel + '), без НДС считается автоматически</summary>';
                var prodWrap = document.createElement('div');
                prodWrap.className = 'cfg-price-groups';

                var byGroup = {};
                var groupOrder = [];
                for (var pi = 0; pi < products.length; pi++) {
                    var g = String(products[pi].group || '').trim() || 'Без группы';
                    if (!byGroup[g]) {
                        byGroup[g] = [];
                        groupOrder.push(g);
                    }
                    byGroup[g].push(products[pi]);
                }
                for (var gi = 0; gi < groupOrder.length; gi++) {
                    var groupName = groupOrder[gi];
                    var gDetails = document.createElement('details');
                    gDetails.className = 'cfg-price-group';
                    gDetails.innerHTML = '<summary>' + escapeHtml(groupName) + '</summary>';
                    var tbody = '';
                    var items = byGroup[groupName];
                    for (var ii = 0; ii < items.length; ii++) {
                        tbody += buildPriceRowHtml(items[ii], prodCols, 'product', groupName);
                    }
                    gDetails.innerHTML += '<div class="cfg-table-wrap"><table class="cfg-table">' +
                        buildPriceTableHead(prodCols) + '<tbody>' + tbody + '</tbody></table></div>';
                    prodWrap.appendChild(gDetails);
                }
                if (!groupOrder.length) {
                    prodWrap.innerHTML = '<p class="cfg-price-empty">Нет составов — добавьте позиции на вкладке «Составы».</p>';
                }
                prodSection.appendChild(prodWrap);
                cfgPricesList.appendChild(prodSection);

                var matCols = cfgPriceColumns('material');
                var matSection = document.createElement('details');
                matSection.className = 'cfg-price-section';
                matSection.innerHTML = '<summary>Материалы — себестоимость (руб/кг)</summary>';
                var matTbody = '';
                for (var mi = 0; mi < materials.length; mi++) {
                    matTbody += buildPriceRowHtml(materials[mi], matCols, 'material', '');
                }
                if (!materials.length) {
                    matSection.innerHTML += '<p class="cfg-price-empty">Нет материалов — добавьте на вкладке «Материалы».</p>';
                } else {
                    matSection.innerHTML += '<div class="cfg-table-wrap"><table class="cfg-table">' +
                        buildPriceTableHead(matCols) + '<tbody>' + matTbody + '</tbody></table></div>';
                }
                cfgPricesList.appendChild(matSection);
                syncAllPriceRowsNoVat();
            }

            function getPricesFromUI() {
                var out = [];
                if (!cfgPricesList) return out;
                var rows = cfgPricesList.querySelectorAll('tr.cfg-price-row');
                for (var i = 0; i < rows.length; i++) {
                    var tr = rows[i];
                    var nameEl = tr.querySelector('.price-name-cell');
                    var name = nameEl ? String(nameEl.textContent || '').trim() : '';
                    var kind = tr.getAttribute('data-kind') || 'product';
                    var group = tr.getAttribute('data-group') || '';
                    var row = { name: name, kind: kind, group: group };
                    if (kind === 'product') {
                        var vatInputs = tr.querySelectorAll('.cfg-price-vat-input');
                        for (var vi = 0; vi < vatInputs.length; vi++) {
                            var vatField = vatInputs[vi].getAttribute('data-field');
                            var vRaw = String(vatInputs[vi].value || '').trim();
                            if (!vatField || vRaw === '' || isNaN(parseFloat(vRaw))) continue;
                            var vatNum = parseFloat(vRaw);
                            row[vatField] = vatNum;
                            var noVatField = CFG_VAT_TO_NO_VAT[vatField];
                            if (noVatField) {
                                var noVatNum = parseFloat(cfgPriceNoVatFromVat(vatNum));
                                if (!isNaN(noVatNum)) row[noVatField] = noVatNum;
                            }
                        }
                    } else {
                        var inputs = tr.querySelectorAll('input[data-field]');
                        for (var j = 0; j < inputs.length; j++) {
                            var field = inputs[j].getAttribute('data-field');
                            var v = String(inputs[j].value || '').trim();
                            if (field && v !== '' && !isNaN(parseFloat(v))) {
                                row[field] = parseFloat(v);
                            }
                        }
                    }
                    if (name) out.push(row);
                }
                return out;
            }

            function getConfigPayloadFromUI() {
                return {
                    scope: currentConfigScope,
                    materials: getMaterialsFromUI(),
                    recipes: getRecipesFromUI(),
                    prices: getPricesFromUI(),
                };
            }

            function applyConfigPayloadToUI(payload) {
                payload = payload || {};
                var imported = payload;
                if (Array.isArray(payload.profiles) && payload.profiles.length) {
                    imported = payload.profiles[0] || {};
                }
                renderMaterials(imported.materials || []);
                var mats = imported.materials || [];
                var names = [];
                for (var i = 0; i < mats.length; i++) names.push(mats[i].name);
                for (var j = 0; j < currentExternalMaterialNames.length; j++) names.push(currentExternalMaterialNames[j]);
                renderRecipes(imported.recipes || [], names);
                renderPrices(imported.prices || []);
            }

            function downloadConfigPayload(payload) {
                var text = JSON.stringify(payload, null, 2);
                var blob = new Blob([text], { type: 'application/json;charset=utf-8' });
                var a = document.createElement('a');
                var suffix = currentConfigScope === 'jbi' ? 'jbi' : 'beton';
                a.href = URL.createObjectURL(blob);
                a.download = 'base-config-' + suffix + '.json';
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                setTimeout(function() { URL.revokeObjectURL(a.href); }, 1000);
            }

            function loadConfig(password) {
                if (!window.fetch) return;
                clearConfigErrors();
                setScopeTexts();
                return configFetch('/api/config?scope=' + encodeURIComponent(currentConfigScope), {}, password)
                    .then(function(res) {
                        if (!res.ok) {
                            return parseResponseError(res, 'Не удалось открыть конфигуратор.').then(function(error) {
                                throw new Error(error.message);
                            });
                        }
                        return res.json();
                    })
                    .then(function(data) {
                        renderMaterials(data.materials || []);
                        currentExternalMaterialNames = data.external_materials || [];
                        var mats = data.materials || [];
                        var names = [];
                        for (var i2 = 0; i2 < mats.length; i2++) names.push(mats[i2].name);
                        for (var i3 = 0; i3 < currentExternalMaterialNames.length; i3++) names.push(currentExternalMaterialNames[i3]);
                        renderRecipes(data.recipes || [], names);
                        renderPrices(data.prices || []);
                        clearConfigStatus();
                        cfgPanel.style.display = 'flex';
                    })
                    .catch(function(e) {
                        closePanel();
                        alert('Ошибка доступа к конфигуратору: ' + (e && e.message ? e.message : String(e)));
                    });
            }

            function safeClosest(el, selector) {
                if (!el) return null;
                if (el.closest) return el.closest(selector);
                return null;
            }

            if (saveBtn) {
                saveBtn.addEventListener('click', function() {
                    clearConfigErrors();
                    reindexConfigUI();
                    if (!window.fetch) return;
                    var body = getConfigPayloadFromUI();
                    configFetch('/api/config/profile', {
                        method: 'POST',
                        headers: { 'Content-Type': 'application/json' },
                        body: JSON.stringify(body),
                    })
                        .then(function(res) {
                            if (res.ok) {
                                clearConfigErrors();
                                return null;
                            }
                            return parseResponseError(res, 'Не удалось сохранить базовую конфигурацию.').then(function(error) {
                                if (error.errors && error.errors.length) {
                                    applyValidationErrors(error.errors);
                                } else {
                                    showConfigStatus(error.message);
                                }
                                throw new Error(error.message);
                            });
                        })
                        .then(function() {
                            showConfigSuccess('Базовая конфигурация успешно сохранена.');
                        })
                        .catch(function(e) {
                            if (e && e.message === 'Ошибка валидации конфигурации') return;
                            showConfigStatus(e && e.message ? e.message : String(e));
                        });
                });
            }

            if (exportBtn) {
                exportBtn.addEventListener('click', function() {
                    clearConfigErrors();
                    reindexConfigUI();
                    downloadConfigPayload(getConfigPayloadFromUI());
                    showConfigStatus('Конфигурация выгружена в JSON.');
                });
            }

            if (importBtn) {
                importBtn.addEventListener('click', function() {
                    clearConfigErrors();
                    var raw = window.prompt('Вставьте JSON конфигурации. После вставки нажмите "Сохранить базовую конфигурацию".');
                    if (!raw) return;
                    try {
                        var parsed = JSON.parse(raw);
                        applyConfigPayloadToUI(parsed);
                        showConfigStatus('Конфигурация вставлена. Проверьте данные и сохраните базовую конфигурацию.');
                    } catch (e) {
                        showConfigStatus('Не удалось прочитать JSON конфигурации: ' + (e && e.message ? e.message : String(e)));
                    }
                });
            }

            var cfgMaterialsAdd = document.getElementById('cfgMaterialsAdd');
            var cfgRecipesAdd = document.getElementById('cfgRecipesAdd');
            if (cfgMaterialsAdd && cfgMaterialsBody) {
                cfgMaterialsAdd.addEventListener('click', function() {
                    var tr = document.createElement('tr');
                    tr.innerHTML = '<td><input type="text" class="mat-name" /></td><td><input type="text" class="mat-aliases" placeholder="через ||" /></td><td class="col-del"><button type="button" class="cfg-btn-sm cfg-del-mat" title="Удалить">✕</button></td>';
                    cfgMaterialsBody.appendChild(tr);
                });
            }
            if (cfgRecipesAdd && cfgRecipesList) {
                cfgRecipesAdd.addEventListener('click', function() {
                    var materialNames = getAvailableMaterialNames();
                    var opts = '';
                    if (materialNames.length) {
                        for (var j = 0; j < materialNames.length; j++) {
                            opts += '<option value="' + escapeAttr(materialNames[j]) + '">' + escapeHtml(materialNames[j]) + '</option>';
                        }
                    } else {
                        opts = '<option value="">— выберите материал —</option>';
                    }
                    var block = document.createElement('div');
                    block.className = 'cfg-recipe-block';
                    block.innerHTML = '<h4>Состав</h4><div class="cfg-recipe-name"><label>Наименование<input type="text" class="rec-name" placeholder="Наименование позиции" /></label>' +
                        recipeGroupFieldHtml('') +
                        '</div><div class="cfg-table-wrap"><table class="cfg-table"><thead><tr><th>Материал</th><th>кг</th><th class="col-del"></th></tr></thead><tbody><tr><td><select class="rec-mat-name">' + opts + '</select></td><td><input type="number" step="any" class="rec-mat-kg" /></td><td class="col-del"><button type="button" class="cfg-btn-sm cfg-del-rec-row" title="Удалить">✕</button></td></tr></tbody></table></div><button type="button" class="cfg-btn-sm cfg-add-rec-row">+ Строка</button> <button type="button" class="cfg-btn-sm cfg-del-recipe" title="Удалить состав">Удалить состав</button>';
                    cfgRecipesList.appendChild(block);
                    bindRecipeGroupInputs(block);
                });
            }

            if (cfgMaterialsBody) cfgMaterialsBody.addEventListener('click', function(e) {
                if (e.target && e.target.classList && e.target.classList.contains('cfg-del-mat')) {
                    var tr = safeClosest(e.target, 'tr');
                    if (tr && tr.parentNode) tr.parentNode.removeChild(tr);
                }
            });
            if (cfgPricesList) {
                cfgPricesList.addEventListener('input', function(e) {
                    if (e.target && e.target.classList && e.target.classList.contains('cfg-price-vat-input')) {
                        syncPriceRowNoVat(safeClosest(e.target, 'tr'));
                    }
                });
            }
            if (cfgRecipesList) cfgRecipesList.addEventListener('click', function(e) {
                if (!e.target || !e.target.classList) return;
                if (e.target.classList.contains('cfg-rec-group-option')) {
                    var wrap = safeClosest(e.target, '.cfg-rec-group-wrap');
                    var groupInput = wrap ? wrap.querySelector('.rec-group') : null;
                    if (groupInput) {
                        groupInput.value = e.target.getAttribute('data-value') || e.target.textContent || '';
                        hideRecipeGroupSuggest(wrap);
                    }
                    return;
                }
                if (e.target.classList.contains('cfg-del-recipe')) {
                    var b = safeClosest(e.target, '.cfg-recipe-block');
                    if (b && b.parentNode) b.parentNode.removeChild(b);
                }
                if (e.target.classList.contains('cfg-del-rec-row')) {
                    var tr = safeClosest(e.target, 'tr');
                    if (tr && tr.parentNode) tr.parentNode.removeChild(tr);
                }
                if (e.target.classList.contains('cfg-add-rec-row')) {
                    var block = safeClosest(e.target, '.cfg-recipe-block');
                    var tbody = block ? block.querySelector('tbody') : null;
                    var materialNames2 = getAvailableMaterialNames();
                    var opts2 = '';
                    if (materialNames2.length) {
                        for (var j = 0; j < materialNames2.length; j++) {
                            opts2 += '<option value="' + escapeAttr(materialNames2[j]) + '">' + escapeHtml(materialNames2[j]) + '</option>';
                        }
                    } else {
                        opts2 = '<option value="">— выберите —</option>';
                    }
                    var row = document.createElement('tr');
                    row.innerHTML = '<td><select class="rec-mat-name">' + opts2 + '</select></td><td><input type="number" step="any" class="rec-mat-kg" /></td><td class="col-del"><button type="button" class="cfg-btn-sm cfg-del-rec-row" title="Удалить">✕</button></td>';
                    if (tbody) tbody.appendChild(row);
                }
            });

            function destroyPreviewCharts() {
                for (var pi = 0; pi < __previewChartInstances.length; pi++) {
                    try {
                        if (__previewChartInstances[pi] && typeof __previewChartInstances[pi].destroy === 'function') {
                            __previewChartInstances[pi].destroy();
                        }
                    } catch (ePrev) {}
                }
                __previewChartInstances.length = 0;
            }
            function getZoomPanPlugins() {
                if (typeof Chart === 'undefined' || !window.ChartZoom) {
                    return {};
                }
                return {
                    zoom: {
                        zoom: {
                            wheel: { enabled: true, speed: 0.11 },
                            pinch: { enabled: true },
                            mode: 'xy',
                        },
                        pan: {
                            enabled: true,
                            mode: 'xy',
                        },
                    },
                };
            }
            function withZoomPlugins(base) {
                return Object.assign({}, base || {}, getZoomPanPlugins());
            }
            function bindChartInteractions(canvas, chart) {
                if (!canvas || !chart || typeof chart.resetZoom !== 'function') {
                    return;
                }
                canvas.addEventListener('dblclick', function(evt) {
                    if (evt) evt.preventDefault();
                    chart.resetZoom();
                });
            }
            function shortChartLabel(s, maxLen) {
                s = String(s || '');
                if (s.length <= maxLen) return s;
                return s.slice(0, maxLen - 1) + '…';
            }
            function numberOrZero(v) {
                var n = Number(v);
                return isNaN(n) ? 0 : n;
            }
            function topItemsBy(items, key, limit) {
                var copy = (items || []).slice();
                copy.sort(function(a, b) {
                    return numberOrZero(b[key]) - numberOrZero(a[key]);
                });
                return copy.slice(0, limit);
            }
            function pickBottleneck(item) {
                var limiters = item && item.limiters ? item.limiters : [];
                if (!limiters.length) return null;
                var best = limiters[0];
                for (var i = 1; i < limiters.length; i++) {
                    if (numberOrZero(limiters[i].possible_output) < numberOrZero(best.possible_output)) {
                        best = limiters[i];
                    }
                }
                return best;
            }
            function deficitScore(value, maxValue) {
                value = numberOrZero(value);
                maxValue = numberOrZero(maxValue);
                if (maxValue <= 0) return 100;
                if (value <= 0) return 100;
                return Math.max(0, Math.min(100, 100 - (value / maxValue) * 100));
            }
            function deficitColor(score) {
                score = Math.max(0, Math.min(100, numberOrZero(score)));
                if (score >= 70) return 'rgba(220, 38, 38, 0.82)';
                if (score >= 40) return 'rgba(217, 119, 6, 0.82)';
                return 'rgba(22, 163, 74, 0.78)';
            }
            function b64EncodeRecipeMaterials(arr) {
                try {
                    var raw = JSON.stringify(arr || []);
                    if (typeof btoa !== 'undefined') {
                        return btoa(unescape(encodeURIComponent(raw)));
                    }
                } catch (eB64) {}
                return '';
            }
            function buildBetonRecipeMaterialsTable(mats) {
                var m = mats || [];
                if (!m.length) {
                    return '<p class="beton-mat-empty">Нет состава в профиле для этой марки</p>';
                }
                var u = '<div class="beton-mat-table-wrap"><table class="beton-mat-table"><thead><tr>';
                u += '<th>Материал</th><th class="num">Остаток</th><th class="num">На 1 м³</th><th class="num">Макс. м³</th>';
                u += '</tr></thead><tbody>';
                for (var ri = 0; ri < m.length; ri++) {
                    var L = m[ri];
                    var mat = escapeHtml(String(L.material || ''));
                    u += '<tr><td>' + mat + '</td>';
                    u += '<td class="num">' + formatNumber(numberOrZero(L.available), 3) + '</td>';
                    u += '<td class="num">' + formatNumber(numberOrZero(L.required_per_unit), 3) + '</td>';
                    u += '<td class="num">' + formatNumber(numberOrZero(L.possible_output), 3) + '</td></tr>';
                }
                u += '</tbody></table></div>';
                u += '<p class="beton-target-hint" style="margin-top:8px">Единицы как в рецепте профиля и в файле остатков (для бетона обычно кг). «Макс. м³» — сколько м³ даст только эта строка: остаток ÷ норма на м³.</p>';
                return u;
            }
            function buildBetonAnalyticsHtml(items) {
                if (!items || !items.length) return '';
                var maxM3 = 0;
                for (var i = 0; i < items.length; i++) {
                    maxM3 = Math.max(maxM3, numberOrZero(items[i].max_m3));
                }
                var lead = topItemsBy(items, 'max_m3', 1)[0];
                var leadName = lead ? escapeHtml(shortChartLabel(lead.name || '', 42)) : '—';
                var leadVol = lead ? formatNumber(numberOrZero(lead.max_m3), 3) : '—';
                var leadBn = lead ? pickBottleneck(lead) : null;
                var leadLim = leadBn && leadBn.material ? escapeHtml(shortChartLabel(leadBn.material, 40)) : '—';
                var scored = [];
                for (var s = 0; s < items.length; s++) {
                    var it0 = items[s];
                    scored.push({
                        item: it0,
                        pct: Math.round(deficitScore(numberOrZero(it0.max_m3), maxM3))
                    });
                }
                scored.sort(function(a, b) { return b.pct - a.pct; });
                var top3 = scored.slice(0, 3);
                var out = '';
                out += '<div class="chart-preview">';
                out += '<div class="beton-analytics-strip">';
                out += '<div class="beton-leader-block">';
                out += '<span class="beton-leader-k">Лидер</span>';
                out += '<span class="beton-leader-name">' + leadName + '</span>';
                out += '<span class="beton-leader-meta">' + leadVol + ' м³ · лимит: ' + leadLim + '</span>';
                out += '</div>';
                out += '<div class="beton-def-top3-label">Топ-3 по дефициту</div>';
                for (var t = 0; t < top3.length; t++) {
                    var row = top3[t];
                    var it = row.item;
                    var nm = escapeHtml(shortChartLabel(it.name || '', 48));
                    var rm = it.recipe_materials || [];
                    var matsB64 = b64EncodeRecipeMaterials(rm);
                    var maxThis = formatNumber(numberOrZero(it.max_m3), 3);
                    out += '<details class="beton-def-details" data-mats-b64="' + matsB64 + '">';
                    out += '<summary class="beton-def-summary">';
                    out += '<span class="beton-def-summary-left"><span class="beton-def-rank">' + String(t + 1) + '</span><span class="beton-def-name">' + nm + '</span></span>';
                    out += '<span class="beton-def-summary-right"><span class="beton-def-pct">' + row.pct + '%</span><span class="beton-def-chev">▼</span></span>';
                    out += '</summary>';
                    out += '<div class="beton-mat-panel-inner">' + buildBetonRecipeMaterialsTable(rm) + '</div>';
                    out += '<div class="beton-target-calc">';
                    out += '<p class="beton-max-now">С текущими остатками по файлу можно произвести <strong>' + maxThis + ' м³</strong>.</p>';
                    out += '<div class="beton-target-row"><span class="beton-target-label">Нужно произвести, м³</span>';
                    out += '<input type="number" step="any" min="0" class="beton-target-input" placeholder="например 125" aria-label="Целевой объём бетона м³" /></div>';
                    out += '<button type="button" class="beton-target-btn">Считать докупку по остаткам</button>';
                    out += '<div class="beton-target-out" hidden="hidden"></div>';
                    out += '</div>';
                    out += '</details>';
                }
                out += '</div>';
                out += '<div class="chart-preview-grid">';
                out += '<div class="chart-preview-card chart-preview-span"><div class="chart-preview-cap">Цены по сценариям</div><div class="chart-preview-canvas tall"><canvas id="betonPreviewPrice"></canvas></div></div>';
                out += '<div class="chart-preview-card"><div class="chart-preview-cap">Объёмы, м³</div><div class="chart-preview-canvas"><canvas id="betonPreviewVol"></canvas></div></div>';
                out += '<div class="chart-preview-card danger"><div class="chart-preview-cap">Дефицит</div><div class="chart-preview-canvas"><canvas id="betonPreviewDeficit"></canvas></div></div>';
                out += '</div>';
                out += '<div class="chart-preview-separate-block">';
                out += '<div class="chart-preview-card chart-preview-span">';
                out += '<div class="chart-preview-cap">Цена и объём по маркам</div>';
                out += '<div class="chart-preview-sub">Топ-12 по объёму: столбцы — max м³, красная линия — ₽/м³ (без доставки без НДС).</div>';
                out += '<div class="chart-preview-canvas tall"><canvas id="betonPreviewPriceVolume"></canvas></div>';
                out += '</div></div>';
                out += '</div>';
                return out;
            }
            function buildJbiAnalyticsHtml(items) {
                if (!items || !items.length) return '';
                var totalUnits = 0;
                var sumMoney = 0;
                var maxU = 0;
                for (var i = 0; i < items.length; i++) {
                    var u = numberOrZero(items[i].max_units);
                    totalUnits += u;
                    maxU = Math.max(maxU, u);
                    sumMoney += numberOrZero(items[i].total_price);
                }
                var crit = 0;
                var warn = 0;
                var ok = 0;
                for (var j = 0; j < items.length; j++) {
                    var sc = deficitScore(numberOrZero(items[j].max_units), maxU);
                    if (sc >= 70) crit++;
                    else if (sc >= 40) warn++;
                    else ok++;
                }
                var pLo = null;
                var pHi = null;
                for (var a = 0; a < items.length; a++) {
                    var p = numberOrZero(items[a].unit_price);
                    if (p <= 0) continue;
                    if (pLo === null || p < pLo) pLo = p;
                    if (pHi === null || p > pHi) pHi = p;
                }
                var lead = topItemsBy(items, 'max_units', 1)[0];
                var leadName = lead ? escapeHtml(shortChartLabel(lead.name || '', 30)) : '—';
                var leadU = lead ? String(Math.floor(numberOrZero(lead.max_units))) : '—';
                var leadBn = lead ? pickBottleneck(lead) : null;
                var leadLim = leadBn && leadBn.material ? escapeHtml(shortChartLabel(leadBn.material, 36)) : '—';
                var priceRange = (pLo !== null && pHi !== null) ? (formatNumber(pLo, 2) + ' – ' + formatNumber(pHi, 2) + ' ₽/шт') : '—';
                var out = '';
                out += '<div class="chart-preview">';
                out += '<div class="chart-preview-head">';
                out += '<div class="chart-preview-title">Аналитика по загруженному файлу (ЖБИ)</div>';
                out += '<div class="chart-preview-hint">Показатели по текущему расчёту. Дефицит — отставание выпуска изделия от лучшего по остаткам в этом файле.</div>';
                out += '<div class="chart-preview-hint-tools">Масштаб: колёсико. Сдвиг: перетаскивание. Сброс: двойной щелчок по графику.</div>';
                out += '</div>';
                out += '<div class="chart-stats">';
                out += '<div class="chart-stat"><div class="chart-stat-label">Сумма max шт</div><div class="chart-stat-value">' + String(Math.floor(totalUnits)) + ' шт</div><div class="chart-stat-note">' + items.length + ' изделий · max одного: ' + String(Math.floor(maxU)) + ' шт</div></div>';
                out += '<div class="chart-stat"><div class="chart-stat-label">Лидер</div><div class="chart-stat-value">' + leadName + '</div><div class="chart-stat-note">' + leadU + ' шт · лимит: ' + leadLim + '</div></div>';
                out += '<div class="chart-stat"><div class="chart-stat-label">Сумма ₽ (таблица)</div><div class="chart-stat-value">' + formatNumber(sumMoney, 2) + ' ₽</div><div class="chart-stat-note">Σ (цена × max шт)</div></div>';
                out += '<div class="chart-stat chart-stat-risk"><div class="chart-stat-label">Складской риск</div><div class="chart-stat-value">' + crit + ' · ' + warn + ' · ' + ok + '</div><div class="chart-stat-note">критично · внимание · норма</div></div>';
                out += '</div>';
                out += '<div class="chart-def-legend"><span class="chart-lg sw ok"></span> дефицит &lt;40% &nbsp; <span class="chart-lg sw mid"></span> 40–70% &nbsp; <span class="chart-lg sw bad"></span> ≥70% &nbsp;· цены: ' + priceRange + '</div>';
                out += '<div class="chart-preview-grid">';
                out += '<div class="chart-preview-card"><div class="chart-preview-cap">Max изделий, шт</div><div class="chart-preview-sub">До 12 позиций с наибольшим выпуском.</div><div class="chart-preview-canvas"><canvas id="jbiPreviewVol"></canvas></div></div>';
                out += '<div class="chart-preview-card"><div class="chart-preview-cap">Цена за 1 шт</div><div class="chart-preview-sub">Те же изделия, что и слева.</div><div class="chart-preview-canvas"><canvas id="jbiPreviewPrice"></canvas></div></div>';
                out += '<div class="chart-preview-card danger chart-preview-span"><div class="chart-preview-cap">Индекс дефицита</div><div class="chart-preview-sub">Топ проблемных относительно лидера; в подсказке — лимитирующий ресурс.</div><div class="chart-preview-canvas"><canvas id="jbiPreviewDeficit"></canvas></div></div>';
                out += '</div>';
                out += '<div class="chart-preview-foot">Источник: текущий Excel и профиль ЖБИ. Временной динамики нет.</div>';
                out += '</div>';
                return out;
            }
            function initBetonPreviewCharts(items) {
                if (typeof Chart === 'undefined' || !items || !items.length) return;
                destroyPreviewCharts();
                var elP = document.getElementById('betonPreviewPrice');
                var elV = document.getElementById('betonPreviewVol');
                var elD = document.getElementById('betonPreviewDeficit');
                if (!elP || !elV || !elD) return;
                var sortedByVolume = topItemsBy(items, 'max_m3', 12);
                var labels = sortedByVolume.map(function(it) { return shortChartLabel(it.name || '', 26); });
                var keys = ['no_delivery_no_vat', 'no_delivery_vat_22', 'pickup_no_vat', 'pickup_vat_22'];
                var keyLabels = ['Без доставки без НДС', 'С НДС 22%', 'Самовывоз без НДС', 'Самовывоз НДС 22%'];
                var linePalette = [
                    'rgb(37, 99, 235)',
                    'rgb(8, 145, 178)',
                    'rgb(217, 119, 6)',
                    'rgb(124, 58, 237)',
                    'rgb(22, 163, 74)',
                    'rgb(220, 38, 38)',
                    'rgb(15, 118, 110)',
                    'rgb(180, 83, 9)'
                ];
                Chart.defaults.font.family = "'Segoe UI', system-ui, sans-serif";
                Chart.defaults.color = '#475569';
                var priceItems = topItemsBy(items, 'max_m3', 8);
                var priceDatasets = [];
                for (var pi = 0; pi < priceItems.length; pi++) {
                    var priceItem = priceItems[pi];
                    var series = [];
                    for (var ki = 0; ki < keys.length; ki++) {
                        series.push(numberOrZero((priceItem.unit_prices || {})[keys[ki]]));
                    }
                    priceDatasets.push({
                        label: shortChartLabel(priceItem.name || '', 22),
                        data: series,
                        borderColor: linePalette[pi % linePalette.length],
                        backgroundColor: linePalette[pi % linePalette.length],
                        tension: 0.28,
                        pointRadius: 3,
                        pointHoverRadius: 5,
                        borderWidth: 2
                    });
                }
                var ch1 = new Chart(elP, {
                    type: 'line',
                    data: { labels: keyLabels, datasets: priceDatasets },
                    options: {
                        responsive: true,
                        maintainAspectRatio: false,
                        interaction: { mode: 'index', intersect: false },
                        plugins: withZoomPlugins({
                            legend: { position: 'bottom', labels: { boxWidth: 10, font: { size: 10 }, padding: 10 } },
                            tooltip: {
                                callbacks: {
                                    title: function(tooltipItems) {
                                        if (!tooltipItems || !tooltipItems.length) return '';
                                        return 'Сценарий: ' + keyLabels[tooltipItems[0].dataIndex];
                                    },
                                    label: function(ctx) {
                                        return ctx.dataset.label + ': ' + formatNumber(ctx.parsed.y, 2) + ' ₽/м³';
                                    },
                                    afterBody: function(tooltipItems) {
                                        if (!tooltipItems || !tooltipItems.length) return '';
                                        var seen = {};
                                        var lines = ['Макс. объём и лимит по марке:'];
                                        for (var t = 0; t < tooltipItems.length; t++) {
                                            var dsIx = tooltipItems[t].datasetIndex;
                                            if (seen[dsIx]) continue;
                                            seen[dsIx] = true;
                                            var it = priceItems[dsIx];
                                            if (!it) continue;
                                            var bn = pickBottleneck(it);
                                            var tail = formatNumber(numberOrZero(it.max_m3), 3) + ' м³';
                                            if (bn && bn.material) tail += ' · ' + bn.material;
                                            lines.push('• ' + shortChartLabel(it.name || '', 32) + ': ' + tail);
                                        }
                                        return lines.length > 1 ? lines : '';
                                    }
                                }
                            }
                        }),
                        scales: {
                            x: { ticks: { maxRotation: 0, autoSkip: false } },
                            y: { beginAtZero: true, title: { display: true, text: '₽ / м³' } }
                        }
                    }
                });
                __previewChartInstances.push(ch1);
                bindChartInteractions(elP, ch1);
                var vols = sortedByVolume.map(function(it) { return numberOrZero(it.max_m3); });
                var ch2 = new Chart(elV, {
                    type: 'bar',
                    data: {
                        labels: labels,
                        datasets: [{
                            label: 'Макс. объём, м³',
                            data: vols,
                            backgroundColor: 'rgba(59, 130, 246, 0.75)',
                            borderColor: 'rgb(37, 99, 235)',
                            borderWidth: 1,
                            borderRadius: 6
                        }]
                    },
                    options: {
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: withZoomPlugins({
                            legend: { display: false },
                            tooltip: {
                                callbacks: {
                                    label: function(ctx) {
                                        return 'Объём: ' + formatNumber(ctx.parsed.y, 3) + ' м³';
                                    },
                                    afterBody: function(tooltipItems) {
                                        if (!tooltipItems || !tooltipItems.length) return '';
                                        var ix = tooltipItems[0].dataIndex;
                                        var it = sortedByVolume[ix];
                                        if (!it) return '';
                                        var bn = pickBottleneck(it);
                                        return bn && bn.material ? 'Лимит: ' + bn.material : '';
                                    }
                                }
                            }
                        }),
                        scales: {
                            x: { ticks: { maxRotation: 45, autoSkip: true } },
                            y: { beginAtZero: true, title: { display: true, text: 'м³' } }
                        }
                    }
                });
                __previewChartInstances.push(ch2);
                bindChartInteractions(elV, ch2);
                var maxM3 = 0;
                for (var mi = 0; mi < items.length; mi++) {
                    maxM3 = Math.max(maxM3, numberOrZero(items[mi].max_m3));
                }
                var deficitItems = items.slice().sort(function(a, b) {
                    return deficitScore(numberOrZero(b.max_m3), maxM3) - deficitScore(numberOrZero(a.max_m3), maxM3);
                }).slice(0, 12);
                var deficitLabels = deficitItems.map(function(it) { return shortChartLabel(it.name || '', 26); });
                var deficitValues = deficitItems.map(function(it) {
                    return Math.round(deficitScore(numberOrZero(it.max_m3), maxM3));
                });
                var deficitColors = deficitValues.map(deficitColor);
                var ch3 = new Chart(elD, {
                    type: 'bar',
                    data: {
                        labels: deficitLabels,
                        datasets: [{
                            label: 'Уровень дефицита',
                            data: deficitValues,
                            backgroundColor: deficitColors,
                            borderColor: 'rgba(51, 65, 85, 0.22)',
                            borderWidth: 1,
                            borderRadius: 6
                        }]
                    },
                    options: {
                        responsive: true,
                        maintainAspectRatio: false,
                        indexAxis: 'y',
                        plugins: withZoomPlugins({
                            legend: { display: false },
                            tooltip: {
                                callbacks: {
                                    label: function(ctx) {
                                        return 'Дефицит: ' + ctx.parsed.x + '%';
                                    },
                                    afterBody: function(ctx) {
                                        if (!ctx || !ctx.length) return '';
                                        var ix = ctx[0].dataIndex;
                                        var bottleneck = pickBottleneck(deficitItems[ix]);
                                        return bottleneck && bottleneck.material ? 'Лимит: ' + bottleneck.material : '';
                                    }
                                }
                            }
                        }),
                        scales: {
                            x: { min: 0, max: 100, title: { display: true, text: '% дефицита' } },
                            y: { ticks: { autoSkip: false } }
                        }
                    }
                });
                __previewChartInstances.push(ch3);
                bindChartInteractions(elD, ch3);
                var elPV = document.getElementById('betonPreviewPriceVolume');
                if (elPV) {
                    var comboPrices = sortedByVolume.map(function(it) {
                        return numberOrZero((it.unit_prices || {}).no_delivery_no_vat);
                    });
                    var chPv = new Chart(elPV, {
                        type: 'bar',
                        data: {
                            labels: labels,
                            datasets: [
                                {
                                    type: 'bar',
                                    label: 'Объём, м³',
                                    data: vols,
                                    yAxisID: 'y',
                                    order: 0,
                                    backgroundColor: 'rgba(59, 130, 246, 0.55)',
                                    borderColor: 'rgb(37, 99, 235)',
                                    borderWidth: 1,
                                    borderRadius: 5
                                },
                                {
                                    type: 'line',
                                    label: 'Цена ₽/м³ (без доставки без НДС)',
                                    data: comboPrices,
                                    yAxisID: 'y1',
                                    order: 1,
                                    borderColor: 'rgb(220, 38, 38)',
                                    backgroundColor: 'rgba(220, 38, 38, 0.06)',
                                    borderWidth: 2.5,
                                    tension: 0.22,
                                    pointRadius: 3,
                                    pointHoverRadius: 5,
                                    spanGaps: true
                                }
                            ]
                        },
                        options: {
                            responsive: true,
                            maintainAspectRatio: false,
                            interaction: { mode: 'index', intersect: false },
                            plugins: withZoomPlugins({
                                legend: { position: 'bottom', labels: { boxWidth: 10, font: { size: 10 }, padding: 8 } },
                                tooltip: {
                                    callbacks: {
                                        afterBody: function(tooltipItems) {
                                            if (!tooltipItems || !tooltipItems.length) return '';
                                            var ix = tooltipItems[0].dataIndex;
                                            var it = sortedByVolume[ix];
                                            if (!it) return '';
                                            var bn = pickBottleneck(it);
                                            return bn && bn.material ? 'Лимит: ' + bn.material : '';
                                        }
                                    }
                                }
                            }),
                            scales: {
                                x: { ticks: { maxRotation: 45, autoSkip: true } },
                                y: {
                                    type: 'linear',
                                    position: 'left',
                                    beginAtZero: true,
                                    title: { display: true, text: 'м³' }
                                },
                                y1: {
                                    type: 'linear',
                                    position: 'right',
                                    beginAtZero: true,
                                    title: { display: true, text: '₽/м³' },
                                    grid: { drawOnChartArea: false }
                                }
                            }
                        }
                    });
                    __previewChartInstances.push(chPv);
                    bindChartInteractions(elPV, chPv);
                }
            }
            function initJbiPreviewCharts(items) {
                if (typeof Chart === 'undefined' || !items || !items.length) return;
                destroyPreviewCharts();
                var elP = document.getElementById('jbiPreviewPrice');
                var elV = document.getElementById('jbiPreviewVol');
                var elD = document.getElementById('jbiPreviewDeficit');
                if (!elP || !elV || !elD) return;
                var sortedByUnits = topItemsBy(items, 'max_units', 12);
                var labels = sortedByUnits.map(function(it) { return shortChartLabel(it.name || '', 26); });
                Chart.defaults.font.family = "'Segoe UI', system-ui, sans-serif";
                Chart.defaults.color = '#475569';
                var prices = sortedByUnits.map(function(it) { return numberOrZero(it.unit_price); });
                var ch1 = new Chart(elP, {
                    type: 'bar',
                    data: {
                        labels: labels,
                        datasets: [{
                            label: 'Цена за 1 шт',
                            data: prices,
                            backgroundColor: 'rgba(14, 116, 144, 0.78)',
                            borderColor: 'rgb(14, 116, 144)',
                            borderWidth: 1,
                            borderRadius: 6
                        }]
                    },
                    options: {
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: withZoomPlugins({
                            legend: { display: false },
                            tooltip: {
                                callbacks: {
                                    label: function(ctx) {
                                        return 'Цена: ' + formatNumber(ctx.parsed.y, 2) + ' ₽/шт';
                                    },
                                    afterBody: function(tooltipItems) {
                                        if (!tooltipItems || !tooltipItems.length) return '';
                                        var ix = tooltipItems[0].dataIndex;
                                        var it = sortedByUnits[ix];
                                        if (!it) return '';
                                        var bn = pickBottleneck(it);
                                        var lines = ['Макс. выпуск: ' + formatNumber(numberOrZero(it.max_units), 0) + ' шт'];
                                        if (bn && bn.material) lines.push('Лимит: ' + bn.material);
                                        return lines;
                                    }
                                }
                            }
                        }),
                        scales: {
                            x: { ticks: { maxRotation: 45, autoSkip: true } },
                            y: { beginAtZero: true, title: { display: true, text: '₽' } }
                        }
                    }
                });
                __previewChartInstances.push(ch1);
                bindChartInteractions(elP, ch1);
                var units = sortedByUnits.map(function(it) { return numberOrZero(it.max_units); });
                var ch2 = new Chart(elV, {
                    type: 'bar',
                    data: {
                        labels: labels,
                        datasets: [{
                            label: 'Макс. шт',
                            data: units,
                            backgroundColor: 'rgba(37, 99, 235, 0.75)',
                            borderColor: 'rgb(37, 99, 235)',
                            borderWidth: 1,
                            borderRadius: 6
                        }]
                    },
                    options: {
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: withZoomPlugins({
                            legend: { display: false },
                            tooltip: {
                                callbacks: {
                                    label: function(ctx) {
                                        return 'Выпуск: ' + formatNumber(ctx.parsed.y, 0) + ' шт';
                                    },
                                    afterBody: function(tooltipItems) {
                                        if (!tooltipItems || !tooltipItems.length) return '';
                                        var ix = tooltipItems[0].dataIndex;
                                        var it = sortedByUnits[ix];
                                        if (!it) return '';
                                        var lines = ['Цена: ' + formatNumber(numberOrZero(it.unit_price), 2) + ' ₽/шт'];
                                        var bn = pickBottleneck(it);
                                        if (bn && bn.material) lines.push('Лимит: ' + bn.material);
                                        return lines;
                                    }
                                }
                            }
                        }),
                        scales: {
                            x: { ticks: { maxRotation: 45, autoSkip: true } },
                            y: { beginAtZero: true, title: { display: true, text: 'шт' } }
                        }
                    }
                });
                __previewChartInstances.push(ch2);
                bindChartInteractions(elV, ch2);
                var maxUnits = 0;
                for (var ui = 0; ui < items.length; ui++) {
                    maxUnits = Math.max(maxUnits, numberOrZero(items[ui].max_units));
                }
                var deficitItems = items.slice().sort(function(a, b) {
                    return deficitScore(numberOrZero(b.max_units), maxUnits) - deficitScore(numberOrZero(a.max_units), maxUnits);
                }).slice(0, 12);
                var deficitLabels = deficitItems.map(function(it) { return shortChartLabel(it.name || '', 26); });
                var deficitValues = deficitItems.map(function(it) {
                    return Math.round(deficitScore(numberOrZero(it.max_units), maxUnits));
                });
                var ch3 = new Chart(elD, {
                    type: 'bar',
                    data: {
                        labels: deficitLabels,
                        datasets: [{
                            label: 'Уровень дефицита',
                            data: deficitValues,
                            backgroundColor: deficitValues.map(deficitColor),
                            borderColor: 'rgba(51, 65, 85, 0.22)',
                            borderWidth: 1,
                            borderRadius: 6
                        }]
                    },
                    options: {
                        responsive: true,
                        maintainAspectRatio: false,
                        indexAxis: 'y',
                        plugins: withZoomPlugins({
                            legend: { display: false },
                            tooltip: {
                                callbacks: {
                                    label: function(ctx) {
                                        return 'Дефицит: ' + ctx.parsed.x + '%';
                                    },
                                    afterBody: function(ctx) {
                                        if (!ctx || !ctx.length) return '';
                                        var ix = ctx[0].dataIndex;
                                        var bottleneck = pickBottleneck(deficitItems[ix]);
                                        return bottleneck && bottleneck.material ? 'Лимит: ' + bottleneck.material : '';
                                    }
                                }
                            }
                        }),
                        scales: {
                            x: { min: 0, max: 100, title: { display: true, text: '% дефицита' } },
                            y: { ticks: { autoSkip: false } }
                        }
                    }
                });
                __previewChartInstances.push(ch3);
                bindChartInteractions(elD, ch3);
            }

            if (!window.__betonTargetCalcBound) {
                window.__betonTargetCalcBound = true;
                document.addEventListener('click', function(evBetonCalc) {
                    var btn = evBetonCalc.target && evBetonCalc.target.closest ? evBetonCalc.target.closest('.beton-target-btn') : null;
                    if (!btn) return;
                    var det = btn.closest('.beton-def-details');
                    if (!det) return;
                    var inp = det.querySelector('.beton-target-input');
                    var outB = det.querySelector('.beton-target-out');
                    if (!inp || !outB) return;
                    var b64 = det.getAttribute('data-mats-b64') || '';
                    var mats = [];
                    try {
                        if (b64 && typeof atob !== 'undefined') {
                            mats = JSON.parse(decodeURIComponent(escape(atob(b64))));
                        }
                    } catch (eParseMats) { mats = []; }
                    var rawVal = String(inp.value || '').trim().replace(',', '.');
                    var target = rawVal === '' ? NaN : Number(rawVal);
                    if (!isFinite(target) || target <= 0) {
                        outB.innerHTML = '<span class="beton-target-warn">Введите целевой объём больше 0</span>';
                        outB.hidden = false;
                        return;
                    }
                    var lines = [];
                    var hasShort = false;
                    for (var ci = 0; ci < mats.length; ci++) {
                        var L = mats[ci];
                        var need = target * numberOrZero(L.required_per_unit);
                        var av = numberOrZero(L.available);
                        var shortAmt = need - av;
                        if (shortAmt > 1e-9) {
                            hasShort = true;
                            lines.push('<li><span class="beton-mat-name">' + escapeHtml(String(L.material || '')) + '</span><span class="beton-extra-qty">+ ' + formatNumber(shortAmt, 3) + '</span></li>');
                        }
                    }
                    if (!mats.length) {
                        outB.innerHTML = '<span class="beton-target-warn">Нет данных рецепта для расчёта</span>';
                    } else if (!hasShort) {
                        outB.innerHTML = '<p class="beton-target-ok">На <strong>' + formatNumber(target, 3) + ' м³</strong> по всем строкам рецепта текущих остатков из файла хватает (докупка не нужна).</p>';
                    } else {
                        outB.innerHTML = '<div class="beton-extra-head">Докупить к цели ' + formatNumber(target, 3) + ' м³:</div><ul class="beton-extra-list">' + lines.join('') + '</ul>';
                    }
                    outB.hidden = false;
                });
            }

            // основная форма расчета: отдельные действия "Посчитать" и "Скачать"
            if (calcForm && window.fetch && resultBox && calcOnlyBtn && downloadBtn) {
                function runBetonCalculation(shouldDownload) {
                    var fileInput = document.getElementById('file');
                    if (!fileInput || !fileInput.files || !fileInput.files[0]) {
                        alert('Выберите файл .xlsx');
                        return;
                    }
                    calcOnlyBtn.disabled = true;
                    downloadBtn.disabled = true;
                    calcOnlyBtn.textContent = shouldDownload ? 'Посчитать' : 'Считаем...';
                    downloadBtn.textContent = shouldDownload ? 'Скачиваем...' : 'Скачать';
                    resultBox.classList.remove('result-ok');
                    resultBox.classList.remove('result-empty');
                    resultBox.classList.remove('has-result');
                    resultBox.innerHTML = '<div class="result-title">Результат расчета</div><div class="result-meta">Выполняется расчет, подождите...</div>';

                    var fd = new FormData(calcForm);
                    fd.set('mode', shouldDownload ? 'excel' : 'summary');
                    fd.set('scope', 'beton');
                    fd.set('profile_name', '__base__');

                    function renderBetonSummary(result) {
                            var items = result.items || [];

                            var html = '<div class="result-title">Результат расчета</div>';

                            function fmtVolume(v) {
                                return formatNumber(v, 3);
                            }
                            function fmtMoney(v) {
                                return v != null && !isNaN(v) ? formatNumber(v, 2) + ' ₽' : '—';
                            }
                            function formatLimiterText(limiters) {
                                if (!limiters || !limiters.length) return '';
                                var names = [];
                                for (var li = 0; li < limiters.length; li++) {
                                    if (limiters[li] && limiters[li].material) names.push(limiters[li].material);
                                }
                                if (!names.length) return '';
                                return (names.length > 1 ? 'Ограничивают: ' : 'Ограничивает: ') + names.join(', ');
                            }
                            function getMaxIndex(sourceItems, key) {
                                var bestIdx = -1;
                                var bestVal = -1;
                                for (var ii = 0; ii < sourceItems.length; ii++) {
                                    var amounts = sourceItems[ii].amounts || {};
                                    var value = amounts[key];
                                    if (value != null && !isNaN(value) && value > bestVal) {
                                        bestVal = value;
                                        bestIdx = ii;
                                    }
                                }
                                return bestIdx;
                            }
                            function buildTable(title, colA, colB, maxKey, labelA, labelB) {
                                var maxIdx = getMaxIndex(items, maxKey);
                                var out = '<div class="result-table-card">';
                                out += '<div class="result-section-title">' + escapeHtml(title) + '</div>';
                                out += '<div class="result-section-subtitle">Объем и цены по каждому виду бетона</div>';
                                out += '<div class="result-table-wrap"><table class="result-table">';
                                out += '<thead><tr><th>Наименование бетона</th><th class="result-num">Объем, м³</th><th class="result-num">' + escapeHtml(labelA) + '</th><th class="result-num">' + escapeHtml(labelB) + '</th></tr></thead><tbody>';
                                for (var iii = 0; iii < items.length; iii++) {
                                    var item = items[iii];
                                    var amounts = item.amounts || {};
                                    var limiterText = Number(item.max_m3 || 0) === 0 ? formatLimiterText(item.limiters || []) : '';
                                    var isMax = iii === maxIdx;
                                    out += '<tr' + (isMax ? ' class="row-max"' : '') + '>';
                                    out += '<td><span class="result-name">' + escapeHtml(item.name || '') + '</span>' + (isMax ? '<span class="result-badge">Макс. цена</span>' : '') + (limiterText ? '<div class="result-limiter">' + escapeHtml(limiterText) + '</div>' : '') + '</td>';
                                    out += '<td class="result-num">' + fmtVolume(item.max_m3) + '</td>';
                                    out += '<td class="result-num">' + fmtMoney(amounts[colA]) + '</td>';
                                    out += '<td class="result-num">' + fmtMoney(amounts[colB]) + '</td>';
                                    out += '</tr>';
                                }
                                out += '</tbody></table></div></div>';
                                return out;
                            }

                            if (items.length) {
                                html += '<div class="result-tables">';
                                html += buildTable(
                                    'Для организации А',
                                    'no_delivery_no_vat',
                                    'no_delivery_vat_22',
                                    'no_delivery_vat_22',
                                    'Без доставки без НДС',
                                    'Без доставки с НДС 22%'
                                );
                                html += buildTable(
                                    'Для иных организаций',
                                    'pickup_no_vat',
                                    'pickup_vat_22',
                                    'pickup_vat_22',
                                    'Самовывоз без НДС',
                                    'Самовывоз с НДС 22%'
                                );
                                html += '</div>';
                                html += buildBetonAnalyticsHtml(items);
                            } else {
                                html +=
                                    '<ul class="result-list"><li>Данные по бетонам отсутствуют. Проверьте исходный файл.</li></ul>';
                            }

                            resultBox.classList.add('result-ok');
                            resultBox.classList.add('has-result');
                            destroyPreviewCharts();
                            resultBox.innerHTML = html;
                            if (items.length) {
                                requestAnimationFrame(function() { initBetonPreviewCharts(items); });
                            }

                    }

                    function doDownload(jobId) {
                        return fetch('/upload/file/' + encodeURIComponent(jobId)).then(function(res) {
                            if (!res.ok) throw new Error('Ошибка загрузки файла');
                            return res.blob().then(function(blob) {
                                var url = window.URL.createObjectURL(blob);
                                var a = document.createElement('a');
                                a.href = url;
                                a.download = 'raschet_po_ostatkam.xlsx';
                                document.body.appendChild(a);
                                a.click();
                                setTimeout(function() {
                                    document.body.removeChild(a);
                                    window.URL.revokeObjectURL(url);
                                }, 0);
                            });
                        });
                    }

                    function pollResult(jobId) {
                        return new Promise(function(resolve, reject) {
                            var iv = setInterval(function() {
                                fetch('/upload/result/' + encodeURIComponent(jobId))
                                    .then(function(r) { return r.json(); })
                                    .then(function(data) {
                                        if (data.status === 'ready') {
                                            clearInterval(iv);
                                            renderBetonSummary(data.summary);
                                            if (shouldDownload && data.has_excel) {
                                                doDownload(jobId).then(resolve).catch(reject);
                                            } else {
                                                resolve();
                                            }
                                        } else if (data.status === 'failed') {
                                            clearInterval(iv);
                                            reject(new Error(data.error || 'Ошибка обработки'));
                                        }
                                    })
                                    .catch(function(err) {
                                        clearInterval(iv);
                                        reject(err);
                                    });
                            }, 500);
                        });
                    }

                    fetch('/upload', { method: 'POST', body: fd })
                        .then(function(res) {
                            if (!res.ok) {
                                return res.text().then(function(t) { throw new Error(t || 'Ошибка сервера'); });
                            }
                            var ct = (res.headers.get('content-type') || '');
                            if (ct.indexOf('json') >= 0) {
                                return res.json();
                            }
                            return res.blob().then(function(blob) {
                                var url = window.URL.createObjectURL(blob);
                                var a = document.createElement('a');
                                a.href = url;
                                a.download = 'raschet_po_ostatkam.xlsx';
                                document.body.appendChild(a);
                                a.click();
                                setTimeout(function() {
                                    document.body.removeChild(a);
                                    window.URL.revokeObjectURL(url);
                                }, 0);
                                resultBox.classList.add('result-ok');
                                resultBox.classList.add('has-result');
                                resultBox.innerHTML = '<div class="result-title">Результат расчета</div><div class="result-meta">Файл скачан.</div>';
                                return null;
                            });
                        })
                        .then(function(result) {
                            if (!result) return;
                            if (result.job_id) {
                                return pollResult(result.job_id);
                            }
                            renderBetonSummary(result);
                        })
                        .catch(function(err) {
                            resultBox.classList.remove('result-ok');
                            resultBox.classList.remove('has-result');
                            resultBox.innerHTML =
                                '<div class="result-title">Ошибка расчета</div><div class="result-meta">' +
                                escapeHtml(err && err.message ? err.message : String(err)) +
                                '</div>';
                        })
                        .finally(function() {
                            calcOnlyBtn.disabled = false;
                            downloadBtn.disabled = false;
                            calcOnlyBtn.textContent = 'Посчитать';
                            downloadBtn.textContent = 'Скачать';
                        });
                }

                calcOnlyBtn.addEventListener('click', function() {
                    runBetonCalculation(false);
                });
                downloadBtn.addEventListener('click', function() {
                    runBetonCalculation(true);
                });
            }

            if (jbiForm && resultBox && jbiCalcOnlyBtn && jbiDownloadBtn) {
                function runJbiCalculation(shouldDownload) {
                    var jbiFileInput = document.getElementById('jbiFile');
                    if (!jbiFileInput || !jbiFileInput.files || !jbiFileInput.files[0]) {
                        alert('Выберите файл .xlsx');
                        return;
                    }
                    jbiCalcOnlyBtn.disabled = true;
                    jbiDownloadBtn.disabled = true;
                    jbiCalcOnlyBtn.textContent = shouldDownload ? 'Посчитать' : 'Считаем...';
                    jbiDownloadBtn.textContent = shouldDownload ? 'Скачиваем...' : 'Скачать';
                    resultBox.classList.remove('result-ok');
                    resultBox.classList.remove('result-empty');
                    resultBox.classList.remove('has-result');
                    resultBox.innerHTML = '<div class="result-title">Результат расчета</div><div class="result-meta">Выполняется расчет ЖБИ, подождите...</div>';

                    var fdJbi = new FormData(jbiForm);
                    fdJbi.set('mode', shouldDownload ? 'excel' : 'summary');
                    fdJbi.set('scope', 'jbi');
                    fdJbi.set('profile_name', '__base__');

                    function renderJbiSummary(summary) {
                            var items = summary.items || [];
                            var html = '<div class="result-title">Результат расчета</div>';
                            function fmtMoney(v) {
                                return v != null && !isNaN(v) ? formatNumber(v, 2) + ' ₽' : '—';
                            }
                            function formatLimiterText(limiters) {
                                if (!limiters || !limiters.length) return '';
                                var names = [];
                                for (var li = 0; li < limiters.length; li++) {
                                    if (limiters[li] && limiters[li].material) names.push(limiters[li].material);
                                }
                                if (!names.length) return '';
                                return (names.length > 1 ? 'Ограничивают: ' : 'Ограничивает: ') + names.join(', ');
                            }
                            if (items.length) {
                                html += '<div class="result-table-card">';
                                html += '<div class="result-section-title">Расчет ЖБИ</div>';
                                html += '<div class="result-section-subtitle">Максимум изделий и итоговая стоимость</div>';
                                html += '<div class="result-table-wrap"><table class="result-table">';
                                html += '<thead><tr><th>Наименование изделия</th><th class="result-num">Максимум, шт</th><th class="result-num">Цена за 1 шт</th><th class="result-num">Общая цена</th></tr></thead><tbody>';
                                for (var i = 0; i < items.length; i++) {
                                    var limiterText = Number(items[i].max_units || 0) === 0 ? formatLimiterText(items[i].limiters || []) : '';
                                    html += '<tr><td><span class="result-name">' + escapeHtml(items[i].name || '') + '</span>' + (limiterText ? '<div class="result-limiter">' + escapeHtml(limiterText) + '</div>' : '') + '</td><td class="result-num">' + String(items[i].max_units != null ? items[i].max_units : 0) + '</td><td class="result-num">' + fmtMoney(items[i].unit_price) + '</td><td class="result-num">' + fmtMoney(items[i].total_price) + '</td></tr>';
                                }
                                html += '</tbody></table></div></div>';
                                html += buildJbiAnalyticsHtml(items);
                            } else {
                                html += '<div class="result-meta">Данные по ЖБИ отсутствуют.</div>';
                            }
                            resultBox.classList.add('result-ok');
                            resultBox.classList.add('has-result');
                            destroyPreviewCharts();
                            resultBox.innerHTML = html;
                            if (items.length) {
                                requestAnimationFrame(function() { initJbiPreviewCharts(items); });
                            }
                    }
                    function doDownloadJbi(jobId) {
                        return fetch('/upload/file/' + encodeURIComponent(jobId)).then(function(res) {
                            if (!res.ok) throw new Error('Ошибка загрузки файла');
                            return res.blob().then(function(blob) {
                                var url = window.URL.createObjectURL(blob);
                                var a = document.createElement('a');
                                a.href = url;
                                a.download = 'raschet_zhb.xlsx';
                                document.body.appendChild(a);
                                a.click();
                                setTimeout(function() {
                                    document.body.removeChild(a);
                                    window.URL.revokeObjectURL(url);
                                }, 0);
                            });
                        });
                    }

                    function pollJbiResult(jobId) {
                        return new Promise(function(resolve, reject) {
                            var iv = setInterval(function() {
                                fetch('/upload/result/' + encodeURIComponent(jobId))
                                    .then(function(r) { return r.json(); })
                                    .then(function(data) {
                                        if (data.status === 'ready') {
                                            clearInterval(iv);
                                            renderJbiSummary(data.summary);
                                            if (shouldDownload && data.has_excel) {
                                                doDownloadJbi(jobId).then(resolve).catch(reject);
                                            } else {
                                                resolve();
                                            }
                                        } else if (data.status === 'failed') {
                                            clearInterval(iv);
                                            reject(new Error(data.error || 'Ошибка обработки'));
                                        }
                                    })
                                    .catch(function(err) {
                                        clearInterval(iv);
                                        reject(err);
                                    });
                            }, 500);
                        });
                    }
                    fetch('/upload', { method: 'POST', body: fdJbi })
                        .then(function(res) {
                            if (!res.ok) {
                                return res.text().then(function(t) { throw new Error(t || 'Ошибка расчета ЖБИ'); });
                            }
                            var ct = (res.headers.get('content-type') || '');
                            if (ct.indexOf('json') >= 0) {
                                return res.json();
                            }
                            return res.blob().then(function(blob) {
                                var url = window.URL.createObjectURL(blob);
                                var a = document.createElement('a');
                                a.href = url;
                                a.download = 'raschet_zhb.xlsx';
                                document.body.appendChild(a);
                                a.click();
                                setTimeout(function() {
                                    document.body.removeChild(a);
                                    window.URL.revokeObjectURL(url);
                                }, 0);
                                resultBox.classList.add('result-ok');
                                resultBox.classList.add('has-result');
                                resultBox.innerHTML = '<div class="result-title">Результат расчета</div><div class="result-meta">Файл скачан.</div>';
                                return null;
                            });
                        })
                        .then(function(result) {
                            if (!result) return;
                            if (result.job_id) {
                                return pollJbiResult(result.job_id);
                            }
                            renderJbiSummary(result);
                        })
                        .catch(function(err) {
                            resultBox.classList.remove('result-ok');
                            resultBox.classList.remove('has-result');
                            resultBox.innerHTML =
                                '<div class="result-title">Ошибка расчета</div><div class="result-meta">' +
                                escapeHtml(err && err.message ? err.message : String(err)) +
                                '</div>';
                        })
                        .finally(function() {
                            jbiCalcOnlyBtn.disabled = false;
                            jbiDownloadBtn.disabled = false;
                            jbiCalcOnlyBtn.textContent = 'Посчитать';
                            jbiDownloadBtn.textContent = 'Скачать';
                        });
                }

                jbiCalcOnlyBtn.addEventListener('click', function() {
                    runJbiCalculation(false);
                });
                jbiDownloadBtn.addEventListener('click', function() {
                    runJbiCalculation(true);
                });
            }
        });
        </script>
    </body>
    </html>
    """
    return HTMLResponse(content=html)


def _upload_sync(
    content: bytes,
    filename: str,
    mode: str,
    scope: str,
    selected_profile: Optional[str],
):
    """Синхронная обработка (fallback при недоступности очереди)."""
    direction = get_direction(scope)
    with tempfile.TemporaryDirectory() as tmpdir:
        input_path = Path(tmpdir) / (filename or "остатки.xlsx")
        input_path.write_bytes(content)
        materials = _load_materials(scope=scope, profile_name=selected_profile)
        concrete_materials = (
            _load_materials(scope=direction.concrete_source, profile_name=None)
            if direction.concrete_source
            else []
        )
        balances = extract_balances(str(input_path), materials)
        concrete_balances: dict[str, float] = {}
        if direction.concrete_source:
            try:
                concrete_balances = extract_balances(str(input_path), concrete_materials)
            except Exception:
                pass
        if direction.calc_type == "units":
            combined = {**balances, **concrete_balances}
            summary = _build_jbi_summary(combined, profile_name=selected_profile)
            if mode == "excel":
                excel_bytes = _build_jbi_excel(combined, profile_name=selected_profile)
                return {"summary": summary, "has_excel": True, "excel_bytes": excel_bytes}
            return {"summary": summary, "has_excel": False}
        summary = _build_summary(balances, scope=scope, profile_name=selected_profile)
        if mode == "excel":
            excel_bytes = _build_excel(balances, scope=scope, profile_name=selected_profile)
            return {"summary": summary, "has_excel": True, "excel_bytes": excel_bytes}
        return {"summary": summary, "has_excel": False}


@app.post("/upload")
async def upload(
    request: Request,
    file: UploadFile = File(...),
    website: str = Form(""),
    mode: str = Form("excel"),
    scope: str = Form("beton"),
    profile_name: str = Form("__base__"),
):
    if website:
        raise HTTPException(status_code=400, detail="Spam detected")

    scope = validate_scope(scope)
    selected_profile = None

    ip = _client_ip(request)
    if mode == "excel" and _is_rate_limited(ip):
        raise HTTPException(status_code=429, detail="Слишком много запросов, попробуйте позже.")

    if not file.filename or not file.filename.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Поддерживаются только файлы Excel .xlsx.")

    if not get_direction(scope).supports_excel and mode == "excel":
        raise HTTPException(status_code=400, detail="Excel для данного направления пока не реализован")

    content = await file.read()
    filename = file.filename or "остатки.xlsx"

    max_bytes = _max_upload_bytes()
    if len(content) > max_bytes:
        max_mb = max_bytes / (1024 * 1024)
        raise HTTPException(
            status_code=413,
            detail=f"Файл слишком большой (лимит {max_mb:g} МБ).",
        )

    use_queue = not os.environ.get("TESTING")
    if use_queue:
        try:
            from app.tasks import process_excel_task
            task = process_excel_task.delay(
                content, filename, mode, scope, profile_name
            )
            return JSONResponse(content={"job_id": task.id})
        except Exception as e:
            from celery.exceptions import OperationalError
            if not isinstance(e, (ImportError, OperationalError)):
                raise
    result = _upload_sync(content, filename, mode, scope, selected_profile)
    if result.get("has_excel") and result.get("excel_bytes"):
        return StreamingResponse(
            io.BytesIO(result["excel_bytes"]),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": 'attachment; filename="raschet_po_ostatkam.xlsx"'},
        )
    return JSONResponse(content=result["summary"])


@app.get("/upload/result/{job_id}")
async def upload_result(job_id: str):
    """Получить результат фоновой обработки."""
    try:
        from celery.result import AsyncResult
        from app.celery_app import app as celery_app
        ar = AsyncResult(job_id, app=celery_app)
        if ar.state == "PENDING":
            return JSONResponse(content={"status": "pending"})
        if ar.state == "SUCCESS":
            result = ar.result
            if isinstance(result, dict) and "summary" in result:
                return JSONResponse(content={
                    "status": "ready",
                    "summary": result["summary"],
                    "has_excel": result.get("has_excel", False),
                })
            return JSONResponse(content={"status": "ready", "summary": result})
        if ar.state == "FAILURE":
            return JSONResponse(
                status_code=500,
                content={"status": "failed", "error": str(ar.result) if ar.result else "Ошибка обработки"},
            )
    except (ImportError, Exception) as e:
        return JSONResponse(status_code=503, content={"status": "error", "error": str(e)})
    return JSONResponse(content={"status": "pending"})


@app.get("/upload/file/{job_id}")
async def upload_file(job_id: str):
    """Скачать Excel-файл по job_id."""
    from app.tasks import JOBS_DIR
    path = JOBS_DIR / f"{job_id}.xlsx"
    if not path.exists():
        raise HTTPException(status_code=404, detail="Файл не найден или устарел")
    return StreamingResponse(
        io.BytesIO(path.read_bytes()),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="raschet_po_ostatkam.xlsx"'},
    )


def _material_calculator_unit(scope: str) -> str:
    return "м³" if get_direction(scope).calc_type == "m3" else "шт"


@app.get("/api/material-calculator/recipes")
async def api_material_calculator_recipes(scope: str = "beton") -> Dict[str, Any]:
    scope = validate_scope(scope)
    recipes = _load_recipes(scope=scope)
    items = sorted(
        [
            {
                "name": r.name,
                "group": r.group or "",
                "calculable": _recipe_is_calculable(r),
            }
            for r in recipes
        ],
        key=lambda item: (item["group"].lower(), item["name"].lower()),
    )
    return {
        "scope": scope,
        "unit": _material_calculator_unit(scope),
        "recipes": items,
        "total": len(items),
    }


@app.get("/api/material-calculator")
async def api_material_calculator(
    scope: str = "beton",
    recipe: str = "",
    quantity: float = 1.0,
) -> Dict[str, Any]:
    scope = validate_scope(scope)
    recipe_name = recipe.strip()
    if not recipe_name:
        raise HTTPException(status_code=400, detail="Укажите позицию")
    if quantity <= 0:
        raise HTTPException(status_code=400, detail="Количество должно быть больше нуля")

    recipes = _load_recipes(scope=scope)
    found = next((item for item in recipes if item.name == recipe_name), None)
    if not found:
        raise HTTPException(status_code=404, detail="Позиция не найдена")
    if not _recipe_is_calculable(found):
        raise HTTPException(
            status_code=400,
            detail="У позиции нет состава с расходом материалов — заполните состав в конфигураторе",
        )

    materials_cfg = _load_materials(scope=scope)
    materials_raw = [
        {"name": item.name, "aliases": list(item.aliases)} for item in materials_cfg
    ]
    recipes_raw = _load_recipes_config(scope=scope)
    price_rows = _sync_prices_with_catalog(
        _load_price_rows(scope=scope), recipes_raw, materials_raw, scope
    )
    material_prices = _material_unit_prices_from_rows(
        price_rows, recipes_raw, materials_raw, scope
    )
    beton_recipes_by_name: Dict[str, Recipe] = {}
    if scope == "jbi":
        beton_recipes_by_name = {
            item.name: item for item in _load_recipes(scope="beton")
        }
        beton_materials_cfg = _load_materials(scope="beton")
        beton_materials_raw = [
            {"name": item.name, "aliases": list(item.aliases)}
            for item in beton_materials_cfg
        ]
        beton_recipes_raw = [
            {
                "name": item.name,
                "group": item.group,
                "materials": dict(item.materials),
            }
            for item in _load_recipes(scope="beton")
        ]
        beton_price_rows = _sync_prices_with_catalog(
            _load_price_rows(scope="beton"),
            beton_recipes_raw,
            beton_materials_raw,
            "beton",
        )
        beton_material_prices = _material_unit_prices_from_rows(
            beton_price_rows, beton_recipes_raw, beton_materials_raw, "beton"
        )
        material_prices = {**beton_material_prices, **material_prices}
    cost_lines, total_cost = calculate_material_costs_for_quantity(
        found,
        quantity,
        material_prices,
        beton_recipes_by_name=beton_recipes_by_name or None,
        normalize_key=_normalize_name,
    )
    sale_fields = _sale_price_fields_for_scope(scope)
    product_prices = _product_sale_prices_from_rows(price_rows, scope)
    unit_sale = product_prices.get(_normalize_name(found.name), {f: 0.0 for f in sale_fields})
    qty_f = float(quantity)
    sale_unit = {field: unit_sale.get(field, 0.0) for field in sale_fields}
    sale_total = {field: unit_sale.get(field, 0.0) * qty_f for field in sale_fields}
    return {
        "scope": scope,
        "recipe": found.name,
        "group": found.group,
        "quantity": qty_f,
        "unit": _material_calculator_unit(scope),
        "materials": _serialize_cost_lines(cost_lines),
        "total_cost": float(total_cost),
        "sale_unit": sale_unit,
        "sale_total": sale_total,
        "sale_fields": list(sale_fields),
    }


@app.get("/api/directions")
async def api_get_directions() -> List[Dict[str, Any]]:
    """Список направлений расчёта для динамического UI."""
    return [
        {
            "id": d.id,
            "display_name": d.display_name,
            "calc_type": d.calc_type,
            "concrete_source": d.concrete_source,
            "supports_excel": d.supports_excel,
        }
        for d in get_all_directions()
    ]


@app.get("/api/config")
async def api_get_config(request: Request, scope: str = "beton") -> Dict[str, Any]:
    _require_config_password(request)
    scope = validate_scope(scope)
    profiles = _load_profiles(scope)
    active_profile = _get_active_profile(profiles)

    base = _default_config_payload(scope)
    materials = active_profile.get("materials") if active_profile and "materials" in active_profile else base["materials"]
    recipes = active_profile.get("recipes") if active_profile and "recipes" in active_profile else base["recipes"]
    prices = active_profile.get("prices") if active_profile and "prices" in active_profile else base["prices"]
    prices = _sync_prices_with_catalog(prices, recipes, materials, scope)

    return {
        "materials": materials,
        "recipes": recipes,
        "prices": prices,
        "scope": scope,
        "external_materials": (
            [r.name for r in _load_recipes(scope=src)]
            if (src := get_direction(scope).concrete_source)
            else []
        ),
    }


@app.post("/api/config/profile")
async def api_save_profile(
    request: Request, payload: Dict[str, Any] = Body(...)
) -> Dict[str, str]:
    _require_config_password(request)
    scope = validate_scope(payload.get("scope"))
    payload = dict(payload)
    payload["name"] = SINGLE_BASE_PROFILE_NAME
    validated = _validate_and_prepare_profile(payload, scope=scope)

    new_profile = {
        "name": SINGLE_BASE_PROFILE_NAME,
        "materials": validated["materials"],
        "recipes": validated["recipes"],
        "prices": validated["prices"],
    }

    profiles = {"profiles": [new_profile], "active": SINGLE_BASE_PROFILE_NAME}
    _save_profiles(profiles, scope)
    return {"status": "ok"}

