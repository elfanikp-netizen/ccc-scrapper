"""CCC workfile crawler driven by an input Excel workbook."""

from __future__ import annotations

import argparse
from collections import Counter, defaultdict, deque
import json
import logging
import os
import random
import re
import sys
import tempfile
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from playwright.sync_api import BrowserContext, Error as PlaywrightError, Locator, Page, TimeoutError as PlaywrightTimeoutError, sync_playwright


BASE_URL = "https://www.cccone.com/login/login-idp"
AUTH_STATE = Path("playwright/.auth/ccc-state.json")
OUTPUT_COLUMNS = [
    "Year",
    "Make",
    "Model",
    "VIN",
    "Partslink",
    "OEM",
    "Part Description",
    "Ipart listed on CCC",
    "Ipart List Price CCC",
    "Lowest CCC Price",
    "Lowest CCC Supplier",
    "Next Lowest CCC Price",
    "Next Lowest CCC Supplier",
    "Lowest CCC Price Supplier",
    "Status",
    "date_time",
    "market_data",
    "Description Target",
]
PART_TYPE_OUTPUT_COLUMNS = OUTPUT_COLUMNS + [
    "Part Type Code", "Part Type Description", "Input Part Type Description",
    "Scenario", "Scenario Categories", "Catalog Part", "Category Parts",
]
VENDOR_OUTPUT_COLUMNS = [
    "Input Row", "Year", "Make", "Model", "VIN", "OEM", "Part Description",
    "Vendor Match", "Vendor", "Description", "PART#", "Delivery", "EXT. PRICE",
    "Labor", "Paint", "Total", "Diff", "Margin", "Status", "date_time", "market_data",
]
IPART_VENDOR = "iPart Automotive Inc."
TARGET_DESCRIPTION = "A/M: CAPA"
MAX_VENDOR_SEARCH_RETRIES = 3
MAX_ROW_RETRIES = 1
MAX_CATALOG_CANDIDATE_RETRIES = 20
RESULT_SAVE_INTERVAL = 1
RECALL_NOTICE_DETECT_TIMEOUT_MS = 1000
CATALOG_QUICK_WAIT_MS = 1500
CATALOG_LOADING_WAIT_MS = 15000
CATALOG_SCAN_TIMEOUT_SECONDS = 300
CATALOG_LOADING_SELECTOR = (
    "[aria-busy='true']:visible, [role='progressbar']:visible, "
    "mat-progress-spinner:visible, mat-spinner:visible, "
    ".loading-spinner:visible, .spinner:visible"
)
MODEL_MISMATCH_RE = re.compile(
    r"part does not match (?:(?:the )?(?:year[, ]+)?(?:model|engine)(?: of the vehicle)?|the year of the vehicle)",
    re.I,
)
NO_SOURCE_PARTS_RE = re.compile(
    r"no part lines to source",
    re.I,
)
VEHICLE_TITLE_RE = re.compile(
    r"(?:^|\n)\s*New workfile,\s*(\d{4})\s+([A-Za-z][A-Za-z-]*)\s+(.+?)\s*(?:\n|$)",
    re.I,
)
MULTIWORD_MAKES = ("Alfa Romeo", "Aston Martin", "Land Rover", "Rolls Royce")
VIN_MODEL_YEAR_CODES = "ABCDEFGHJKLMNPRSTVWXY123456789"
MARKET_DATA_FIELDS = {
    "description": "description",
    "vendor": "vendor",
    "partno": "part-no",
    "partnumber": "part-no",
    "delivery": "delivery",
    "extprice": "ext-price",
    "labor": "labor",
    "paint": "paint",
    "total": "total",
    "diff": "diff",
    "margin": "margin",
}

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s", datefmt="%H:%M:%S")
log = logging.getLogger("ccc-crawler")


@dataclass
class PartOffer:
    vendor: str
    description: str
    total: float


class CatalogPartNotFoundError(RuntimeError):
    pass


class CatalogSearchTimeoutError(RuntimeError):
    pass


class FatalCrawlerError(RuntimeError):
    pass


def block_nonessential_resources(route: Any) -> None:
    if route.request.resource_type in {"image", "media"}:
        route.abort()
    else:
        route.continue_()


def normalize(value: str) -> str:
    return re.sub(r"\s+", " ", value or "").strip().casefold()


def vin_model_year_matches(vin: str, year: str | int) -> bool:
    rendered_vin = (vin or "").strip().upper()
    try:
        model_year = int(year)
    except (TypeError, ValueError):
        return False
    if len(rendered_vin) < 10 or not 1980 <= model_year <= 2100:
        return False
    return rendered_vin[9] == VIN_MODEL_YEAR_CODES[(model_year - 1980) % len(VIN_MODEL_YEAR_CODES)]


def validate_selected_vehicle_year(vin: str, year: str) -> None:
    if year and not vin_model_year_matches(vin, year):
        raise FatalCrawlerError(
            f"CCC selected model year {year}, which conflicts with VIN {vin}'s model-year code; retry required"
        )


def choose_vin_vehicle_option(vin: str, option_texts: list[str]) -> int:
    for index, option_text in enumerate(option_texts):
        years = re.findall(r"(?<!\d)(?:19|20)\d{2}(?!\d)", option_text)
        if any(vin_model_year_matches(vin, year) for year in years):
            return index
    return 0


def remaining_catalog_categories(category_names: list[str], checked: set[str]) -> deque[str]:
    return deque(name for name in category_names if normalize(name) not in checked)


def scenario_path_parts(scenario: str) -> list[str]:
    return [part.strip() for part in scenario.split(">") if part.strip()]


def matching_part_type_categories(search: str, categories: list[str]) -> list[str]:
    wanted = normalize(search)
    matches = [category for category in categories if wanted and wanted in normalize(category)]
    built_matches = [category for category in matches if re.search(r"\b(?:US|JAPAN)\s+BUILT\b", category, re.I)]
    return built_matches if built_matches else matches[:1]


def matching_catalog_parts(descriptions: list[str]) -> list[str]:
    if not descriptions:
        return []
    first = descriptions[0]
    side_pattern = re.compile(r"\b(right|left|rt|lt)\b", re.I)
    side = side_pattern.search(first)
    if not side:
        return [first]
    opposite = {"right": {"left", "lt"}, "rt": {"left", "lt"},
                "left": {"right", "rt"}, "lt": {"right", "rt"}}[side.group().casefold()]
    key = normalize(side_pattern.sub("<side>", first, count=1))
    for candidate in descriptions[1:]:
        candidate_side = side_pattern.search(candidate)
        if candidate_side and candidate_side.group().casefold() in opposite and normalize(side_pattern.sub("<side>", candidate, count=1)) == key:
            return [first, candidate]
    return [first]


def catalog_part_description(row_text: str) -> str:
    lines = [line.strip() for line in row_text.splitlines() if line.strip()]
    return next((line for line in lines if not re.fullmatch(r"[\d.,$]+", line)), "")


def description_matches_target(description: str, target: str) -> bool:
    return normalize(description) == normalize(target)


def market_data_matches_target(market_data: Any, target: str) -> bool:
    if isinstance(market_data, str):
        try:
            market_data = json.loads(market_data)
        except json.JSONDecodeError:
            return False
    normalized_target = normalize(target)
    if not isinstance(market_data, list) or not normalized_target:
        return False
    for row in market_data:
        if not isinstance(row, dict):
            continue
        if "description_expand" in row:
            if description_matches_target(str(row.get("description") or ""), target):
                return True
        elif row.get("description_type"):
            if description_matches_target(str(row["description_type"]), target):
                return True
        elif re.match(re.escape(normalized_target) + r"(?=$|[\s,;])", normalize(str(row.get("description") or ""))):
            return True
    return False


def should_retry_row_status(status: str) -> bool:
    normalized_status = (status or "").strip().casefold()
    return normalized_status.startswith((
        "error:",
        "no sourceable parts available",
        "vendor search failed",
    ))


def is_no_catalog_results(body_text: str) -> bool:
    text = normalize(body_text)
    return "no results found for search text:" in text


def catalog_not_found_error(
    body_text: str,
    oem: str,
    visible_category_count: int = 0,
) -> CatalogPartNotFoundError | None:
    if not is_no_catalog_results(body_text):
        return None
    quoted_search = re.search(r"no results found for search text:\s*['\"]([^'\"]+)['\"]", body_text, re.I)
    unquoted_search = re.search(r"no results found for search text:\s*([^\r\n;]+)", body_text, re.I)
    for match in (quoted_search, unquoted_search):
        if match and normalize(match.group(1).rstrip(".,:)!? ")) == normalize(oem):
            return CatalogPartNotFoundError(f"No catalog results found for OEM {oem}")
    result = re.search(
        r"no results found for search text:\s*[\"']?([^\s\"';]+)",
        normalize(body_text),
    )
    if result and normalize(result.group(1).rstrip(".,:)!?")) == normalize(oem):
        return CatalogPartNotFoundError(f"No catalog results found for OEM {oem}")
    if visible_category_count == 0 and result is None:
        return CatalogPartNotFoundError(f"No catalog results found for OEM {oem}")
    return None


def parse_price(value: str) -> float | None:
    cleaned = re.sub(r"[^0-9.\-]", "", value.replace(",", ""))
    try:
        return float(cleaned)
    except ValueError:
        return None


def prefer_full_part_number(visible: str, candidates: list[str]) -> str:
    visible = (visible or "").strip()
    full_values = [value.strip() for value in candidates if value and value.strip()]
    if "..." in visible or "…" in visible:
        untruncated = [value for value in full_values if "..." not in value and "…" not in value]
        if untruncated:
            return max(untruncated, key=len)
    longer_values = [value for value in full_values if len(value) > len(visible)]
    return max(longer_values, key=len) if longer_values else visible


def prefer_cell_title(visible: str, title: str | None) -> str:
    full_title = (title or "").strip()
    return full_title if full_title else (visible or "").strip()


def preferred_market_description(visible: str, detail: str | None) -> str:
    full_detail = (detail or "").strip()
    return full_detail if full_detail else (visible or "").strip()


def parse_vendor_match(value: str) -> list[tuple[str, bool]]:
    return [(term.replace("*", "").strip().casefold(), "*" in term)
            for term in (part.strip() for part in value.split(",")) if term.replace("*", "").strip()]


def vendor_matches(vendor: str, terms: list[tuple[str, bool]]) -> bool:
    candidate = vendor.strip().casefold()
    return any(term in candidate if contains else candidate == term for term, contains in terms)


def vendor_output_rows(record: dict[str, Any], result: dict[str, Any], vendor_match: str) -> list[dict[str, Any]]:
    raw_market = result.get("market_data") or []
    if isinstance(raw_market, str):
        try:
            raw_market = json.loads(raw_market)
        except json.JSONDecodeError:
            raw_market = []
    terms = parse_vendor_match(vendor_match)
    base = {
        "Input Row": record.get("_row", ""),
        "Year": result.get("Year", ""), "Make": result.get("Make", ""), "Model": result.get("Model", ""),
        "VIN": record.get("VIN", ""), "OEM": record.get("OEM", ""),
        "Part Description": result.get("Part Description", ""), "Vendor Match": vendor_match,
        "date_time": result.get("date_time", ""),
        "market_data": json.dumps(raw_market, ensure_ascii=False),
    }
    rows = []
    if isinstance(raw_market, list):
        for offer in raw_market:
            if not isinstance(offer, dict):
                continue
            vendor = str(next((value for key, value in offer.items() if key.casefold() == "vendor"), "") or "").strip()
            if not vendor_matches(vendor, terms):
                continue
            field_map = {
                "Vendor": "vendor", "Description": "description", "PART#": "part-no",
                "Delivery": "delivery", "EXT. PRICE": "ext-price", "Labor": "labor",
                "Paint": "paint", "Total": "total", "Diff": "diff", "Margin": "margin",
            }
            row = dict(base)
            for output_field, source_field in field_map.items():
                row[output_field] = next((value for key, value in offer.items() if key.casefold().replace("_", "-") == source_field), "")
            if offer.get("description_expand"):
                row["Description"] = offer["description_expand"]
            row["Status"] = "OK"
            rows.append(row)
    if not rows:
        row = dict(base)
        for field in VENDOR_OUTPUT_COLUMNS:
            row.setdefault(field, "")
        row["Status"] = result.get("Status") if not raw_market else "No market offers matched vendor criteria"
        rows.append(row)
    return rows


def extract_vehicle_details(page_text: str) -> dict[str, str]:
    match = VEHICLE_TITLE_RE.search(page_text)
    if match is None:
        return {"Year": "", "Make": "", "Model": ""}

    year, make, model = match.groups()
    title = f"{make} {model}"
    for multiword_make in MULTIWORD_MAKES:
        if title.casefold().startswith(f"{multiword_make.casefold()} "):
            make = title[:len(multiword_make)]
            model = title[len(multiword_make):].strip()
            break
    return {"Year": year, "Make": make, "Model": model.strip()}


def read_input(path: Path, search_action: str = "vin_oem") -> list[dict[str, str]]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    sheet = workbook.active
    rows = sheet.iter_rows(values_only=True)
    headers = [normalize(str(value or "")) for value in next(rows, ())]
    if search_action == "vin_part_type_scenario":
        fields = ("VIN", "Part Type Code", "Part Type Description", "Scenario")
        try:
            indexes = [headers.index(normalize(field)) for field in fields]
        except ValueError as error:
            workbook.close()
            raise ValueError("Part type scenario input workbook must have VIN, Part Type Code, Part Type Description, and Scenario columns.") from error
        records = []
        for row_number, row in enumerate(rows, start=2):
            values = [str(row[index] or "").strip() if index < len(row) else "" for index in indexes]
            if all(values):
                records.append({**dict(zip(fields, values)), "_row": str(row_number)})
            elif any(values):
                log.warning("Skipping input row %d: a part type scenario field is blank", row_number)
        workbook.close()
        return records
    if search_action == "vin_partslink_scenario":
        try:
            vin_index = headers.index("vin")
            partslink_index = headers.index("partslink")
            scenario_index = headers.index("scenario")
        except ValueError as error:
            raise ValueError("Scenario input workbook must have VIN, PARTSLINK, and Scenario columns.") from error

        records = []
        for row_number, row in enumerate(rows, start=2):
            vin = str(row[vin_index] or "").strip() if len(row) > vin_index else ""
            partslink = str(row[partslink_index] or "").strip() if len(row) > partslink_index else ""
            scenario = str(row[scenario_index] or "").strip() if len(row) > scenario_index else ""
            if vin and partslink and scenario:
                records.append({
                    "VIN": vin,
                    "PARTSLINK": partslink,
                    "Scenario": scenario,
                    "_row": str(row_number),
                })
            elif vin or partslink or scenario:
                log.warning("Skipping input row %d: VIN, PARTSLINK, or Scenario is blank", row_number)
        workbook.close()
        return records

    try:
        vin_index = headers.index("vin")
        oem_index = headers.index("oem")
    except ValueError as error:
        raise ValueError("Input workbook must have VIN and OEM column headers.") from error

    records = []
    for row_number, row in enumerate(rows, start=2):
        vin = str(row[vin_index] or "").strip() if len(row) > vin_index else ""
        oem_cell = str(row[oem_index] or "").strip() if len(row) > oem_index else ""
        oems = [value.strip() for value in oem_cell.split(",") if value.strip()]
        if vin and oems:
            for oem_index_in_cell, oem in enumerate(oems, start=1):
                row_label = str(row_number) if len(oems) == 1 else f"{row_number}.{oem_index_in_cell}"
                records.append({"VIN": vin, "OEM": oem, "_row": row_label})
        elif vin or oem_cell:
            log.warning("Skipping input row %d: VIN or OEM is blank", row_number)
    workbook.close()
    return records


def save_results(path: Path, results: list[dict[str, Any]], columns: list[str] = OUTPUT_COLUMNS) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "CCC Results"
    sheet.append(columns)
    for result in results:
        sheet.append([result.get(column) for column in columns])
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    temporary_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            dir=path.parent,
            prefix=f".{path.stem}.",
            suffix=path.suffix,
            delete=False,
        ) as temporary_file:
            temporary_path = Path(temporary_file.name)
        workbook.save(temporary_path)
        with temporary_path.open("rb+") as saved_file:
            os.fsync(saved_file.fileno())
        os.replace(temporary_path, path)
    finally:
        workbook.close()
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


def load_results(path: Path, preserve_all: bool = False) -> list[dict[str, Any]]:
    if not path.is_file():
        return []
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        headers = [str(value or "").strip() for value in next(rows, ())]
        header_indexes = {header: index for index, header in enumerate(headers)}
        if "VIN" not in header_indexes or "OEM" not in header_indexes:
            log.warning("Existing output has no VIN/OEM columns; starting without prior results")
            return []
        results = []
        for row in rows:
            result = {
                column: row[index] if index < len(row) else None
                for column, index in header_indexes.items()
                if column in PART_TYPE_OUTPUT_COLUMNS or column in VENDOR_OUTPUT_COLUMNS or column == "OG OEM"
            }
            if result.get("OG OEM"):
                result["Partslink"] = result.get("Partslink") or result.get("OEM")
                result["OEM"] = result["OG OEM"]
            result.pop("OG OEM", None)
            if (preserve_all and any(value is not None for value in row)) or (
                result.get("VIN") and (result.get("Partslink") or result.get("OEM"))
            ):
                results.append(result)
        return results
    finally:
        workbook.close()


def resume_state(
    results: list[dict[str, Any]],
    description_target: str = TARGET_DESCRIPTION,
) -> tuple[Counter, dict[tuple[str, str], deque[int]]]:
    completed: Counter = Counter()
    retry_rows: dict[tuple[str, str], deque[int]] = defaultdict(deque)
    for index, result in enumerate(results):
        key = (
            str(result.get("VIN") or "").strip(),
            str(result.get("Partslink") or result.get("OEM") or "").strip(),
        )
        if not all(key):
            continue
        status = str(result.get("Status") or "").strip()
        saved_market_has_target = market_data_matches_target(
            result.get("market_data"), description_target
        )
        saved_target = normalize(str(result.get("Description Target") or ""))
        target_matches = not saved_target or saved_target == normalize(description_target)
        completed_no_match = (
            status.casefold().startswith("no catalog results found for oem ")
            or (
                status.casefold().startswith("no offers matching description:")
                and target_matches
                and bool(result.get("market_data"))
                and not saved_market_has_target
            )
        )
        if status.casefold() == "ok" or completed_no_match:
            completed[key] += 1
        else:
            retry_rows[key].append(index)
    return completed, retry_rows


def prepare_result_slots(
    records: list[dict[str, str]],
    saved_results: list[dict[str, Any]],
    description_target: str = TARGET_DESCRIPTION,
) -> tuple[list[dict[str, Any] | None], dict[tuple[str, str], list[int]]]:
    """Align saved row occurrences with input order and collect rows needing lookup."""
    saved_by_key: dict[tuple[str, str], deque[tuple[int, dict[str, Any]]]] = defaultdict(deque)
    for index, result in enumerate(saved_results):
        key = (
            str(result.get("VIN") or "").strip(),
            str(result.get("Partslink") or result.get("OEM") or "").strip(),
        )
        if all(key):
            saved_by_key[key].append((index, result))

    slots: list[dict[str, Any] | None] = [None] * len(records)
    pending: dict[tuple[str, str, str], list[int]] = defaultdict(list)
    input_groups: dict[tuple[str, str], list[int]] = defaultdict(list)
    for index, record in enumerate(records):
        row_key = (record["VIN"], record.get("PARTSLINK") or record.get("OEM", ""))
        input_groups[row_key].append(index)
    for row_key, indexes in input_groups.items():
        group_key = (*row_key, normalize(description_target))
        saved_rows = list(saved_by_key[row_key])
        valid_saved = next(
            (result for _, result in saved_rows
             if resume_state([result], description_target)[0][row_key] > 0),
            None,
        )
        if valid_saved is not None:
            for index in indexes:
                slots[index] = valid_saved
        else:
            pending[group_key].extend(indexes)
    return slots, pending


def expand_group_result(
    result: dict[str, Any],
    records: list[dict[str, str]],
    indexes: list[int],
) -> list[dict[str, Any]]:
    expanded = []
    for index in indexes:
        row = dict(result)
        row["VIN"] = records[index]["VIN"]
        if records[index].get("PARTSLINK"):
            row["Partslink"] = records[index]["PARTSLINK"]
        else:
            row["OEM"] = records[index]["OEM"]
        expanded.append(row)
    return expanded


def vendor_row_key(record: dict[str, Any]) -> tuple[str, str, str, str]:
    return (str(record.get("Input Row") or "").strip(), str(record.get("VIN") or "").strip(),
            str(record.get("OEM") or "").strip().casefold(), str(record.get("Vendor Match") or "").strip().casefold())


def run_vendor_mode(
    crawler: CCCCrawler,
    records: list[dict[str, str]],
    results: list[dict[str, Any]],
    output: Path,
    vendor_match: str,
    safety: SafetyCrawlPolicy | None = None,
) -> list[dict[str, Any]]:
    safety = safety or SafetyCrawlPolicy()
    complete_statuses = {"ok", "no market offers matched vendor criteria", "no sourceable parts available; skipped"}
    total = len(records)
    for index, record in enumerate(records, start=1):
        key = (record["_row"], record["VIN"], record["OEM"].casefold(), vendor_match.casefold())
        previous = [row for row in results if vendor_row_key(row) == key]
        if previous and all(str(row.get("Status") or "").strip().casefold() in complete_statuses for row in previous):
            log.info("Progress: lookup %d/%d already saved for VIN=%s OEM=%s", index, total, record["VIN"], record["OEM"])
            continue

        log.info("Progress: lookup %d/%d for VIN=%s OEM=%s", index, total, record["VIN"], record["OEM"])
        result = crawler.crawl_row(record)
        output_rows = vendor_output_rows(record, result, vendor_match)
        results = [row for row in results if vendor_row_key(row) != key]
        results.extend(output_rows)
        save_results(output, results, VENDOR_OUTPUT_COLUMNS)
        log.info("Saved %d vendor result row(s) for input row %s", len(output_rows), record["_row"])
        safety.random_delay()
        completed_units = index
        safety.pause(completed_units)
    return results


class CCCCrawler:
    def __init__(
        self,
        page: Page,
        username: str,
        password: str,
        artifacts: Path,
        description_target: str = TARGET_DESCRIPTION,
        context: BrowserContext | None = None,
    ):
        self.page = page
        self.context = context or page.context
        self.username = username
        self.password = password
        self.artifacts = artifacts
        self.description_target = description_target
        self.workfiles_url: str | None = None
        self._workfile_initialized = False
        self._part_type_vin: str | None = None
        self._part_type_all_models = False
        self._vehicle_details: dict[str, str] = {"Year": "", "Make": "", "Model": ""}
        self.no_sourceable_candidates = False
        self.artifacts.mkdir(parents=True, exist_ok=True)

    def checkpoint(self, label: str) -> None:
        log.info("%s", label)

    def wait_for_catalog_element(self, locator: Locator, oem: str, action: str) -> bool:
        try:
            locator.first.wait_for(state="visible", timeout=CATALOG_QUICK_WAIT_MS)
            return True
        except PlaywrightTimeoutError:
            body_text = self.page.locator("body").inner_text()
            not_found_error = catalog_not_found_error(body_text, oem)
            if not_found_error is not None:
                raise not_found_error

            loading = self.page.locator(CATALOG_LOADING_SELECTOR)
            if not loading.count():
                return bool(locator.count())

            self.checkpoint(f"CCC is still loading while {action}; extending the wait")
            try:
                locator.first.wait_for(state="visible", timeout=CATALOG_LOADING_WAIT_MS)
                return True
            except PlaywrightTimeoutError as error:
                body_text = self.page.locator("body").inner_text()
                not_found_error = catalog_not_found_error(body_text, oem)
                if not_found_error is not None:
                    raise not_found_error from error
                raise CatalogSearchTimeoutError(
                    f"CCC remained busy while {action} for OEM {oem}; retry required"
                ) from error

    @staticmethod
    def check_catalog_scan_deadline(started_at: float, oem: str) -> None:
        elapsed = time.monotonic() - started_at
        if elapsed >= CATALOG_SCAN_TIMEOUT_SECONDS:
            raise CatalogSearchTimeoutError(
                f"CCC catalog scan exceeded {CATALOG_SCAN_TIMEOUT_SECONDS} seconds "
                f"for OEM {oem}; retry required"
            )

    def selected_catalog_group_control(self) -> Locator | None:
        visible = self.page.locator("button.selected-group-button:visible")
        if visible.count():
            return visible.first
        attached = self.page.locator("button.selected-group-button")
        return attached.first if attached.count() else None

    def apply_oem_catalog_filter(self, oem: str, open_estimate: bool = True, model_scope: str = "ALL MODELS") -> None:
        self.dismiss_jumpstart_prompt()
        if open_estimate:
            self.page.locator('a[aria-label="Estimate"]').click()
        self.dismiss_jumpstart_prompt()
        filter_button = self.page.locator("button.filter-button:visible").first
        filter_button.wait_for(state="visible", timeout=20000)
        filter_button.click()
        keyword_box = self.page.locator("input.search-input:visible").last
        keyword_box.wait_for(state="visible", timeout=10000)
        keyword_box.fill(oem)
        self.page.get_by_text(model_scope, exact=True).last.click(timeout=10000)
        self.dismiss_jumpstart_prompt()
        filter_dialog = self.page.locator(".cdk-overlay-pane").filter(
            has_text=re.compile(r"Filter parts database", re.I)
        ).last
        try:
            filter_dialog.wait_for(state="visible", timeout=5000)
            ok_button = filter_dialog.locator("button").filter(
                has_text=re.compile(r"^\s*OK\s*$", re.I)
            )
            ok_control = self.first_visible(ok_button)
            if ok_control is None:
                ok_control = self.first_visible(
                    filter_dialog.get_by_text(re.compile(r"^\s*OK\s*$", re.I))
                )
            if ok_control is None:
                raise RuntimeError("Visible exact OK button was not found")
            ok_control.click(timeout=10000)
            filter_dialog.wait_for(state="hidden", timeout=10000)
        except (PlaywrightError, RuntimeError) as error:
            cancel = self.first_visible(
                filter_dialog.get_by_text(re.compile(r"^\s*CANCEL\s*$", re.I))
            )
            if cancel is None:
                cancel = self.first_visible(self.page.get_by_text("CANCEL", exact=True))
            if cancel is not None:
                cancel.click(timeout=5000)
            raise RuntimeError(f"CCC OEM filter could not confirm {oem} with its OK button: {error}") from error

    def load_catalog_categories(self, oem: str, lookup_label: str = "OEM") -> tuple[Locator, list[str]]:
        categories = self.page.locator("button.group-list-item:visible")
        if not self.wait_for_catalog_element(categories, oem, "loading catalog categories"):
            selected_group = self.selected_catalog_group_control()
            if selected_group is not None:
                selected_group.click(force=True)
                self.wait_for_catalog_element(categories, oem, "opening catalog categories")
            else:
                try:
                    categories.first.wait_for(state="visible", timeout=CATALOG_LOADING_WAIT_MS)
                except PlaywrightTimeoutError:
                    pass

        category_names = categories.all_inner_texts()
        if category_names:
            return categories, category_names

        if lookup_label == "scenario":
            self.checkpoint(f"Reopening the current estimate to recover catalog categories for scenario {oem}")
            self.page.reload(wait_until="domcontentloaded", timeout=30000)
            self.page.locator('a[aria-label="Estimate"]').wait_for(state="visible", timeout=30000)
            self.open_part_type_catalog(oem)
            if self._part_type_all_models:
                self.apply_oem_catalog_filter("", open_estimate=False, model_scope="ALL MODELS")
            try:
                categories.first.wait_for(state="visible", timeout=CATALOG_LOADING_WAIT_MS)
            except PlaywrightTimeoutError:
                pass
            category_names = categories.all_inner_texts()
            if category_names:
                return categories, category_names

        body_text = self.page.locator("body").inner_text()
        not_found_error = catalog_not_found_error(body_text, oem)
        if not_found_error is not None:
            raise not_found_error
        raise CatalogSearchTimeoutError(
            f"CCC catalog category controls did not load for {lookup_label} {oem}; retry required"
        )

    def select_catalog_category(self, category_name: str, oem: str) -> bool:
        categories = self.page.locator("button.group-list-item:visible")
        matching_category = None
        for index in range(categories.count()):
            candidate = categories.nth(index)
            if normalize(candidate.inner_text()) == normalize(category_name):
                matching_category = candidate
                break

        if matching_category is None:
            selected_group = self.selected_catalog_group_control()
            if selected_group is None:
                self.checkpoint(f"CCC category control is missing; resetting OEM search for {oem}")
                self.apply_oem_catalog_filter(oem, open_estimate=False)
            else:
                selected_group.click(force=True)
            if not self.wait_for_catalog_element(
                categories, oem, "reopening catalog categories"
            ):
                raise CatalogSearchTimeoutError(
                    f"CCC category menu did not reopen for OEM {oem}; retry required"
                )
            for index in range(categories.count()):
                candidate = categories.nth(index)
                if normalize(candidate.inner_text()) == normalize(category_name):
                    matching_category = candidate
                    break

        if matching_category is None:
            self.checkpoint(
                f"CCC category list changed after reopening for OEM {oem}; refreshing remaining categories"
            )
            return False
        matching_category.click(force=True)
        return True

    def find_catalog_text_control(self, selectors: tuple[str, ...], text: str) -> Locator | None:
        wanted = normalize(text)
        for selector in selectors:
            controls = self.page.locator(selector)
            for index in range(controls.count()):
                candidate = controls.nth(index)
                try:
                    if candidate.is_visible() and wanted in normalize(candidate.inner_text()):
                        return candidate
                except PlaywrightError:
                    continue
        return None

    def read_selected_part_properties(self, selected_part_text: str, select_added_line: bool = False) -> tuple[str, str]:
        if select_added_line:
            words = selected_part_text.split()
            if words and words[0].casefold() in {"right", "left"}:
                side = "RT" if words[0].casefold() == "right" else "LT"
                words[0] = side
            description_pattern = r"\s+".join(re.escape(word) for word in words)
            estimate_line = self.page.locator(".line-item-display-row .column-description").filter(
                has_text=re.compile(r"^\s*replace\s+" + description_pattern, re.I)
            ).last
            estimate_line.wait_for(state="visible", timeout=15000)
            estimate_row = estimate_line.locator("xpath=ancestor::app-estimate-row[1]")
            estimate_row.locator(".line-item-display-row .column-part-number").first.click(timeout=10000)
        edit_properties = self.first_visible(
            self.page.get_by_role("button", name=re.compile(r"edit properties", re.I))
        )
        if edit_properties is None:
            edit_properties = self.first_visible(
                self.page.get_by_text(re.compile(r"^\s*EDIT PROPERTIES\s*$", re.I))
            )
        if edit_properties is None:
            estimate_part = self.first_visible(
                self.page.get_by_text(re.compile(re.escape(selected_part_text), re.I)).last
            )
            if estimate_part is not None:
                estimate_part.click(timeout=10000)
                edit_properties = self.first_visible(
                    self.page.get_by_role("button", name=re.compile(r"edit properties", re.I))
                )
        if edit_properties is None:
            raise RuntimeError("Selected estimate part has no visible Edit Properties control")
        edit_properties.click(timeout=10000)
        part_number_label = self.page.get_by_text(re.compile(r"^\s*Part Number\s*$", re.I)).last
        description_label = self.page.get_by_text(re.compile(r"^\s*Description\s*$", re.I)).last
        part_number_label.wait_for(state="visible", timeout=15000)
        description_label.wait_for(state="visible", timeout=15000)

        properties = self.page.evaluate(
            """() => {
                    const visible = element => {
                        const rect = element.getBoundingClientRect();
                        const style = getComputedStyle(element);
                        return rect.width > 0 && rect.height > 0 && style.visibility !== 'hidden' && style.display !== 'none';
                    };
                    const overlays = [...document.querySelectorAll('.cdk-overlay-pane')].filter(visible);
                    const root = overlays[overlays.length - 1] || document.body;
                    const controls = 'input, textarea, [contenteditable="true"]';
                    const controlValue = element => (element.value ?? element.innerText ?? element.textContent ?? '').trim();

                    const readLabel = label => {
                        const wanted = label.toLowerCase();
                        const exactLabels = [...root.querySelectorAll('*')].filter(element =>
                            visible(element)
                            && (element.innerText || element.textContent || '').trim().toLowerCase() === wanted
                        );
                        for (const labelElement of exactLabels) {
                            let ancestor = labelElement;
                            for (let depth = 0; ancestor && depth < 8; depth++, ancestor = ancestor.parentElement) {
                                const nearbyControls = [...ancestor.querySelectorAll(controls)].filter(visible);
                                if (nearbyControls.length === 1) return controlValue(nearbyControls[0]);
                            }
                        }

                        let best = null;
                        const otherLabel = wanted === 'description' ? /part\\s*number/i : /description/i;
                        for (const control of [...root.querySelectorAll(controls)].filter(visible)) {
                            let ancestor = control;
                            for (let depth = 0; ancestor && depth < 8; depth++, ancestor = ancestor.parentElement) {
                                const text = (ancestor.innerText || '').toLowerCase();
                                if (text.includes(wanted) && !otherLabel.test(text)) {
                                    const candidate = { depth, value: controlValue(control) };
                                    if (!best || candidate.depth < best.depth) best = candidate;
                                    break;
                                }
                            }
                        }
                        return best?.value || '';
                    };

                    const values = {
                        partNumber: readLabel('Part Number'),
                        description: readLabel('Description'),
                    };
                    if (!values.partNumber || !values.description) {
                        values.visibleControls = [...root.querySelectorAll(controls)].filter(visible).map(control => ({
                            value: controlValue(control),
                            labels: [...(control.labels || [])].map(label => (label.innerText || '').trim()),
                            ancestors: [control.parentElement, control.parentElement?.parentElement,
                                control.parentElement?.parentElement?.parentElement]
                                .map(element => (element?.innerText || '').trim()),
                        }));
                    }
                    return values;
                }"""
        )
        part_number = str(properties.get("partNumber") or "").strip()
        description = str(properties.get("description") or "").strip()
        if not part_number:
            self.capture_failure("scenario_part_number_not_found")
            log.error("Visible Edit Properties controls: %s", properties.get("visibleControls", []))
            raise RuntimeError("Edit Properties opened, but its Part Number value was empty or inaccessible")
        dialog = self.page.locator(".cdk-overlay-pane").filter(has_text=re.compile(r"part number", re.I)).last
        close_control = self.first_visible(
            dialog.get_by_role("button", name=re.compile(r"^\s*(?:DONE|CANCEL|CLOSE)\s*$", re.I))
        ) if dialog.count() else None
        if close_control is not None:
            close_control.click(timeout=5000)
        else:
            self.page.keyboard.press("Escape")
        return part_number, description

    def open_scenario_part_results(self, scenario: str, partslink: str) -> tuple[int | None, str, str]:
        path_parts = scenario_path_parts(scenario)
        if not path_parts:
            raise CatalogPartNotFoundError(f"No catalog path is configured for PARTSLINK {partslink}")
        self.checkpoint(f"Estimate: following CCC Scenario for PARTSLINK {partslink}")
        self.dismiss_jumpstart_prompt()
        self.page.locator('a[aria-label="Estimate"]').click()
        categories, _ = self.load_catalog_categories(partslink)
        category_selectors = ("button.group-list-item:visible", "button.subgroup-button:visible")

        for segment in path_parts[:-1]:
            control = self.find_catalog_text_control(category_selectors, segment)
            if control is None:
                raise CatalogPartNotFoundError(
                    f"CCC catalog path segment '{segment}' was not found for PARTSLINK {partslink}"
                )
            self.checkpoint(f"CCC Scenario catalog: selecting {segment}")
            control.click(force=True)
            self.wait_for_catalog_element(
                categories, partslink, f"opening CCC Scenario catalog segment {segment}"
            )

        final_segment = path_parts[-1]
        part_rows = self.page.locator("app-part-selector-part-row:visible")
        candidate = self.find_catalog_text_control(("app-part-selector-part-row:visible",), final_segment)
        if candidate is None:
            final_category = self.find_catalog_text_control(category_selectors, final_segment)
            if final_category is not None:
                self.checkpoint(f"CCC Scenario catalog: selecting final category {final_segment}")
                final_category.click(force=True)
                if not self.wait_for_catalog_element(
                    part_rows, partslink, f"loading CCC Scenario part {final_segment}"
                ):
                    raise CatalogPartNotFoundError(
                        f"CCC catalog has no part containing '{final_segment}' for PARTSLINK {partslink}"
                    )
                candidate = self.find_catalog_text_control(("app-part-selector-part-row:visible",), final_segment)
        if candidate is None:
            raise CatalogPartNotFoundError(
                f"CCC catalog has no part containing '{final_segment}' for PARTSLINK {partslink}"
            )

        self.checkpoint(f"Double-clicking CCC Scenario part {final_segment} for PARTSLINK {partslink}")
        candidate.dblclick(timeout=15000)
        self.resolve_part_prompts()
        part_number, part_description = self.read_selected_part_properties(final_segment)
        price_prompt_acknowledged = self.dismiss_enter_part_price_prompt()
        source_tab = self.page.locator("[role=tab].source-parts-tab")
        source_tag = self.page.get_by_role("button", name="Show sourced parts").first
        if price_prompt_acknowledged:
            source_tab.wait_for(state="visible", timeout=10000)
            source_tab.click(timeout=10000)
            source_tag.wait_for(state="visible", timeout=10000)
            source_tag.click()
            return self.wait_for_vendor_inventory(), part_number, part_description
        source_tab.wait_for(state="visible", timeout=30000)
        source_tab.click()
        source_tag.wait_for(state="visible", timeout=10000)
        source_tag.click()
        return self.wait_for_vendor_inventory(), part_number, part_description

    def discover_part_type_categories(self, record: dict[str, str]) -> list[str]:
        self.ensure_part_type_vehicle(record["VIN"])
        try:
            self.open_part_type_catalog(record["Scenario"])
            _, categories = self.load_catalog_categories(record["Scenario"], lookup_label="scenario")
            if self._part_type_all_models:
                self.apply_oem_catalog_filter("", open_estimate=False, model_scope="ALL MODELS")
                self._part_type_all_models = False
                _, categories = self.load_catalog_categories(record["Scenario"], lookup_label="scenario")
            self.apply_oem_catalog_filter("", open_estimate=False, model_scope="ALL MODELS")
            self._part_type_all_models = True
            _, all_categories = self.load_catalog_categories(record["Scenario"], lookup_label="scenario")
            all_matches = matching_part_type_categories(record["Scenario"], all_categories)
            has_us = any(re.search(r"\bUS\s+BUILT\b", item, re.I) for item in all_matches)
            has_japan = any(re.search(r"\bJAPAN\s+BUILT\b", item, re.I) for item in all_matches)
            if has_us and has_japan:
                log.info("Processing US and Japan build variants for scenario %s; CCC model mismatch prompts may apply", record["Scenario"])
                return all_matches
            self.apply_oem_catalog_filter("", open_estimate=False, model_scope="THIS MODEL w/ OPTIONS")
            self._part_type_all_models = False
        except CatalogPartNotFoundError:
            return []
        return matching_part_type_categories(record["Scenario"], categories)

    def ensure_part_type_vehicle(self, vin: str) -> None:
        self.recover_closed_page()
        if self._workfile_initialized and self._part_type_vin == vin:
            return
        self._part_type_vin = None
        self._part_type_all_models = False
        self.open_new_workfile()
        if not self.enter_vehicle(vin):
            self._workfile_initialized = False
            raise RuntimeError(f"Vehicle/model not found for VIN {vin}")
        self._part_type_vin = vin

    def open_part_type_catalog(self, scenario: str) -> None:
        self.dismiss_jumpstart_prompt()
        self.page.locator('a[aria-label="Estimate"]').click()
        self.dismiss_jumpstart_prompt()

    def open_part_type_catalog_parts(self, scenario: str, category: str) -> Locator:
        self.open_part_type_catalog(scenario)
        self.load_catalog_categories(scenario, lookup_label="scenario")
        if re.search(r"\b(?:US|JAPAN)\s+BUILT\b", category, re.I):
            categories = self.page.locator("button.group-list-item:visible")
            if not any(normalize(name) == normalize(category) for name in categories.all_inner_texts()):
                self.apply_oem_catalog_filter("", open_estimate=False, model_scope="ALL MODELS")
                self._part_type_all_models = True
        if not self.select_catalog_category(category, scenario):
            raise CatalogSearchTimeoutError(f"CCC category '{category}' is no longer available; retry required")
        parts = self.page.locator("app-part-selector-part-row:visible")
        scan_started_at = time.monotonic()
        found = self.wait_for_catalog_element(parts, scenario, f"loading parts in {category}")
        while not found and not parts.count():
            self.check_catalog_scan_deadline(scan_started_at, scenario)
            subgroups = self.page.locator("button.subgroup-button:visible")
            collapsed = [subgroups.nth(index) for index in range(subgroups.count())
                         if "expanded" not in (subgroups.nth(index).get_attribute("class") or "")]
            if not collapsed:
                raise CatalogSearchTimeoutError(f"CCC showed no part rows in '{category}'; retry required")
            collapsed[0].click()
            found = self.wait_for_catalog_element(parts, scenario, f"expanding {category}")
        return parts

    def discover_part_type_parts(self, scenario: str, category: str) -> list[str]:
        parts = self.open_part_type_catalog_parts(scenario, category)
        descriptions = [catalog_part_description(text) for text in parts.all_inner_texts()]
        if not descriptions or not descriptions[0]:
            raise CatalogSearchTimeoutError(f"CCC showed no readable part in '{category}'; retry required")
        return matching_catalog_parts(descriptions)

    def open_part_type_scenario_results(self, scenario: str, category: str, catalog_part: str = "") -> tuple[int | None, str, str]:
        parts = self.open_part_type_catalog_parts(scenario, category)
        candidate = parts.first
        if catalog_part:
            candidate = None
            for index in range(parts.count()):
                part = parts.nth(index)
                if normalize(catalog_part_description(part.inner_text())) == normalize(catalog_part):
                    candidate = part
                    break
            if candidate is None:
                raise CatalogSearchTimeoutError(f"CCC catalog part '{catalog_part}' is no longer available; retry required")
        selected_text = catalog_part_description(candidate.inner_text())
        if not selected_text:
            raise RuntimeError("Selected catalog part has no readable description")
        candidate.dblclick(timeout=15000)
        self.resolve_part_prompts()
        part_number, part_description = self.read_selected_part_properties(selected_text, select_added_line=True)
        self.dismiss_enter_part_price_prompt()
        source_tab = self.page.locator("[role=tab].source-parts-tab")
        source_tab.wait_for(state="visible", timeout=30000)
        source_tab.click()
        source_row = self.page.locator("app-estimate-row").filter(has_text=part_description).last
        source_row.wait_for(state="visible", timeout=10000)
        source_tag = source_row.get_by_role("button", name="Show sourced parts")
        try:
            source_tag.wait_for(state="visible", timeout=10000)
        except PlaywrightTimeoutError:
            if source_tag.count() and source_tag.is_visible():
                raise
            self.no_sourceable_candidates = True
            return None, part_number, part_description
        source_tag.click()
        return self.wait_for_vendor_inventory(), part_number, part_description

    @dataclass
    class SafetyCrawlPolicy:
        enabled: bool = False
        minimum_seconds: float = 3.0
        maximum_seconds: float = 8.0
        pause_after: int = 100
        pause_seconds: int = 300
        failure_limit: int = 3

        def random_delay(self) -> None:
            if not self.enabled:
                return
            minimum = max(0.0, self.minimum_seconds)
            maximum = max(minimum, self.maximum_seconds)
            time.sleep(random.uniform(minimum, maximum))

        def should_pause(self, completed_units: int) -> bool:
            return self.enabled and self.pause_after > 0 and completed_units > 0 and completed_units % self.pause_after == 0

        def pause(self, completed_units: int) -> None:
            if not self.should_pause(completed_units):
                return
            log.info("Safety Crawl pause: completed %d lookups; pausing %d seconds", completed_units, max(60, self.pause_seconds))
            time.sleep(max(60, self.pause_seconds))

    def crawl_row(
        self,
        record: dict[str, str],
        retry_attempt: int = 0,
    ) -> dict[str, Any]:
        vin = record["VIN"]
        scenario_mode = bool(record.get("Scenario"))
        part_type_mode = bool(record.get("Part Type Code"))
        partslink = record.get("PARTSLINK", "")
        oem = record.get("OEM", "")
        lookup_value = record["Scenario"] if part_type_mode else partslink if scenario_mode else oem
        lookup_label = "Scenario" if part_type_mode else "PARTSLINK" if scenario_mode else "OEM"
        self.checkpoint(f"Input row {record['_row']}: VIN={vin}, {lookup_label}={lookup_value}")
        result: dict[str, Any] = {
            "Year": "", "Make": "", "Model": "", "VIN": vin,
            "OEM": oem, "Partslink": partslink, "Part Description": "",
        }
        self.no_sourceable_candidates = False
        try:
            if part_type_mode:
                self.ensure_part_type_vehicle(vin)
                vehicle_selected = True
            else:
                self.recover_closed_page()
                if not self._workfile_initialized:
                    self.open_new_workfile()
                elif not self.page.locator('a[aria-label="Vehicle"]').count():
                    if self.workfiles_url:
                        self.page.goto(self.workfiles_url, wait_until="domcontentloaded")
                    self.open_new_workfile()
                vehicle_selected = self.enter_vehicle(vin)
            if not vehicle_selected:
                result["Status"] = "Vehicle/model not found; skipped"
            else:
                result.update(self._vehicle_details)
                attempted_catalog_parts: set[tuple[str, int]] = set()
                selected_oem = ""
                part_description = ""

                def open_catalog_lookup() -> int | None:
                    nonlocal selected_oem, part_description
                    if part_type_mode:
                        retry_count_value, selected_oem, part_description = self.open_part_type_scenario_results(
                            record["Scenario"], record["_category"], record.get("_catalog_part", "")
                        )
                        return retry_count_value
                    if scenario_mode:
                        retry_count_value, selected_oem, part_description = self.open_scenario_part_results(
                            record["Scenario"], record["PARTSLINK"]
                        )
                        return retry_count_value
                    return self.open_part_results(oem, attempted_catalog_parts)

                retry_count = open_catalog_lookup()
                if scenario_mode:
                    result["OEM"] = selected_oem
                    result["Part Description"] = part_description
                for candidate_attempt in range(1, MAX_CATALOG_CANDIDATE_RETRIES):
                    if scenario_mode or retry_count is not None or not self.no_sourceable_candidates:
                        break
                    log.info(
                        "Trying the next untested catalog option for VIN=%s OEM=%s (%d/%d)",
                        vin,
                        oem,
                        candidate_attempt,
                        MAX_CATALOG_CANDIDATE_RETRIES - 1,
                    )
                    self._workfile_initialized = False
                    self.open_new_workfile()
                    if not self.enter_vehicle(vin):
                        retry_count = None
                        break
                    result.update(self._vehicle_details)
                    previous_candidate_count = len(attempted_catalog_parts)
                    retry_count = open_catalog_lookup()
                    if scenario_mode:
                        result["OEM"] = selected_oem
                        result["Part Description"] = part_description
                    if len(attempted_catalog_parts) == previous_candidate_count:
                        log.info(
                            "No new catalog options appeared for VIN=%s OEM=%s; stopping candidate retries",
                            vin,
                            oem,
                        )
                        break
                if retry_count is None:
                    body_text = normalize(self.page.locator("body").inner_text())
                    if self.no_sourceable_candidates or NO_SOURCE_PARTS_RE.search(body_text):
                        result["Status"] = "No sourceable parts available; skipped"
                        log.warning("Skipping VIN=%s OEM=%s: CCC added the estimate line but no sourceable parts were available", vin, oem)
                    else:
                        retries = getattr(self, "vendor_search_retry_count", 0)
                        result["Status"] = f"Vendor search failed after {retries} Retry clicks; skipped"
                else:
                    offers, market_data = self.read_vendor_inventory()
                    result = self.summarize(
                        vin,
                        selected_oem if scenario_mode else oem,
                        offers,
                        self.description_target,
                        partslink,
                        part_description,
                    )
                    result.update(self._vehicle_details)
                    result["market_data"] = json.dumps(market_data, ensure_ascii=False)
                    log.info("Completed VIN=%s OEM=%s; iPart listed=%s", vin, oem, result["Ipart listed on CCC"])
        except CatalogPartNotFoundError as error:
            log.warning("Skipping VIN=%s OEM=%s: %s", vin, oem, error)
            result["Status"] = f"{error}; skipped"
        except CatalogSearchTimeoutError as error:
            self._workfile_initialized = False
            log.warning(
                "Catalog search did not complete for VIN=%s OEM=%s; continuing after row retry: %s",
                vin,
                oem,
                error,
            )
            result["Status"] = f"ERROR: catalog search did not complete: {error}; retry on resume"
        except FatalCrawlerError as error:
            self._workfile_initialized = False
            log.warning(
                "Unrecoverable CCC row state for VIN=%s OEM=%s; continuing with the next row after retry: %s",
                vin,
                oem,
                error,
            )
            result["Status"] = f"ERROR: CCC row state could not be recovered: {error}; retry on resume"
        except Exception as error:
            error_text = str(error).lower()
            browser_closed = self.page.is_closed() or (
                isinstance(error, PlaywrightError) and "closed" in error_text
            )
            overlay_blocked = isinstance(error, PlaywrightError) and "intercepts pointer events" in error_text
            if browser_closed:
                try:
                    self.capture_failure(f"browser_closed_{record['_row']}_{vin}")
                except PlaywrightError:
                    pass
                log.warning(
                    "CCC browser tab closed while processing VIN=%s OEM=%s; the row will be retried and the run will continue",
                    vin,
                    oem,
                )
                result["Status"] = f"ERROR: CCC browser tab closed: {error}; retry on resume"
                self._workfile_initialized = False
            elif overlay_blocked:
                try:
                    self.capture_failure(f"overlay_blocked_{record['_row']}_{vin}")
                except PlaywrightError:
                    pass
                log.warning(
                    "Skipping VIN=%s OEM=%s: CCC overlay blocked interaction; continuing with a fresh workfile",
                    vin,
                    oem,
                )
                result["Status"] = "ERROR: CCC overlay blocked interaction; retry on resume"
                self._workfile_initialized = False
            else:
                log.exception("Row failed: VIN=%s OEM=%s: %s", vin, oem, error)
                self.capture_failure(f"row_{record['_row']}_{vin}")
                result["Status"] = f"ERROR: {error}"
                self._workfile_initialized = False
        finally:
            result["date_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        result["Description Target"] = self.description_target
        if should_retry_row_status(str(result.get("Status") or "")) and not (
            part_type_mode and self.no_sourceable_candidates
        ):
            self._workfile_initialized = False
            if retry_attempt < MAX_ROW_RETRIES:
                log.warning(
                    "Retrying VIN=%s OEM=%s in a fresh workfile (%d/%d) after: %s",
                    vin,
                    oem,
                    retry_attempt + 1,
                    MAX_ROW_RETRIES,
                    result["Status"],
                )
                return self.crawl_row(record, retry_attempt + 1)
        return result


def part_type_key(record: dict[str, Any], saved: bool = False) -> tuple[str, ...]:
    description_field = "Input Part Type Description" if saved else "Part Type Description"
    return tuple(normalize(str(record.get(field) or "")) for field in
                 ("VIN", "Part Type Code", description_field, "Scenario"))


def part_type_result_complete(result: dict[str, Any], target: str) -> bool:
    if normalize(str(result.get("Description Target") or "")) != normalize(target):
        return False
    status = normalize(str(result.get("Status") or ""))
    if status in {"ok", "no matching catalog categories; skipped", "no sourceable parts available; skipped"}:
        return True
    if not status.startswith("no offers matching description:"):
        return False
    try:
        market_data = json.loads(str(result.get("market_data") or ""))
    except (TypeError, ValueError):
        return False
    return isinstance(market_data, list) and not market_data_matches_target(market_data, target)


def run_part_type_groups(
    crawler: CCCCrawler,
    records: list[dict[str, str]],
    results: list[dict[str, Any]],
    output: Path,
    target: str,
    safety: SafetyCrawlPolicy | None = None,
) -> list[dict[str, Any]]:
    safety = safety or SafetyCrawlPolicy()
    groups: dict[tuple[str, ...], list[dict[str, str]]] = defaultdict(list)
    completed_units = 0
    vin_order: dict[str, int] = {}
    for record in records:
        vin_order.setdefault(normalize(record["VIN"]), len(vin_order))
        groups[part_type_key(record)].append(record)

    ordered_groups = sorted(groups.items(), key=lambda item: vin_order[item[0][0]])
    for group_number, (key, group) in enumerate(ordered_groups, start=1):
        record = group[0]
        log.info("Progress: lookup %d/%d for %d matching input row(s)", group_number, len(groups), len(group))
        previous = [row for row in results if part_type_key(row, saved=True) == key]
        categories = None
        for row in previous:
            try:
                candidate = json.loads(str(row.get("Scenario Categories") or ""))
                if isinstance(candidate, list) and all(isinstance(item, str) and item for item in candidate):
                    categories = candidate
                    break
            except (TypeError, ValueError):
                continue
        def checkpoint(rows: list[dict[str, Any]]) -> None:
            nonlocal results
            results = [row for row in results if part_type_key(row, saved=True) != key]
            for _record in group:
                results.extend(dict(row) for row in rows)
            save_results(output, results, PART_TYPE_OUTPUT_COLUMNS)

        def decorate(row: dict[str, Any], category: str, expected: list[str] | None) -> dict[str, Any]:
            row.update({"VIN": record["VIN"], "Part Type Code": record["Part Type Code"],
                        "Input Part Type Description": record["Part Type Description"],
                        "Part Type Description": category, "Scenario": record["Scenario"],
                        "Scenario Categories": json.dumps(expected) if expected is not None else "",
                        "Description Target": target})
            return row

        if categories is None:
            try:
                categories = crawler.discover_part_type_categories(record)
            except Exception as error:
                log.exception("Could not discover categories for VIN=%s scenario=%s", record["VIN"], record["Scenario"])
                checkpoint([decorate({"Status": f"ERROR: category discovery failed: {error}",
                                      "date_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}, "", None)])
                continue
        if not categories:
            log.info("No matching catalog category for VIN=%s scenario=%s; continuing with the next scenario", record["VIN"], record["Scenario"])
            checkpoint([decorate({"Status": "No matching catalog categories; skipped",
                                  "date_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}, "", [])])
            continue

        rows_by_part: dict[tuple[str, str], dict[str, Any]] = {}
        for row in previous:
            row_key = (normalize(str(row.get("Part Type Description") or "")), normalize(str(row.get("Catalog Part") or "")))
            if row_key not in rows_by_part or part_type_result_complete(row, target):
                rows_by_part[row_key] = row
        rows = list(rows_by_part.values())
        for category in categories:
            category_rows = [row for row in rows if normalize(str(row.get("Part Type Description") or "")) == normalize(category)]
            parts = None
            for row in category_rows:
                try:
                    saved_parts = json.loads(str(row.get("Category Parts") or ""))
                    if isinstance(saved_parts, list) and saved_parts and all(isinstance(part, str) and part for part in saved_parts):
                        parts = saved_parts
                        break
                except (TypeError, ValueError):
                    continue
            if parts is None:
                try:
                    crawler.ensure_part_type_vehicle(record["VIN"])
                    parts = crawler.discover_part_type_parts(record["Scenario"], category)
                except Exception as error:
                    log.exception("Could not discover parts for VIN=%s category=%s", record["VIN"], category)
                    rows = [row for row in rows if not (normalize(str(row.get("Part Type Description") or "")) == normalize(category) and not row.get("Catalog Part"))]
                    rows.append(decorate({"Status": f"ERROR: part discovery failed: {error}",
                                          "date_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}, category, categories))
                    checkpoint(rows)
                    continue
            for part in parts:
                matching_rows = [row for row in category_rows if normalize(str(row.get("Catalog Part") or "")) == normalize(part)]
                if any(part_type_result_complete(row, target) for row in matching_rows):
                    continue
                result = crawler.crawl_row({**record, "_category": category, "_catalog_part": part})
                rows = [row for row in rows if not (normalize(str(row.get("Part Type Description") or "")) == normalize(category)
                        and (normalize(str(row.get("Catalog Part") or "")) == normalize(part) or not row.get("Catalog Part")))]
                result.update({"Catalog Part": part, "Category Parts": json.dumps(parts)})
                rows.append(decorate(result, category, categories))
                checkpoint(rows)
                safety.random_delay()
                completed_units += 1
                safety.pause(completed_units)
        if rows:
            checkpoint(rows)
    return results


def main() -> int:
    load_dotenv()
    parser = argparse.ArgumentParser(description="Crawl CCC vendor prices from an Excel input workbook.")
    parser.add_argument("--input", type=Path, default=Path(os.getenv("CCC_INPUT", "input.xlsx")))
    parser.add_argument("--output", type=Path, default=Path(os.getenv("CCC_OUTPUT", "ccc-results.xlsx")))
    parser.add_argument(
        "--description",
        default=os.getenv("CCC_DESCRIPTION", TARGET_DESCRIPTION),
        help=f"Description substring to match when ranking offers (default: {TARGET_DESCRIPTION}).",
    )
    parser.add_argument("--headed", action="store_true", help="Show the browser window (recommended for first run).")
    parser.add_argument("--resume", action="store_true", help="Continue from completed rows in the existing output workbook.")
    parser.add_argument("--vendor-match", default=os.getenv("CCC_VENDOR_MATCH", ""),
                        help="Comma-separated vendor names; * marks a substring match.")
    parser.add_argument(
        "--search-action",
        choices=("vin_oem", "vin_partslink_scenario", "vin_part_type_scenario", "vin_oem_vendors"),
        default="vin_oem",
    )
    parser.add_argument("--safety-crawl", action="store_true", help="Use conservative timing and pause checkpoints")
    parser.add_argument("--safety-min", type=float, default=3.0)
    parser.add_argument("--safety-max", type=float, default=8.0)
    parser.add_argument("--pause-after", type=int, default=100)
    parser.add_argument("--pause-seconds", type=int, default=300)
    parser.add_argument("--failure-limit", type=int, default=3)
    args = parser.parse_args()

    username = os.getenv("CCC_USERNAME")
    password = os.getenv("CCC_PASSWORD")
    if not username or not password:
        log.error("Set CCC_USERNAME and CCC_PASSWORD in your environment or .env file.")
        return 2
    if not args.input.is_file():
        log.error("Input workbook not found: %s", args.input)
        return 2

    try:
        records = read_input(args.input, args.search_action)
    except Exception as error:
        log.error("Could not read input workbook: %s", error)
        return 2
    if not records:
        log.error("No valid CCC input rows were found in %s", args.input)
        return 2

    part_type_mode = args.search_action == "vin_part_type_scenario"
    vendor_mode = args.search_action == "vin_oem_vendors"
    if vendor_mode and not parse_vendor_match(args.vendor_match):
        log.error("Vendor mode requires at least one vendor name in --vendor-match.")
        return 2
    if part_type_mode or vendor_mode:
        if args.input.resolve() == args.output.resolve():
            log.error("Input and output workbooks must be different files.")
            return 2
        if args.output.exists() and not args.resume:
            log.error("Output already exists; use --resume or choose a new output file.")
            return 2
        if args.output.exists():
            try:
                workbook = load_workbook(args.output, read_only=True, data_only=True)
                headers = list(next(workbook.active.iter_rows(values_only=True), ()))
                sheet_names = workbook.sheetnames
                workbook.close()
                allowed_headers = (PART_TYPE_OUTPUT_COLUMNS, PART_TYPE_OUTPUT_COLUMNS[:-2]) if part_type_mode else (VENDOR_OUTPUT_COLUMNS,)
                if headers not in allowed_headers or sheet_names != ["CCC Results"]:
                    raise ValueError("output columns do not match this crawler's result schema")
            except Exception as error:
                log.error("Cannot safely resume output workbook: %s", error)
                return 2

    results = load_results(args.output, preserve_all=part_type_mode or vendor_mode) if args.resume else []
    if args.resume:
        log.info("Resume enabled: loaded %d saved result row(s) from %s", len(results), args.output)
    if results:
        log.info("Loaded %d saved result(s) from %s", len(results), args.output)
    result_slots, pending_groups = ([], {}) if part_type_mode or vendor_mode else prepare_result_slots(records, results, args.description)
    if not part_type_mode and not vendor_mode and not pending_groups:
        log.info("All %d input rows already have saved results", len(records))
        return 0

    AUTH_STATE.parent.mkdir(parents=True, exist_ok=True)
    safety = SafetyCrawlPolicy(
        enabled=args.safety_crawl,
        minimum_seconds=max(0.0, args.safety_min),
        maximum_seconds=max(args.safety_min, args.safety_max),
        pause_after=max(1, args.pause_after),
        pause_seconds=max(60, args.pause_seconds),
        failure_limit=max(1, args.failure_limit),
    )
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=not args.headed)
        context_options: dict[str, Any] = {}
        if AUTH_STATE.is_file():
            context_options["storage_state"] = str(AUTH_STATE)
        context: BrowserContext = browser.new_context(**context_options)
        page = context.new_page()
        page.route("**/*", block_nonessential_resources)
        crawler = CCCCrawler(page, username, password, Path("artifacts"), args.description, context)
        try:
            crawler.sign_in_if_needed()
            context.storage_state(path=str(AUTH_STATE))
            crawler.open_workfiles()
            if part_type_mode:
                results = run_part_type_groups(crawler, records, results, args.output, args.description, safety)
            elif vendor_mode:
                results = run_vendor_mode(crawler, records, results, args.output, args.vendor_match, safety)
            consecutive_safety_failures = 0
            completed_safety_units = 0
            for group_number, (key, indexes) in enumerate(pending_groups.items(), start=1):
                first_index = indexes[0]
                log.info(
                    "Progress: lookup %d/%d for %d matching input row(s)",
                    group_number,
                    len(pending_groups),
                    len(indexes),
                )
                result = crawler.crawl_row(records[first_index])
                for index, expanded in zip(indexes, expand_group_result(result, records, indexes)):
                    result_slots[index] = expanded
                if not part_type_mode and not vendor_mode:
                    save_results(args.output, [row for row in result_slots if row is not None])
                log.info("Saved progress to %s", args.output)
                status = str(result.get("Status") or "")
                if should_retry_row_status(status):
                    consecutive_safety_failures += 1
                else:
                    consecutive_safety_failures = 0
                if safety.enabled and consecutive_safety_failures >= safety.failure_limit:
                    log.warning("Safety Crawl stopped after %d consecutive retryable failures", consecutive_safety_failures)
                    break
                completed_safety_units += 1
                safety.random_delay()
                safety.pause(completed_safety_units)
        except Exception as error:
            log.exception("Crawler stopped before completing all rows: %s", error)
            try:
                if not part_type_mode and not vendor_mode:
                    save_results(args.output, [row for row in result_slots if row is not None])
            except Exception:
                log.exception("Could not save partial results to %s", args.output)
            try:
                crawler.capture_failure("crawler_stopped")
            except Exception:
                log.exception("Could not capture failure evidence")
            return 1
        finally:
            try:
                context.close()
            except PlaywrightError as error:
                log.warning("CCC browser context was already closed during cleanup: %s", error)
            try:
                browser.close()
            except PlaywrightError as error:
                log.warning("CCC browser was already closed during cleanup: %s", error)
    completed_rows = len(records) if vendor_mode else len(results) if part_type_mode else sum(result is not None for result in result_slots)
    log.info("Crawl complete: %d/%d rows written to %s", completed_rows, len(records), args.output)
    return 0


if __name__ == "__main__":
    sys.exit(main())