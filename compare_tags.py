#!/usr/bin/env python3
r"""Compare mapped record fields on McArthur's PastPerfect and CatalogIt pages.

Create a venv, install dependencies, then run:
  py -m venv .venv
  .venv\Scripts\python.exe -m pip install playwright openpyxl
  .venv\Scripts\python.exe -m playwright install chromium
  .venv\Scripts\python.exe compare_tags.py
Run with --cli to use the command line instead of the roseCheck GUI.
The GUI shows issue counts after each run; the workbook contains the details.
GUI reports are named rOseChecker-YYYY-MM-DD_HH-MM-SS.xlsx automatically.
Use the Field mappings tab to add, edit, or remove comparisons. Comma-separated
field names are aliases: the first non-empty field found on each site is used.
Mappings are saved beside this script in compare_fields.json, also used by --cli.
The packaged app saves mappings and default reports in LocalAppData\roSeChecker.
PastPerfect is the control: comparisons with no non-empty PastPerfect value are skipped.
No Equivalent Field Found means PastPerfect has a value, but none of the configured
CatalogIt aliases has a non-empty public value.
PastPerfect blocks headless access, so the comparison opens a visible browser.
CatalogIt records are read from its public API, without opening individual pages.
An incomplete or invalid API response stops the run rather than reporting missing records.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import threading
import time
import tkinter as tk
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from queue import Empty, Queue
from tkinter import messagebox, ttk
from typing import Callable
from urllib.parse import quote, urlparse

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import Page, sync_playwright
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError


PASTPERFECT_URL = "https://mcarthur.pastperfectonline.com/"
CATALOGIT_URL = "https://hub.catalogit.app/mcarthurlibrary.org/folder"
CATALOGIT_API_URL = (
    "https://api.catalogit.app/api/public/accounts/mcarthurlibrary.org/entries"
)
CATALOGIT_PAGE_SIZE = 100
ROSE_IMAGE_PATH = Path(__file__).resolve().with_name("rosecheck_rose.png")
FIELD_MAP_PATH = Path(__file__).resolve().with_name("compare_fields.json")
PACKAGED = bool(getattr(sys, "frozen", False))
APP_DATA_PATH = Path(
    os.environ.get("LOCALAPPDATA", str(Path.home() / "AppData" / "Local"))
) / "roSeChecker"
if PACKAGED:
    FIELD_MAP_PATH = APP_DATA_PATH / "compare_fields.json"
    os.environ["PLAYWRIGHT_BROWSERS_PATH"] = str(
        Path(__file__).resolve().parent / "browsers"
    )
ProgressCallback = Callable[[int | None, int | None, str], None]
FieldMapping = tuple[str, tuple[str, ...], tuple[str, ...]]

# Keep the mapped fields that are rendered on CatalogIt's public entry pages.
FIELD_MAP: tuple[FieldMapping, ...] = (
    ("Object ID", ("Catalog Number", "Object ID", "Object No.", "Object #"),
     ("Object ID",)),
    ("Title", ("Title",), ("Title",)),
    ("Film Size", ("Film Size",), ("Dimension Notes",)),
    ("Collection", ("Collection",), ("Collection",)),
)

HEADING_VALUES_SCRIPT = """
() => Array.from(document.querySelectorAll('h1,h2,h3,h4,h5,h6,dt,th,label'))
  .map((el) => {
    const label = el.innerText.trim();
    let node = el;
    for (let depth = 0; node && depth < 4; depth++, node = node.parentElement) {
      const text = node.innerText || '';
      const value = text.replace(label, '').trim();
      if (value) return [label, value];
    }
    return [label, ''];
  })
"""

ISSUE_CATEGORIES = (
    ("field_mismatch", "Field Mismatches"),
    ("missing_record", "Missing Records"),
    ("field_not_exposed", "No Equivalent Field Found"),
    ("ambiguous_match", "Ambiguous Matches"),
    ("scan_error", "Scan Errors"),
    ("invalid_record", "Invalid Records"),
    ("lookup_error", "Lookup Errors"),
    ("browser_error", "Browser Errors"),
)

DETAIL_SHEETS = tuple(
    (category, sheet_name)
    for category, sheet_name in ISSUE_CATEGORIES
    if category not in ("field_mismatch", "missing_record")
)


@dataclass
class Record:
    url: str
    title: str
    values: dict[str, str]


@dataclass
class OutputRow:
    category: str
    object_id: str = ""
    field: str = ""
    status: str = ""
    pastperfect_title: str = ""
    catalogit_title: str = ""
    pastperfect_value: str = ""
    catalogit_value: str = ""
    pastperfect_url: str = ""
    catalogit_url: str = ""
    details: str = ""


@dataclass
class IssueSummary:
    object_id: str
    count: int = 0
    statuses: set[str] = field(default_factory=set)


def compact(value: str) -> str:
    return re.sub(r"\s+", " ", value).strip()


def clean_object_id(value: str) -> str:
    return compact(value)


def label_key(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", value.casefold())


def field_mapping(name: str, pp_fields: str, ci_fields: str) -> FieldMapping:
    name = compact(name)
    pp_labels = tuple(compact(label) for label in pp_fields.split(",") if compact(label))
    ci_labels = tuple(compact(label) for label in ci_fields.split(",") if compact(label))
    if not label_key(name) or not pp_labels or not ci_labels:
        raise ValueError("Enter a comparison name and at least one field for each site.")
    if any(not label_key(label) for label in (*pp_labels, *ci_labels)):
        raise ValueError("Field names must contain letters or numbers.")
    return name, pp_labels, ci_labels


def load_field_map() -> tuple[FieldMapping, ...]:
    try:
        text = FIELD_MAP_PATH.read_text(encoding="utf-8")
    except FileNotFoundError:
        return FIELD_MAP
    try:
        data = json.loads(text)
    except json.JSONDecodeError as error:
        raise ValueError(f"Cannot read saved field mappings: {error}") from error
    if not isinstance(data, list) or not data:
        raise ValueError("Saved field mappings must contain at least one comparison.")
    mappings = []
    for row in data:
        if not isinstance(row, dict):
            raise ValueError("Saved field mappings contain an invalid row.")
        name = row.get("name")
        pp_fields = row.get("pastperfect")
        ci_fields = row.get("catalogit")
        if (
            not isinstance(name, str)
            or not isinstance(pp_fields, str)
            or not isinstance(ci_fields, str)
        ):
            raise ValueError("Saved field mappings contain invalid field names.")
        mappings.append(field_mapping(name, pp_fields, ci_fields))
    names = [label_key(row[0]) for row in mappings]
    if len(set(names)) != len(names):
        raise ValueError("Saved comparison names must be unique.")
    return tuple(mappings)


def save_field_map(mappings: tuple[FieldMapping, ...]) -> None:
    data = [
        {"name": name, "pastperfect": ", ".join(pp), "catalogit": ", ".join(ci)}
        for name, pp, ci in mappings
    ]
    temp = FIELD_MAP_PATH.with_suffix(".json.tmp")
    FIELD_MAP_PATH.parent.mkdir(parents=True, exist_ok=True)
    try:
        temp.write_text(json.dumps(data, indent=2) + "\n", encoding="utf-8")
        temp.replace(FIELD_MAP_PATH)
    finally:
        temp.unlink(missing_ok=True)


def record_id(page: Page) -> str | None:
    text = page.locator("body").inner_text()
    patterns = (
        r"\bObject ID\s*:\s*([^\s]+)",
        r"\bCatalog Number\s*:?\s*\n\s*([^\s]+)",
    )
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return None


def read_record(page: Page) -> Record:
    headings = page.evaluate(HEADING_VALUES_SCRIPT)
    values: dict[str, str] = {}
    for label, value in headings:
        key = label_key(label)
        if key and value:
            values[key] = compact(value)

    text = page.locator("body").inner_text()
    title = page.title().split(" | ")[0].strip()
    object_id = record_id(page)
    if object_id:
        title = re.sub(
            rf"\s+-\s+{re.escape(object_id)}$",
            "",
            title,
            flags=re.IGNORECASE,
        )
    if not title:
        title_match = re.search(r"^\s*(.+?)\s*$", text, re.MULTILINE)
        title = title_match.group(1) if title_match else "(untitled)"

    if "/folder/entry/" in urlparse(page.url).path:
        values.setdefault("title", title)
    if object_id:
        values["objectid"] = object_id
        values.setdefault("catalognumber", object_id)
    return Record(page.url, title, values)


def result_links(page: Page, platform: str) -> list[str]:
    links = page.locator("a[href]").evaluate_all(
        "(els) => els.map((a) => a.href)"
    )
    found = []
    for link in links:
        path = urlparse(link).path.casefold()
        if platform == "catalogit" and "/folder/entry/" in path:
            found.append(link)
        elif platform == "pastperfect" and re.search(
            r"/(photo|webobject|archive|library|containerlist)/[^/]+", path
        ):
            found.append(link)
    return list(dict.fromkeys(found))


def find_record(
    page: Page,
    object_id: str,
    platform: str,
    expected_title: str | None = None,
    catalog_records: list[Record] | None = None,
) -> Record:
    object_id = clean_object_id(object_id)
    if platform == "catalogit":
        if catalog_records is None:
            catalog_records = all_catalogit_entries(page)
        candidates = catalog_records
    else:
        encoded_id = quote(object_id, safe="")
        search_url = (
            f"{PASTPERFECT_URL}Search?"
            f"search_criteria={encoded_id}&onlyimages=false"
        )
        page.goto(search_url, wait_until="domcontentloaded", timeout=30_000)
        candidates = []
        for link in result_links(page, platform):
            page.goto(link, wait_until="domcontentloaded", timeout=30_000)
            candidates.append(read_record(page))

    matches = []
    for candidate in candidates:
        if clean_object_id(candidate.values.get("objectid", "")).casefold() == object_id.casefold():
            matches.append(candidate)

    if not matches:
        raise ValueError(f"{platform}: no exact record found for Object ID {object_id}")
    if len(matches) > 1 and expected_title:
        title_matches = [
            record for record in matches
            if compact(record.title).casefold() == compact(expected_title).casefold()
        ]
        if len(title_matches) == 1:
            return title_matches[0]

    if len(matches) > 1:
        urls = "\n  ".join(record.url for record in matches)
        raise ValueError(
            f"{platform}: multiple records have Object ID {object_id}:\n  {urls}"
        )
    return matches[0]


def catalogit_property(properties: dict[str, object], key: str) -> dict[str, object]:
    value = properties.get(key, {})
    if not isinstance(value, dict):
        raise RuntimeError(f"CatalogIt returned an invalid {key} property.")
    return value


def catalogit_value_children(prop: dict[str, object]) -> list[object]:
    value = prop["value"]
    if isinstance(value, dict):
        return list(value.values())
    if isinstance(value, list):
        return value
    raise RuntimeError("CatalogIt returned an invalid value property.")


def catalogit_value(prop: dict[str, object]) -> str:
    if "value" in prop:
        parts = []
        for child in catalogit_value_children(prop):
            if not isinstance(child, dict):
                raise RuntimeError("CatalogIt returned invalid nested field data.")
            if "label" in child or any(key.startswith("value_") for key in child):
                text = catalogit_value(child)
                label = child.get("label", "")
            else:
                text = catalogit_value({"value": child})
                label = ""
            if text:
                parts.append(f"{label}: {text}" if label else text)
        return compact(" ".join(parts))
    for key, value in prop.items():
        if not key.startswith("value_") or value is None:
            continue
        if isinstance(value, dict):
            value = next(
                (item for name, item in value.items() if name.endswith("_value")),
                None,
            )
            if value is None:
                raise RuntimeError(
                    f"CatalogIt field {prop.get('label', key)} has an unsupported value format."
                )
        if not isinstance(value, (str, int, float, bool)):
            raise RuntimeError(f"CatalogIt field {prop.get('label', key)} has an invalid value.")
        return compact(str(value))
    return ""


def catalogit_fields(
    properties: dict[str, object], wanted: set[str], values: dict[str, str]
) -> None:
    for prop in properties.values():
        if not isinstance(prop, dict):
            raise RuntimeError("CatalogIt returned invalid field data.")
        label = prop.get("label", "")
        if not isinstance(label, str):
            raise RuntimeError("CatalogIt returned an invalid field label.")
        key = label_key(label)
        if key in wanted:
            text = catalogit_value(prop)
            if text:
                values.setdefault(key, text)
        if "value" in prop:
            children = prop["value"]
            if isinstance(children, dict):
                catalogit_fields(children, wanted, values)
            elif isinstance(children, list):
                for child in children:
                    if not isinstance(child, dict):
                        raise RuntimeError("CatalogIt returned invalid nested field data.")
                    catalogit_fields(child, wanted, values)
            else:
                raise RuntimeError("CatalogIt returned an invalid value property.")


def catalogit_record(
    entry: dict[str, object], field_map: tuple[FieldMapping, ...] = FIELD_MAP
) -> Record:
    slug = entry.get("slug")
    if not isinstance(slug, str) or not slug:
        raise RuntimeError("CatalogIt entry is missing its public URL slug.")
    properties = catalogit_property(entry, "properties")
    dimensions = catalogit_property(properties, "hasDimensions")
    dimension_values = catalogit_property(dimensions, "value")
    collection = catalogit_property(properties, "hasCollection")
    reference = catalogit_property(collection, "value_reference")
    fields = (
        ("objectid", catalogit_property(properties, "hasCatalogNumber"), "value_text"),
        ("title", catalogit_property(properties, "hasName"), "value_text"),
        ("dimensionnotes", catalogit_property(dimension_values, "hasNotes"), "value_text"),
        ("collection", reference, "reference_value"),
    )
    values: dict[str, str] = {}
    wanted = {label_key(label) for _, _, labels in field_map for label in labels}
    catalogit_fields(properties, wanted, values)
    for name, prop, key in fields:
        value = prop.get(key)
        if value is None:
            continue
        if not isinstance(value, str):
            raise RuntimeError(f"CatalogIt entry {slug} has an invalid {name} value.")
        text = compact(value)
        if text:
            values[name] = text
    url = f"{CATALOGIT_URL}/entry/{quote(slug, safe='')}"
    return Record(url, values.get("title", "(untitled)"), values)


def all_catalogit_entries(
    page: Page,
    progress: ProgressCallback | None = None,
    field_map: tuple[FieldMapping, ...] = FIELD_MAP,
) -> list[Record]:
    records: dict[str, Record] = {}
    seen_cursors: set[str] = set()
    cursor: str | None = None
    expected_total: int | None = None
    entries_read = 0

    while True:
        params = {"size": str(CATALOGIT_PAGE_SIZE)}
        if cursor:
            params["cursor"] = cursor
        for attempt in range(2):
            try:
                response = page.context.request.get(
                    CATALOGIT_API_URL,
                    params=params,
                    headers={"x-cit-origin": "hub"},
                    timeout=30_000,
                )
                break
            except PlaywrightTimeoutError:
                if attempt == 1:
                    raise
                print("CatalogIt API timed out; retrying the current batch.")
        if not response.ok:
            raise RuntimeError(
                "CatalogIt entry listing failed "
                f"({response.status} {response.status_text})."
            )

        try:
            data = response.json()
        except ValueError as error:
            raise RuntimeError("CatalogIt returned invalid entry-list data.") from error
        if not isinstance(data, dict):
            raise RuntimeError("CatalogIt returned an invalid entry-list response.")

        results = data.get("results")
        total = data.get("total")
        next_cursor = data.get("cursor")
        if not isinstance(results, list) or type(total) is not int:
            raise RuntimeError("CatalogIt entry-list response is missing results or total.")
        if expected_total is None:
            expected_total = total
        elif total != expected_total:
            raise RuntimeError("CatalogIt entry count changed during pagination.")

        for entry in results:
            if not isinstance(entry, dict):
                raise RuntimeError("CatalogIt returned an invalid entry.")
            record = catalogit_record(entry, field_map)
            records[record.url] = record
        entries_read += len(results)

        if progress:
            report_progress(
                progress,
                None,
                None,
                f"Loading CatalogIt entries ({entries_read:,}/{total:,})…",
            )

        if not next_cursor:
            if entries_read != total:
                raise RuntimeError(
                    f"CatalogIt pagination stopped at {entries_read:,} of {total:,} entries."
                )
            break
        if not isinstance(next_cursor, str) or next_cursor in seen_cursors:
            raise RuntimeError("CatalogIt returned an invalid pagination cursor.")
        if entries_read >= total:
            if entries_read != total:
                raise RuntimeError(
                    f"CatalogIt returned more than its reported {total:,} entries."
                )
            break
        seen_cursors.add(next_cursor)
        cursor = next_cursor

    if len(records) != entries_read:
        raise RuntimeError(
            f"CatalogIt returned {entries_read:,} entries but only "
            f"{len(records):,} unique public URLs."
        )
    return [records[url] for url in sorted(records)]


def all_pastperfect_record_index(page: Page) -> dict[str, list[str]]:
    categories = ("Photo", "Archive", "Library", "WebObject")
    records: dict[str, list[str]] = {}

    def add_current_page() -> None:
        entries = page.locator("a[href]").evaluate_all(
            "(els) => els.map(a => [a.href, a.innerText.trim()])"
        )
        for href, text in entries:
            path = urlparse(href).path.casefold()
            if not re.search(
                r"/(photo|webobject|archive|library|containerlist)/[^/]+", path
            ):
                continue
            label = compact(text)
            object_id = (
                compact(label.rsplit(" - ", 1)[1])
                if " - " in label
                else label
            )
            object_id = clean_object_id(object_id)
            if object_id:
                urls = records.setdefault(object_id.casefold(), [])
                if href not in urls:
                    urls.append(href)

    for category in categories:
        base_url = f"{PASTPERFECT_URL}{category}"
        page.goto(base_url, wait_until="domcontentloaded", timeout=30_000)
        if page.title().strip() == "403 Forbidden":
            raise RuntimeError(
                "PastPerfect blocked automated access; run the script with its "
                "visible browser mode."
            )
        add_current_page()

        page_numbers = [
            int(match.group(1))
            for href in page.locator("a[href]").evaluate_all(
                "(els) => els.map((a) => a.href)"
            )
            if (match := re.search(r"[?&]page=(\d+)", href))
        ]
        if not page_numbers:
            continue

        last_page = max(page_numbers)
        for page_number in range(2, last_page + 1):
            page.goto(
                f"{base_url}?page={page_number}&onlyimages=False",
                wait_until="domcontentloaded",
                timeout=30_000,
            )
            if page.title().strip() == "403 Forbidden":
                raise RuntimeError("PastPerfect blocked access during pagination.")
            add_current_page()
            if page_number % 25 == 0:
                print(f"Listed {category} page {page_number}/{last_page}.")
    return records


def mapped_value(record: Record, aliases: tuple[str, ...]) -> str | None:
    for alias in aliases:
        value = record.values.get(label_key(alias))
        if value is not None and compact(value):
            return value
    return None


def compare_records(
    object_id: str,
    pastperfect: Record,
    catalogit: Record,
    field_map: tuple[FieldMapping, ...] = FIELD_MAP,
) -> tuple[str | None, list[OutputRow]]:
    differences = []
    output_rows = []
    for name, pp_labels, ci_labels in field_map:
        pp_value = mapped_value(pastperfect, pp_labels)
        if pp_value is None:
            continue
        ci_value = mapped_value(catalogit, ci_labels)
        if ci_value is None:
            output_rows.append(
                OutputRow(
                    category="field_not_exposed",
                    object_id=object_id,
                    field=name,
                    status="NO EQUIVALENT FIELD FOUND",
                    pastperfect_title=pastperfect.title,
                    catalogit_title=catalogit.title,
                    pastperfect_value=pp_value,
                    pastperfect_url=pastperfect.url,
                    catalogit_url=catalogit.url,
                    details=(
                        "PastPerfect has a value, but no matching CatalogIt field "
                        f"has a non-empty public value. CatalogIt aliases: {', '.join(ci_labels)}"
                    ),
                )
            )
            continue

        if compact(pp_value).casefold() == compact(ci_value).casefold():
            continue

        differences.append((name, pp_value, ci_value, "DIFFERENT"))
        output_rows.append(
            OutputRow(
                category="field_mismatch",
                object_id=object_id,
                field=name,
                status="DIFFERENT",
                pastperfect_title=pastperfect.title,
                catalogit_title=catalogit.title,
                pastperfect_value=pp_value,
                catalogit_value=ci_value,
                pastperfect_url=pastperfect.url,
                catalogit_url=catalogit.url,
            )
        )

    if not differences:
        return None, output_rows

    lines = [
        f"Object ID {object_id} — {pastperfect.title} / {catalogit.title}"
    ]
    for name, pp_value, ci_value, status in differences:
        lines.append(
            f"  {name} [{status}]: "
            f"PastPerfect={pp_value if pp_value is not None else '[not exposed]'}; "
            f"CatalogIt={ci_value if ci_value is not None else '[not exposed]'}"
        )
    return "\n".join(lines), output_rows


def report_progress(
    callback: ProgressCallback | None,
    completed: int | None,
    total: int | None,
    message: str,
) -> None:
    if callback:
        callback(completed, total, message)


def report_all_records(
    page: Page,
    progress: ProgressCallback | None = None,
    field_map: tuple[FieldMapping, ...] = FIELD_MAP,
) -> tuple[int, list[str], list[OutputRow]]:
    report_progress(progress, None, None, "Finding PastPerfect records…")
    print("Finding all PastPerfect records...")
    pastperfect_index = all_pastperfect_record_index(page)
    pastperfect_total = sum(len(urls) for urls in pastperfect_index.values())
    print(f"Found {pastperfect_total} PastPerfect records.")

    report_progress(progress, None, None, "Finding CatalogIt entries…")
    print("Finding all CatalogIt entries...")
    catalogit_entries = all_catalogit_entries(page, progress, field_map)
    print(f"Read {len(catalogit_entries)} CatalogIt entries from the public API.")

    total_work = pastperfect_total
    progress_done = 0

    def advance(message: str) -> None:
        nonlocal progress_done
        progress_done += 1
        report_progress(progress, progress_done, total_work, message)

    report_progress(progress, 0, total_work, "Comparing PastPerfect records…")
    differences = []
    output_rows = []
    catalog_records: dict[str, list[Record]] = {}
    for record in catalogit_entries:
        object_id = record.values.get("objectid")
        if not object_id:
            message = f"CatalogIt record has no Object ID: {record.title} ({record.url})"
            differences.append(message)
            output_rows.append(
                OutputRow(
                    category="invalid_record",
                    status="MISSING_OBJECT_ID",
                    catalogit_title=record.title,
                    catalogit_url=record.url,
                    details=message,
                )
            )
            continue
        catalog_records.setdefault(clean_object_id(object_id).casefold(), []).append(record)

    all_ids = set(pastperfect_index) | set(catalog_records)
    for object_id in sorted(all_ids):
        pp_links = pastperfect_index.get(object_id, [])
        ci_records = catalog_records.get(object_id, [])
        if not pp_links or not ci_records:
            display_id = object_id
            if ci_records:
                display_id = clean_object_id(ci_records[0].values["objectid"])
            missing_platform = "CatalogIt" if pp_links else "PastPerfect"
            message = f"Object ID {display_id} — missing from {missing_platform}."
            differences.append(message)
            output_rows.append(
                OutputRow(
                    category="missing_record",
                    object_id=display_id,
                    status=f"MISSING_FROM_{missing_platform.upper()}",
                    pastperfect_url=pp_links[0] if pp_links else "",
                    catalogit_url=ci_records[0].url if ci_records else "",
                    details=message,
                )
            )
            if pp_links and not ci_records:
                for _ in pp_links:
                    advance(f"Checking Object ID {display_id}")
            continue

        pp_records = []
        for link in pp_links:
            try:
                page.goto(link, wait_until="domcontentloaded", timeout=30_000)
                page.wait_for_selector("h1", timeout=15_000)
                record = read_record(page)
            except PlaywrightError as error:
                differences.append(f"PastPerfect page failed: {link}: {error}")
                output_rows.append(
                    OutputRow(
                        category="scan_error",
                        status="ERROR",
                        object_id=object_id,
                        pastperfect_url=link,
                        details=str(error),
                    )
                )
                advance(f"Read PastPerfect record for {object_id}")
                continue
            if clean_object_id(record.values.get("objectid", "")).casefold() == object_id:
                pp_records.append(record)
            advance(f"Read PastPerfect record for {object_id}")

        unmatched_ci = list(ci_records)
        for pp_record in pp_records:
            title_match = next(
                (
                    candidate for candidate in unmatched_ci
                    if compact(candidate.title).casefold()
                    == compact(pp_record.title).casefold()
                ),
                None,
            )
            ci_record = title_match or (
                unmatched_ci[0] if len(pp_records) == 1 and len(ci_records) == 1 else None
            )
            if ci_record is None:
                message = (
                    f"Object ID {clean_object_id(pp_record.values['objectid'])} has no unambiguous "
                    f"CatalogIt match for {pp_record.title}."
                )
                differences.append(f"\n{message}")
                output_rows.append(
                    OutputRow(
                        category="ambiguous_match",
                        object_id=clean_object_id(pp_record.values["objectid"]),
                        status="NO_UNAMBIGUOUS_CATALOGIT_MATCH",
                        pastperfect_title=pp_record.title,
                        pastperfect_url=pp_record.url,
                        details=message,
                    )
                )
                continue
            unmatched_ci.remove(ci_record)
            mismatch, mismatch_rows = compare_records(
                clean_object_id(pp_record.values["objectid"]), pp_record, ci_record, field_map
            )
            if mismatch:
                differences.append(mismatch)
            output_rows.extend(mismatch_rows)

        for ci_record in unmatched_ci:
            message = (
                f"Object ID {clean_object_id(ci_record.values['objectid'])} has no unambiguous "
                f"PastPerfect match for {ci_record.title}."
            )
            differences.append(f"\n{message}")
            output_rows.append(
                OutputRow(
                    category="ambiguous_match",
                    object_id=clean_object_id(ci_record.values["objectid"]),
                    status="NO_UNAMBIGUOUS_PASTPERFECT_MATCH",
                    catalogit_title=ci_record.title,
                    catalogit_url=ci_record.url,
                    details=message,
                )
            )

    return len(all_ids), differences, output_rows


def style_sheet(sheet, headers: list[str], filter_data: bool = True) -> None:
    sheet.freeze_panes = "A2"
    if filter_data:
        sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="365F91")
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    for column_index, header in enumerate(headers, start=1):
        values = [str(sheet.cell(row, column_index).value or "") for row in range(1, sheet.max_row + 1)]
        width = min(max(max(map(len, values), default=len(header)) + 2, 12), 55)
        sheet.column_dimensions[sheet.cell(1, column_index).column_letter].width = width

    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")


def summarize_by_id(rows: list[OutputRow]) -> dict[str, IssueSummary]:
    summaries = {}
    for row in rows:
        if not row.object_id:
            continue
        object_id = clean_object_id(row.object_id)
        item = summaries.setdefault(
            object_id.casefold(), IssueSummary(object_id)
        )
        item.count += 1
        if row.status:
            item.statuses.add(row.status)
    return summaries


def count_issues(rows: list[OutputRow]) -> dict[str, int]:
    counts = {category: 0 for category, _ in ISSUE_CATEGORIES}
    for row in rows:
        if row.category in counts:
            counts[row.category] += 1
    return counts


def write_xlsx(output_path: str, rows: list[OutputRow], checked: int) -> None:
    columns = list(OutputRow.__dataclass_fields__)
    workbook = Workbook()
    summary_sheet = workbook.active
    summary_sheet.title = "Summary"

    issue_rows = [row for row in rows if row.category != "summary"]
    summary_row = next((row for row in rows if row.category == "summary"), None)
    issue_ids = summarize_by_id(
        [row for row in issue_rows if row.category != "field_not_exposed"]
    )
    mismatch_ids = summarize_by_id(
        [row for row in issue_rows if row.category == "field_mismatch"]
    )
    missing_ids = summarize_by_id(
        [row for row in issue_rows if row.category == "missing_record"]
    )

    summary_sheet.append(["Report", "Value"])
    summary_sheet.append(["Status", summary_row.status if summary_row else "COMPLETED"])
    summary_sheet.append(["Object IDs checked", checked])
    summary_sheet.append(["Report rows", len(issue_rows)])
    summary_sheet.append(["Object IDs with issues", len(issue_ids)])
    summary_sheet.append([])
    summary_sheet.append(["Issue category", "Count"])
    category_counts = count_issues(issue_rows)
    for category, sheet_name in ISSUE_CATEGORIES:
        summary_sheet.append([sheet_name, category_counts[category]])

    mismatch_index = workbook.create_sheet("Mismatches by ID")
    mismatch_index.append(["Object ID", "Mismatch count"])
    for item in sorted(
        mismatch_ids.values(), key=lambda entry: entry.object_id.casefold()
    ):
        mismatch_index.append([item.object_id, item.count])
    style_sheet(mismatch_index, ["Object ID", "Mismatch count"])

    missing_index = workbook.create_sheet("Missing Records")
    missing_index.append(["Object ID", "Missing record count", "Missing from"])
    for item in sorted(
        missing_ids.values(), key=lambda entry: entry.object_id.casefold()
    ):
        missing_from = sorted(
            status.removeprefix("MISSING_FROM_").replace("_", " ").title()
            for status in item.statuses
            if status.startswith("MISSING_FROM_")
        )
        missing_index.append(
            [item.object_id, item.count, ", ".join(missing_from)]
        )
    style_sheet(
        missing_index,
        ["Object ID", "Missing record count", "Missing from"],
    )

    display_headers = {
        "category": "Category",
        "object_id": "Object ID",
        "field": "Field",
        "status": "Status",
        "pastperfect_title": "PastPerfect title",
        "catalogit_title": "CatalogIt title",
        "pastperfect_value": "PastPerfect value",
        "catalogit_value": "CatalogIt value",
        "pastperfect_url": "PastPerfect URL",
        "catalogit_url": "CatalogIt URL",
        "details": "Details",
    }
    headers = [display_headers[column] for column in columns]
    for category, sheet_name in DETAIL_SHEETS:
        sheet = workbook.create_sheet(sheet_name)
        sheet.append(headers)
        for row in issue_rows:
            if row.category == category:
                values = asdict(row)
                sheet.append([values[column] for column in columns])
        style_sheet(sheet, headers)

    # Keep the complete field-level list as the final tab.
    mismatch_sheet = workbook.create_sheet("All Mismatches")
    mismatch_sheet.append(headers)
    for row in issue_rows:
        if row.category == "field_mismatch":
            values = asdict(row)
            mismatch_sheet.append([values[column] for column in columns])
    style_sheet(mismatch_sheet, headers)

    style_sheet(summary_sheet, ["Report", "Value"], filter_data=False)
    for cell in summary_sheet[7]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="365F91")
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Compare mapped PastPerfect and CatalogIt fields by Object ID."
    )
    parser.add_argument(
        "object_ids",
        nargs="*",
        help="One or more Object IDs. If omitted, every record on both sites is scanned.",
    )
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument(
        "--gui",
        action="store_true",
        help="Open the roseCheck desktop interface.",
    )
    mode.add_argument(
        "--cli",
        action="store_true",
        help="Run in command-line mode.",
    )
    parser.add_argument(
        "--output-xlsx",
        default=None,
        help="Excel workbook path (default: compare_tags_results.xlsx).",
    )
    return parser.parse_args()


def run_comparison(
    object_ids: list[str],
    output_xlsx: str,
    progress: ProgressCallback | None = None,
    field_map: tuple[FieldMapping, ...] = FIELD_MAP,
) -> tuple[int, str, int, dict[str, int]]:
    differences = []
    output_rows = []
    checked = 0
    browser_error = False
    browser_error_message = ""
    last_progress_total: int | None = None

    def update_progress(
        completed: int | None, total: int | None, message: str
    ) -> None:
        nonlocal last_progress_total
        if total is not None:
            last_progress_total = total
        report_progress(progress, completed, total, message)

    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(headless=False)
            page = browser.new_page()
            if not object_ids:
                checked, differences, output_rows = report_all_records(
                    page, update_progress, field_map
                )
                print(f"\nFinished: {checked} unique Object IDs checked.")
            else:
                checked = len(object_ids)
                catalog_records = all_catalogit_entries(page, update_progress, field_map)
                update_progress(0, checked, "Checking selected Object IDs…")
                for index, object_id in enumerate(object_ids, start=1):
                    object_id = clean_object_id(object_id)
                    update_progress(
                        index - 1,
                        checked,
                        f"Checking Object ID {object_id} ({index}/{checked})…",
                    )
                    try:
                        pastperfect = find_record(page, object_id, "pastperfect")
                        catalogit = find_record(
                            page, object_id, "catalogit", catalog_records=catalog_records
                        )
                        mismatch, mismatch_rows = compare_records(
                            object_id, pastperfect, catalogit, field_map
                        )
                        if mismatch:
                            differences.append(mismatch)
                        output_rows.extend(mismatch_rows)
                    except (ValueError, PlaywrightError) as error:
                        message = f"Object ID {object_id}: {error}"
                        differences.append(message)
                        output_rows.append(
                            OutputRow(
                                category="lookup_error",
                                object_id=object_id,
                                status="ERROR",
                                details=str(error),
                            )
                        )
                    update_progress(
                        index,
                        checked,
                        f"Checked Object ID {object_id} ({index}/{checked})",
                    )
                print(f"\nFinished: {len(object_ids)} Object IDs checked.")
            browser.close()
    except (PlaywrightError, RuntimeError) as error:
        print(f"Browser error: {error}", file=sys.stderr)
        browser_error = True
        browser_error_message = str(error)
        differences.append(f"Browser error: {error}")
        output_rows.append(
            OutputRow(
                category="browser_error",
                status="ERROR",
                details=str(error),
            )
        )

    output_rows.append(
        OutputRow(
            category="summary",
            status="FAILED" if browser_error else "COMPLETED",
            details=(
                f"{checked} Object IDs checked; {len(differences)} issue(s) found."
                if differences
                else f"{checked} Object IDs checked; no differences found."
            ),
        )
    )
    if last_progress_total is not None:
        update_progress(
            last_progress_total,
            last_progress_total,
            "Writing Excel report…",
        )
    category_counts = count_issues(output_rows)
    try:
        write_xlsx(output_xlsx, output_rows, checked)
        print(f"Workbook report written to: {output_xlsx}")
    except OSError as error:
        print(f"Could not write workbook report: {error}", file=sys.stderr)
        return 2, f"Could not write workbook: {error}", checked, category_counts
    if last_progress_total is not None:
        update_progress(last_progress_total, last_progress_total, "Report saved.")

    print("\nDifferences:")
    if differences:
        for difference in differences:
            print(f"\n{difference}")
    else:
        print("No differences found.")
    if browser_error:
        return 2, f"Browser error: {browser_error_message}", checked, category_counts
    if differences:
        message = f"Completed with {len(differences)} issue(s). Workbook: {output_xlsx}"
        return 1, message, checked, category_counts
    return 0, f"Completed without mismatches. Workbook: {output_xlsx}", checked, category_counts


def format_duration(seconds: float) -> str:
    remaining = max(0, int(seconds))
    minutes, seconds_part = divmod(remaining, 60)
    hours, minutes = divmod(minutes, 60)
    if hours:
        return f"{hours}h {minutes}m"
    if minutes:
        return f"{minutes}m {seconds_part}s"
    return f"{seconds_part}s"


def build_mapping_table(
    parent: ttk.Frame, mappings: tuple[FieldMapping, ...]
) -> Callable[[], tuple[FieldMapping, ...]]:
    current = mappings
    parent.columnconfigure(0, weight=1)
    parent.rowconfigure(1, weight=1)
    ttk.Label(
        parent,
        text=(
            "Separate aliases with commas, in priority order. The first non-empty field is used.\n"
            "Use the field labels shown on each site. Records are still matched by Object ID.\n"
            "Example: Print Size | Print Size | Size, Dimensions, Dimension Notes"
        ),
        style="Rose.TLabel",
        wraplength=720,
    ).grid(row=0, column=0, sticky="w", pady=(0, 14))
    table_frame = ttk.Frame(parent, style="Rose.TFrame")
    table_frame.grid(row=1, column=0, sticky="nsew")
    table_frame.columnconfigure(0, weight=1)
    table_frame.rowconfigure(0, weight=1)
    table = ttk.Treeview(
        table_frame, columns=("name", "pastperfect", "catalogit"),
        show="headings", selectmode="browse", height=6,
    )
    for key, label in (
        ("name", "Comparison name"),
        ("pastperfect", "PastPerfect fields"),
        ("catalogit", "CatalogIt fields"),
    ):
        table.heading(key, text=label)
        table.column(key, width=220, minwidth=100)
    table.grid(row=0, column=0, sticky="nsew")
    scroll = ttk.Scrollbar(table_frame, orient="vertical", command=table.yview)
    scroll.grid(row=0, column=1, sticky="ns")
    table.configure(yscrollcommand=scroll.set)

    editor = ttk.Frame(parent, style="Rose.TFrame")
    editor.grid(row=2, column=0, sticky="ew", pady=(14, 0))
    editor.columnconfigure(1, weight=1)
    cells = [tk.StringVar(master=parent) for _ in range(3)]
    for index, label in enumerate(
        ("Comparison name", "PastPerfect aliases", "CatalogIt aliases")
    ):
        ttk.Label(editor, text=label, style="Rose.TLabel").grid(
            row=index, column=0, sticky="w", padx=(0, 12), pady=4
        )
        ttk.Entry(editor, textvariable=cells[index]).grid(
            row=index, column=1, sticky="ew", pady=4
        )
    notice = tk.StringVar(value="Add or update a row to save it. Changes apply to the next run.")
    ttk.Label(parent, textvariable=notice, style="Rose.TLabel", wraplength=720).grid(
        row=4, column=0, sticky="w", pady=(12, 0)
    )

    def refresh() -> None:
        table.delete(*table.get_children())
        for index, (name, pp, ci) in enumerate(current):
            table.insert(
                "", "end", iid=str(index), values=(name, ", ".join(pp), ", ".join(ci))
            )

    def select_row(event: tk.Event) -> None:
        selected = table.selection()
        if not selected:
            return
        name, pp, ci = current[int(selected[0])]
        for cell, text in zip(cells, (name, ", ".join(pp), ", ".join(ci))):
            cell.set(text)

    def commit(rows: list[FieldMapping]) -> None:
        nonlocal current
        names = [label_key(row[0]) for row in rows]
        if not rows:
            messagebox.showerror("Field mappings", "Keep at least one comparison.", parent=parent)
            return
        if len(set(names)) != len(names):
            messagebox.showerror(
                "Field mappings", "Use a unique comparison name for each row.", parent=parent
            )
            return
        updated = tuple(rows)
        try:
            save_field_map(updated)
        except OSError as error:
            messagebox.showerror(
                "Field mappings", f"Could not save field mappings: {error}", parent=parent
            )
            return
        current = updated
        refresh()
        for cell in cells:
            cell.set("")
        notice.set("Saved. These comparisons will be used for the next run.")

    def apply_row(update: bool) -> None:
        selected = table.selection()
        if update and not selected:
            messagebox.showerror("Field mappings", "Select a row to update.", parent=parent)
            return
        try:
            row = field_mapping(*(cell.get() for cell in cells))
        except ValueError as error:
            messagebox.showerror("Field mappings", str(error), parent=parent)
            return
        rows = list(current)
        if update:
            rows[int(selected[0])] = row
        else:
            rows.append(row)
        commit(rows)

    def remove_row() -> None:
        selected = table.selection()
        if not selected:
            messagebox.showerror("Field mappings", "Select a row to remove.", parent=parent)
            return
        rows = list(current)
        del rows[int(selected[0])]
        commit(rows)

    actions = ttk.Frame(parent, style="Rose.TFrame")
    actions.grid(row=3, column=0, sticky="e", pady=(12, 0))
    for text, command in (
        ("Add row", lambda: apply_row(False)),
        ("Update selected", lambda: apply_row(True)),
        ("Remove selected", remove_row),
    ):
        ttk.Button(actions, text=text, command=command, style="Rose.TButton").pack(
            side="left", padx=(8, 0)
        )
    table.bind("<<TreeviewSelect>>", select_row)
    refresh()
    return lambda: current


def launch_gui(output_path: str, initial_ids: list[str]) -> None:
    splash = tk.Tk()
    splash.overrideredirect(True)
    splash.configure(bg="#171717")
    splash_width, splash_height = 920, 400
    left = (splash.winfo_screenwidth() - splash_width) // 2
    top = (splash.winfo_screenheight() - splash_height) // 2
    splash.geometry(f"{splash_width}x{splash_height}+{left}+{top}")

    rose_image = tk.PhotoImage(file=str(ROSE_IMAGE_PATH)).subsample(3, 3)
    splash_content = tk.Frame(splash, bg="#171717")
    splash_content.pack(expand=True)
    tk.Label(splash_content, image=rose_image, bg="#171717").pack(
        side="left", padx=(24, 34)
    )
    brand = tk.Frame(splash_content, bg="#171717")
    brand.pack(side="left")
    for text, color in (("ro", "#ffffff"), ("S", "#d94b55"), ("eChecker", "#ffffff")):
        tk.Label(
            brand,
            text=text,
            font=("Segoe UI", 40, "bold"),
            fg=color,
            bg="#171717",
        ).pack(side="left")
    tk.Label(
        brand,
        text="PastPerfect  ×  CatalogIt",
        font=("Segoe UI", 12),
        fg="#c7c3c2",
        bg="#171717",
    ).pack(anchor="w", pady=(8, 0))
    splash.after(5000, splash.destroy)
    splash.mainloop()

    root = tk.Tk()
    root.title("roSeChecker")
    root.configure(bg="#fffaf8")
    root.geometry("820x680")
    root.minsize(700, 620)
    try:
        mappings = load_field_map()
    except (OSError, ValueError) as error:
        messagebox.showerror("Field mappings", str(error), parent=root)
        root.destroy()
        return

    style = ttk.Style(root)
    style.configure("Rose.TFrame", background="#fffaf8")
    style.configure(
        "Rose.TLabel",
        background="#fffaf8",
        foreground="#332b29",
        font=("Segoe UI", 10),
    )
    style.configure(
        "RoseTitle.TLabel",
        background="#fffaf8",
        foreground="#8d1b32",
        font=("Segoe UI", 24, "bold"),
    )
    style.configure("Rose.TButton", font=("Segoe UI", 10), padding=(12, 7))

    tabs = ttk.Notebook(root)
    tabs.pack(fill="both", expand=True)
    frame = ttk.Frame(tabs, padding=28, style="Rose.TFrame")
    tabs.add(frame, text="Comparison")
    mapping_tab = ttk.Frame(tabs, padding=28, style="Rose.TFrame")
    tabs.add(mapping_tab, text="Field mappings")
    get_mappings = build_mapping_table(mapping_tab, mappings)
    frame.columnconfigure(0, weight=1)

    header = ttk.Frame(frame, style="Rose.TFrame")
    header.grid(row=0, column=0, sticky="ew")
    home_rose = tk.PhotoImage(master=root, file=str(ROSE_IMAGE_PATH)).subsample(12, 12)
    ttk.Label(header, image=home_rose, style="Rose.TLabel").pack(
        side="left", padx=(0, 15)
    )
    ttk.Label(header, text="roSeChecker", style="RoseTitle.TLabel").pack(
        side="left"
    )
    ttk.Label(
        frame,
        text="Compare public PastPerfect and CatalogIt records.",
        style="Rose.TLabel",
    ).grid(row=1, column=0, sticky="w", pady=(3, 22))

    ttk.Label(
        frame,
        text="Object IDs (optional; leave blank to scan all records)",
        style="Rose.TLabel",
    ).grid(row=2, column=0, sticky="w", pady=(0, 6))
    ids_entry = ttk.Entry(frame)
    ids_entry.grid(row=3, column=0, sticky="ew")
    if initial_ids:
        ids_entry.insert(0, ", ".join(initial_ids))

    ttk.Label(
        frame,
        text=f"Reports save automatically in:\n{Path(output_path).parent.resolve()}",
        style="Rose.TLabel",
        wraplength=720,
    ).grid(row=4, column=0, sticky="w", pady=(18, 0))

    status_var = tk.StringVar(value="Ready")
    ttk.Label(
        frame,
        textvariable=status_var,
        style="Rose.TLabel",
        wraplength=620,
    ).grid(row=5, column=0, sticky="w", pady=(20, 8))
    progress = ttk.Progressbar(frame, mode="indeterminate", maximum=1)
    progress.grid(row=6, column=0, sticky="ew")
    progress_info = ttk.Frame(frame, style="Rose.TFrame")
    progress_info.grid(row=7, column=0, sticky="ew", pady=(5, 0))
    percent_var = tk.StringVar(value="—")
    eta_var = tk.StringVar(value="Estimated time remaining: —")
    ttk.Label(progress_info, textvariable=percent_var, style="Rose.TLabel").pack(
        side="left"
    )
    ttk.Label(progress_info, textvariable=eta_var, style="Rose.TLabel").pack(
        side="right"
    )

    buttons = ttk.Frame(frame, style="Rose.TFrame")
    buttons.grid(row=8, column=0, sticky="e", pady=(20, 0))
    results_frame = ttk.Frame(frame, style="Rose.TFrame")
    results_frame.grid(row=9, column=0, sticky="ew", pady=(12, 0))
    results_frame.columnconfigure(0, weight=1)
    results_frame.columnconfigure(1, weight=1)
    results_title = tk.StringVar()
    ttk.Label(results_frame, textvariable=results_title, style="Rose.TLabel").grid(
        row=0, column=0, columnspan=2, sticky="w", pady=(0, 4)
    )
    result_vars = {}
    for index, (category, _) in enumerate(ISSUE_CATEGORIES):
        result_vars[category] = tk.StringVar()
        ttk.Label(
            results_frame, textvariable=result_vars[category], style="Rose.TLabel"
        ).grid(row=1 + index // 2, column=index % 2, sticky="w")
    results_frame.grid_remove()
    is_running = False
    progress_mode: str | None = None
    estimate_started: float | None = None
    progress_updates: Queue[tuple[int | None, int | None, str]] = Queue()
    run_results: Queue[tuple[int, str, int, dict[str, int]]] = Queue()
    last_progress: tuple[int | None, int | None, str] | None = None

    def update_progress(
        completed: int | None, total: int | None, message: str
    ) -> None:
        nonlocal progress_mode, estimate_started
        status_var.set(message)
        if total is None:
            if progress_mode != "indeterminate":
                progress.stop()
                progress.configure(mode="indeterminate")
                progress.start(12)
                progress_mode = "indeterminate"
            percent_var.set("—")
            eta_var.set("Estimating time remaining…")
            return

        if progress_mode != "determinate":
            progress.stop()
            progress.configure(mode="determinate")
            progress_mode = "determinate"
            estimate_started = time.monotonic()

        total = max(0, total)
        completed = max(0, completed or 0)
        progress.configure(maximum=max(1, total), value=min(completed, total))
        percent = 100 if total == 0 else min(100, completed / total * 100)
        percent_var.set(f"{percent:.0f}%")
        if completed >= total:
            eta_var.set("Finishing report…")
        elif not completed or estimate_started is None:
            eta_var.set("Estimating time remaining…")
        else:
            elapsed = time.monotonic() - estimate_started
            eta_seconds = elapsed * (total - completed) / completed
            eta_var.set(f"Estimated time remaining: {format_duration(eta_seconds)}")

    def finish_run(
        code: int, message: str, checked: int, counts: dict[str, int]
    ) -> None:
        nonlocal is_running, progress_mode
        is_running = False
        progress.stop()
        progress.configure(mode="determinate", maximum=100, value=100 if code != 2 else 0)
        progress_mode = "determinate"
        percent_var.set("100%" if code != 2 else "—")
        eta_var.set("Complete" if code != 2 else "Stopped")
        run_button.configure(state="normal")
        status_var.set(message)
        title = "Partial results" if code == 2 else "Results"
        results_title.set(f"{title} — {checked:,} Object IDs checked (issue rows)")
        for category, label in ISSUE_CATEGORIES:
            result_vars[category].set(f"{label}: {counts[category]:,}")
        results_frame.grid()
        if code == 2:
            messagebox.showerror("roseCheck", message, parent=root)

    def poll_updates() -> None:
        nonlocal last_progress
        received_update = False
        while True:
            try:
                last_progress = progress_updates.get_nowait()
                received_update = True
            except Empty:
                break

        if received_update and last_progress is not None:
            update_progress(*last_progress)
        elif last_progress is not None and last_progress[1] is not None:
            update_progress(*last_progress)

        try:
            result = run_results.get_nowait()
        except Empty:
            result = None
        if result is not None:
            finish_run(*result)

        if is_running:
            root.after(250, poll_updates)

    def start_run() -> None:
        nonlocal is_running, estimate_started, last_progress, progress_mode
        if is_running:
            return

        stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        output_file = str(Path(output_path).with_name(f"rOseChecker-{stamp}.xlsx"))

        object_ids = [
            value for value in re.split(r"[,;\s]+", ids_entry.get().strip()) if value
        ]
        run_mappings = get_mappings()
        is_running = True
        results_frame.grid_remove()
        run_button.configure(state="disabled")
        progress.stop()
        progress.configure(mode="indeterminate")
        progress.start(12)
        progress_mode = "indeterminate"
        estimate_started = None
        last_progress = None
        percent_var.set("—")
        eta_var.set("Estimating time remaining…")
        status_var.set("Opening the browser and comparing records…")

        def queue_progress(
            completed: int | None, total: int | None, message: str
        ) -> None:
            progress_updates.put((completed, total, message))

        def work() -> None:
            run_results.put(
                run_comparison(object_ids, output_file, queue_progress, run_mappings)
            )

        threading.Thread(target=work, daemon=True).start()
        root.after(0, poll_updates)

    def close_window() -> None:
        if is_running:
            messagebox.showwarning(
                "roseCheck",
                "Wait for the comparison to finish before closing.",
                parent=root,
            )
            return
        root.destroy()

    run_button = ttk.Button(
        buttons,
        text="Run comparison",
        command=start_run,
        style="Rose.TButton",
    )
    run_button.pack(side="left", padx=(0, 8))
    ttk.Button(
        buttons,
        text="Exit",
        command=close_window,
        style="Rose.TButton",
    ).pack(side="left")
    root.protocol("WM_DELETE_WINDOW", close_window)
    root.mainloop()


def main() -> int:
    args = parse_args()
    default_output = (
        str(APP_DATA_PATH / "reports" / "compare_tags_results.xlsx")
        if PACKAGED else "compare_tags_results.xlsx"
    )
    output_path = args.output_xlsx or default_output
    cli_requested = (
        args.cli
        or bool(args.object_ids)
        or args.output_xlsx is not None
    )
    if args.gui or not cli_requested:
        launch_gui(output_path, args.object_ids)
        return 0
    try:
        mappings = load_field_map()
    except (OSError, ValueError) as error:
        print(f"Could not load field mappings: {error}", file=sys.stderr)
        return 2
    code, _, _, _ = run_comparison(args.object_ids, output_path, field_map=mappings)
    return code


if __name__ == "__main__":
    raise SystemExit(main())
