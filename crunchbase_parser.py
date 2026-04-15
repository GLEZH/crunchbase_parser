#!/usr/bin/env python3
from __future__ import annotations

import argparse
import csv
import json
import os
import re
import sys
import time
import traceback
import uuid
from pathlib import Path
from typing import Any

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright


API_URL = "https://www.crunchbase.com/v4/data/searches/organization.companies"
SOURCE = "slug_advanced_search"
MAX_RESULTS_PER_SEARCH = 750
ILLEGAL_XLSX_CHARS_RE = re.compile(r"[\x00-\x08\x0B-\x0C\x0E-\x1F]")
REFERER = (
    "https://www.crunchbase.com/discover/organization.companies/"
    "021655331025112d4c0fee2401503c85"
)
LOGIN_URL = "https://www.crunchbase.com/login"

DEFAULT_FIELD_IDS = [
    "identifier",
    "ipo_status",
    "last_equity_funding_type",
    "hub_tags",
    "founded_on",
    "last_funding_at",
    "num_funding_rounds",
    "revenue_range",
    "num_employees_enum",
    "last_funding_total",
    "last_equity_funding_total",
    "num_founders",
    "funding_total",
    "equity_funding_total",
    "num_investors",
    "website",
    "description",
    "short_description",
    "operating_status",
    "company_type",
    "location_identifiers",
    "location_group_identifiers",
    "hq_postal_code",
    "founder_identifiers",
    "categories",
    "category_groups",
    "primary_category",
    "investor_type",
    "funding_stage",
    "last_funding_type",
    "lead_investors",
    "investor_identifiers",
    "num_lead_investors",
    "growth_score_tier",
    "heat_score_tier",
    "last_key_employee_change_date",
    "last_layoff_date",
    "semrush_visits_latest_month",
    "semrush_visits_latest_6_months_avg",
    "semrush_visits_mom_pct",
    "semrush_visit_duration",
    "semrush_visit_duration_mom_pct",
    "semrush_visit_pageviews",
    "semrush_visit_pageview_mom_pct",
    "semrush_bounce_rate",
    "semrush_bounce_rate_mom_pct",
    "semrush_global_rank",
    "semrush_global_rank_mom",
    "semrush_global_rank_mom_pct",
    "builtwith_num_technologies_used",
    "apptopia_total_apps",
    "apptopia_total_downloads",
    "siftery_num_products",
    "ipqwery_num_patent_granted",
    "ipqwery_num_trademark_registered",
    "ipqwery_popular_patent_category",
    "ipqwery_popular_trademark_class",
    "aberdeen_site_it_spend",
    "private_tags",
    "num_private_notes",
    "num_xrm_deals",
    "diversity_spotlights",
    "exited_on",
    "num_articles",
    "num_portfolio_organizations",
    "num_investments_funding_rounds",
    "num_lead_investments",
    "num_diversity_spotlight_investments",
    "num_exits",
    "num_founder_alumni",
    "num_acquisitions",
    "acquisition_status",
    "acquisition_announced_on",
    "acquisition_identifier",
    "acquirer_identifier",
    "acquisition_price",
]

BASIC_FIELD_IDS = [
    "identifier",
    "ipo_status",
    "founded_on",
    "last_funding_at",
    "num_employees_enum",
    "last_funding_total",
    "last_equity_funding_total",
    "funding_total",
    "equity_funding_total",
    "short_description",
    "location_identifiers",
    "founder_identifiers",
    "categories",
    "category_groups",
    "primary_category",
    "investor_type",
    "funding_stage",
    "last_funding_type",
    "investor_identifiers",
    "diversity_spotlights",
    "exited_on",
    "num_investments_funding_rounds",
    "num_diversity_spotlight_investments",
    "num_exits",
    "acquisition_announced_on",
    "acquisition_identifier",
    "acquirer_identifier",
    "acquisition_price",
]


class RestartRequested(RuntimeError):
    pass


def load_dotenv(dotenv_path: Path = Path(".env")) -> None:
    if not dotenv_path.exists():
        return

    for raw_line in dotenv_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip("'").strip('"')
        if key and key not in os.environ:
            os.environ[key] = value


def set_env_value(dotenv_path: Path, key: str, value: str) -> None:
    lines: list[str] = []
    if dotenv_path.exists():
        lines = dotenv_path.read_text(encoding="utf-8").splitlines()

    updated = False
    new_lines: list[str] = []
    for line in lines:
        if line.strip().startswith(f"{key}="):
            new_lines.append(f"{key}={value}")
            updated = True
        else:
            new_lines.append(line)

    if not updated:
        new_lines.append(f"{key}={value}")

    dotenv_path.write_text("\n".join(new_lines) + "\n", encoding="utf-8")
    os.environ[key] = value


def delete_env_value(dotenv_path: Path, key: str) -> None:
    if not dotenv_path.exists():
        os.environ.pop(key, None)
        return

    new_lines = [
        line
        for line in dotenv_path.read_text(encoding="utf-8").splitlines()
        if not line.strip().startswith(f"{key}=")
    ]
    dotenv_path.write_text("\n".join(new_lines) + ("\n" if new_lines else ""), encoding="utf-8")
    os.environ.pop(key, None)


def format_http_error(exc: requests.HTTPError) -> str:
    response = exc.response
    if response is None:
        return str(exc)

    details = ""
    try:
        payload = response.json()
        if isinstance(payload, list):
            details = "; ".join(
                item.get("message", str(item)) if isinstance(item, dict) else str(item)
                for item in payload
            )
        elif isinstance(payload, dict):
            details = json.dumps(payload, ensure_ascii=False)
    except ValueError:
        text = response.text.strip()
        if text:
            details = text[:1000]

    message = f"HTTP {response.status_code} for {response.url}"
    if details:
        message += f": {details}"
    return message


def extract_http_error_messages(exc: requests.HTTPError) -> list[str]:
    response = exc.response
    if response is None:
        return [str(exc)]
    try:
        payload = response.json()
    except ValueError:
        text = response.text.strip()
        return [text] if text else [str(exc)]

    if isinstance(payload, list):
        messages: list[str] = []
        for item in payload:
            if isinstance(item, dict):
                message = item.get("message")
                if message:
                    messages.append(str(message))
            else:
                messages.append(str(item))
        return messages or [str(payload)]
    if isinstance(payload, dict):
        return [json.dumps(payload, ensure_ascii=False)]
    return [str(payload)]


def is_auth_error(exc: requests.HTTPError) -> bool:
    response = exc.response
    if response is None:
        return False
    if response.status_code not in {401, 403}:
        return False

    text = ""
    try:
        payload = response.json()
        text = json.dumps(payload, ensure_ascii=False).lower()
    except ValueError:
        text = response.text.lower()

    auth_markers = [
        "login",
        "sign in",
        "unauth",
        "session",
        "expired",
        "forbidden",
        "auth",
    ]
    return any(marker in text for marker in auth_markers)


def is_permissions_workspace_error(exc: requests.HTTPError) -> bool:
    messages = " ; ".join(extract_http_error_messages(exc)).lower()
    markers = [
        "search limit cannot exceed 15",
        "insufficient permissions to select field",
        "insufficient permissions to read field",
        "missing workspace id",
    ]
    return any(marker in messages for marker in markers)


def build_cookie_header(cookies: list[dict[str, Any]]) -> str:
    pairs: list[str] = []
    for cookie in cookies:
        name = cookie.get("name")
        value = cookie.get("value")
        domain = cookie.get("domain", "")
        if not name or value is None:
            continue
        if "crunchbase.com" not in domain and domain not in {"", None}:
            continue
        pairs.append(f"{name}={value}")
    return "; ".join(pairs)


def refresh_auth_via_browser(
    email: str,
    password: str,
    dotenv_path: Path = Path(".env"),
    headless: bool = True,
    timeout_ms: int = 60000,
) -> tuple[str, str]:
    client_app_instance_id = os.getenv("CRUNCHBASE_CLIENT_APP_INSTANCE_ID") or str(uuid.uuid4())

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=headless)
        context = browser.new_context()
        page = context.new_page()
        page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=timeout_ms)

        for selector in [
            "#onetrust-accept-btn-handler",
            "#onetrust-reject-all-handler",
            "button:has-text('ACCEPT ALL')",
            "button:has-text('DECLINE ALL')",
        ]:
            try:
                page.locator(selector).click(timeout=1500)
                break
            except PlaywrightTimeoutError:
                continue
            except Exception:
                continue

        page.locator("input[type='email']").fill(email, timeout=timeout_ms)
        page.locator("input[type='password']").fill(password, timeout=timeout_ms)
        page.locator("button[type='submit']:has-text('Log In')").click(timeout=timeout_ms)

        try:
            page.wait_for_url(lambda url: "/login" not in url, timeout=timeout_ms)
        except PlaywrightTimeoutError:
            pass

        page.wait_for_timeout(5000)
        cookies = context.cookies()
        browser.close()

    cookie_header = build_cookie_header(cookies)
    if "authcookie=" not in cookie_header:
        raise RuntimeError(
            "Browser login did not yield Crunchbase auth cookies. "
            "Check credentials, captcha, or 2FA requirements."
        )

    set_env_value(dotenv_path, "CRUNCHBASE_COOKIE", cookie_header)
    set_env_value(dotenv_path, "CRUNCHBASE_CLIENT_APP_INSTANCE_ID", client_app_instance_id)
    return cookie_header, client_app_instance_id


def ensure_auth(
    dotenv_path: Path = Path(".env"),
    force_refresh: bool = False,
) -> tuple[str | None, str | None]:
    cookie = os.getenv("CRUNCHBASE_COOKIE")
    client_app_instance_id = os.getenv("CRUNCHBASE_CLIENT_APP_INSTANCE_ID")

    if cookie and not force_refresh:
        return cookie, client_app_instance_id

    email = os.getenv("CRUNCHBASE_EMAIL")
    password = os.getenv("CRUNCHBASE_PASSWORD")
    if not email or not password:
        return cookie, client_app_instance_id

    headless = os.getenv("CRUNCHBASE_HEADLESS", "true").lower() not in {"0", "false", "no"}
    return refresh_auth_via_browser(
        email=email,
        password=password,
        dotenv_path=dotenv_path,
        headless=headless,
    )


def auto_relogin(dotenv_path: Path = Path(".env")) -> bool:
    email = os.getenv("CRUNCHBASE_EMAIL")
    password = os.getenv("CRUNCHBASE_PASSWORD")
    if not email or not password:
        return False
    ensure_auth(dotenv_path=dotenv_path, force_refresh=True)
    return True


def use_basic_mode() -> bool:
    return os.getenv("CRUNCHBASE_SAFE_MODE", "false").lower() in {"1", "true", "yes", "on"}


def get_active_field_ids() -> list[str]:
    return BASIC_FIELD_IDS if use_basic_mode() else DEFAULT_FIELD_IDS


def get_active_limit(requested_limit: int) -> int:
    if use_basic_mode():
        return min(requested_limit, 15)
    return requested_limit


def build_session(cookie_header: str, client_app_instance_id: str | None) -> requests.Session:
    session = requests.Session()
    session.headers.update(
        {
            "Accept": "application/json, text/plain, */*",
            "Content-Type": "application/json",
            "Origin": "https://www.crunchbase.com",
            "Referer": REFERER,
            "User-Agent": (
                "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/140.0.0.0 Safari/537.36"
            ),
            "X-Requested-With": "XMLHttpRequest",
            "Cookie": cookie_header,
        }
    )
    if client_app_instance_id:
        session.headers["X-Cb-Client-App-Instance-Id"] = client_app_instance_id
    return session


def build_payload(
    field_ids: list[str],
    limit: int,
    query: list[dict[str, Any]] | None = None,
    order: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    return {
        "field_ids": field_ids,
        "order": order or [{"field_id": "rank_org_company", "sort": "asc"}],
        "query": query or [],
        "field_aggregators": [],
        "collection_id": "organization.companies",
        "limit": limit,
    }


def post_search(
    session: requests.Session,
    payload: dict[str, Any],
    timeout: int,
    after_id: str | None = None,
) -> dict[str, Any]:
    params = {"source": SOURCE}
    request_payload = dict(payload)
    if after_id:
        request_payload["after_id"] = after_id

    response = session.post(API_URL, params=params, json=request_payload, timeout=timeout)
    response.raise_for_status()
    return response.json()


def get_entities(data: dict[str, Any]) -> list[dict[str, Any]]:
    for key in ("entities", "items", "results"):
        value = data.get(key)
        if isinstance(value, list):
            return value

    nested = data.get("data")
    if isinstance(nested, dict):
        for key in ("entities", "items", "results"):
            value = nested.get(key)
            if isinstance(value, list):
                return value

    return []


def get_total_count(data: dict[str, Any]) -> int | None:
    value = data.get("count")
    return value if isinstance(value, int) else None


def get_next_after_id(data: dict[str, Any], entities: list[dict[str, Any]]) -> str | None:
    for container in (data, data.get("data", {})):
        if not isinstance(container, dict):
            continue
        for key in ("next_after_id", "after_id", "next_after"):
            value = container.get(key)
            if isinstance(value, str) and value:
                return value

    last = entities[-1] if entities else None
    if isinstance(last, dict):
        identifier = last.get("identifier")
        if isinstance(identifier, dict):
            value = identifier.get("uuid") or identifier.get("permalink")
            if isinstance(value, str) and value:
                return value
        for key in ("uuid", "id"):
            value = last.get(key)
            if isinstance(value, str) and value:
                return value

    return None


def to_scalar(value: Any) -> Any:
    if isinstance(value, dict):
        for key in ("value", "name", "short_name", "title", "permalink", "uuid"):
            if key in value:
                return to_scalar(value[key])
        return json.dumps(value, ensure_ascii=False)
    if isinstance(value, list):
        flattened = [to_scalar(item) for item in value]
        return " | ".join("" if item is None else str(item) for item in flattened)
    return value


def sanitize_excel_value(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, str):
        cleaned = ILLEGAL_XLSX_CHARS_RE.sub("", value)
        return cleaned[:32767]
    return value


def normalize_entity(entity: dict[str, Any], field_ids: list[str]) -> dict[str, Any]:
    properties = entity.get("properties", {})
    if not isinstance(properties, dict):
        properties = {}

    row: dict[str, Any] = {}
    for field_id in field_ids:
        row[field_id] = to_scalar(properties.get(field_id, entity.get(field_id)))

    identifier = properties.get("identifier", entity.get("identifier"))
    if isinstance(identifier, dict):
        row["organization_name"] = identifier.get("value") or identifier.get("name")
        row["permalink"] = identifier.get("permalink")
        row["uuid"] = identifier.get("uuid") or entity.get("uuid")
    else:
        row["organization_name"] = None
        row["permalink"] = None
        row["uuid"] = entity.get("uuid")

    row["raw"] = json.dumps(entity, ensure_ascii=False)
    return row


def write_csv(rows: list[dict[str, Any]], output_path: Path, field_ids: list[str]) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = ["organization_name", "permalink", "uuid", *field_ids, "raw"]

    with output_path.open("w", encoding="utf-8", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def write_json(rows: list[dict[str, Any]], output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(
        json.dumps(rows, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def write_xlsx(rows: list[dict[str, Any]], output_path: Path, field_ids: list[str]) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Crunchbase Companies"

    fieldnames = ["organization_name", "permalink", "uuid", *field_ids]
    headers = {
        "organization_name": "Organization Name",
        "permalink": "Permalink",
        "uuid": "UUID",
        "identifier": "Identifier",
        "ipo_status": "IPO Status",
        "last_equity_funding_type": "Last Equity Funding Type",
        "hub_tags": "Hub Tags",
        "founded_on": "Founded On",
        "last_funding_at": "Last Funding At",
        "num_funding_rounds": "Funding Rounds",
        "revenue_range": "Revenue Range",
        "num_employees_enum": "Employees",
        "last_funding_total": "Last Funding Total",
        "last_equity_funding_total": "Last Equity Funding Total",
        "num_founders": "Founders Count",
        "funding_total": "Funding Total",
        "equity_funding_total": "Equity Funding Total",
        "num_investors": "Investors Count",
        "website": "Website",
        "description": "Description",
        "short_description": "Short Description",
        "operating_status": "Operating Status",
        "company_type": "Company Type",
        "location_identifiers": "Locations",
        "location_group_identifiers": "Location Groups",
        "hq_postal_code": "HQ Postal Code",
        "founder_identifiers": "Founders",
        "categories": "Categories",
        "category_groups": "Category Groups",
        "primary_category": "Primary Category",
        "investor_type": "Investor Type",
        "funding_stage": "Funding Stage",
        "last_funding_type": "Last Funding Type",
        "lead_investors": "Lead Investors",
        "investor_identifiers": "Investors",
        "num_lead_investors": "Lead Investors Count",
        "growth_score_tier": "Growth Score Tier",
        "heat_score_tier": "Heat Score Tier",
        "last_key_employee_change_date": "Last Key Employee Change",
        "last_layoff_date": "Last Layoff Date",
        "semrush_visits_latest_month": "Semrush Visits Latest Month",
        "semrush_visits_latest_6_months_avg": "Semrush Visits 6M Avg",
        "semrush_visits_mom_pct": "Semrush Visits MoM %",
        "semrush_visit_duration": "Semrush Visit Duration",
        "semrush_visit_duration_mom_pct": "Semrush Visit Duration MoM %",
        "semrush_visit_pageviews": "Semrush Pageviews",
        "semrush_visit_pageview_mom_pct": "Semrush Pageviews MoM %",
        "semrush_bounce_rate": "Semrush Bounce Rate",
        "semrush_bounce_rate_mom_pct": "Semrush Bounce Rate MoM %",
        "semrush_global_rank": "Semrush Global Rank",
        "semrush_global_rank_mom": "Semrush Global Rank MoM",
        "semrush_global_rank_mom_pct": "Semrush Global Rank MoM %",
        "builtwith_num_technologies_used": "BuiltWith Technologies",
        "apptopia_total_apps": "Apptopia Total Apps",
        "apptopia_total_downloads": "Apptopia Total Downloads",
        "siftery_num_products": "Siftery Products",
        "ipqwery_num_patent_granted": "Patents Granted",
        "ipqwery_num_trademark_registered": "Trademarks Registered",
        "ipqwery_popular_patent_category": "Popular Patent Category",
        "ipqwery_popular_trademark_class": "Popular Trademark Class",
        "aberdeen_site_it_spend": "Aberdeen Site IT Spend",
        "private_tags": "Private Tags",
        "num_private_notes": "Private Notes",
        "num_xrm_deals": "XRM Deals",
        "diversity_spotlights": "Diversity Spotlights",
        "exited_on": "Exited On",
        "num_articles": "Articles Count",
        "num_portfolio_organizations": "Portfolio Organizations",
        "num_investments_funding_rounds": "Investments Funding Rounds",
        "num_lead_investments": "Lead Investments",
        "num_diversity_spotlight_investments": "Diversity Spotlight Investments",
        "num_exits": "Exits",
        "num_founder_alumni": "Founder Alumni",
        "num_acquisitions": "Acquisitions",
        "acquisition_status": "Acquisition Status",
        "acquisition_announced_on": "Acquisition Announced On",
        "acquisition_identifier": "Acquisition Identifier",
        "acquirer_identifier": "Acquirer Identifier",
        "acquisition_price": "Acquisition Price",
    }

    header_fill = PatternFill(fill_type="solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    for column_index, fieldname in enumerate(fieldnames, start=1):
        cell = sheet.cell(row=1, column=column_index, value=headers.get(fieldname, fieldname))
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_index, row in enumerate(rows, start=2):
        for column_index, fieldname in enumerate(fieldnames, start=1):
            value = row.get(fieldname)
            cell = sheet.cell(
                row=row_index,
                column=column_index,
                value=sanitize_excel_value(value),
            )
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if fieldname in {"website", "permalink"} and value:
                cell.hyperlink = str(value)
                cell.style = "Hyperlink"

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for column_index, fieldname in enumerate(fieldnames, start=1):
        max_length = len(headers.get(fieldname, fieldname))
        for row in rows:
            value = row.get(fieldname)
            if value is None:
                continue
            max_length = max(max_length, len(str(value)))
        adjusted_width = min(max(max_length + 2, 12), 60)
        sheet.column_dimensions[get_column_letter(column_index)].width = adjusted_width

    sheet.sheet_view.showGridLines = True
    workbook.save(output_path)


def write_chunk_outputs(
    rows: list[dict[str, Any]],
    chunk_dir: Path,
    chunk_index: int,
    field_ids: list[str],
) -> dict[str, Any]:
    chunk_dir.mkdir(parents=True, exist_ok=True)
    stem = f"crunchbase_companies_part_{chunk_index:05d}"
    csv_path = chunk_dir / f"{stem}.csv"
    json_path = chunk_dir / f"{stem}.json"
    xlsx_path = chunk_dir / f"{stem}.xlsx"

    write_csv(rows, csv_path, field_ids)
    write_json(rows, json_path)
    write_xlsx(rows, xlsx_path, field_ids)

    return {
        "chunk_index": chunk_index,
        "rows": len(rows),
        "csv": str(csv_path),
        "json": str(json_path),
        "xlsx": str(xlsx_path),
    }


def load_checkpoint(state_file: Path) -> dict[str, Any] | None:
    if not state_file.exists():
        return None
    return json.loads(state_file.read_text(encoding="utf-8"))


def save_checkpoint(state_file: Path, state: dict[str, Any]) -> None:
    state_file.parent.mkdir(parents=True, exist_ok=True)
    state_file.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


def write_manifest(manifest_path: Path, manifest: dict[str, Any]) -> None:
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")


def fetch_max_rank(session: requests.Session, timeout: int) -> int:
    payload = build_payload(
        ["identifier", "rank_org_company"],
        limit=1,
        query=[
            {
                "type": "predicate",
                "field_id": "rank_org_company",
                "operator_id": "gte",
                "values": [1],
            }
        ],
        order=[{"field_id": "rank_org_company", "sort": "desc"}],
    )
    data = post_search(session, payload, timeout=timeout)
    entities = get_entities(data)
    if not entities:
        raise RuntimeError("Could not determine max rank: no entities returned")
    value = entities[0].get("properties", {}).get("rank_org_company")
    if not isinstance(value, int):
        raise RuntimeError("Could not determine max rank from response")
    return value


def fetch_rows_for_query(
    session: requests.Session,
    field_ids: list[str],
    timeout: int,
    limit: int,
    query: list[dict[str, Any]],
    max_pages: int = 0,
) -> tuple[list[dict[str, Any]], dict[str, Any] | None]:
    payload = build_payload(field_ids, limit=limit, query=query)
    rows: list[dict[str, Any]] = []
    after_id: str | None = None
    page = 1
    last_response: dict[str, Any] | None = None

    while True:
        data = post_search(session, payload, timeout=timeout, after_id=after_id)
        last_response = data
        entities = get_entities(data)
        if not entities:
            break

        rows.extend(normalize_entity(entity, field_ids) for entity in entities)

        next_after_id = get_next_after_id(data, entities)
        if not next_after_id or next_after_id == after_id:
            break
        after_id = next_after_id
        page += 1
        if max_pages and page > max_pages:
            break

    return rows, last_response


def fetch_count_for_query(
    session: requests.Session,
    timeout: int,
    query: list[dict[str, Any]],
) -> int:
    payload = build_payload(["identifier"], limit=1, query=query)
    data = post_search(session, payload, timeout=timeout)
    count = get_total_count(data)
    if count is None:
        raise RuntimeError("Could not determine count for query")
    return count


def split_rank_ranges(
    session: requests.Session,
    timeout: int,
    start_rank: int,
    end_rank: int,
    max_results_per_search: int,
) -> list[tuple[int, int, int]]:
    query = [
        {
            "type": "predicate",
            "field_id": "rank_org_company",
            "operator_id": "gte",
            "values": [start_rank],
        },
        {
            "type": "predicate",
            "field_id": "rank_org_company",
            "operator_id": "lte",
            "values": [end_rank],
        },
    ]
    count = fetch_count_for_query(session, timeout=timeout, query=query)
    if count == 0:
        return []
    if count <= max_results_per_search or start_rank == end_rank:
        return [(start_rank, end_rank, count)]

    mid = (start_rank + end_rank) // 2
    if mid == start_rank:
        return [(start_rank, end_rank, count)]

    return split_rank_ranges(
        session,
        timeout,
        start_rank,
        mid,
        max_results_per_search,
    ) + split_rank_ranges(
        session,
        timeout,
        mid + 1,
        end_rank,
        max_results_per_search,
    )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Parse Crunchbase organizations via the v4 search API."
    )
    parser.add_argument(
        "--cookie",
        default=os.getenv("CRUNCHBASE_COOKIE"),
        help="Raw Cookie header. By default reads CRUNCHBASE_COOKIE from env.",
    )
    parser.add_argument(
        "--client-app-instance-id",
        default=os.getenv("CRUNCHBASE_CLIENT_APP_INSTANCE_ID"),
        help="Optional X-Cb-Client-App-Instance-Id header value.",
    )
    parser.add_argument(
        "--basic-fields",
        action="store_true",
        help="Use the smaller field set that matches Crunchbase web UI access limits.",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=50,
        help="Rows per request. Crunchbase typically uses 50.",
    )
    parser.add_argument(
        "--pages",
        type=int,
        default=0,
        help="How many pages to fetch. Use 0 to fetch all available pages.",
    )
    parser.add_argument(
        "--output-csv",
        default="output/crunchbase_companies.csv",
        help="Path to single CSV output file. Used when chunking is disabled.",
    )
    parser.add_argument(
        "--output-json",
        default="output/crunchbase_companies.json",
        help="Path to single JSON output file. Used when chunking is disabled.",
    )
    parser.add_argument(
        "--output-xlsx",
        default="output/crunchbase_companies.xlsx",
        help="Path to single XLSX output file. Used when chunking is disabled.",
    )
    parser.add_argument(
        "--chunk-size",
        type=int,
        default=5000,
        help="Rows per saved chunk. Use 0 to keep a single output file.",
    )
    parser.add_argument(
        "--chunk-dir",
        default="output/chunks",
        help="Directory for chunked output files.",
    )
    parser.add_argument(
        "--state-file",
        default="output/crunchbase_checkpoint.json",
        help="Checkpoint file for resuming chunked downloads.",
    )
    parser.add_argument(
        "--manifest-file",
        default="output/crunchbase_manifest.json",
        help="Manifest file listing saved chunks.",
    )
    parser.add_argument(
        "--resume",
        action="store_true",
        help="Resume from the checkpoint file if it exists.",
    )
    parser.add_argument(
        "--partition-by-rank",
        action="store_true",
        help="Download all companies by rank windows to avoid deep pagination limits.",
    )
    parser.add_argument(
        "--rank-window-size",
        type=int,
        default=5000,
        help="Rows per rank window when --partition-by-rank is enabled.",
    )
    parser.add_argument(
        "--max-results-per-search",
        type=int,
        default=MAX_RESULTS_PER_SEARCH,
        help="Maximum safe number of rows per individual Crunchbase search before auto-splitting.",
    )
    parser.add_argument(
        "--debug-response",
        default="output/crunchbase_last_response.json",
        help="Where to save the last raw API response",
    )
    parser.add_argument(
        "--max-restarts",
        type=int,
        default=5,
        help="Maximum automatic restart attempts after parser failure.",
    )
    parser.add_argument(
        "--restart-delay",
        type=int,
        default=5,
        help="Delay in seconds before automatic restart.",
    )
    parser.add_argument("--timeout", type=int, default=30, help="HTTP timeout in seconds")
    return parser.parse_args()


def run_once() -> int:
    load_dotenv()
    args = parse_args()
    dotenv_path = Path(".env")
    if args.basic_fields:
        set_env_value(dotenv_path, "CRUNCHBASE_SAFE_MODE", "true")
    if not args.cookie:
        cookie, client_app_instance_id = ensure_auth(dotenv_path=dotenv_path)
        args.cookie = cookie
        if not args.client_app_instance_id:
            args.client_app_instance_id = client_app_instance_id
    if not args.cookie:
        print(
            "Missing auth. Set CRUNCHBASE_COOKIE or provide CRUNCHBASE_EMAIL/CRUNCHBASE_PASSWORD.",
            file=sys.stderr,
        )
        return 2

    session = build_session(args.cookie, args.client_app_instance_id)
    active_field_ids = get_active_field_ids()
    active_limit = get_active_limit(args.limit)
    chunk_mode = args.chunk_size > 0
    state_file = Path(args.state_file)
    manifest_file = Path(args.manifest_file)
    chunk_dir = Path(args.chunk_dir)

    checkpoint = load_checkpoint(state_file) if args.resume and chunk_mode else None
    manifest: dict[str, Any]
    if manifest_file.exists() and args.resume and chunk_mode:
        manifest = json.loads(manifest_file.read_text(encoding="utf-8"))
    else:
        manifest = {
            "collection": "organization.companies",
            "chunk_size": args.chunk_size,
            "limit": active_limit,
            "chunks": [],
        }

    all_rows: list[dict[str, Any]] = []
    after_id: str | None = None
    last_response: dict[str, Any] | None = None
    page = 1
    total_rows = 0
    chunk_index = 1

    if checkpoint:
        after_id = checkpoint.get("after_id")
        page = checkpoint.get("page", 1)
        total_rows = checkpoint.get("total_rows", 0)
        chunk_index = checkpoint.get("chunk_index", 1)

    try:
        if args.partition_by_rank:
            checkpoint = load_checkpoint(state_file) if args.resume else None
            max_rank = (
                checkpoint.get("max_rank")
                if checkpoint and isinstance(checkpoint.get("max_rank"), int)
                else fetch_max_rank(session, timeout=args.timeout)
            )
            next_rank_start = (
                checkpoint.get("next_rank_start")
                if checkpoint and isinstance(checkpoint.get("next_rank_start"), int)
                else 1
            )
            blank_rank_done = bool(checkpoint.get("blank_rank_done")) if checkpoint else False
            total_rows = checkpoint.get("total_rows", 0) if checkpoint else 0
            chunk_index = checkpoint.get("chunk_index", 1) if checkpoint else 1

            manifest["mode"] = "partition_by_rank"
            manifest["rank_window_size"] = args.rank_window_size
            manifest["max_rank"] = max_rank
            manifest["max_results_per_search"] = args.max_results_per_search

            rank_start = next_rank_start
            while rank_start <= max_rank:
                rank_end = min(rank_start + args.rank_window_size - 1, max_rank)
                subranges = split_rank_ranges(
                    session=session,
                    timeout=args.timeout,
                    start_rank=rank_start,
                    end_rank=rank_end,
                    max_results_per_search=args.max_results_per_search,
                )

                for sub_start, sub_end, expected_count in subranges:
                    query = [
                        {
                            "type": "predicate",
                            "field_id": "rank_org_company",
                            "operator_id": "gte",
                            "values": [sub_start],
                        },
                        {
                            "type": "predicate",
                            "field_id": "rank_org_company",
                            "operator_id": "lte",
                            "values": [sub_end],
                        },
                    ]
                    rows, last_response = fetch_rows_for_query(
                        session=session,
                        field_ids=active_field_ids,
                        timeout=args.timeout,
                        limit=active_limit,
                        query=query,
                    )
                    if rows:
                        chunk_info = write_chunk_outputs(
                            rows,
                            chunk_dir=chunk_dir,
                            chunk_index=chunk_index,
                            field_ids=active_field_ids,
                        )
                        chunk_info["rank_start"] = sub_start
                        chunk_info["rank_end"] = sub_end
                        chunk_info["expected_count"] = expected_count
                        manifest["chunks"].append(chunk_info)
                        total_rows += len(rows)
                        manifest["total_rows"] = total_rows
                        manifest["last_completed_chunk"] = chunk_index
                        write_manifest(manifest_file, manifest)
                        print(
                            f"Saved rank chunk {chunk_index} for ranks {sub_start}-{sub_end} "
                            f"with {len(rows)} rows (expected {expected_count}, total {total_rows})"
                        )
                        chunk_index += 1

                rank_start = rank_end + 1
                save_checkpoint(
                    state_file,
                    {
                        "mode": "partition_by_rank",
                        "max_rank": max_rank,
                        "next_rank_start": rank_start,
                        "blank_rank_done": blank_rank_done,
                        "total_rows": total_rows,
                        "chunk_index": chunk_index,
                    },
                )

            if not blank_rank_done:
                query = [
                    {
                        "type": "predicate",
                        "field_id": "rank_org_company",
                        "operator_id": "blank",
                        "values": ["true"],
                    }
                ]
                rows, last_response = fetch_rows_for_query(
                    session=session,
                    field_ids=active_field_ids,
                    timeout=args.timeout,
                    limit=active_limit,
                    query=query,
                )
                if rows:
                    chunk_info = write_chunk_outputs(
                        rows,
                        chunk_dir=chunk_dir,
                        chunk_index=chunk_index,
                        field_ids=active_field_ids,
                    )
                    chunk_info["rank_start"] = None
                    chunk_info["rank_end"] = None
                    chunk_info["note"] = "blank rank_org_company"
                    manifest["chunks"].append(chunk_info)
                    total_rows += len(rows)
                    manifest["total_rows"] = total_rows
                    manifest["last_completed_chunk"] = chunk_index
                    write_manifest(manifest_file, manifest)
                    print(
                        f"Saved blank-rank chunk {chunk_index} with {len(rows)} rows "
                        f"(total {total_rows})"
                    )
                    chunk_index += 1

                save_checkpoint(
                    state_file,
                    {
                        "mode": "partition_by_rank",
                        "max_rank": max_rank,
                        "next_rank_start": max_rank + 1,
                        "blank_rank_done": True,
                        "total_rows": total_rows,
                        "chunk_index": chunk_index,
                    },
                )
        elif chunk_mode:
            payload = build_payload(active_field_ids, limit=active_limit)
            while True:
                chunk_rows: list[dict[str, Any]] = []
                chunk_start_after_id = after_id
                chunk_start_page = page

                while True:
                    data = post_search(session, payload, timeout=args.timeout, after_id=after_id)
                    last_response = data
                    entities = get_entities(data)
                    if not entities:
                        break

                    chunk_rows.extend(
                        normalize_entity(entity, active_field_ids) for entity in entities
                    )

                    next_after_id = get_next_after_id(data, entities)
                    page += 1

                    if not next_after_id or next_after_id == after_id:
                        after_id = None
                        break

                    after_id = next_after_id

                    if args.pages and page > args.pages:
                        break

                    if len(chunk_rows) >= args.chunk_size:
                        break

                if not chunk_rows:
                    break

                chunk_info = write_chunk_outputs(
                    chunk_rows,
                    chunk_dir=chunk_dir,
                    chunk_index=chunk_index,
                    field_ids=active_field_ids,
                )
                manifest["chunks"].append(chunk_info)
                total_rows += len(chunk_rows)
                manifest["total_rows"] = total_rows
                manifest["last_completed_chunk"] = chunk_index
                write_manifest(manifest_file, manifest)

                save_checkpoint(
                    state_file,
                    {
                        "after_id": after_id,
                        "page": page,
                        "total_rows": total_rows,
                        "chunk_index": chunk_index + 1,
                        "last_chunk_start_after_id": chunk_start_after_id,
                        "last_chunk_start_page": chunk_start_page,
                    },
                )

                print(
                    f"Saved chunk {chunk_index} with {len(chunk_rows)} rows "
                    f"(total {total_rows})"
                )
                chunk_index += 1

                if after_id is None:
                    break

                if args.pages and page > args.pages:
                    break
        else:
            payload = build_payload(active_field_ids, limit=active_limit)
            while True:
                data = post_search(session, payload, timeout=args.timeout, after_id=after_id)
                last_response = data
                entities = get_entities(data)
                if not entities:
                    print(f"No entities returned on page {page}.", file=sys.stderr)
                    break

                for entity in entities:
                    all_rows.append(normalize_entity(entity, active_field_ids))

                next_after_id = get_next_after_id(data, entities)
                if not next_after_id or next_after_id == after_id:
                    break
                after_id = next_after_id
                page += 1
                if args.pages and page > args.pages:
                    break
    except requests.HTTPError as exc:
        if is_permissions_workspace_error(exc):
            print(
                "Permission/workspace error detected. Resetting Crunchbase cookie, "
                "refreshing auth, and enabling safe mode...",
                file=sys.stderr,
            )
            delete_env_value(dotenv_path, "CRUNCHBASE_COOKIE")
            set_env_value(dotenv_path, "CRUNCHBASE_SAFE_MODE", "true")
            email = os.getenv("CRUNCHBASE_EMAIL")
            password = os.getenv("CRUNCHBASE_PASSWORD")
            if email and password:
                try:
                    ensure_auth(dotenv_path=dotenv_path, force_refresh=True)
                    raise RestartRequested("safe mode enabled after permissions/workspace error")
                except RestartRequested:
                    raise
                except Exception as auth_exc:
                    print(f"HTTP error: {format_http_error(exc)}", file=sys.stderr)
                    print(f"Auto-login failed: {auth_exc}", file=sys.stderr)
                    return 1
        if is_auth_error(exc):
            email = os.getenv("CRUNCHBASE_EMAIL")
            password = os.getenv("CRUNCHBASE_PASSWORD")
            if email and password:
                print("Auth expired, refreshing Crunchbase cookies via browser login...")
                try:
                    cookie, client_app_instance_id = ensure_auth(
                        dotenv_path=dotenv_path,
                        force_refresh=True,
                    )
                except Exception as auth_exc:
                    print(f"HTTP error: {format_http_error(exc)}", file=sys.stderr)
                    print(f"Auto-login failed: {auth_exc}", file=sys.stderr)
                    return 1
                args.cookie = cookie
                args.client_app_instance_id = client_app_instance_id or args.client_app_instance_id
                print("Cookies refreshed. Restart requested...", file=sys.stderr)
                raise RestartRequested("cookies refreshed")
        print(f"HTTP error: {format_http_error(exc)}", file=sys.stderr)
        return 1
    except requests.RequestException as exc:
        print(f"Request failed: {exc}", file=sys.stderr)
        return 1

    if last_response is not None:
        debug_path = Path(args.debug_response)
        debug_path.parent.mkdir(parents=True, exist_ok=True)
        debug_path.write_text(
            json.dumps(last_response, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    if chunk_mode:
        if total_rows == 0:
            print("No rows collected from the API.", file=sys.stderr)
            return 3
        print(f"Saved {total_rows} rows across {len(manifest['chunks'])} chunk(s)")
        print(f"Chunk directory: {args.chunk_dir}")
        print(f"Manifest: {args.manifest_file}")
        print(f"Checkpoint: {args.state_file}")
    else:
        if not all_rows:
            print("No rows collected from the API.", file=sys.stderr)
            return 3

        write_csv(all_rows, Path(args.output_csv), active_field_ids)
        write_json(all_rows, Path(args.output_json))
        write_xlsx(all_rows, Path(args.output_xlsx), active_field_ids)

        print(f"Saved {len(all_rows)} rows to {args.output_csv}")
        print(f"Saved JSON to {args.output_json}")
        print(f"Saved XLSX to {args.output_xlsx}")
    if last_response is not None:
        print(f"Saved last raw response to {args.debug_response}")
    return 0


def main() -> int:
    load_dotenv()
    args = parse_args()
    dotenv_path = Path(".env")

    attempt = 0
    while True:
        try:
            return run_once()
        except RestartRequested as exc:
            if attempt >= args.max_restarts:
                print(
                    f"Automatic restart limit reached after restart request: {exc}",
                    file=sys.stderr,
                )
                return 1
            attempt += 1
            print(
                f"Restarting parser automatically ({attempt}/{args.max_restarts}) in "
                f"{args.restart_delay}s...",
                file=sys.stderr,
            )
            time.sleep(args.restart_delay)
            continue
        except Exception as exc:
            if attempt >= args.max_restarts:
                print(
                    f"Automatic restart limit reached after crash: {exc}",
                    file=sys.stderr,
                )
                traceback.print_exc()
                return 1

            relogin_ok = False
            try:
                relogin_ok = auto_relogin(dotenv_path=dotenv_path)
            except Exception as auth_exc:
                print(f"Auto re-login failed: {auth_exc}", file=sys.stderr)

            attempt += 1
            print(
                f"Parser crashed: {exc}. "
                f"{'Re-login completed. ' if relogin_ok else ''}"
                f"Restarting automatically ({attempt}/{args.max_restarts}) in "
                f"{args.restart_delay}s...",
                file=sys.stderr,
            )
            time.sleep(args.restart_delay)
            continue


if __name__ == "__main__":
    raise SystemExit(main())
