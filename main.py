import argparse
import json
import os
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from typing import Any

import requests
from dotenv import load_dotenv

try:
    from openpyxl import load_workbook
except ImportError as exc:
    raise SystemExit(
        "openpyxl is required. Install with: pip install openpyxl"
    ) from exc


load_dotenv()


@dataclass
class Config:
    repairshopr_api_key: str
    repairshopr_subdomain: str
    repairshopr_problem_type: str
    repairshopr_ticket_status: str
    repairshopr_ticket_type_id: int | None
    repairshopr_user_id: int | None
    repairshopr_default_customer_id: int | None


def get_config() -> Config:
    api_key = os.getenv("REPAIRSHOPPR_API_KEY", "").strip()
    subdomain = os.getenv("REPAIRSHOPPR_SUBDOMAIN", "").strip()
    problem_type = os.getenv("REPAIRSHOPPR_PROBLEM_TYPE", "Software").strip()
    ticket_status = os.getenv("REPAIRSHOPPR_TICKET_STATUS", "New").strip()

    ticket_type_id_raw = os.getenv("REPAIRSHOPPR_TICKET_TYPE_ID", "").strip()
    user_id_raw = os.getenv("REPAIRSHOPPR_USER_ID", "").strip()
    default_customer_id_raw = os.getenv(
        "REPAIRSHOPPR_DEFAULT_CUSTOMER_ID", "").strip()

    if not api_key:
        raise SystemExit("Missing env var REPAIRSHOPPR_API_KEY")
    if not subdomain:
        raise SystemExit("Missing env var REPAIRSHOPPR_SUBDOMAIN")

    return Config(
        repairshopr_api_key=api_key,
        repairshopr_subdomain=subdomain,
        repairshopr_problem_type=problem_type,
        repairshopr_ticket_status=ticket_status,
        repairshopr_ticket_type_id=int(
            ticket_type_id_raw) if ticket_type_id_raw else None,
        repairshopr_user_id=int(user_id_raw) if user_id_raw else None,
        repairshopr_default_customer_id=int(
            default_customer_id_raw) if default_customer_id_raw else None,
    )


def next_month_window(today: date) -> tuple[date, date]:
    this_month_start = today.replace(day=1)
    next_month_start = (this_month_start + timedelta(days=32)).replace(day=1)
    month_after_start = (next_month_start + timedelta(days=32)).replace(day=1)
    next_month_end = month_after_start - timedelta(days=1)
    return next_month_start, next_month_end


def month_window(year: int, month: int) -> tuple[date, date]:
    start = date(year, month, 1)
    next_start = (start + timedelta(days=32)).replace(day=1)
    end = next_start - timedelta(days=1)
    return start, end


def parse_maybe_date(value: Any) -> date | None:
    if value is None:
        return None

    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value

    text = str(value).strip()
    if not text:
        return None

    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%m-%d-%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue

    return None


def find_expiry_column(headers: list[str], rows: list[dict[str, Any]]) -> str:
    preferred_names = [
        "expiry",
        "expiration",
        "expires",
        "renewal",
        "renew",
        "expiry date",
        "expiration date",
        "note",
    ]

    lowered = {h: h.lower().strip() for h in headers}
    for header, low in lowered.items():
        if any(name in low for name in preferred_names):
            return header

    for header in headers:
        valid_dates = 0
        sample_size = 0
        for row in rows[:100]:
            value = row.get(header)
            if value is None or str(value).strip() == "":
                continue
            sample_size += 1
            if parse_maybe_date(value):
                valid_dates += 1
        if sample_size > 0 and valid_dates / sample_size >= 0.8:
            return header

    raise SystemExit(
        "Could not detect an expiry-date column. Set one in your sheet like 'Expiry Date' or 'Note'."
    )


def row_to_dict(headers: list[str], row_values: list[Any]) -> dict[str, Any]:
    row: dict[str, Any] = {}
    for idx, header in enumerate(headers):
        value = row_values[idx] if idx < len(row_values) else None
        row[header] = "" if value is None else value
    return row


def read_sheet_rows(xlsx_path: str, sheet_name: str | None = None) -> tuple[list[str], list[dict[str, Any]]]:
    workbook = load_workbook(filename=xlsx_path, data_only=True)
    ws = workbook[sheet_name] if sheet_name else workbook.active

    matrix = list(ws.iter_rows(values_only=True))
    if not matrix:
        raise SystemExit("Spreadsheet is empty")

    headers = [str(h).strip() if h is not None else "" for h in matrix[0]]
    headers = [h if h else f"Column_{i+1}" for i, h in enumerate(headers)]

    rows: list[dict[str, Any]] = []
    for row_values in matrix[1:]:
        if row_values is None:
            continue
        if all(v is None or str(v).strip() == "" for v in row_values):
            continue
        rows.append(row_to_dict(headers, list(row_values)))

    return headers, rows


def parse_person_name(row: dict[str, Any]) -> str:
    workspace = str(row.get("Workspace", "")).strip()
    if " - " in workspace:
        return workspace.split(" - ")[-1].strip()
    return workspace or "Unknown"


def format_ticket_comment(row: dict[str, Any], expiry_date: date, expiry_column: str) -> str:
    lines = [
        "License expiring in selected date range",
        "",
        f"Detected expiry date: {expiry_date.isoformat()} (from column '{expiry_column}')",
        "",
        "Full details:",
    ]
    for key, value in row.items():
        if isinstance(value, datetime):
            out = value.isoformat(sep=" ", timespec="seconds")
        elif isinstance(value, date):
            out = value.isoformat()
        else:
            out = str(value)
        lines.append(f"- {key}: {out}")

    return "\n".join(lines)


def rs_headers(cfg: Config) -> dict[str, str]:
    return {
        "Authorization": f"Bearer {cfg.repairshopr_api_key}",
        "Content-Type": "application/json",
        "Accept": "application/json",
    }


def rs_base_url(cfg: Config) -> str:
    return f"https://{cfg.repairshopr_subdomain}.repairshopr.com/api/v1"


def find_customer_id(cfg: Config, session: requests.Session, name_query: str) -> int | None:
    if not name_query:
        return None

    url = f"{rs_base_url(cfg)}/customers/autocomplete"
    resp = session.get(url, headers=rs_headers(cfg), params={
                       "query": name_query}, timeout=30)
    if resp.status_code != 200:
        print(
            f"DEBUG: customers.autocomplete returned {resp.status_code}: {resp.text[:500]}")
        return None

    payload = resp.json() if resp.content else {}
    customers = payload.get("customers", [])
    if not customers:
        return None

    best = customers[0]
    exact = name_query.strip().lower()
    for candidate in customers:
        names = [
            str(candidate.get("business_name") or "").strip().lower(),
            str(candidate.get("fullname") or "").strip().lower(),
            str(candidate.get("business_then_name") or "").strip().lower(),
        ]
        if exact in names:
            best = candidate
            break

    cid = best.get("id")
    if cid is not None:
        return int(cid)

    return search_customer_id(cfg, session, name_query)


def search_customer_id(cfg: Config, session: requests.Session, query: str) -> int | None:
    url = f"{rs_base_url(cfg)}/search"
    resp = session.get(url, headers=rs_headers(
        cfg), params={"query": query}, timeout=30)
    if resp.status_code != 200:
        print(
            f"DEBUG: search endpoint returned {resp.status_code}: {resp.text[:500]}")
        return None

    payload = resp.json() if resp.content else {}
    results = payload.get("results", [])

    for result in results:
        table = result.get("table") if isinstance(result, dict) else None
        if not isinstance(table, dict):
            continue

        result_type = str(table.get("_type") or "").lower()
        result_id = table.get("_id")
        source_table = (((table.get("_source") or {}).get("table") or {})
                        if isinstance(table.get("_source"), dict)
                        else {})

        if result_type == "customer" and result_id is not None:
            return int(result_id)

        if result_type == "contact":
            contact_customer_id = source_table.get("customer_id")
            if contact_customer_id is not None:
                return int(contact_customer_id)

    return None


def list_techs(cfg: Config, session: requests.Session) -> None:
    url = f"{rs_base_url(cfg)}/users"
    resp = session.get(url, headers=rs_headers(cfg), timeout=30)
    if resp.status_code != 200:
        raise RuntimeError(
            f"Could not list users ({resp.status_code}): {resp.text}")

    payload = resp.json() if resp.content else {}
    users = payload.get("users", [])
    print("Available techs (user_id -> name):")
    for entry in users:
        if isinstance(entry, list) and len(entry) >= 2:
            print(f"- {entry[0]} -> {entry[1]}")
        elif isinstance(entry, dict):
            print(
                f"- {entry.get('id')} -> {entry.get('name') or entry.get('full_name')}")


def create_ticket(
        cfg: Config,
        session: requests.Session,
        customer_id: int,
        subject: str,
        body: str,
    assigned_user_id: int | None,
) -> dict[str, Any]:
    url = f"{rs_base_url(cfg)}/tickets"
    ticket: dict[str, Any] = {
        "customer_id": customer_id,
        "subject": subject,
        "problem_type": cfg.repairshopr_problem_type,
        "status": cfg.repairshopr_ticket_status,
        "comments_attributes": [
            {
                "subject": subject,
                "body": body,
                "hidden": False,
            }
        ],
    }

    if cfg.repairshopr_ticket_type_id is not None:
        ticket["ticket_type_id"] = cfg.repairshopr_ticket_type_id
    if assigned_user_id is not None:
        ticket["user_id"] = assigned_user_id

    resp = session.post(url, headers=rs_headers(cfg), json=ticket, timeout=30)
    if resp.status_code not in (200, 201):
        raise RuntimeError(
            f"Ticket create failed ({resp.status_code}): {resp.text}")
    return resp.json()


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Create RepairShopr tickets for licenses expiring next month from an XLSX file."
    )
    parser.add_argument(
        "--xlsx",
        default="Emsisoft-MSP-June2026-June2027.xlsx",
        help="Path to source spreadsheet",
    )
    parser.add_argument(
        "--sheet",
        default=None,
        help="Optional worksheet name (defaults to first sheet)",
    )
    parser.add_argument(
        "-m",
        "--month",
        type=int,
        choices=range(1, 13),
        default=None,
        help="Month number to check (1-12). If omitted, checks next month.",
    )
    parser.add_argument(
        "--user-id",
        type=int,
        default=None,
        help="Assign created tickets to this RepairShopr user ID (tech). Overrides REPAIRSHOPPR_USER_ID.",
    )
    parser.add_argument(
        "--default-customer-id",
        type=int,
        default=None,
        help="Use this customer_id if name matching fails. Overrides REPAIRSHOPPR_DEFAULT_CUSTOMER_ID.",
    )
    parser.add_argument(
        "--list-techs",
        action="store_true",
        help="List available RepairShopr techs (user IDs) and exit.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Preview tickets without creating them",
    )
    args = parser.parse_args()

    cfg = get_config()
    session = requests.Session()

    if args.list_techs:
        list_techs(cfg, session)
        return

    headers, rows = read_sheet_rows(args.xlsx, args.sheet)
    expiry_column = find_expiry_column(headers, rows)
    effective_user_id = args.user_id if args.user_id is not None else cfg.repairshopr_user_id
    effective_default_customer_id = (
        args.default_customer_id
        if args.default_customer_id is not None
        else cfg.repairshopr_default_customer_id
    )

    today = date.today()
    if args.month is None:
        start, end = next_month_window(today)
        print(
            f"Looking for expirations in next month ({start.strftime('%B %Y')}) "
            f"between {start.isoformat()} and {end.isoformat()}"
        )
    else:
        target_year = today.year
        if args.month < today.month:
            target_year += 1
        start, end = month_window(target_year, args.month)
        print(
            f"Looking for expirations in selected month ({start.strftime('%B %Y')}) "
            f"between {start.isoformat()} and {end.isoformat()}"
        )

    print(f"Using expiry column: {expiry_column}")
    if effective_user_id is None:
        print("Ticket assignment: unassigned")
    else:
        print(f"Ticket assignment user_id: {effective_user_id}")

    expiring_rows: list[tuple[dict[str, Any], date]] = []
    for row in rows:
        expiry = parse_maybe_date(row.get(expiry_column))
        if expiry is None:
            continue
        if start <= expiry <= end:
            expiring_rows.append((row, expiry))

    if not expiring_rows:
        print("No expiring licenses found for selected date range.")
        return

    print(f"Found {len(expiring_rows)} row(s) in selected date range.")

    created = 0
    skipped = 0

    for row, expiry in expiring_rows:
        workspace = str(row.get("Workspace", "")).strip()
        person_name = parse_person_name(row)
        query_candidates: list[str] = []
        if workspace:
            query_candidates.append(workspace)
            if " - " in workspace:
                left, right = workspace.split(" - ", 1)
                query_candidates.extend([left.strip(), right.strip()])
        if person_name:
            query_candidates.append(person_name)

        # Preserve order and remove empties/duplicates.
        deduped_candidates: list[str] = []
        seen: set[str] = set()
        for candidate in query_candidates:
            norm = candidate.strip()
            if not norm:
                continue
            key = norm.lower()
            if key in seen:
                continue
            seen.add(key)
            deduped_candidates.append(norm)

        customer_id: int | None = None
        for candidate in deduped_candidates:
            customer_id = find_customer_id(cfg, session, candidate)
            if customer_id is not None:
                break

        if customer_id is None and effective_default_customer_id is not None:
            customer_id = effective_default_customer_id
            print(
                f"FALLBACK: Using default customer_id={effective_default_customer_id} "
                f"for '{workspace or person_name}'"
            )

        if customer_id is None:
            skipped += 1
            print(
                f"SKIP: Could not match customer for '{workspace or person_name}'")
            continue

        subject = f"Emsisoft Renewal? - {expiry.strftime('%d-%m-%Y')}"
        body = format_ticket_comment(row, expiry, expiry_column)

        if args.dry_run:
            print(
                f"DRY-RUN: Would create ticket for customer_id={customer_id} "
                f"subject='{subject}'"
            )
            created += 1
            continue

        result = create_ticket(
            cfg,
            session,
            customer_id,
            subject,
            body,
            effective_user_id,
        )
        ticket = result.get("ticket", {}) if isinstance(result, dict) else {}
        ticket_id = ticket.get("id", "unknown")
        ticket_number = ticket.get("number", "unknown")
        print(
            f"CREATED: ticket_id={ticket_id}, ticket_number={ticket_number}, "
            f"customer_id={customer_id}, workspace='{workspace}'"
        )
        created += 1

    print(
        f"Done. processed={len(expiring_rows)} created_or_previewed={created} skipped={skipped}")


if __name__ == "__main__":
    main()
