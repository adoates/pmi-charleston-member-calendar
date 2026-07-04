#!/usr/bin/env python3
"""Generate the PMI Charleston member iCalendar feed from SharePoint.

README:
Set these environment variables before running:
  MS_GRAPH_CLIENT_ID     Entra app registration client ID.
  MS_GRAPH_TENANT_ID     Tenant ID/domain; defaults to "organizations".
  SHAREPOINT_SITE_ID     Graph site ID, site locator, or SharePoint site URL.

Optional:
  SHAREPOINT_DRIVE_ID       Document library drive ID; defaults to the site's
                            standard Documents library.
  SHAREPOINT_FOLDER         Folder within Documents; defaults to the library root.
  MS_GRAPH_TOKEN_CACHE      Token cache path for the reused Graph helper.
  CALENDAR_LIST_NAME        Defaults to "Calendaring MVP".
  CALENDAR_OUTPUT_FILENAME  Defaults to "member.ics".
  CALENDAR_TIME_ZONE        Defaults to "America/New_York".
  CALENDAR_TIME_SHIFT_HOURS Optional numeric correction applied to timed events
                            before writing the feed. Use -3 if SharePoint is
                            storing Charleston events three hours late.
  CALENDARING_NO_VENV_REEXEC
                            Set to 1 to prevent auto-restart under the sibling
                            ../teams-transcript/.venv Python when available.

If a .env file exists in this directory or ../teams-transcript, simple KEY=VALUE
entries are loaded before command-line defaults are evaluated.

The script reuses Graph authentication and request helpers from the sibling
../teams-transcript package. It writes member.ics locally, then uploads it to
the same site's Documents library as text/calendar, replacing any existing file.
"""

from __future__ import annotations

import argparse
import logging
import os
import re
import sys
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Iterable, Optional


SIBLING_PROJECT = Path(__file__).resolve().parent.parent / "teams-transcript"
HELPER_VENV_PYTHON = SIBLING_PROJECT / ".venv" / "bin" / "python"
HELPER_SRC = SIBLING_PROJECT / "src"

if (
    HELPER_VENV_PYTHON.exists()
    and os.getenv("CALENDARING_NO_VENV_REEXEC") != "1"
    and Path(sys.executable).resolve() != HELPER_VENV_PYTHON.resolve()
):
    os.execv(str(HELPER_VENV_PYTHON), [str(HELPER_VENV_PYTHON), *sys.argv])

if HELPER_SRC.exists():
    sys.path.insert(0, str(HELPER_SRC))

from teams_transcript.graph_client import (  # noqa: E402
    GraphApiError,
    acquire_access_token,
    graph_collection,
    graph_get,
    graph_put_file,
)
from teams_transcript.sharepoint import (  # noqa: E402
    _sharepoint_item_path,
)


CALENDAR_NAME = "PMI Charleston Member Calendar"
PRODUCT_ID = "-//PMI Charleston//Calendaring MVP//EN"
DEFAULT_LIST_NAME = "Calendaring MVP"
DEFAULT_OUTPUT_FILENAME = "member.ics"
DEFAULT_AUDIENCE = "Member"
DEFAULT_PUBLIC_ONLY = True
DEFAULT_TIME_ZONE = "America/New_York"
UID_DOMAIN = "pmi-charleston.org"

FIELD_ALIASES = {
    "title": ("Title",),
    "start": ("Date/time", "Date Time", "DateTime", "Start", "EventDate"),
    "end": ("End date/time", "End Date Time", "EndDateTime", "End", "EndDate"),
    "audience": ("Audience",),
    "type": ("Type",),
    "public": ("Public",),
    "location": ("Location",),
    "street": ("Location: Street", "Location Street", "Street"),
    "city": ("Location: City", "Location City", "City"),
    "state": ("Location: State", "Location State", "State"),
}


@dataclass(frozen=True)
class FeedConfig:
    list_name: str
    filename: str
    audience: str
    public_only: bool
    calendar_name: str = CALENDAR_NAME
    product_id: str = PRODUCT_ID
    upload_folder: str = ""
    time_zone: str = DEFAULT_TIME_ZONE
    time_shift_hours: float = 0.0


def main() -> None:
    load_dotenv_files(Path(__file__).resolve().parent / ".env", SIBLING_PROJECT / ".env")

    parser = argparse.ArgumentParser(
        description="Generate and upload the PMI Charleston member .ics feed."
    )
    parser.add_argument(
        "--client-id",
        default=os.getenv("MS_GRAPH_CLIENT_ID"),
        help="Entra application client ID, or set MS_GRAPH_CLIENT_ID.",
    )
    parser.add_argument(
        "--tenant-id",
        default=os.getenv("MS_GRAPH_TENANT_ID", "organizations"),
        help="Tenant ID or domain. Defaults to organizations.",
    )
    parser.add_argument(
        "--site-id",
        default=os.getenv("SHAREPOINT_SITE_ID"),
        help="Graph site ID, site locator, or full SharePoint site URL.",
    )
    parser.add_argument(
        "--drive-id",
        default=os.getenv("SHAREPOINT_DRIVE_ID"),
        help="Optional Documents library drive ID.",
    )
    parser.add_argument(
        "--folder-path",
        default=os.getenv("SHAREPOINT_FOLDER", ""),
        help="Optional destination folder within Documents.",
    )
    parser.add_argument(
        "--list-name",
        default=os.getenv("CALENDAR_LIST_NAME", DEFAULT_LIST_NAME),
        help=f'SharePoint list display name. Defaults to "{DEFAULT_LIST_NAME}".',
    )
    parser.add_argument(
        "--output",
        default=os.getenv("CALENDAR_OUTPUT_FILENAME", DEFAULT_OUTPUT_FILENAME),
        help=f"Output .ics filename. Defaults to {DEFAULT_OUTPUT_FILENAME}.",
    )
    parser.add_argument(
        "--audience",
        default=DEFAULT_AUDIENCE,
        help=f'Only include this Audience value. Defaults to "{DEFAULT_AUDIENCE}".',
    )
    parser.add_argument(
        "--include-non-public",
        action="store_true",
        help="Include items even when Public is not Yes/true.",
    )
    parser.add_argument(
        "--time-zone",
        default=os.getenv("CALENDAR_TIME_ZONE", DEFAULT_TIME_ZONE),
        help=f"IANA timezone for timed events. Defaults to {DEFAULT_TIME_ZONE}.",
    )
    parser.add_argument(
        "--time-shift-hours",
        type=float,
        default=float(os.getenv("CALENDAR_TIME_SHIFT_HOURS", "0")),
        help=(
            "Hours to shift timed events before writing. "
            "Use -3 when SharePoint values are three hours late."
        ),
    )
    parser.add_argument(
        "--log-level",
        default=os.getenv("LOG_LEVEL", "INFO"),
        choices=("DEBUG", "INFO", "WARNING", "ERROR"),
    )
    args = parser.parse_args()

    logging.basicConfig(
        level=getattr(logging, args.log_level),
        format="%(levelname)s: %(message)s",
    )

    if not args.client_id:
        parser.error(
            "--client-id or MS_GRAPH_CLIENT_ID is required. "
            "Set it in your shell, pass --client-id, or add it to .env."
        )
    if not args.site_id:
        parser.error(
            "--site-id or SHAREPOINT_SITE_ID is required. "
            "Set it in your shell, pass --site-id, or add it to .env."
        )

    config = FeedConfig(
        list_name=args.list_name,
        filename=Path(args.output).name,
        audience=args.audience,
        public_only=not args.include_non_public,
        upload_folder=args.folder_path,
        time_zone=args.time_zone,
        time_shift_hours=args.time_shift_hours,
    )

    try:
        token = acquire_access_token(args.client_id, args.tenant_id)
        site_id = resolve_site_id(token, args.site_id)
        site_path = f"/sites/{site_id}"
        logging.info("Reading SharePoint list %r", config.list_name)
        items = list_sharepoint_items(token, site_path, config.list_name)
        events = [item for item in items if include_item(item, config)]
        logging.info("Included %d of %d list items", len(events), len(items))

        ics_text = build_calendar(events, config)
        output_path = Path(args.output)
        output_path.write_text(ics_text, encoding="utf-8", newline="")
        logging.info("Wrote %s", output_path)

        uploaded = upload_calendar(
            token,
            site_id,
            config,
            ics_text.encode("utf-8"),
            drive_id=args.drive_id,
        )
    except (GraphApiError, KeyError, ValueError, RuntimeError, OSError) as exc:
        logging.error("%s", exc)
        raise SystemExit(1) from exc

    logging.info("Uploaded to SharePoint: %s", uploaded.get("webUrl", uploaded))


def load_dotenv_files(*paths: Path) -> None:
    for path in paths:
        if not path.exists():
            continue
        for line_number, raw_line in enumerate(
            path.read_text(encoding="utf-8").splitlines(),
            start=1,
        ):
            line = raw_line.strip()
            if not line or line.startswith("#"):
                continue
            if line.startswith("export "):
                line = line[len("export ") :].lstrip()
            if "=" not in line:
                logging.warning("Ignoring malformed .env line %s:%s", path, line_number)
                continue
            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip().strip("\"'")
            if key and key not in os.environ:
                os.environ[key] = value


def resolve_site_id(token: str, site_id: str) -> str:
    """Return a canonical Graph site ID.

    Accepts Graph site IDs, hostname/path site locators, full /sites/... URLs,
    and root communication-site URLs such as https://contoso.sharepoint.com.
    """
    normalized = normalize_sharepoint_site_id(site_id)
    if "," in normalized:
        return normalized

    site = graph_get(token, f"/sites/{normalized.rstrip(':')}")
    resolved_id = site.get("id")
    if not resolved_id:
        raise GraphApiError("Graph resolved the site but returned no site ID.")
    return resolved_id


def normalize_sharepoint_site_id(site_id: str) -> str:
    site_id = site_id.strip()
    if not site_id.lower().startswith(("http://", "https://")):
        return site_id

    from urllib.parse import urlparse

    parsed = urlparse(site_id)
    site_path = parsed.path.rstrip("/")
    if not parsed.hostname:
        raise ValueError("SharePoint site URL must include a hostname.")
    if not site_path:
        return parsed.hostname
    return f"{parsed.hostname}:{site_path}"


def list_sharepoint_items(
    token: str,
    site_path: str,
    list_name: str,
) -> list[dict[str, Any]]:
    list_id = find_list_id(token, site_path, list_name)
    params = {"$expand": "fields"}
    return list(
        graph_collection(token, f"{site_path}/lists/{list_id}/items", params=params)
    )


def find_list_id(token: str, site_path: str, list_name: str) -> str:
    escaped_name = list_name.replace("'", "''")
    lists = list(
        graph_collection(
            token,
            f"{site_path}/lists",
            params={"$filter": f"displayName eq '{escaped_name}'"},
        )
    )
    if not lists:
        logging.debug("List filter returned no rows; scanning site lists by displayName")
        lists = list(graph_collection(token, f"{site_path}/lists"))

    for candidate in lists:
        if candidate.get("displayName", "").casefold() == list_name.casefold():
            list_id = candidate.get("id")
            if not list_id:
                raise GraphApiError(f"SharePoint list {list_name!r} has no id.")
            return list_id
    raise GraphApiError(f"Could not find SharePoint list named {list_name!r}.")


def include_item(item: dict[str, Any], config: FeedConfig) -> bool:
    fields = item.get("fields", {})
    if config.public_only and not is_truthy(field_value(fields, "public")):
        return False
    audience = str(field_value(fields, "audience") or "").strip()
    return audience.casefold() == config.audience.casefold()


def build_calendar(items: Iterable[dict[str, Any]], config: FeedConfig) -> str:
    now = datetime.now(timezone.utc)
    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        f"PRODID:{escape_ics_text(config.product_id)}",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        f"X-WR-CALNAME:{escape_ics_text(config.calendar_name)}",
        f"X-WR-TIMEZONE:{escape_ics_text(config.time_zone)}",
        f"NAME:{escape_ics_text(config.calendar_name)}",
    ]

    for item in items:
        lines.extend(build_event(item, now, config))

    lines.append("END:VCALENDAR")
    return crlf_join(fold_line(line) for line in lines)


def build_event(item: dict[str, Any], dtstamp: datetime, config: FeedConfig) -> list[str]:
    item_id = str(item.get("id") or "").strip()
    if not item_id:
        raise ValueError(f"SharePoint item is missing an id: {item!r}")

    fields = item.get("fields", {})
    title = str(field_value(fields, "title") or "(No title)").strip()
    start_value = adjust_event_time(
        parse_sharepoint_datetime(field_value(fields, "start"), "Date/time"),
        config,
    )
    end_value = adjust_event_time(
        parse_sharepoint_datetime(field_value(fields, "end"), "End date/time"),
        config,
    )
    location = build_location(fields)
    description = build_description(fields, location)

    event_lines = [
        "BEGIN:VEVENT",
        f"UID:{escape_ics_text(f'sp-list-item-{item_id}@{UID_DOMAIN}')}",
        f"DTSTAMP:{format_ics_datetime(dtstamp)}",
        f"SUMMARY:{escape_ics_text(title)}",
        format_ics_property("DTSTART", start_value, config),
        format_ics_property("DTEND", end_value, config),
    ]
    if location:
        event_lines.append(f"LOCATION:{escape_ics_text(location)}")
    if description:
        event_lines.append(f"DESCRIPTION:{escape_ics_text(description)}")
    event_lines.append("END:VEVENT")
    return event_lines


def field_value(fields: dict[str, Any], logical_name: str) -> Any:
    aliases = FIELD_ALIASES[logical_name]
    for alias in aliases:
        if alias in fields:
            return fields[alias]

    normalized_aliases = {normalize_field_name(alias) for alias in aliases}
    for key, value in fields.items():
        if normalize_field_name(key) in normalized_aliases:
            return value
    return None


def normalize_field_name(name: str) -> str:
    name = decode_sharepoint_internal_name(name)
    return re.sub(r"[^a-z0-9]", "", name.casefold())


def decode_sharepoint_internal_name(name: str) -> str:
    return re.sub(
        r"_x([0-9a-fA-F]{4})_",
        lambda match: chr(int(match.group(1), 16)),
        name,
    )


def is_truthy(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0
    if value is None:
        return False
    return str(value).strip().casefold() in {"true", "yes", "y", "1"}


def build_location(fields: dict[str, Any]) -> str:
    location_value = field_value(fields, "location")
    location_parts = location_to_parts(location_value)
    parts = [
        *location_parts,
        clean_text(field_value(fields, "street")),
        clean_text(field_value(fields, "city")),
        clean_text(field_value(fields, "state")),
    ]
    return ", ".join(dedupe_nonempty(parts))


def location_to_parts(value: Any) -> list[str]:
    if not value:
        return []
    if not isinstance(value, dict):
        return [clean_text(value)]

    parts = [clean_text(value.get("displayName"))]
    address = value.get("address")
    if isinstance(address, dict):
        parts.extend(
            [
                clean_text(address.get("street")),
                clean_text(address.get("city")),
                clean_text(address.get("state")),
                clean_text(address.get("postalCode")),
            ]
        )
    return dedupe_nonempty(parts)


def dedupe_nonempty(values: Iterable[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for value in values:
        value = clean_text(value)
        if not value:
            continue
        key = value.casefold()
        if key in seen:
            continue
        seen.add(key)
        result.append(value)
    return result


def build_description(fields: dict[str, Any], location: str) -> str:
    details = [
        ("Type", field_value(fields, "type")),
        ("Audience", field_value(fields, "audience")),
        ("Location", location),
    ]
    return "\n".join(
        f"{label}: {clean_text(value)}"
        for label, value in details
        if clean_text(value)
    )


def clean_text(value: Any) -> str:
    return str(value or "").strip()


def parse_sharepoint_datetime(value: Any, label: str) -> date | datetime:
    if not value:
        raise ValueError(f"Required SharePoint field {label!r} is missing.")
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return value

    text = str(value).strip()
    if not text:
        raise ValueError(f"Required SharePoint field {label!r} is blank.")

    if "T" not in text and re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        return date.fromisoformat(text)

    normalized = text.replace("Z", "+00:00")
    try:
        parsed = datetime.fromisoformat(normalized)
    except ValueError as exc:
        raise ValueError(f"Could not parse {label!r} value {text!r}.") from exc

    if parsed.tzinfo is None:
        logging.warning(
            "%s value %r has no timezone; treating it as UTC for the feed.",
            label,
            text,
        )
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed


def adjust_event_time(value: date | datetime, config: FeedConfig) -> date | datetime:
    if not isinstance(value, datetime):
        return value
    if config.time_shift_hours:
        value = value + timedelta(hours=config.time_shift_hours)
    return value


def format_ics_property(name: str, value: date | datetime, config: FeedConfig) -> str:
    if isinstance(value, datetime):
        return f"{name}:{format_ics_datetime(value)}"
    return f"{name};VALUE=DATE:{value:%Y%m%d}"


def format_ics_datetime(value: datetime) -> str:
    if value.tzinfo is None:
        value = value.replace(tzinfo=timezone.utc)
    return value.astimezone(timezone.utc).strftime("%Y%m%dT%H%M%SZ")


def escape_ics_text(value: str) -> str:
    return (
        value.replace("\\", "\\\\")
        .replace("\r\n", "\n")
        .replace("\r", "\n")
        .replace("\n", "\\n")
        .replace(";", "\\;")
        .replace(",", "\\,")
    )


def fold_line(line: str, limit: int = 75) -> str:
    """Fold one content line to 75 octets, prefixing continuations with space."""
    encoded = line.encode("utf-8")
    if len(encoded) <= limit:
        return line

    folded: list[str] = []
    remaining = line
    first = True
    while remaining:
        byte_limit = limit if first else limit - 1
        chunk = take_utf8_prefix(remaining, byte_limit)
        folded.append(chunk if first else f" {chunk}")
        remaining = remaining[len(chunk) :]
        first = False
    return "\r\n".join(folded)


def take_utf8_prefix(text: str, max_bytes: int) -> str:
    used = 0
    chars = []
    for char in text:
        char_len = len(char.encode("utf-8"))
        if chars and used + char_len > max_bytes:
            break
        chars.append(char)
        used += char_len
    return "".join(chars)


def crlf_join(lines: Iterable[str]) -> str:
    return "\r\n".join(lines) + "\r\n"


def upload_calendar(
    token: str,
    site_id: str,
    config: FeedConfig,
    content: bytes,
    *,
    drive_id: Optional[str] = None,
) -> dict[str, Any]:
    drive_path = f"/drives/{drive_id}" if drive_id else f"/sites/{site_id}/drive"
    destination_path = _sharepoint_item_path(config.upload_folder, config.filename)
    upload_path = f"{drive_path}/root:/{destination_path}:/content"
    logging.info("Uploading %s to the site's Documents library", config.filename)
    return graph_put_file(
        token,
        upload_path,
        content,
        content_type="text/calendar; charset=utf-8",
    )


if __name__ == "__main__":
    main()
