from __future__ import annotations

import os
import re
from datetime import datetime, timedelta
from typing import cast
from urllib.parse import quote
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

import httpx
from markdown import markdown as md_to_html

from .auth import AuthManager
from .config import Settings
from .errors import GraphApiError, OutlookSkillError

_TIMEZONE_ALIASES: dict[str, str] = {
    "PT": "America/Los_Angeles",
    "PST": "America/Los_Angeles",
    "PDT": "America/Los_Angeles",
    "PACIFIC": "America/Los_Angeles",
    "US/PACIFIC": "America/Los_Angeles",
    "PACIFIC STANDARD TIME": "America/Los_Angeles",
    "MT": "America/Denver",
    "CT": "America/Chicago",
    "ET": "America/New_York",
}


def resolve_timezone(name: str, *, command: str = "calendar invite") -> str:
    key = name.strip()
    if key.upper() == "UTC":
        return "UTC"
    if key.upper() in _TIMEZONE_ALIASES:
        return _TIMEZONE_ALIASES[key.upper()]
    if not key:
        raise OutlookSkillError(f"{command} requires a non-empty --timezone value.")
    try:
        ZoneInfo(key)
    except (ZoneInfoNotFoundError, ValueError) as exc:
        aliases = ", ".join(sorted(set(_TIMEZONE_ALIASES) | {"UTC"}))
        raise OutlookSkillError(
            f"{command} --timezone {name!r} is not a recognized timezone. "
            f"Use an IANA zone name (e.g. America/Los_Angeles) or an alias: {aliases}."
        ) from exc
    return key


def create_calendar_invite(
    settings: Settings,
    *,
    subject: str,
    start: str,
    end: str,
    timezone: str = "UTC",
    attendees: tuple[str, ...],
    body_text: str = "",
    body_format: str = "markdown",
    location: str | None = None,
    optional_attendees: tuple[str, ...] = (),
    reminder_minutes: int | None = None,
    dry_run: bool = False,
) -> dict[str, object]:
    if not subject.strip():
        raise OutlookSkillError("calendar invite requires --subject.")
    if body_format not in ("text", "html", "markdown", "md"):
        raise OutlookSkillError(f"Unsupported body format: {body_format}")
    if reminder_minutes is not None and reminder_minutes < 0:
        raise OutlookSkillError("calendar invite requires --reminder-minutes to be zero or positive.")
    resolved_timezone, start_aware, end_aware = _resolve_event_times(
        start, end, timezone, command="calendar invite"
    )

    content_type, content_value = _prepare_body(body_text, body_format)
    graph_payload: dict[str, object] = {
        "subject": subject,
        "body": {"contentType": content_type, "content": content_value},
        "start": {"dateTime": start, "timeZone": resolved_timezone},
        "end": {"dateTime": end, "timeZone": resolved_timezone},
        "attendees": [
            {**_recipient(addr), "type": "required"}
            for addr in attendees
        ] + [
            {**_recipient(addr), "type": "optional"}
            for addr in optional_attendees
        ],
    }
    if location:
        graph_payload["location"] = {"displayName": location}
    if reminder_minutes is not None:
        graph_payload["reminderMinutesBeforeStart"] = reminder_minutes

    result = {
        "dry_run": dry_run,
        "endpoint": "/me/calendar/events",
        "subject": subject,
        "start": start,
        "end": end,
        "timezone": resolved_timezone,
        "start_utc": _to_utc_iso(start_aware),
        "end_utc": _to_utc_iso(end_aware),
        "attendees": list(attendees),
        "optional_attendees": list(optional_attendees),
        "location": location,
        "reminder_minutes": reminder_minutes,
        "body_content_type": content_type,
        "body_chars": len(content_value),
    }
    if dry_run:
        return {**result, "created": False, "note": "dry run; Graph /me/calendar/events was not called"}

    token = AuthManager(settings).get_access_token()
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
        "Content-Type": "application/json",
    }
    with httpx.Client(base_url=settings.graph_base_url, timeout=httpx.Timeout(120.0, connect=10.0), headers=headers) as client:
        response = client.post("/me/calendar/events", json=graph_payload)
    if response.is_error:
        raise GraphApiError(
            f"Graph calendar event creation failed with status {response.status_code}",
            status_code=response.status_code,
            response_text=response.text,
        )
    payload = cast(dict[str, object], response.json() if response.content else {})
    event_id = payload.get("id")
    web_link = payload.get("webLink")
    return {
        **result,
        "created": True,
        "event_id": event_id if isinstance(event_id, str) else None,
        "web_link": web_link if isinstance(web_link, str) else None,
    }


def _prepare_body(body_text: str, body_format: str) -> tuple[str, str]:
    if body_format in ("markdown", "md"):
        return "HTML", md_to_html(body_text, extensions=["extra", "sane_lists"])
    if body_format == "html":
        return "HTML", body_text
    return "Text", body_text


def _recipient(address: str) -> dict[str, dict[str, str]]:
    return {"emailAddress": {"address": address}}


def _resolve_event_times(
    start: str,
    end: str,
    timezone: str,
    *,
    command: str = "calendar invite",
) -> tuple[str, datetime, datetime]:
    resolved_timezone = resolve_timezone(timezone, command=command)
    zone = ZoneInfo(resolved_timezone)
    start_dt = _parse_wall_clock(start, "--start", command=command)
    end_dt = _parse_wall_clock(end, "--end", command=command)
    if end_dt <= start_dt:
        raise OutlookSkillError(f"{command} requires --end to be after --start.")
    start_aware = _to_aware_local(start_dt, zone, "--start", command=command)
    end_aware = _to_aware_local(end_dt, zone, "--end", command=command)
    _validate_absolute_order(start_aware, end_aware, command=command)
    return resolved_timezone, start_aware, end_aware


def _parse_wall_clock(value: str, flag: str, *, command: str = "calendar invite") -> datetime:
    try:
        parsed = datetime.fromisoformat(value)
    except ValueError as exc:
        raise OutlookSkillError(
            f"{command} requires ISO-like {flag} values, e.g. 2026-05-06T10:00:00."
        ) from exc
    if parsed.tzinfo is not None:
        raise OutlookSkillError(
            f"{command} {flag} must be a wall-clock time without a UTC offset "
            f"(e.g. 2026-10-01T18:00:00); the zone is set by --timezone."
        )
    return parsed


def _validate_absolute_order(
    start_aware: datetime, end_aware: datetime, *, command: str = "calendar invite"
) -> None:
    # Compare as absolute instants: aware datetimes sharing one ZoneInfo
    # object compare by wall time in CPython, which inverts across DST gaps.
    if end_aware.astimezone(ZoneInfo("UTC")) <= start_aware.astimezone(ZoneInfo("UTC")):
        raise OutlookSkillError(f"{command} requires --end to be after --start in absolute time.")


def _to_aware_local(dt: datetime, zone: ZoneInfo, flag: str, *, command: str = "calendar invite") -> datetime:
    aware = dt.replace(tzinfo=zone)
    round_trip = aware.astimezone(ZoneInfo("UTC")).astimezone(zone).replace(tzinfo=None)
    if round_trip != dt:
        raise OutlookSkillError(
            f"{command} {flag} {dt.isoformat()} does not exist in {zone.key} "
            f"(DST spring-forward gap). Use a valid wall-clock time in that zone."
        )
    # Ambiguous fall-back times keep Python's fold=0 default: first occurrence
    # (DST offset, the earlier UTC instant).
    return aware


def _to_utc_iso(aware: datetime) -> str:
    return aware.astimezone(ZoneInfo("UTC")).isoformat().replace("+00:00", "Z")


# --- calendar list ---

_CALENDAR_VIEW_PAGE_SIZE = 100
_MAX_CALENDAR_VIEW_ROWS = 1000


def _resolve_local_zone_name() -> str:
    # Mirror libc's resolution order (TZ env var overrides /etc/localtime) and
    # NEVER silently fall back to UTC: an unresolvable zone window mis-slots
    # every local-time event. Raise instead. Do NOT use
    # datetime.now().astimezone().tzinfo: it yields the CURRENT fixed offset
    # (e.g. UTC-8), not a zone, and breaks across DST.
    fallback = os.getenv("TZ", "").strip()
    candidates = []
    if fallback:
        candidates.append(fallback)
    try:
        target = os.path.realpath("/etc/localtime")
    except OSError:
        target = ""
    marker = "zoneinfo/"
    idx = target.rfind(marker)
    if idx != -1:
        candidates.append(target[idx + len(marker):])
    for name in candidates:
        try:
            ZoneInfo(name)
            return name
        except (ZoneInfoNotFoundError, ValueError):
            continue
    raise OutlookSkillError(
        "calendar list could not resolve the machine's local IANA timezone "
        "(set TZ or link /etc/localtime into the zoneinfo tree)."
    )


def local_today() -> str:
    # Machine-local "today" (YYYY-MM-DD); single source of truth with the
    # list window's zone resolver.
    return local_date_plus(0)


def local_date_plus(days: int) -> str:
    # Machine-local date shifted by N days (YYYY-MM-DD).
    return (datetime.now(ZoneInfo(_resolve_local_zone_name())) + timedelta(days=days)).strftime("%Y-%m-%d")


def _absolute_utc(value: str, field: str, zone: ZoneInfo, *, is_end: bool) -> datetime:
    # Interpret a YYYY-MM-DD (or naive ISO datetime) wall-clock value in the
    # machine's local zone and return an absolute UTC-aware datetime. Date-only
    # end values get an exclusive upper bound (next local midnight).
    text = (value or "").strip()
    if not text:
        raise OutlookSkillError(f"calendar list requires {field} in YYYY-MM-DD form.")
    try:
        parsed = datetime.fromisoformat(text)
    except ValueError as exc:
        raise OutlookSkillError(
            f"calendar list could not parse {field}={value!r}: use YYYY-MM-DD."
        ) from exc
    if parsed.tzinfo is not None:
        return parsed.astimezone(ZoneInfo("UTC"))
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        parsed = parsed.replace(hour=0, minute=0, second=0)
        if is_end:
            parsed = parsed + timedelta(days=1)
    return parsed.replace(tzinfo=zone).astimezone(ZoneInfo("UTC"))


def list_calendar_events(
    settings: Settings,
    *,
    start_date: str,
    end_date: str,
    skip_recurring: str = "daily,weekly",
) -> dict[str, object]:
    # /me/calendar/events does not expand recurring series into instances and
    # its start/dateTime filter compares the event's own-timezone wall clock
    # against a bare literal: UTC-stored events on the requested local day are
    # silently dropped and series occurrences never appear (seen 2026-12-01,
    # where an event stored at UTC 2026-12-02T03:00 = PT 12-01 19:00 vanished).
    # /me/calendarView with absolute UTC bounds fixes both.
    zone_name = _resolve_local_zone_name()
    zone = ZoneInfo(zone_name)
    start_utc_dt = _absolute_utc(start_date, "--start", zone, is_end=False)
    end_utc_dt = _absolute_utc(end_date, "--end", zone, is_end=True)
    if end_utc_dt <= start_utc_dt:
        raise OutlookSkillError("calendar list --end must be after --start.")
    start_utc = _to_utc_iso(start_utc_dt)
    end_utc = _to_utc_iso(end_utc_dt)

    token = AuthManager(settings).get_access_token()
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
        # Without this header Graph returns start/end in UTC and the wall
        # clock the caller sees drifts a day. Ask for local wall clock; the
        # absolute window itself always travels as UTC per Graph docs.
        "Prefer": f'outlook.timezone="{zone_name}"',
    }

    skip_types: set[str] | None = None  # None = "none", empty = "all", specific = matched types
    if skip_recurring == "all":
        skip_types = set()
    elif skip_recurring and skip_recurring != "none":
        skip_types = set(t.strip() for t in skip_recurring.split(",") if t.strip())

    raw_events: list[dict[str, object]] = []
    master_types: dict[str, str | None] = {}
    truncated = False
    seen_links: set[str] = set()
    next_link: str | None = None
    fetched = 0

    with httpx.Client(base_url=settings.graph_base_url, timeout=httpx.Timeout(120.0, connect=10.0), headers=headers) as client:
        select = "id,subject,start,end,recurrence,importance,isAllDay,showAs,location,webLink,seriesMasterId,isCancelled"
        while True:
            if next_link:
                response = client.get(next_link)
            else:
                response = client.get(
                    "/me/calendarView",
                    params={
                        "startDateTime": start_utc,
                        "endDateTime": end_utc,
                        "$select": select,
                        "$top": _CALENDAR_VIEW_PAGE_SIZE,
                    },
                )
            if response.is_error:
                raise GraphApiError(
                    f"Graph calendar list failed with status {response.status_code}",
                    status_code=response.status_code,
                    response_text=response.text,
                )
            payload = cast(dict[str, object], response.json() if response.content else {})
            page = payload.get("value", []) if isinstance(payload.get("value"), list) else []
            raw_events.extend([item for item in page if isinstance(item, dict)])
            fetched += len(page)
            link = payload.get("@odata.nextLink")
            next_link = link.strip() if isinstance(link, str) and link.strip() else None
            if next_link is None:
                break  # normal end of the result set
            if next_link in seen_links:
                truncated = True
                break
            seen_links.add(next_link)
            if not page:
                truncated = True  # empty page but more data advertised
                break
            if fetched >= _MAX_CALENDAR_VIEW_ROWS:
                truncated = True
                break

        # Instances returned by calendarView carry only seriesMasterId; the
        # recurrence pattern lives on the series master. Resolve it lazily and
        # only when skip filtering is active. A failed master read caches None
        # and keeps the event (fail-open: losing a real event is worse than
        # showing one extra row). Real Graph event ids contain '/', '+' and
        # '=', so the path segment must be percent-encoded.
        if skip_types is not None:
            for sid in sorted({s for raw in raw_events if (s := raw.get("seriesMasterId")) and isinstance(s, str)}):
                try:
                    master_response = client.get(
                        f"/me/calendar/events/{quote(str(sid), safe='')}",
                        params={"$select": "id,recurrence"},
                    )
                except httpx.HTTPError:
                    master_types[sid] = None
                    continue
                try:
                    master_payload = master_response.json() if not master_response.is_error else None
                except ValueError:
                    master_types[sid] = None
                    continue
                if not isinstance(master_payload, dict):
                    master_types[sid] = None
                    continue
                recurrence = master_payload.get("recurrence")
                master_types[sid] = _extract_recurrence_type(recurrence) if isinstance(recurrence, dict) else None

    # calendarView expands series instances but also surfaces cancelled
    # occurrences; they carry no decision value and would show as busy.
    raw_events = [raw for raw in raw_events if not raw.get("isCancelled")]
    total_count = len(raw_events)
    filtered_events: list[dict[str, object]] = []
    skipped_recurring = 0

    for raw in raw_events:
        recurrence = raw.get("recurrence")
        if isinstance(recurrence, dict):
            rec_type = _extract_recurrence_type(recurrence)
        else:
            series_id = raw.get("seriesMasterId")
            rec_type = master_types.get(series_id) if isinstance(series_id, str) and series_id else None

        should_skip = False
        if rec_type is not None:
            if skip_types is None:
                should_skip = False
            elif len(skip_types) == 0:
                should_skip = True
            elif rec_type in skip_types:
                should_skip = True

        if should_skip:
            skipped_recurring += 1
            continue

        start_data = raw.get("start")
        start_dt_str = ""
        tz = ""
        if isinstance(start_data, dict):
            start_dt_str = str(start_data.get("dateTime", ""))
            tz = str(start_data.get("timeZone", ""))

        end_data = raw.get("end")
        end_dt_str = ""
        if isinstance(end_data, dict):
            end_dt_str = str(end_data.get("dateTime", ""))

        loc_data = raw.get("location")
        loc_name = ""
        if isinstance(loc_data, dict):
            loc_name = str(loc_data.get("displayName", ""))

        series_id = raw.get("seriesMasterId")
        filtered_events.append({
            "event_id": str(raw.get("id", "")),
            "subject": str(raw.get("subject", "")),
            "start": start_dt_str,
            "end": end_dt_str,
            "timezone": tz,
            "is_all_day": bool(raw.get("isAllDay", False)),
            "importance": str(raw.get("importance", "normal")),
            "show_as": str(raw.get("showAs", "free")),
            "location": loc_name,
            "recurrence_type": rec_type,
            "series_master_id": series_id if isinstance(series_id, str) else "",
            "web_link": str(raw.get("webLink", "")),
        })

    return {
        "start_date": start_date,
        "end_date": end_date,
        "window_timezone": zone_name,
        "window_utc": {"start": start_utc, "end": end_utc},
        "total_count": total_count,
        "shown_count": len(filtered_events),
        "skipped_recurring": skipped_recurring,
        "truncated": truncated,
        "events": filtered_events,
    }


def _extract_recurrence_type(recurrence: dict[str, object]) -> str | None:
    pattern = recurrence.get("pattern")
    if isinstance(pattern, dict):
        rec_type = pattern.get("type")
        if isinstance(rec_type, str):
            return rec_type
    return None


def delete_calendar_event(
    settings: Settings,
    *,
    event_id: str,
    dry_run: bool = False,
) -> dict[str, object]:
    if not event_id.strip():
        raise OutlookSkillError("calendar delete requires --event-id.")

    result = {
        "dry_run": dry_run,
        "endpoint": f"/me/calendar/events/{event_id}",
        "event_id": event_id,
    }
    if dry_run:
        return {**result, "deleted": False, "note": "dry run; Graph DELETE was not called"}

    token = AuthManager(settings).get_access_token()
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
    }
    with httpx.Client(base_url=settings.graph_base_url, timeout=httpx.Timeout(120.0, connect=10.0), headers=headers) as client:
        get_response = client.get(f"/me/calendar/events/{event_id}")
        if get_response.is_error:
            raise GraphApiError(
                f"Graph calendar event fetch before deletion failed with status {get_response.status_code}",
                status_code=get_response.status_code,
                response_text=get_response.text,
            )
        deleted_event = cast(dict[str, object], get_response.json() if get_response.content else {})
        response = client.delete(f"/me/calendar/events/{event_id}")
    if response.is_error:
        raise GraphApiError(
            f"Graph calendar event deletion failed with status {response.status_code}",
            status_code=response.status_code,
            response_text=response.text,
        )
    return {**result, "deleted": True, "deleted_event": deleted_event}


def update_calendar_event(
    settings: Settings,
    *,
    event_id: str,
    subject: str | None = None,
    start: str | None = None,
    end: str | None = None,
    timezone: str = "UTC",
    location: str | None = None,
    reminder_minutes: int | None = None,
    dry_run: bool = False,
) -> dict[str, object]:
    if not event_id.strip():
        raise OutlookSkillError("calendar update requires --event-id.")

    provided = [name for name, value in (
        ("--subject", subject),
        ("--start/--end", start),
        ("--location", location),
        ("--reminder-minutes", reminder_minutes),
    ) if value is not None]
    if not provided:
        raise OutlookSkillError(
            "calendar update requires at least one field to change "
            "(--subject, --start/--end, --location, or --reminder-minutes)."
        )
    if (start is None) != (end is None):
        raise OutlookSkillError("calendar update requires both --start and --end when changing the time.")
    if reminder_minutes is not None and reminder_minutes < 0:
        raise OutlookSkillError("calendar update requires --reminder-minutes to be zero or positive.")
    if subject is not None and not subject.strip():
        raise OutlookSkillError("calendar update requires --subject to be non-empty when provided.")
    if location is not None and not location.strip():
        raise OutlookSkillError(
            "calendar update requires --location to be non-empty when provided; "
            "Graph replaces the whole location list, so an empty value would clear it."
        )

    graph_payload: dict[str, object] = {}
    resolved_timezone: str | None = None
    start_utc: str | None = None
    end_utc: str | None = None

    if start is not None and end is not None:
        resolved_timezone, start_aware, end_aware = _resolve_event_times(
            start, end, timezone, command="calendar update"
        )
        graph_payload["start"] = {"dateTime": start, "timeZone": resolved_timezone}
        graph_payload["end"] = {"dateTime": end, "timeZone": resolved_timezone}
        start_utc = _to_utc_iso(start_aware)
        end_utc = _to_utc_iso(end_aware)

    if subject is not None:
        graph_payload["subject"] = subject

    if location is not None:
        graph_payload["location"] = {"displayName": location}

    if reminder_minutes is not None:
        graph_payload["reminderMinutesBeforeStart"] = reminder_minutes

    result = {
        "dry_run": dry_run,
        "endpoint": f"/me/calendar/events/{event_id}",
        "event_id": event_id,
        "changed_fields": sorted(provided),
        "subject": subject,
        "start": start,
        "end": end,
        "timezone": resolved_timezone,
        "start_utc": start_utc,
        "end_utc": end_utc,
        "location": location,
        "reminder_minutes": reminder_minutes,
        "update_notifications": (
            "Changing the time or subject of an event with attendees makes Graph email "
            "an updated invitation and reset the attendees' response status. Other field "
            "changes may or may not notify; confirm in the event's Sent Items if it matters."
        ),
    }
    if dry_run:
        return {**result, "updated": False, "note": "dry run; Graph PATCH was not called"}

    token = AuthManager(settings).get_access_token()
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
        "Content-Type": "application/json",
    }
    with httpx.Client(base_url=settings.graph_base_url, timeout=httpx.Timeout(120.0, connect=10.0), headers=headers) as client:
        response = client.patch(f"/me/calendar/events/{event_id}", json=graph_payload)
    if response.is_error:
        raise GraphApiError(
            f"Graph calendar event update failed with status {response.status_code}",
            status_code=response.status_code,
            response_text=response.text,
        )
    payload = cast(dict[str, object], response.json() if response.content else {})
    web_link = payload.get("webLink")
    return {
        **result,
        "updated": True,
        "web_link": web_link if isinstance(web_link, str) else None,
    }


def get_calendar_event(
    settings: Settings,
    *,
    event_id: str,
) -> dict[str, object]:
    if not event_id.strip():
        raise OutlookSkillError("calendar get requires --event-id.")

    token = AuthManager(settings).get_access_token()
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json",
    }
    with httpx.Client(base_url=settings.graph_base_url, timeout=httpx.Timeout(120.0, connect=10.0), headers=headers) as client:
        response = client.get(f"/me/calendar/events/{event_id}")
    if response.is_error:
        raise GraphApiError(
            f"Graph calendar event fetch failed with status {response.status_code}",
            status_code=response.status_code,
            response_text=response.text,
        )
    event = cast(dict[str, object], response.json() if response.content else {})
    return {
        "endpoint": f"/me/calendar/events/{event_id}",
        "event_id": event_id,
        "event": event,
    }
