from __future__ import annotations

import json
from datetime import datetime
from typing import Any, cast
from urllib.parse import unquote
from zoneinfo import ZoneInfo

import httpx
import pytest

from outlook_skill import calendar
from outlook_skill.config import Settings
from outlook_skill.errors import OutlookSkillError


class FakeTransport(httpx.BaseTransport):
    def __init__(self) -> None:
        self.requests: list[tuple[str, str, Any]] = []

    def handle_request(self, request: httpx.Request) -> httpx.Response:
        self.requests.append((request.method, str(request.url), request.content))
        if request.method == "POST" and str(request.url).endswith("/me/calendar/events"):
            return httpx.Response(201, json={"id": "EVENT_123", "webLink": "https://calendar.example/event"})
        return httpx.Response(404, json={"error": "unexpected"})


def install_fake_graph(monkeypatch, transport: FakeTransport) -> None:
    class FakeAuthManager:
        def __init__(self, settings): pass
        def get_access_token(self): return "TOKEN"

    original_client = httpx.Client

    def fake_client(*args, **kwargs):
        kwargs.pop("transport", None)
        return original_client(*args, transport=transport, **kwargs)

    monkeypatch.setattr(calendar, "AuthManager", FakeAuthManager)
    monkeypatch.setattr(calendar.httpx, "Client", fake_client)


def settings() -> Settings:
    value = object.__new__(type("S", (), {"graph_base_url": "https://example.test/v1.0"}))
    return cast(Settings, cast(object, value))


def test_create_calendar_invite_dry_run_does_not_call_graph(monkeypatch):
    transport = FakeTransport()
    install_fake_graph(monkeypatch, transport)

    payload = calendar.create_calendar_invite(
        settings(),
        subject="Meeting",
        start="2026-05-06T10:00:00",
        end="2026-05-06T10:30:00",
        attendees=("duck@example.com",),
        dry_run=True,
    )

    assert payload["dry_run"] is True
    assert payload["created"] is False
    assert transport.requests == []


def test_create_calendar_invite_posts_to_me_calendar_events(monkeypatch):
    transport = FakeTransport()
    install_fake_graph(monkeypatch, transport)

    payload = calendar.create_calendar_invite(
        settings(),
        subject="Meeting",
        start="2026-05-06T10:00:00",
        end="2026-05-06T10:30:00",
        timezone="Pacific Standard Time",
        attendees=("required@example.com",),
        optional_attendees=("optional@example.com",),
        location="Zoom",
        body_text="Agenda",
    )

    assert payload["created"] is True
    assert payload["event_id"] == "EVENT_123"
    assert payload["timezone"] == "America/Los_Angeles"
    assert payload["start_utc"] == "2026-05-06T17:00:00Z"
    assert payload["end_utc"] == "2026-05-06T17:30:00Z"
    assert transport.requests[0][0] == "POST"
    assert transport.requests[0][1].endswith("/me/calendar/events")
    graph_payload = json.loads(transport.requests[0][2])
    assert graph_payload["subject"] == "Meeting"
    assert graph_payload["start"] == {"dateTime": "2026-05-06T10:00:00", "timeZone": "America/Los_Angeles"}
    assert graph_payload["end"] == {"dateTime": "2026-05-06T10:30:00", "timeZone": "America/Los_Angeles"}
    assert graph_payload["location"] == {"displayName": "Zoom"}
    assert graph_payload["attendees"][0]["emailAddress"]["address"] == "required@example.com"
    assert graph_payload["attendees"][0]["type"] == "required"
    assert graph_payload["attendees"][1]["emailAddress"]["address"] == "optional@example.com"
    assert graph_payload["attendees"][1]["type"] == "optional"


def test_create_calendar_invite_markdown_body_converts_to_html(monkeypatch):
    transport = FakeTransport()
    install_fake_graph(monkeypatch, transport)

    calendar.create_calendar_invite(
        settings(),
        subject="Meeting",
        start="2026-05-06T10:00:00",
        end="2026-05-06T10:30:00",
        attendees=("duck@example.com",),
        body_text="**bold**",
        body_format="markdown",
    )

    graph_payload = json.loads(transport.requests[0][2])
    assert graph_payload["body"]["contentType"] == "HTML"
    assert "<strong>bold</strong>" in graph_payload["body"]["content"]


def test_create_calendar_invite_with_no_attendees(monkeypatch):
    transport = FakeTransport()
    install_fake_graph(monkeypatch, transport)

    payload = calendar.create_calendar_invite(
        settings(),
        subject="Appointment",
        start="2026-05-06T10:00:00",
        end="2026-05-06T10:30:00",
        attendees=(),
    )

    assert payload["created"] is True
    assert payload["attendees"] == []
    graph_payload = json.loads(transport.requests[0][2])
    assert graph_payload["attendees"] == []
    assert "attendees" in graph_payload


def test_create_calendar_invite_rejects_missing_subject():
    with pytest.raises(OutlookSkillError):
        calendar.create_calendar_invite(
            settings(),
            subject=" ",
            start="2026-05-06T10:00:00",
            end="2026-05-06T10:30:00",
            attendees=("duck@example.com",),
        )


def test_create_calendar_invite_rejects_bad_body_format():
    with pytest.raises(OutlookSkillError):
        calendar.create_calendar_invite(
            settings(),
            subject="Meeting",
            start="2026-05-06T10:00:00",
            end="2026-05-06T10:30:00",
            attendees=("duck@example.com",),
            body_format="xml",
        )


def test_create_calendar_invite_rejects_end_before_start():
    with pytest.raises(OutlookSkillError):
        calendar.create_calendar_invite(
            settings(),
            subject="Meeting",
            start="2026-05-06T10:30:00",
            end="2026-05-06T10:00:00",
            attendees=("duck@example.com",),
        )


def test_create_calendar_invite_resolves_pt_alias_with_dst(monkeypatch):
    transport = FakeTransport()
    install_fake_graph(monkeypatch, transport)

    payload = calendar.create_calendar_invite(
        settings(),
        subject="Dinner",
        start="2026-10-01T18:00:00",
        end="2026-10-01T20:00:00",
        timezone="PT",
        attendees=(),
    )

    # October 1 is PDT (UTC-7): 18:00 local is 01:00 UTC the next day.
    assert payload["timezone"] == "America/Los_Angeles"
    assert payload["start_utc"] == "2026-10-02T01:00:00Z"
    assert payload["end_utc"] == "2026-10-02T03:00:00Z"
    graph_payload = json.loads(transport.requests[0][2])
    assert graph_payload["start"] == {"dateTime": "2026-10-01T18:00:00", "timeZone": "America/Los_Angeles"}
    assert graph_payload["end"] == {"dateTime": "2026-10-01T20:00:00", "timeZone": "America/Los_Angeles"}


def test_create_calendar_invite_pt_alias_uses_standard_time_in_winter(monkeypatch):
    transport = FakeTransport()
    install_fake_graph(monkeypatch, transport)

    payload = calendar.create_calendar_invite(
        settings(),
        subject="Dinner",
        start="2026-01-15T18:00:00",
        end="2026-01-15T20:00:00",
        timezone="pt",
        attendees=(),
    )

    # January is PST (UTC-8): 18:00 local is 02:00 UTC the next day.
    assert payload["timezone"] == "America/Los_Angeles"
    assert payload["start_utc"] == "2026-01-16T02:00:00Z"
    assert payload["end_utc"] == "2026-01-16T04:00:00Z"


def test_create_calendar_invite_utc_is_identity(monkeypatch):
    transport = FakeTransport()
    install_fake_graph(monkeypatch, transport)

    payload = calendar.create_calendar_invite(
        settings(),
        subject="Dinner",
        start="2026-10-02T01:00:00",
        end="2026-10-02T03:00:00",
        timezone="UTC",
        attendees=(),
    )

    assert payload["timezone"] == "UTC"
    assert payload["start_utc"] == "2026-10-02T01:00:00Z"
    assert payload["end_utc"] == "2026-10-02T03:00:00Z"
    graph_payload = json.loads(transport.requests[0][2])
    assert graph_payload["start"]["timeZone"] == "UTC"


@pytest.mark.parametrize("bad_start", ["2026-10-01T18:00:00+00:00", "2026-10-01T18:00:00Z"])
def test_create_calendar_invite_rejects_offset_bearing_start(bad_start):
    with pytest.raises(OutlookSkillError, match="wall-clock"):
        calendar.create_calendar_invite(
            settings(),
            subject="Dinner",
            start=bad_start,
            end="2026-10-01T20:00:00",
            timezone="PT",
            attendees=(),
        )


def test_create_calendar_invite_rejects_offset_bearing_end():
    with pytest.raises(OutlookSkillError, match="wall-clock"):
        calendar.create_calendar_invite(
            settings(),
            subject="Dinner",
            start="2026-10-01T18:00:00",
            end="2026-10-01T20:00:00Z",
            timezone="PT",
            attendees=(),
        )


def test_create_calendar_invite_rejects_unknown_timezone():
    with pytest.raises(OutlookSkillError, match="not a recognized timezone"):
        calendar.create_calendar_invite(
            settings(),
            subject="Dinner",
            start="2026-10-01T18:00:00",
            end="2026-10-01T20:00:00",
            timezone="Mars/Olympus_Mons",
            attendees=(),
        )


def test_create_calendar_invite_rejects_nonexistent_spring_forward_time():
    # 2026-03-08 02:00-03:00 PT does not exist (DST spring-forward).
    # Without validation, 02:30 (PST offset) would map to 10:30Z while 03:00
    # (PDT offset) maps to 10:00Z — end before start.
    with pytest.raises(OutlookSkillError, match="does not exist"):
        calendar.create_calendar_invite(
            settings(),
            subject="Dinner",
            start="2026-03-08T02:30:00",
            end="2026-03-08T03:00:00",
            timezone="PT",
            attendees=(),
        )


def test_create_calendar_invite_ambiguous_fall_back_time_uses_first_occurrence(monkeypatch):
    transport = FakeTransport()
    install_fake_graph(monkeypatch, transport)

    payload = calendar.create_calendar_invite(
        settings(),
        subject="Dinner",
        start="2026-11-01T01:30:00",
        end="2026-11-01T02:00:00",
        timezone="PT",
        attendees=(),
    )

    # 01:30 happens twice on 2026-11-01; fold=0 picks the first occurrence (PDT, UTC-7).
    assert payload["start_utc"] == "2026-11-01T08:30:00Z"
    assert payload["end_utc"] == "2026-11-01T10:00:00Z"


def test_create_calendar_invite_preserves_fractional_seconds(monkeypatch):
    transport = FakeTransport()
    install_fake_graph(monkeypatch, transport)

    payload = calendar.create_calendar_invite(
        settings(),
        subject="Dinner",
        start="2026-10-01T18:00:00.500000",
        end="2026-10-01T20:00:00.500000",
        timezone="PT",
        attendees=(),
    )

    assert payload["start_utc"] == "2026-10-02T01:00:00.500000Z"
    assert payload["end_utc"] == "2026-10-02T03:00:00.500000Z"


def test_validate_absolute_order_catches_wall_time_inversion():
    la = ZoneInfo("America/Los_Angeles")
    # Wall time 02:30 < 03:00, but absolute 10:30Z > 10:00Z (gap-time offsets).
    # A shared-ZoneInfo wall-time comparison would pass this pair.
    start = datetime(2026, 3, 8, 2, 30, tzinfo=la)
    end = datetime(2026, 3, 8, 3, 0, tzinfo=la)
    with pytest.raises(OutlookSkillError, match="absolute time"):
        calendar._validate_absolute_order(start, end)


def test_create_calendar_invite_normalizes_lowercase_utc(monkeypatch):
    transport = FakeTransport()
    install_fake_graph(monkeypatch, transport)

    payload = calendar.create_calendar_invite(
        settings(),
        subject="Dinner",
        start="2026-10-02T01:00:00",
        end="2026-10-02T03:00:00",
        timezone="utc",
        attendees=(),
    )

    assert payload["timezone"] == "UTC"
    graph_payload = json.loads(transport.requests[0][2])
    assert graph_payload["start"]["timeZone"] == "UTC"


# --- calendar list tests ---


def sample_graph_event(**overrides: Any) -> dict[str, Any]:
    base = {
        "id": "EVT_001",
        "subject": "Test Event",
        "start": {"dateTime": "2026-05-15T10:00:00.0000000", "timeZone": "Pacific Standard Time"},
        "end": {"dateTime": "2026-05-15T11:00:00.0000000", "timeZone": "Pacific Standard Time"},
        "recurrence": None,
        "importance": "normal",
        "isAllDay": False,
        "showAs": "busy",
        "location": {"displayName": "Room A"},
        "webLink": "https://outlook.live.com/calendar/0/event/EVM_001",
    }
    base.update(overrides)
    return base


_SERIES_MASTERS: dict[str, dict[str, Any]] = {
    "SM_DAILY": sample_graph_event(
        id="SM_DAILY",
        subject="Daily standup",
        recurrence={
            "pattern": {"type": "daily", "interval": 1},
            "range": {"type": "endDate", "startDate": "2026-01-01"},
        },
    ),
    "SM_WEEKLY": sample_graph_event(
        id="SM_WEEKLY",
        subject="Weekly sync",
        recurrence={
            "pattern": {"type": "weekly", "interval": 1, "daysOfWeek": ["Monday"]},
            "range": {"type": "endDate", "startDate": "2026-01-01"},
        },
    ),
    "SM_MONTHLY": sample_graph_event(
        id="SM_MONTHLY",
        subject="Monthly review",
        recurrence={
            "pattern": {"type": "absoluteMonthly", "interval": 1, "dayOfMonth": 15},
            "range": {"type": "noEnd", "startDate": "2026-01-01"},
        },
    ),
    "SM_YEARLY": sample_graph_event(
        id="SM_YEARLY",
        subject="Yearly planning",
        recurrence={
            "pattern": {"type": "absoluteYearly", "interval": 1, "month": 12},
            "range": {"type": "noEnd", "startDate": "2026-01-01"},
        },
    ),
}


def view_window() -> list[dict[str, Any]]:
    # Instances as Graph's calendarView returns them: occurrences carry
    # seriesMasterId and recurrence=None; the series pattern lives on the
    # series master.
    return [
        sample_graph_event(
            id="EVT_001@occ1",
            subject="Non-recurring meeting",
        ),
        {
            **sample_graph_event(
                id="EVT_DAILY@occ1",
                subject="Daily standup",
                start={"dateTime": "2026-05-08T17:00:00.0000000", "timeZone": "UTC"},
            ),
            "seriesMasterId": "SM_DAILY",
            "recurrence": None,
        },
        {
            **sample_graph_event(
                id="EVT_WEEKLY@occ1",
                subject="Weekly sync",
                start={"dateTime": "2026-05-11T17:00:00.0000000", "timeZone": "UTC"},
            ),
            "seriesMasterId": "SM_WEEKLY",
            "recurrence": None,
        },
        {
            **sample_graph_event(
                id="EVT_MONTHLY@occ1",
                subject="Monthly review",
            ),
            "seriesMasterId": "SM_MONTHLY",
            "recurrence": None,
        },
        {
            **sample_graph_event(
                id="EVT_YEARLY@occ1",
                subject="Yearly planning",
            ),
            "seriesMasterId": "SM_YEARLY",
            "recurrence": None,
        },
    ]


class FakeCalendarTransport(httpx.BaseTransport):
    def __init__(self, *, master_lookup_ok: bool = True) -> None:
        self.requests: list[tuple[str, str, Any]] = []
        self.master_lookup_ok = master_lookup_ok

    def handle_request(self, request: httpx.Request) -> httpx.Response:
        url = str(request.url)
        self.requests.append((request.method, url, request.content))
        if request.method == "GET" and "/me/calendarView" in url:
            return httpx.Response(200, json={"value": view_window(), "@odata.nextLink": None})
        if request.method == "GET" and "/me/calendar/events/SM_" in url:
            for sid, master in _SERIES_MASTERS.items():
                if sid in url:
                    if not self.master_lookup_ok:
                        return httpx.Response(404, json={"error": "not found"})
                    return httpx.Response(200, json={"id": sid, "recurrence": master["recurrence"]})
            return httpx.Response(404, json={"error": "unknown master"})
        return httpx.Response(404, json={"error": "unexpected"})


def install_fake_calendar_graph(monkeypatch, transport: httpx.BaseTransport) -> None:
    class FakeAuthManager:
        def __init__(self, settings): pass
        def get_access_token(self): return "TOKEN"

    original_client = httpx.Client

    def fake_client(*args, **kwargs):
        kwargs.pop("transport", None)
        return original_client(*args, transport=transport, **kwargs)

    monkeypatch.setattr(calendar, "AuthManager", FakeAuthManager)
    monkeypatch.setattr(calendar, "_resolve_local_zone_name", lambda: "America/Los_Angeles")
    monkeypatch.setattr(calendar.httpx, "Client", fake_client)


def test_list_calendar_events_default_skips_daily_weekly(monkeypatch):
    transport = FakeCalendarTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.list_calendar_events(
        settings(),
        start_date="2026-05-08",
        end_date="2026-07-08",
    )

    subjects = [e["subject"] for e in result["events"]]
    assert "Non-recurring meeting" in subjects
    assert "Monthly review" in subjects
    assert "Yearly planning" in subjects
    assert "Daily standup" not in subjects
    assert "Weekly sync" not in subjects
    assert result["total_count"] == 5
    assert result["shown_count"] == 3
    assert result["skipped_recurring"] == 2
    first = cast(list[dict[str, Any]], result["events"])[0]
    assert first["event_id"] == "EVT_001@occ1"
    monthly = next(e for e in result["events"] if e["subject"] == "Monthly review")
    assert monthly["recurrence_type"] == "absoluteMonthly"
    assert monthly["series_master_id"] == "SM_MONTHLY"


def test_list_calendar_events_skip_recurring_all(monkeypatch):
    transport = FakeCalendarTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.list_calendar_events(
        settings(),
        start_date="2026-05-08",
        end_date="2026-07-08",
        skip_recurring="all",
    )

    subjects = [e["subject"] for e in result["events"]]
    assert "Non-recurring meeting" in subjects
    assert "Monthly review" not in subjects
    assert "Yearly planning" not in subjects
    assert result["shown_count"] == 1


def test_list_calendar_events_skip_recurring_none(monkeypatch):
    transport = FakeCalendarTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.list_calendar_events(
        settings(),
        start_date="2026-05-08",
        end_date="2026-07-08",
        skip_recurring="none",
    )

    assert result["shown_count"] == 5
    assert result["skipped_recurring"] == 0
    # Lazy resolution: with no skip filtering, no series-master lookups happen.
    assert len(transport.requests) == 1


def test_list_calendar_events_empty_result(monkeypatch):
    class EmptyTransport(httpx.BaseTransport):
        def handle_request(self, request: httpx.Request) -> httpx.Response:
            return httpx.Response(200, json={"value": []})

    install_fake_calendar_graph(monkeypatch, EmptyTransport())

    result = calendar.list_calendar_events(
        settings(),
        start_date="2026-05-08",
        end_date="2026-05-09",
    )

    assert result["total_count"] == 0
    assert result["shown_count"] == 0
    assert result["events"] == []


def test_list_calendar_events_constructs_correct_query(monkeypatch):
    transport = FakeCalendarTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.list_calendar_events(
        settings(),
        start_date="2026-05-08",
        end_date="2026-07-08",
    )

    assert len(transport.requests) >= 1
    method, url, _ = transport.requests[0]
    assert method == "GET"
    assert "/me/calendarView" in url
    decoded = unquote(url)
    # Local PT day 2026-05-08 00:00 is 2026-05-08T07:00:00Z (PDT, UTC-7); the
    # end is an exclusive next-midnight bound, not 23:59:59.
    assert "startDateTime=2026-05-08T07:00:00Z" in decoded
    assert "endDateTime=2026-07-09T07:00:00Z" in decoded
    assert "$filter" not in decoded
    assert "seriesMasterId" in decoded
    assert result["window_utc"] == {
        "start": "2026-05-08T07:00:00Z",
        "end": "2026-07-09T07:00:00Z",
    }
    assert result["window_timezone"] == "America/Los_Angeles"


def test_list_calendar_events_handles_custom_recurring_types(monkeypatch):
    transport = FakeCalendarTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.list_calendar_events(
        settings(),
        start_date="2026-05-08",
        end_date="2026-07-08",
        skip_recurring="daily,weekly,absoluteMonthly",
    )

    subjects = [e["subject"] for e in result["events"]]
    assert "Non-recurring meeting" in subjects
    assert "Yearly planning" in subjects
    assert "Monthly review" not in subjects
    assert result["shown_count"] == 2
    assert result["skipped_recurring"] == 3


def test_list_calendar_events_includes_utc_stored_events_on_local_day(monkeypatch):
    # Regression for 2026-12-01: an event stored at UTC 2026-12-02T03:00 is
    # 2026-12-01T19:00 PT, so it belongs in the 2026-12-01 day window even
    # though a bare wall-clock filter would drop it.
    class UtcEventTransport(httpx.BaseTransport):
        def __init__(self) -> None:
            self.requests: list[tuple[str, str, Any]] = []

        def handle_request(self, request: httpx.Request) -> httpx.Response:
            url = str(request.url)
            self.requests.append((request.method, url, request.content))
            if "/me/calendarView" in url:
                decoded = unquote(url)
                assert "endDateTime=2026-12-02T08:00:00Z" in decoded
                return httpx.Response(
                    200,
                    json={"value": [sample_graph_event(
                        id="QIEWEN@occ1",
                        subject="切问·鸭哥 02",
                        start={"dateTime": "2026-12-02T03:00:00.0000000", "timeZone": "UTC"},
                    )]},
                )
            return httpx.Response(404, json={"error": "unexpected"})

    install_fake_calendar_graph(monkeypatch, UtcEventTransport())

    result = calendar.list_calendar_events(
        settings(),
        start_date="2026-12-01",
        end_date="2026-12-01",
        skip_recurring="none",
    )

    subjects = [e["subject"] for e in result["events"]]
    assert "切问·鸭哥 02" in subjects
    assert result["window_utc"]["start"] == "2026-12-01T08:00:00Z"


def test_list_calendar_events_master_lookup_failure_keeps_event(monkeypatch):
    transport = FakeCalendarTransport(master_lookup_ok=False)
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.list_calendar_events(
        settings(),
        start_date="2026-05-08",
        end_date="2026-07-08",
    )

    subjects = [e["subject"] for e in result["events"]]
    # Fail-open: an unresolved series pattern shows the instance instead of
    # silently hiding a real event.
    assert "Daily standup" in subjects
    assert "Weekly sync" in subjects
    standalone = [e for e in (result["events"]) if e["subject"] == "Daily standup"][0]
    assert standalone["recurrence_type"] is None


def test_list_calendar_events_follows_pagination(monkeypatch):
    class PagedTransport(httpx.BaseTransport):
        def __init__(self) -> None:
            self.page = 0

        def handle_request(self, request: httpx.Request) -> httpx.Response:
            if "/me/calendarView" in str(request.url):
                self.page += 1
                if self.page == 1:
                    return httpx.Response(200, json={
                        "value": [sample_graph_event(id="P1_A", subject="Page one")],
                        "@odata.nextLink": "https://example.test/v1.0/me/calendarView?$skipToken=abc",
                    })
                return httpx.Response(200, json={
                    "value": [sample_graph_event(id="P2_B", subject="Page two")],
                    "@odata.nextLink": None,
                })
            return httpx.Response(404, json={"error": "unexpected"})

    install_fake_calendar_graph(monkeypatch, PagedTransport())

    result = calendar.list_calendar_events(
        settings(),
        start_date="2026-05-08",
        end_date="2026-05-09",
        skip_recurring="none",
    )

    subjects = [e["subject"] for e in result["events"]]
    assert "Page one" in subjects
    assert "Page two" in subjects
    assert result["total_count"] == 2


def test_list_calendar_events_sends_prefer_local_timezone_header(monkeypatch):
    captured: dict[str, str] = {}

    class HeaderCaptureTransport(httpx.BaseTransport):
        def handle_request(self, request: httpx.Request) -> httpx.Response:
            captured["prefer"] = request.headers.get("prefer", "")
            return httpx.Response(200, json={"value": []})

    install_fake_calendar_graph(monkeypatch, HeaderCaptureTransport())
    calendar.list_calendar_events(settings(), start_date="2026-05-08", end_date="2026-05-09")
    assert 'outlook.timezone="America/Los_Angeles"' in captured["prefer"]


def test_resolve_local_zone_name_prefers_tz_env(monkeypatch):
    monkeypatch.setenv("TZ", "Asia/Taipei")
    monkeypatch.setattr(calendar.os.path, "realpath", lambda p: "/nonexistent")
    assert calendar._resolve_local_zone_name() == "Asia/Taipei"


def test_resolve_local_zone_name_raises_when_unresolvable(monkeypatch):
    monkeypatch.setenv("TZ", "Not/AZone")
    monkeypatch.setattr(calendar.os.path, "realpath", lambda p: "/weird")
    with pytest.raises(OutlookSkillError):
        calendar._resolve_local_zone_name()


def test_list_calendar_events_encodes_series_master_id_path(monkeypatch):
    encoded_seen: list[str] = []

    class EncodedIdTransport(httpx.BaseTransport):
        def handle_request(self, request: httpx.Request) -> httpx.Response:
            url = str(request.url)
            if "/me/calendarView" in url:
                return httpx.Response(200, json={
                    "value": [{**sample_graph_event(id="INST", subject="Instance"),
                               "seriesMasterId": "SM/1+2=3", "recurrence": None}],
                    "@odata.nextLink": None,
                })
            path = url.split("/me/calendar/events/", 1)[1].split("?", 1)[0]
            encoded_seen.append(path)
            return httpx.Response(200, json={
                "id": "SM/1+2=3",
                "recurrence": {"pattern": {"type": "weekly", "interval": 1}, "range": None},
            })

    install_fake_calendar_graph(monkeypatch, EncodedIdTransport())

    result = calendar.list_calendar_events(settings(), start_date="2026-05-08", end_date="2026-05-09")

    # '/' '+' '=' must not leak unencoded into the path segment.
    assert encoded_seen == ["SM%2F1%2B2%3D3"]
    assert len(result["events"]) == 0  # weekly instance skipped by default


def test_list_calendar_events_master_transport_error_keeps_event(monkeypatch):
    class FailMasterTransport(httpx.BaseTransport):
        def handle_request(self, request: httpx.Request) -> httpx.Response:
            if "/me/calendarView" in str(request.url):
                return httpx.Response(200, json={
                    "value": [{**sample_graph_event(id="INST2", subject="Standup"),
                               "seriesMasterId": "SM_X", "recurrence": None}],
                    "@odata.nextLink": None,
                })
            raise httpx.ConnectError("boom", request=request)

    install_fake_calendar_graph(monkeypatch, FailMasterTransport())

    result = calendar.list_calendar_events(settings(), start_date="2026-05-08", end_date="2026-05-09")

    subjects = [e["subject"] for e in result["events"]]
    assert "Standup" in subjects


def test_list_calendar_events_marks_truncated_when_cap_reached(monkeypatch):
    class EndlessTransport(httpx.BaseTransport):
        def __init__(self) -> None:
            self.page = 0

        def handle_request(self, request: httpx.Request) -> httpx.Response:
            self.page += 1
            return httpx.Response(200, json={
                "value": [sample_graph_event(id=f"E{self.page}", subject=f"Event {self.page}")],
                "@odata.nextLink": "https://example.test/v1.0/me/calendarView?$skip=n",
            })

    install_fake_calendar_graph(monkeypatch, EndlessTransport())
    monkeypatch.setattr(calendar, "_CALENDAR_VIEW_PAGE_SIZE", 1)
    monkeypatch.setattr(calendar, "_MAX_CALENDAR_VIEW_ROWS", 2)

    result = calendar.list_calendar_events(
        settings(), start_date="2026-05-08", end_date="2026-05-09", skip_recurring="none",
    )

    assert result["truncated"] is True
    assert len(result["events"]) == 2


def test_list_calendar_events_drops_cancelled_instances(monkeypatch):
    class CancelledTransport(httpx.BaseTransport):
        def handle_request(self, request: httpx.Request) -> httpx.Response:
            if "/me/calendarView" in str(request.url):
                return httpx.Response(200, json={
                    "value": [
                        sample_graph_event(id="E_OK", subject="Kept"),
                        {**sample_graph_event(id="E_CXL", subject="Cancelled"),
                         "isCancelled": True},
                    ],
                    "@odata.nextLink": None,
                })
            return httpx.Response(404, json={"error": "unexpected"})

    install_fake_calendar_graph(monkeypatch, CancelledTransport())

    result = calendar.list_calendar_events(
        settings(), start_date="2026-05-08", end_date="2026-05-09", skip_recurring="none",
    )

    subjects = [e["subject"] for e in result["events"]]
    assert "Kept" in subjects
    assert "Cancelled" not in subjects
    assert result["total_count"] == 1


def test_list_calendar_events_dst_crossing_window(monkeypatch):
    class BoundsTransport(httpx.BaseTransport):
        def __init__(self) -> None:
            self.bounds: list[str] = []

        def handle_request(self, request: httpx.Request) -> httpx.Response:
            self.bounds.append(unquote(str(request.url)))
            return httpx.Response(200, json={"value": []})

    transport = BoundsTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.list_calendar_events(
        settings(), start_date="2026-03-07", end_date="2026-03-09", skip_recurring="none",
    )

    # America/Los_Angeles crosses PDT boundary on 2026-03-08: 03-07 00:00 PST
    # is 08:00Z; 03-10 00:00 PDT is 07:00Z.
    assert result["window_utc"] == {"start": "2026-03-07T08:00:00Z", "end": "2026-03-10T07:00:00Z"}


class FakeEventDetailTransport(httpx.BaseTransport):
    def __init__(self) -> None:
        self.requests: list[tuple[str, str, Any]] = []

    def handle_request(self, request: httpx.Request) -> httpx.Response:
        self.requests.append((request.method, str(request.url), request.content))
        if request.method == "GET" and str(request.url).endswith("/me/calendar/events/EVT_123"):
            return httpx.Response(200, json={
                "id": "EVT_123",
                "subject": "Placeholder",
                "body": {"contentType": "html", "content": "<p>full body</p>"},
                "attendees": [],
            })
        if request.method == "DELETE" and str(request.url).endswith("/me/calendar/events/EVT_123"):
            return httpx.Response(204)
        return httpx.Response(404, json={"error": "unexpected"})


def test_get_calendar_event_returns_raw_event(monkeypatch):
    transport = FakeEventDetailTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.get_calendar_event(settings(), event_id="EVT_123")

    assert result["event_id"] == "EVT_123"
    assert cast(dict[str, Any], result["event"])["subject"] == "Placeholder"
    assert transport.requests == [("GET", "https://example.test/v1.0/me/calendar/events/EVT_123", b"")]


def test_delete_calendar_event_fetches_full_event_before_delete(monkeypatch):
    transport = FakeEventDetailTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.delete_calendar_event(settings(), event_id="EVT_123")

    assert result["deleted"] is True
    deleted_event = cast(dict[str, Any], result["deleted_event"])
    assert deleted_event["id"] == "EVT_123"
    assert deleted_event["body"] == {"contentType": "html", "content": "<p>full body</p>"}
    assert [request[0] for request in transport.requests] == ["GET", "DELETE"]


def test_delete_calendar_event_dry_run_does_not_call_graph(monkeypatch):
    transport = FakeEventDetailTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.delete_calendar_event(settings(), event_id="EVT_123", dry_run=True)

    assert result["deleted"] is False
    assert transport.requests == []


# --- calendar update tests ---


class FakeUpdateTransport(httpx.BaseTransport):
    def __init__(self) -> None:
        self.requests: list[tuple[str, str, Any]] = []

    def handle_request(self, request: httpx.Request) -> httpx.Response:
        self.requests.append((request.method, str(request.url), request.content))
        if request.method == "PATCH" and str(request.url).endswith("/me/calendar/events/EVT_123"):
            return httpx.Response(200, json={
                "id": "EVT_123",
                "subject": "Updated",
                "webLink": "https://calendar.example/event",
            })
        return httpx.Response(404, json={"error": "unexpected"})


def test_update_calendar_event_dry_run_does_not_call_graph(monkeypatch):
    transport = FakeUpdateTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.update_calendar_event(
        settings(),
        event_id="EVT_123",
        start="2026-04-15T13:00:00",
        end="2026-04-15T14:30:00",
        timezone="PT",
        dry_run=True,
    )

    assert result["dry_run"] is True
    assert result["updated"] is False
    assert transport.requests == []


def test_update_calendar_event_patches_only_provided_fields(monkeypatch):
    transport = FakeUpdateTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.update_calendar_event(
        settings(),
        event_id="EVT_123",
        subject="Updated",
    )

    assert result["updated"] is True
    assert result["changed_fields"] == ["--subject"]
    assert transport.requests[0][0] == "PATCH"
    assert transport.requests[0][1].endswith("/me/calendar/events/EVT_123")
    graph_payload = json.loads(transport.requests[0][2])
    assert graph_payload == {"subject": "Updated"}


def test_update_calendar_event_resolves_timezone_and_echoes_utc(monkeypatch):
    transport = FakeUpdateTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.update_calendar_event(
        settings(),
        event_id="EVT_123",
        start="2026-04-15T13:00:00",
        end="2026-04-15T14:30:00",
        timezone="PT",
    )

    # April 15 is PDT (UTC-7): 13:00 local is 20:00 UTC.
    assert result["timezone"] == "America/Los_Angeles"
    assert result["start_utc"] == "2026-04-15T20:00:00Z"
    assert result["end_utc"] == "2026-04-15T21:30:00Z"
    assert result["changed_fields"] == ["--start/--end"]
    graph_payload = json.loads(transport.requests[0][2])
    assert graph_payload["start"] == {"dateTime": "2026-04-15T13:00:00", "timeZone": "America/Los_Angeles"}
    assert graph_payload["end"] == {"dateTime": "2026-04-15T14:30:00", "timeZone": "America/Los_Angeles"}
    assert "subject" not in graph_payload


def test_update_calendar_event_requires_at_least_one_field():
    with pytest.raises(OutlookSkillError, match="at least one field"):
        calendar.update_calendar_event(settings(), event_id="EVT_123")


def test_update_calendar_event_requires_both_start_and_end():
    with pytest.raises(OutlookSkillError, match="both --start and --end"):
        calendar.update_calendar_event(settings(), event_id="EVT_123", start="2026-04-15T13:00:00")


def test_update_calendar_event_rejects_missing_event_id():
    with pytest.raises(OutlookSkillError, match="--event-id"):
        calendar.update_calendar_event(settings(), event_id=" ", subject="Updated")


def test_update_calendar_event_rejects_end_before_start():
    with pytest.raises(OutlookSkillError, match="--end to be after --start"):
        calendar.update_calendar_event(
            settings(),
            event_id="EVT_123",
            start="2026-04-15T14:30:00",
            end="2026-04-15T13:00:00",
            timezone="PT",
        )


def test_update_calendar_event_rejects_blank_subject():
    with pytest.raises(OutlookSkillError, match="non-empty"):
        calendar.update_calendar_event(settings(), event_id="EVT_123", subject="   ")


def test_update_calendar_event_rejects_blank_location():
    with pytest.raises(OutlookSkillError, match="non-empty"):
        calendar.update_calendar_event(settings(), event_id="EVT_123", location="  ")


def test_update_calendar_event_rejects_negative_reminder():
    with pytest.raises(OutlookSkillError, match="zero or positive"):
        calendar.update_calendar_event(settings(), event_id="EVT_123", reminder_minutes=-5)


def test_update_calendar_event_reminder_zero_is_sent(monkeypatch):
    transport = FakeUpdateTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.update_calendar_event(
        settings(),
        event_id="EVT_123",
        reminder_minutes=0,
    )

    assert result["changed_fields"] == ["--reminder-minutes"]
    graph_payload = json.loads(transport.requests[0][2])
    assert graph_payload == {"reminderMinutesBeforeStart": 0}


def test_update_calendar_event_location_only_payload(monkeypatch):
    transport = FakeUpdateTransport()
    install_fake_calendar_graph(monkeypatch, transport)

    result = calendar.update_calendar_event(settings(), event_id="EVT_123", location="Room B")

    assert result["changed_fields"] == ["--location"]
    graph_payload = json.loads(transport.requests[0][2])
    assert graph_payload == {"location": {"displayName": "Room B"}}


def test_update_calendar_event_rejects_nonexistent_spring_forward_time():
    with pytest.raises(OutlookSkillError, match="calendar update"):
        calendar.update_calendar_event(
            settings(),
            event_id="EVT_123",
            start="2026-03-08T02:30:00",
            end="2026-03-08T03:00:00",
            timezone="PT",
        )


def test_update_calendar_event_unknown_timezone_error_is_namespaced():
    with pytest.raises(OutlookSkillError, match="calendar update"):
        calendar.update_calendar_event(
            settings(),
            event_id="EVT_123",
            start="2026-04-15T13:00:00",
            end="2026-04-15T14:30:00",
            timezone="Mars/Olympus_Mons",
        )


def test_update_calendar_event_graph_error_raises(monkeypatch):
    class FailingTransport(httpx.BaseTransport):
        def handle_request(self, request: httpx.Request) -> httpx.Response:
            return httpx.Response(404, json={"error": {"message": "not found"}})

    install_fake_calendar_graph(monkeypatch, FailingTransport())

    with pytest.raises(calendar.GraphApiError):
        calendar.update_calendar_event(settings(), event_id="EVT_123", subject="Updated")
