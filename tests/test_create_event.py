"""Offline tests for create_event: target calendar and all-day handling (graph mocked)."""

import pytest

from microsoft_mcp import tools

CALENDARS = [
    {"id": "cal-default", "name": "Calendar"},
    {"id": "cal-shared", "name": "Time-Boxing und Notes"},
]


def _fn(tool):
    return getattr(tool, "fn", tool)


@pytest.fixture
def graph_calls(monkeypatch):
    calls = []

    def request(method, path, account_id, **kwargs):
        calls.append((method, path, kwargs.get("json")))
        return {"id": "new-event", **(kwargs.get("json") or {})}

    def request_paginated(path, account_id, params=None):
        assert path == "/me/calendars"
        yield from CALENDARS

    monkeypatch.setattr(tools.graph, "request", request)
    monkeypatch.setattr(tools.graph, "request_paginated", request_paginated)
    return calls


create_event = _fn(tools.create_event)


def test_default_calendar_unchanged(graph_calls):
    create_event(
        account_id="a",
        subject="x",
        start="2026-12-24T10:00:00",
        end="2026-12-24T11:00:00",
    )
    method, path, body = graph_calls[0]
    assert (method, path) == ("POST", "/me/events")
    assert body["start"] == {"dateTime": "2026-12-24T10:00:00", "timeZone": "UTC"}
    assert "isAllDay" not in body and "showAs" not in body and "isReminderOn" not in body


def test_calendar_name_all_day_single(graph_calls):
    res = create_event(
        account_id="a",
        subject="Restmüll",
        start="2026-12-24",
        timezone="Europe/Berlin",
        calendar_name="time-boxing UND notes ",
        is_all_day=True,
        show_as="Free",
        reminder_minutes=360,
    )
    method, path, body = graph_calls[0]
    assert path == "/me/calendars/cal-shared/events"
    assert body["isAllDay"] is True
    assert body["start"] == {"dateTime": "2026-12-24T00:00:00", "timeZone": "Europe/Berlin"}
    assert body["end"] == {"dateTime": "2026-12-25T00:00:00", "timeZone": "Europe/Berlin"}
    assert body["showAs"] == "free"
    assert body["isReminderOn"] is True and body["reminderMinutesBeforeStart"] == 360
    assert res["calendar_name"] == "Time-Boxing und Notes"


def test_all_day_multi_day_inclusive_end_and_year_boundary(graph_calls):
    create_event(
        account_id="a", subject="x", start="2026-12-31T08:00:00", end="2027-01-01",
        is_all_day=True, calendar_id="cal-x", reminder_minutes=-1,
    )
    _, path, body = graph_calls[0]
    assert path == "/me/calendars/cal-x/events"
    assert body["start"]["dateTime"] == "2026-12-31T00:00:00"
    assert body["end"]["dateTime"] == "2027-01-02T00:00:00"
    assert body["isReminderOn"] is False and "reminderMinutesBeforeStart" not in body


@pytest.mark.parametrize(
    "kwargs, msg",
    [
        ({"start": "2026-12-24T10:00:00"}, "end is required"),
        ({"start": "24.12.2026", "is_all_day": True}, "YYYY-MM-DD"),
        ({"start": "2026-12-24", "end": "2026-12-23", "is_all_day": True}, "before start"),
        ({"start": "2026-12-24", "is_all_day": True, "show_as": "away"}, "show_as"),
        ({"start": "2026-12-24", "is_all_day": True, "calendar_name": "nope"}, "not found"),
    ],
)
def test_errors_before_any_write(graph_calls, kwargs, msg):
    with pytest.raises(ValueError, match=msg):
        create_event(account_id="a", subject="x", **kwargs)
    assert not [c for c in graph_calls if c[0] == "POST"]
