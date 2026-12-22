"""Offline unit tests for calendar selection and all-day events.

Graph is mocked: no account, network or MICROSOFT_MCP_CLIENT_ID needed.
Run: uv run pytest tests/test_calendar_unit.py -v
"""

import asyncio

import pytest

from microsoft_mcp import tools

ACCOUNT = "acc-1"

CALENDARS = [
    {"id": "cal-primary", "name": "Calendar", "canEdit": True},
    {"id": "cal-holidays", "name": "Deutsche Feiertage", "canEdit": False},
    {"id": "cal-tb", "name": "Time-Boxing und Notes", "canEdit": True},
    {"id": "cal-laura", "name": "Laura Wallau", "canEdit": True},
]


def _fn(tool):
    """The plain function behind an @mcp.tool (FunctionTool in fastmcp 2.x)."""
    return getattr(tool, "fn", tool)


create_event = _fn(tools.create_event)
list_events = _fn(tools.list_events)


class FakeGraph:
    """Records every Graph call and answers from a calendar list."""

    def __init__(self, calendars=CALENDARS):
        self.calendars = calendars
        self.calls = []

    def request(self, method, path, account_id=None, params=None, json=None, **kw):
        self.calls.append((method, path, params, json))
        if method == "GET" and path.startswith("/me/calendars/"):
            cal_id = path.removeprefix("/me/calendars/")
            for c in self.calendars:
                if c["id"] == cal_id:
                    return dict(c)
            return None
        if method == "POST":
            return {"id": "new-event", **(json or {})}
        raise AssertionError(f"unexpected request {method} {path}")

    def request_paginated(self, path, account_id=None, params=None, limit=None):
        self.calls.append(("GET*", path, params, None))
        if path == "/me/calendars":
            yield from (dict(c) for c in self.calendars)
        else:
            yield from []

    @property
    def posts(self):
        return [c for c in self.calls if c[0] == "POST"]


@pytest.fixture
def fake(monkeypatch):
    g = FakeGraph()
    monkeypatch.setattr(tools.graph, "request", g.request)
    monkeypatch.setattr(tools.graph, "request_paginated", g.request_paginated)
    return g


# --- backward compatibility -------------------------------------------------


def test_legacy_call_posts_to_me_events_unchanged(fake):
    create_event(
        ACCOUNT,
        "Meeting",
        "2024-01-15T10:00:00",
        "2024-01-15T11:00:00",
        location="Office",
        body="Agenda",
        attendees="a@example.com",
    )
    assert fake.calls == [
        (
            "POST",
            "/me/events",
            None,
            {
                "subject": "Meeting",
                "start": {"dateTime": "2024-01-15T10:00:00", "timeZone": "UTC"},
                "end": {"dateTime": "2024-01-15T11:00:00", "timeZone": "UTC"},
                "location": {"displayName": "Office"},
                "body": {"contentType": "Text", "content": "Agenda"},
                "attendees": [
                    {"emailAddress": {"address": "a@example.com"}, "type": "required"}
                ],
            },
        )
    ]


def test_legacy_call_with_timezone_keeps_it(fake):
    create_event(
        ACCOUNT, "X", "2024-01-15T10:00:00", "2024-01-15T11:00:00",
        timezone="Europe/Berlin",
    )
    (_, path, _, payload), = fake.posts
    assert path == "/me/events"
    assert payload["start"]["timeZone"] == "Europe/Berlin"
    assert "isAllDay" not in payload


def test_timed_event_without_end_is_refused(fake):
    with pytest.raises(ValueError, match="end is required"):
        create_event(ACCOUNT, "X", "2024-01-15T10:00:00")
    assert fake.calls == []


# --- calendar resolution -----------------------------------------------------


def test_waste_pickup_format(fake):
    """The format Edgard approved: all-day, shared calendar, free, 18:00 reminder."""
    res = create_event(
        ACCOUNT,
        "Restmüll, Bio",
        "2026-12-24",
        calendar_name="Time-Boxing und Notes",
        is_all_day=True,
        show_as="Free",
        reminder_minutes=360,
    )
    (_, path, _, payload), = fake.posts
    assert path == "/me/calendars/cal-tb/events"
    assert payload == {
        "subject": "Restmüll, Bio",
        "start": {"dateTime": "2026-12-24T00:00:00", "timeZone": "Europe/Berlin"},
        "end": {"dateTime": "2026-12-25T00:00:00", "timeZone": "Europe/Berlin"},
        "isAllDay": True,
        "showAs": "free",
        "isReminderOn": True,
        "reminderMinutesBeforeStart": 360,
    }
    assert res["calendar_name"] == "Time-Boxing und Notes"


def test_reminder_off(fake):
    create_event(ACCOUNT, "X", "2026-12-24", is_all_day=True, reminder_minutes=-1)
    (_, _, _, payload), = fake.posts
    assert payload["isReminderOn"] is False
    assert "reminderMinutesBeforeStart" not in payload


def test_invalid_show_as_does_not_write(fake):
    with pytest.raises(ValueError, match="show_as"):
        create_event(
            ACCOUNT, "X", "2026-12-24", is_all_day=True, show_as="away",
            calendar_name="Time-Boxing und Notes",
        )
    assert fake.posts == []


def test_acceptance_time_boxing_all_day(fake):
    """calendar_name="Time-Boxing und Notes" + is_all_day=True -> exact request."""
    create_event(
        ACCOUNT,
        "Urlaub",
        "2026-12-24",
        calendar_name="Time-Boxing und Notes",
        is_all_day=True,
    )
    assert fake.calls[0] == (
        "GET*",
        "/me/calendars",
        {"$select": "id,name,canEdit"},
        None,
    )
    assert fake.posts == [
        (
            "POST",
            "/me/calendars/cal-tb/events",
            None,
            {
                "subject": "Urlaub",
                "start": {"dateTime": "2026-12-24T00:00:00", "timeZone": "Europe/Berlin"},
                "end": {"dateTime": "2026-12-25T00:00:00", "timeZone": "Europe/Berlin"},
                "isAllDay": True,
            },
        )
    ]


def test_calendar_name_case_insensitive_fallback(fake):
    create_event(
        ACCOUNT, "X", "2026-01-01T10:00:00", "2026-01-01T11:00:00",
        calendar_name="  time-boxing UND notes ",
    )
    assert fake.posts[0][1] == "/me/calendars/cal-tb/events"


def test_calendar_name_exact_match_wins_over_case_variant(monkeypatch):
    g = FakeGraph(
        [
            {"id": "upper", "name": "Notes", "canEdit": True},
            {"id": "lower", "name": "notes", "canEdit": True},
        ]
    )
    monkeypatch.setattr(tools.graph, "request", g.request)
    monkeypatch.setattr(tools.graph, "request_paginated", g.request_paginated)
    create_event(ACCOUNT, "X", "2026-01-01", calendar_name="notes", is_all_day=True)
    assert g.posts[0][1] == "/me/calendars/lower/events"


def test_calendar_name_ambiguous_lists_calendars(monkeypatch):
    g = FakeGraph(
        [
            {"id": "a", "name": "Notes", "canEdit": True},
            {"id": "b", "name": "NOTES", "canEdit": True},
        ]
    )
    monkeypatch.setattr(tools.graph, "request", g.request)
    monkeypatch.setattr(tools.graph, "request_paginated", g.request_paginated)
    with pytest.raises(ValueError, match="ambiguous") as e:
        create_event(ACCOUNT, "X", "2026-01-01", calendar_name="notes", is_all_day=True)
    assert "'Notes', 'NOTES'" in str(e.value)
    assert g.posts == []


def test_calendar_name_unknown_lists_calendars(fake):
    with pytest.raises(ValueError, match="not found") as e:
        create_event(ACCOUNT, "X", "2026-01-01", calendar_name="Nope", is_all_day=True)
    msg = str(e.value)
    for c in CALENDARS:
        assert repr(c["name"]) in msg
    assert fake.posts == []


def test_read_only_calendar_is_refused_by_name(fake):
    with pytest.raises(ValueError, match="read-only"):
        create_event(
            ACCOUNT, "X", "2026-01-01", calendar_name="Deutsche Feiertage",
            is_all_day=True,
        )
    assert fake.posts == []


def test_calendar_id_checks_can_edit_and_posts(fake):
    create_event(
        ACCOUNT, "X", "2026-01-01T10:00:00", "2026-01-01T11:00:00",
        calendar_id="cal-laura",
    )
    assert fake.calls[0] == (
        "GET",
        "/me/calendars/cal-laura",
        {"$select": "id,name,canEdit"},
        None,
    )
    assert fake.posts[0][1] == "/me/calendars/cal-laura/events"


def test_read_only_calendar_is_refused_by_id(fake):
    with pytest.raises(ValueError, match="read-only"):
        create_event(
            ACCOUNT, "X", "2026-01-01", calendar_id="cal-holidays", is_all_day=True
        )
    assert fake.posts == []


def test_unknown_calendar_id(fake):
    with pytest.raises(ValueError, match="not found"):
        create_event(ACCOUNT, "X", "2026-01-01", calendar_id="nope", is_all_day=True)


def test_list_events_still_resolves_calendar_name(fake):
    list_events(ACCOUNT, calendar_name="laura wallau")
    paths = [c[1] for c in fake.calls]
    assert paths == ["/me/calendars", "/me/calendars/cal-laura/calendarView"]


def test_list_events_unknown_name_still_raises(fake):
    with pytest.raises(ValueError, match="not found"):
        list_events(ACCOUNT, calendar_name="Nope")


# --- all-day normalisation ---------------------------------------------------


@pytest.mark.parametrize(
    "start,end,expected",
    [
        ("2026-12-24", None, ("2026-12-24T00:00:00", "2026-12-25T00:00:00")),
        ("2026-12-24", "", ("2026-12-24T00:00:00", "2026-12-25T00:00:00")),
        ("2026-12-24T00:00:00", None, ("2026-12-24T00:00:00", "2026-12-25T00:00:00")),
        # same day = one-day event, not a zero-length one
        ("2026-12-24", "2026-12-24", ("2026-12-24T00:00:00", "2026-12-25T00:00:00")),
        # multi-day, end exclusive
        ("2026-12-24", "2026-12-27", ("2026-12-24T00:00:00", "2026-12-27T00:00:00")),
        ("2026-12-24T00:00:00", "2026-12-27T00:00:00.000",
         ("2026-12-24T00:00:00", "2026-12-27T00:00:00")),
        # month/year rollover
        ("2026-12-31", None, ("2026-12-31T00:00:00", "2027-01-01T00:00:00")),
        ("2028-02-28", None, ("2028-02-28T00:00:00", "2028-02-29T00:00:00")),
    ],
)
def test_normalize_all_day(start, end, expected):
    assert tools._normalize_all_day(start, end) == expected


@pytest.mark.parametrize(
    "start,end,match",
    [
        ("2026-12-24T10:00:00", None, "midnight"),
        ("2026-12-24", "2026-12-24T23:59:59", "midnight"),
        ("2026-12-24", "2026-12-23", "before start"),
        ("Heiligabend", None, "not a date"),
    ],
)
def test_normalize_all_day_rejects(start, end, match):
    with pytest.raises(ValueError, match=match):
        tools._normalize_all_day(start, end)


def test_all_day_explicit_timezone_is_kept(fake):
    create_event(ACCOUNT, "X", "2026-12-24", is_all_day=True, timezone="UTC")
    (_, path, _, payload), = fake.posts
    assert path == "/me/events"
    assert payload["start"] == {"dateTime": "2026-12-24T00:00:00", "timeZone": "UTC"}
    assert payload["isAllDay"] is True


def test_invalid_all_day_does_not_touch_graph(fake):
    with pytest.raises(ValueError):
        create_event(
            ACCOUNT, "X", "2026-12-24T09:00:00",
            calendar_name="Time-Boxing und Notes", is_all_day=True,
        )
    assert fake.calls == []


# --- tool schema seen by the LLM --------------------------------------------


def _get_tool(name):
    """Tool object as served to clients (fastmcp 2.x and 3.x)."""
    if hasattr(tools.mcp, "get_tools"):  # fastmcp 2.x: dict of all tools
        return asyncio.run(tools.mcp.get_tools())[name]
    return asyncio.run(tools.mcp.get_tool(name))  # fastmcp 3.x


def test_create_event_over_mcp_protocol(fake):
    """Same acceptance call, but through an MCP client like the agent uses."""
    from fastmcp import Client

    async def run():
        async with Client(tools.mcp) as client:
            await client.call_tool(
                "create_event",
                {
                    "account_id": ACCOUNT,
                    "subject": "Urlaub",
                    "start": "2026-12-24",
                    "end": "2026-12-27",
                    "calendar_name": "Time-Boxing und Notes",
                    "is_all_day": True,
                },
            )

    asyncio.run(run())
    (_, path, _, payload), = fake.posts
    assert path == "/me/calendars/cal-tb/events"
    assert payload == {
        "subject": "Urlaub",
        "start": {"dateTime": "2026-12-24T00:00:00", "timeZone": "Europe/Berlin"},
        "end": {"dateTime": "2026-12-27T00:00:00", "timeZone": "Europe/Berlin"},
        "isAllDay": True,
    }


def test_create_event_schema():
    tool = _get_tool("create_event")
    props = tool.parameters["properties"]
    assert set(tool.parameters["required"]) == {"account_id", "subject", "start"}
    for name in (
        "calendar_id", "calendar_name", "is_all_day", "end", "timezone",
        "show_as", "reminder_minutes",
    ):
        assert props[name].get("description"), name
    assert props["is_all_day"]["default"] is False
    assert "Time-Boxing und Notes" in tool.description
