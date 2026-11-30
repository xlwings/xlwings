"""
Tests for @xw.on handler metadata, xw.Event, and stacking with @xw.script.
"""

import collections.abc
import dataclasses
import types
from typing import Optional

import pytest

import xlwings as xw
from xlwings import XlwingsError
from xlwings.pro.udfs_officejs import (
    custom_scripts_call,
    custom_scripts_meta,
    script,
)


@pytest.fixture
def anyio_backend():
    return "asyncio"


BOOK_JSON = {
    "client": "Office.js",
    "version": xw.__version__,
    "book": {"name": "B", "active_sheet_index": 0, "selection": "A1"},
    "names": [],
    "sheets": [{"name": "S", "values": [[None]], "pictures": [], "tables": []}],
}


def _make_module(**funcs):
    mod = types.ModuleType("test_handlers")
    for name, func in funcs.items():
        mod.__dict__[name] = func
    return mod


# --- Public API ---


def test_public_names():
    assert xw.events.RUNTIME_STARTUP == "runtime.startup"
    assert xw.events.WORKSHEET_CHANGED == "worksheet.changed"
    assert xw.events.WORKSHEET_CALCULATED == "worksheet.calculated"
    assert xw.events.TABLE_SELECTION_CHANGED == "table.selection_changed"
    assert xw.events.SHAPE_DEACTIVATED == "shape.deactivated"
    assert xw.Event is xw.events.Event
    assert xw.on is xw.events.on
    for name in ("Event", "events", "on"):
        assert name in xw.__all__


def test_event_defaults_and_frozen():
    event = xw.Event(name="runtime.startup")
    assert event.sheet is None
    assert event.address is None
    assert event.source is None
    assert event.count == 1
    assert event.stale is False
    assert event.change_type is None
    assert event.before is None
    assert event.after is None
    assert event.table is None
    assert event.chart is None
    assert event.shape is None
    assert event.raw == {}
    with pytest.raises(dataclasses.FrozenInstanceError):
        event.name = "other"


def test_event_is_keyword_only():
    with pytest.raises(TypeError):
        xw.Event("runtime.startup")


def test_event_equality_includes_raw_and_isnt_hashable():
    def event(chart_id):
        return xw.Event(
            name="chart.deleted", chart="Revenue", raw={"chartId": chart_id}
        )

    assert event("{c-1}") == event("{c-1}")
    assert event("{c-1}") != event("{c-2}")
    assert not isinstance(event("{c-1}"), collections.abc.Hashable)
    with pytest.raises(TypeError):
        hash(event("{c-1}"))


# --- Decorator metadata ---


def test_sync_handler_metadata():
    def initialize(book: xw.Book):
        pass

    decorated = xw.on("runtime.startup")(initialize)
    # Returned unchanged, so a plain handler is still a plain function
    assert decorated is initialize
    assert initialize.__xlon__ == [{"event": "runtime.startup", "options": {}}]


def test_async_handler_metadata():
    @xw.on(xw.events.RUNTIME_STARTUP)
    async def initialize(book: xw.BookAsync):
        pass

    assert initialize.__xlon__ == [{"event": "runtime.startup", "options": {}}]


def test_options_are_stored():
    @xw.on("worksheet.changed", sheet="Inputs", range="B2:B20", debounce=250)
    def changed(book: xw.Book, event: xw.Event):
        pass

    assert changed.__xlon__ == [
        {
            "event": "worksheet.changed",
            "options": {"sheet": "Inputs", "range": "B2:B20", "debounce": 250},
        }
    ]


def test_multiple_triggers_keep_source_order():
    @xw.on("runtime.startup")
    @xw.on("worksheet.activated", sheet="Inputs")
    def refresh(book: xw.Book):
        pass

    assert [t["event"] for t in refresh.__xlon__] == [
        "runtime.startup",
        "worksheet.activated",
    ]


def test_handler_is_not_a_script():
    @xw.on("runtime.startup")
    def initialize(book: xw.Book):
        pass

    assert not hasattr(initialize, "__xlscript__")
    assert custom_scripts_meta(_make_module(initialize=initialize)) == []


def test_bare_decorator_raises():
    with pytest.raises(XlwingsError, match="requires an event name"):

        @xw.on
        def initialize(book: xw.Book):
            pass


@pytest.mark.parametrize("event", ["", None, 1])
def test_invalid_event_name_raises(event):
    with pytest.raises(XlwingsError, match="non-empty string"):
        xw.on(event)


class _Handlers:
    def method(self, book: xw.Book):
        pass


@pytest.mark.parametrize("obj", ["not a function", len, _Handlers, _Handlers().method])
def test_non_function_raises(obj):
    with pytest.raises(XlwingsError, match="only decorate functions"):
        xw.on("runtime.startup")(obj)


# --- Stacking with @xw.script ---


def test_script_outside_on():
    @script(button="[xlwings_button]Inputs!A1")
    @xw.on("runtime.startup")
    @xw.on("worksheet.activated", sheet="Inputs")
    def refresh(book: xw.Book, event: Optional[xw.Event] = None):
        pass

    assert refresh.__xlscript__["button"] == "[xlwings_button]Inputs!A1"
    assert [t["event"] for t in refresh.__xlon__] == [
        "runtime.startup",
        "worksheet.activated",
    ]
    # The wrapper got a copy of the list; extending the wrapper's triggers
    # mustn't leak into the inner function's.
    xw.on("worksheet.deactivated")(refresh)
    assert len(refresh.__xlon__) == 3
    assert len(refresh.__wrapped__.__xlon__) == 2


def test_on_outside_script():
    @xw.on("runtime.startup")
    @xw.on("worksheet.activated", sheet="Inputs")
    @script(button="[xlwings_button]Inputs!A1")
    def refresh(book: xw.Book, event: xw.Event | None = None):
        pass

    assert refresh.__xlscript__["button"] == "[xlwings_button]Inputs!A1"
    assert [t["event"] for t in refresh.__xlon__] == [
        "runtime.startup",
        "worksheet.activated",
    ]


def test_stacked_handler_is_listed_as_script():
    @script
    @xw.on("runtime.startup")
    def refresh(book: xw.Book, event: xw.Event | None = None):
        pass

    meta = custom_scripts_meta(_make_module(refresh=refresh))
    assert [m["function_name"] for m in meta] == ["refresh"]


@pytest.mark.parametrize("order", ["script_outside", "on_outside"])
def test_stacked_handler_with_required_event_raises(order):
    def refresh(book: xw.Book, event: xw.Event):
        pass

    with pytest.raises(XlwingsError, match="'event' is annotated 'xw.Event'"):
        if order == "script_outside":
            script(xw.on("runtime.startup")(refresh))
        else:
            xw.on("runtime.startup")(script(refresh))


@pytest.mark.anyio
async def test_optional_event_without_default_is_accepted():
    received = []

    @script
    def refresh(book: xw.Book, event: xw.Event | None, region: str):
        received.append((event, region))

    book = xw.Book(json=BOOK_JSON)
    await custom_scripts_call(
        _make_module(refresh=refresh),
        "refresh",
        typehint_to_value={xw.Book: book},
        args=["EU"],
    )
    assert received == [(None, "EU")]
    book.close()


def test_handler_without_script_may_require_event():
    @xw.on("runtime.startup")
    def initialize(book: xw.Book, event: xw.Event):
        pass

    assert initialize.__xlon__[0]["event"] == "runtime.startup"


# --- Event injection in custom_scripts_call ---


@pytest.mark.anyio
@pytest.mark.parametrize("is_async", [False, True])
async def test_manual_run_injects_none(is_async):
    received = []

    if is_async:

        @script
        @xw.on("runtime.startup")
        async def refresh(book: xw.Book, event: xw.Event | None = None):
            received.append(event)

    else:

        @script
        @xw.on("runtime.startup")
        def refresh(book: xw.Book, event: xw.Event | None = None):
            received.append(event)

    book = xw.Book(json=BOOK_JSON)
    result = await custom_scripts_call(
        _make_module(refresh=refresh), "refresh", typehint_to_value={xw.Book: book}
    )
    assert result is book
    assert received == [None]
    book.close()


@pytest.mark.anyio
async def test_event_is_injected_when_provided():
    received = []

    @script
    @xw.on("runtime.startup")
    def refresh(event: Optional[xw.Event] = None, *, book: xw.Book):
        received.append(event)

    event = xw.Event(name="runtime.startup")
    book = xw.Book(json=BOOK_JSON)
    await custom_scripts_call(
        _make_module(refresh=refresh),
        "refresh",
        typehint_to_value={xw.Book: book, xw.Event: event},
    )
    assert received == [event]
    book.close()


@pytest.mark.anyio
async def test_event_param_is_not_a_user_argument():
    received = []

    @script
    def my_script(book: xw.Book, event: xw.Event | None = None, name: str = "x"):
        received.append((event, name))

    book = xw.Book(json=BOOK_JSON)
    await custom_scripts_call(
        _make_module(my_script=my_script),
        "my_script",
        typehint_to_value={xw.Book: book},
        args=["hello"],
    )
    assert received == [(None, "hello")]
    book.close()
