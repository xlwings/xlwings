"""Constants for the event names accepted by {func}`xlwings.on`, which you can use instead of the strings, e.g., `xw.events.WORKSHEET_CHANGED` for `"worksheet.changed"`. The event names are normalized, namespaced strings that are the stable xlwings API; the runtime (e.g. xlwings Lite) maps them to the underlying Office.js events."""

from __future__ import annotations

import inspect
from dataclasses import dataclass, field
from typing import Any, Callable, TypeVar

from . import XlwingsError

_F = TypeVar("_F", bound=Callable[..., Any])

#: Runs once per Python runtime activation, after the workbook code has imported.
RUNTIME_STARTUP = "runtime.startup"

#: Runs when the workbook is activated, e.g. when switching back to its window.
WORKBOOK_ACTIVATED = "workbook.activated"

#: Runs when the selection changes on any sheet.
WORKBOOK_SELECTION_CHANGED = "workbook.selection_changed"

#: Runs when a sheet is activated.
WORKSHEET_ACTIVATED = "worksheet.activated"

#: Runs when a sheet is deactivated.
WORKSHEET_DEACTIVATED = "worksheet.deactivated"

#: Runs when a sheet is added.
WORKSHEET_ADDED = "worksheet.added"

#: Runs when a sheet is deleted.
WORKSHEET_DELETED = "worksheet.deleted"

#: Runs when cells on a worksheet change, e.g. when a value is entered or a row is deleted.
WORKSHEET_CHANGED = "worksheet.changed"

#: Runs when a sheet has been recalculated.
WORKSHEET_CALCULATED = "worksheet.calculated"

#: Runs when the selection changes on a sheet.
WORKSHEET_SELECTION_CHANGED = "worksheet.selection_changed"

#: Runs when the format of cells changes, e.g. a fill color.
WORKSHEET_FORMAT_CHANGED = "worksheet.format_changed"

#: Runs when a formula changes in a cell that already had a formula.
WORKSHEET_FORMULA_CHANGED = "worksheet.formula_changed"

#: Runs when rows are sorted.
WORKSHEET_ROW_SORTED = "worksheet.row_sorted"

#: Runs when columns are sorted.
WORKSHEET_COLUMN_SORTED = "worksheet.column_sorted"

#: Runs when a cell is clicked with the mouse.
WORKSHEET_SINGLE_CLICKED = "worksheet.single_clicked"

#: Runs when rows are hidden or unhidden.
WORKSHEET_ROW_HIDDEN_CHANGED = "worksheet.row_hidden_changed"

#: Runs when a sheet is protected or unprotected.
WORKSHEET_PROTECTION_CHANGED = "worksheet.protection_changed"

#: Runs when a sheet is renamed.
WORKSHEET_NAME_CHANGED = "worksheet.name_changed"

#: Runs when a sheet is hidden or unhidden.
WORKSHEET_VISIBILITY_CHANGED = "worksheet.visibility_changed"

#: Runs when a sheet is moved to another position.
WORKSHEET_MOVED = "worksheet.moved"

#: Runs when a table is added.
TABLE_ADDED = "table.added"

#: Runs when a table is deleted.
TABLE_DELETED = "table.deleted"

#: Runs when cells of a table change.
TABLE_CHANGED = "table.changed"

#: Runs when the selection changes within a table.
TABLE_SELECTION_CHANGED = "table.selection_changed"

#: Runs when a chart is activated, e.g. by clicking it.
CHART_ACTIVATED = "chart.activated"

#: Runs when a chart is deactivated.
CHART_DEACTIVATED = "chart.deactivated"

#: Runs when a chart is added.
CHART_ADDED = "chart.added"

#: Runs when a chart is deleted.
CHART_DELETED = "chart.deleted"

#: Runs when a comment is added.
COMMENT_ADDED = "comment.added"

#: Runs when a comment is edited, resolved, or reopened, or a reply changes.
COMMENT_CHANGED = "comment.changed"

#: Runs when a comment is deleted.
COMMENT_DELETED = "comment.deleted"

#: Runs when a shape is activated, e.g. by clicking it.
SHAPE_ACTIVATED = "shape.activated"

#: Runs when a shape is deactivated.
SHAPE_DEACTIVATED = "shape.deactivated"

#: Attribute that holds a handler's triggers, a list of `{"event", "options"}` dicts.
HANDLER_ATTRIBUTE = "__xlon__"


@dataclass(frozen=True, kw_only=True)
class Event:
    """Describes the event that triggered a handler.

    The runtime injects it into a parameter annotated with `xw.Event`. When a handler is also a script (`@xw.script`) and runs manually, there is no event and the parameter receives `None`, so annotate it as `event: xw.Event | None`.

    Events compare by all their attributes, including `raw`. They aren't hashable.

    Its attributes are:

    - `name`: The normalized event name, e.g. `"runtime.startup"`.
    - `sheet`: Name of the sheet the event refers to, if any.
    - `address`: Address the event refers to, if any. For coalesced events, the comma-separated union of their addresses, e.g. `"B2,B5:B6"`.
    - `source`: `"local"` or `"remote"` (coauthor), if the event reports it.
    - `count`: Number of raw events coalesced into this one.
    - `stale`: `True` if the event waited long before the handler ran.
    - `change_type`: The kind of change, e.g. `"range_edited"` or `"row_inserted"` for `worksheet.changed`, or `"reply_added"` for `comment.changed`, if the event reports it.
    - `before`: The value before the change, if the event reports it, e.g. the old cell value for `worksheet.changed` on a single cell, or the old name for `worksheet.name_changed`.
    - `after`: The value after the change, if the event reports it.
    - `table`: Name of the table the event refers to, for table events.
    - `chart`: Name of the chart the event refers to, for chart events.
    - `shape`: Name of the shape the event refers to, for shape events.
    - `raw`: The event arguments as reported by the runtime, for fields that aren't normalized.
    """

    name: str
    sheet: str | None = None
    address: str | None = None
    source: str | None = None
    count: int = 1
    stale: bool = False
    change_type: str | None = None
    before: Any = None
    after: Any = None
    table: str | None = None
    chart: str | None = None
    shape: str | None = None
    raw: dict[str, Any] = field(default_factory=dict)

    # Frozen, but `raw` is a dict: say so instead of a __hash__ that raises.
    __hash__ = None  # type: ignore[assignment]


def on(event: str, **options: Any) -> Callable[[_F], _F]:
    """Runs the decorated function automatically when an event occurs.

    The handler takes exactly one parameter annotated with {class}`Book <xlwings.Book>` or {class}`BookAsync <xlwings.BookAsync>` and optionally one parameter annotated with {class}`Event <xlwings.Event>`; both are injected. Handlers may be sync or async. Apply `@xw.on` several times to subscribe one function to several events. Stack it with {func}`script <xlwings.script>` (in either order) to also make the handler runnable manually.

    Args:
        event: The normalized event name, e.g. `"runtime.startup"` or `xw.events.RUNTIME_STARTUP`.

    Keyword Args:
        options: Event options, e.g. filters. The runtime validates them and reports unknown options or options that don't apply to the event.

    Returns:
        callable: A decorator that returns the function unchanged, with the trigger attached.

    Examples:
        ```python
        import xlwings as xw

        @xw.on("runtime.startup")
        def initialize(book: xw.Book):
            book.sheets[0]["A1"].value = "Ready"
        ```
    """
    if callable(event):
        raise XlwingsError(
            '@xw.on requires an event name, e.g. @xw.on("runtime.startup").'
        )
    if not isinstance(event, str) or not event:
        raise XlwingsError(
            f"@xw.on: the event name must be a non-empty string, not {event!r}."
        )

    def inner(func: _F) -> _F:
        if not inspect.isfunction(func):
            raise XlwingsError(f"@xw.on can only decorate functions, not {func!r}.")
        trigger = {"event": event, "options": dict(options)}
        # Decorators apply bottom-up, so prepend to keep the source order. Build a new
        # list rather than appending: @xw.script copies the function's __dict__ via
        # functools.wraps, so the inner function and the wrapper would share it.
        triggers = [trigger, *getattr(func, HANDLER_ATTRIBUTE, ())]
        setattr(func, HANDLER_ATTRIBUTE, triggers)
        return func

    return inner
