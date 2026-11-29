"""Lifecycle and workbook events that can run Python code automatically.

Handlers are declared with {func}`xlwings.on`. The event names are normalized,
namespaced strings that are the stable xlwings API; the runtime (e.g. xlwings Lite)
maps them to the underlying Office.js events. The constants in this module spell out
the supported names, e.g. `xw.events.RUNTIME_STARTUP`.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Callable, TypeVar

from . import XlwingsError

_F = TypeVar("_F", bound=Callable[..., Any])

#: Runs once per Python runtime activation, after the workbook code has imported.
RUNTIME_STARTUP = "runtime.startup"

#: Runs when cells on a worksheet change, e.g. when a value is entered or a row is deleted.
WORKSHEET_CHANGED = "worksheet.changed"

#: Attribute that holds a handler's triggers, a list of `{"event", "options"}` dicts.
HANDLER_ATTRIBUTE = "__xlon__"


@dataclass(frozen=True)
class Event:
    """Describes the event that triggered a handler.

    The runtime injects it into a parameter annotated with `xw.Event`. When a handler is also a script (`@xw.script`) and runs manually, there is no event and the parameter receives `None`, so annotate it as `event: xw.Event | None = None`.

    Attributes:
        name: The normalized event name, e.g. `"runtime.startup"`.
        sheet: Name of the sheet the event refers to, if any.
        address: Address the event refers to, if any. For coalesced events, the comma-separated union of their addresses, e.g. `"B2,B5:B6"`.
        source: `"local"` or `"remote"` (coauthor), if the event reports it.
        count: Number of raw events coalesced into this one.
        stale: `True` if the event waited long before the handler ran.
        change_type: For `worksheet.changed`, the kind of change, e.g. `"range_edited"` or `"row_inserted"`.
        before: For `worksheet.changed` on a single cell, the value before the change.
        after: For `worksheet.changed` on a single cell, the value after the change.
        raw: The event arguments as reported by the runtime, for fields that aren't normalized.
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
    raw: dict[str, Any] = field(default_factory=dict)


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
        if not callable(func):
            raise XlwingsError(f"@xw.on can only decorate functions, not {func!r}.")
        trigger = {"event": event, "options": dict(options)}
        # Decorators apply bottom-up, so prepend to keep the source order. Build a new
        # list rather than appending: @xw.script copies the function's __dict__ via
        # functools.wraps, so the inner function and the wrapper would share it.
        triggers = [trigger, *getattr(func, HANDLER_ATTRIBUTE, ())]
        setattr(func, HANDLER_ATTRIBUTE, triggers)
        return func

    return inner
