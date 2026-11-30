# Event handlers

Event handlers are functions that run automatically when an event occurs, e.g., when the Python runtime starts or when cells change. They're currently supported by xlwings Lite, see [Event handlers](https://lite.xlwings.org/event-handlers) for the events it supports, their options, and how handlers run.

```{eval-rst}
.. autofunction:: xlwings.on

.. autoclass:: xlwings.Event
```

## Event names

Instead of the event name, you can use the constants in `xlwings.events`, e.g., `xw.events.WORKSHEET_CHANGED` for `"worksheet.changed"`.

```{eval-rst}
.. automodule:: xlwings.events
    :members:
    :exclude-members: Event, on, HANDLER_ATTRIBUTE
```
