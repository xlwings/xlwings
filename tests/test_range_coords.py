import sys
from unittest.mock import MagicMock, PropertyMock

import pytest

from xlwings import main


@pytest.mark.parametrize(
    ("collection", "dimension", "insert", "delete", "last"),
    [
        ("rows", "Rows", "down", "up", (6, 1)),
        ("columns", "Columns", "right", "left", (1, 6)),
    ],
)
def test_windows_range_tracks_edits_through_a_slice(
    collection, dimension, insert, delete, last
):
    if sys.platform != "win32":
        pytest.skip("Windows engine test")
    from xlwings import _xlwindows

    native = MagicMock(Row=1, Column=1)
    native.Rows.Count = native.Columns.Count = 5
    rng = main.Range(impl=_xlwindows.Range(native))
    items = getattr(rng, collection)
    assert items.count == 5

    # Excel updates the original COM range when a slice inside it is edited.
    cells = native.Worksheet.Range.return_value
    axis = getattr(native, dimension)
    cells.Insert.side_effect = lambda **kwargs: setattr(axis, "Count", 6)
    cells.Delete.side_effect = lambda **kwargs: setattr(axis, "Count", 5)
    items[3].insert(shift=insert)
    assert items.count == 6
    assert (items[-1].row, items[-1].column) == last

    items[3].delete(shift=delete)
    assert items.count == 5
    assert rng.shape == (5, 5)


def test_windows_range_tracks_shift_without_materializing_empty_slices():
    if sys.platform != "win32":
        pytest.skip("Windows engine test")
    from xlwings import _xlwindows

    native = MagicMock(Row=1, Column=1)
    native.Rows.Count = native.Columns.Count = 1
    rng = main.Range(impl=_xlwindows.Range(native))
    empty = rng[:0, :]
    assert (rng.row, rng.column) == (1, 1)
    rng.insert(shift="down")
    native.Row = 2
    assert rng.row == 2
    rng.insert(shift="right")
    native.Column = 2
    assert rng.column == 2
    assert empty.shape == (0, 1)
    assert empty.api is None
    native.Worksheet.Range.assert_not_called()


def test_windows_slice_keeps_cached_coordinates_between_edits():
    if sys.platform != "win32":
        pytest.skip("Windows engine test")
    from xlwings import _xlwindows

    sheet = MagicMock()
    sliced = _xlwindows.Range((sheet, 2, 3, 4, 5))
    assert sliced.shape == (4, 5)
    sheet.Range.assert_not_called()

    native = sliced.api
    row = PropertyMock(return_value=1)
    type(native).Row = row
    native.Column = 3
    native.Rows.Count = 4
    native.Columns.Count = 5
    # No extra COM reads until an edit can affect the stored coordinates.
    assert sliced.row == 2
    row.assert_not_called()
    _xlwindows.Range(MagicMock()).delete(shift="up")
    assert sliced.row == 1
    assert sliced.shape == (4, 5)
    row.assert_called_once_with()
