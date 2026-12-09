import asyncio
import datetime as dt
import json
import os
import re
from pathlib import Path
from unittest import mock

import pytest

try:
    import numpy as np
except ImportError:
    np = None
try:
    import pandas as pd
except ImportError:
    pd = None
try:
    from dateutil import tz
except ImportError:
    tz = None

import xlwings as xw
from xlwings import base_classes
from xlwings.main import ChartSeries, ChartSeriesCollection, Note

this_dir = Path(__file__).resolve().parent

# "calamine", "remote", or "excel"
engine = os.environ.get("XLWINGS_ENGINE") or "remote"
# "xlsm", "xlsb", or "xls"
file_extension = os.environ.get("XLWINGS_FILE_EXTENSION") or "xlsm"


data = {
    "client": "Microsoft Office Scripts",
    "version": xw.__version__,
    "book": {
        "name": f"engines.{file_extension}",
        "active_sheet_index": 0,
        "selection": "B3:B4",
        "calculation": "Automatic",
    },
    "names": [
        {
            "name": "one",
            "sheet_index": 0,
            "address": "A1",
            "scope_sheet_name": None,
            "scope_sheet_index": None,
            "book_scope": True,
        },
        {
            "name": "two",  # VBA/GS send: "'Sheet 1'!two"
            "sheet_index": 0,
            "address": "C7:D8",
            "scope_sheet_name": "Sheet 1",
            "scope_sheet_index": 0,
            "book_scope": False,
        },
        {
            "name": "two",  # VBA/GS send: "Sheet2!two"
            "sheet_index": 2,
            "address": "B3",
            "book_scope": False,
            "scope_sheet_name": "Sheet2",
            "scope_sheet_index": 1,
        },
        {
            "name": "two",
            "sheet_index": 1,
            "address": "A1:A2",
            "scope_sheet_name": None,
            "scope_sheet_index": None,
            "book_scope": True,
        },
    ],
    "sheets": [
        {
            "name": "Sheet 1",
            "visibility": "Visible",
            "print_area": "$A$1:$B$3",
            "values": [
                ["a", "b", "c", ""],
                [1.1, 2.2, 3.3, "2021-01-01T00:00:00.000Z"],
                [4.4, 5.5, 6.6, ""],
                ["", "", "", ""],
                ["", "", "", ""],
                ["", "", "", ""],
                ["", "", "", ""],
                ["", "", "", ""],
                ["", "", "", ""],
                ["Column1", "Column2", "", ""],
                [1.1, 2.2, "", ""],
                ["", "", "", ""],
                ["", "", "", ""],
                ["", "", "", ""],
                [1.1, 2.2, 3.3, ""],
                [4.4, 5.5, 6.6, ""],
                ["Total", "", 9.9, ""],
            ],
            # Office.js Range.address is relative ("A1"), while xlwings'
            # Range.address is absolute ("$A$1"). The engine normalizes them
            # when matching notes to cells.
            "notes": [{"address": "A1"}],
            "charts": [
                {
                    "name": "mychart1",
                    "chart_type": "Line",
                    "left": 10,
                    "top": 20,
                    "width": 300,
                    "height": 200,
                }
            ],
            "shapes": [
                {
                    "name": "myshape1",
                    "type": "GeometricShape",
                    "left": 11,
                    "top": 22,
                    "width": 33,
                    "height": 44,
                },
                {
                    "name": "mypic1",
                    "type": "Image",
                    "left": 50,
                    "top": 60,
                    "width": 20,
                    "height": 10,
                },
            ],
            "pictures": [
                {
                    "name": "mypic1",
                    "height": 10,
                    "width": 20,
                    "left": 50,
                    "top": 60,
                    "lock_aspect_ratio": True,
                },
                {
                    "name": "mypic2",
                    "height": 30,
                    "width": 40,
                    "left": 70,
                    "top": 80,
                    "lock_aspect_ratio": False,
                },
            ],
            "tables": [
                {
                    "name": "Table1",
                    "range_address": "A10:B11",
                    "header_row_range_address": "A10:B10",
                    "data_body_range_address": "A11:B11",
                    "total_row_range_address": None,
                    "show_headers": True,
                    "show_totals": False,
                    "table_style": "TableStyleMedium2",
                    "show_autofilter": True,
                    "show_table_style_first_column": True,
                    "show_table_style_last_column": False,
                    "show_table_style_row_stripes": True,
                    "show_table_style_column_stripes": False,
                },
                {
                    "name": "Table2",
                    "range_address": "A15:C17",
                    "header_row_range_address": None,
                    "data_body_range_address": "A15:C16",
                    "total_row_range_address": "A17:C17",
                    "show_headers": False,
                    "show_totals": True,
                    "table_style": "TableStyleLight1",
                    "show_autofilter": False,
                    "show_table_style_first_column": False,
                    "show_table_style_last_column": True,
                    "show_table_style_row_stripes": False,
                    "show_table_style_column_stripes": True,
                },
            ],
        },
        {
            "name": "Sheet2",
            "visibility": "Hidden",
            "values": [["aa", "bb"], [11.1, 22.2]],
            "pictures": [],
            "tables": [],
        },
        {
            "name": "Sheet3",
            "visibility": "VeryHidden",
            "values": [
                ["", "string"],
                [-1.1, 1.1],
                [True, False],
                ["2021-10-01T00:00:00.000Z", "2021-12-31T23:35:00.000Z"],
            ],
            "pictures": [],
            "tables": [],
        },
    ],
}


@pytest.fixture(scope="module")
def book():
    if engine == "remote":
        book = xw.Book(json=data)
    elif engine == "calamine":
        book = xw.Book(this_dir / f"engines.{file_extension}", mode="r")
    else:
        book = xw.Book(this_dir / f"engines.{file_extension}")
    yield book
    book.close()


@pytest.fixture(autouse=True)
def clear_json(book):
    book.impl._json = {"actions": []}


# range.value
def test_range_index(book):
    sheet = book.sheets[0]
    assert sheet.range((1, 1)).value == "a"
    assert sheet.range((1, 1), (3, 1)).value == ["a", 1.1, 4.4]
    assert sheet.range((1, 3), (3, 3)).value == ["c", 3.3, 6.6]
    assert sheet.range((1, 1), (3, 3)).value == [
        ["a", "b", "c"],
        [1.1, 2.2, 3.3],
        [4.4, 5.5, 6.6],
    ]
    assert sheet.range((2, 2), (3, 3)).value == [[2.2, 3.3], [5.5, 6.6]]


def test_range_a1(book):
    sheet = book.sheets[0]
    assert sheet.range("A1").value == "a"
    assert sheet.range("A1:A3").value == ["a", 1.1, 4.4]
    assert sheet.range("C1:C3").value == ["c", 3.3, 6.6]
    assert sheet.range("A1:C3").value == [
        ["a", "b", "c"],
        [1.1, 2.2, 3.3],
        [4.4, 5.5, 6.6],
    ]
    assert sheet.range("B2:C3").value == [[2.2, 3.3], [5.5, 6.6]]


def test_range_shortcut_address(book):
    sheet = book.sheets[0]
    assert sheet["A1"].value == "a"
    assert sheet["A1:A3"].value == ["a", 1.1, 4.4]
    assert sheet["C1:C3"].value == ["c", 3.3, 6.6]
    assert sheet["A1:C3"].value == [["a", "b", "c"], [1.1, 2.2, 3.3], [4.4, 5.5, 6.6]]
    assert sheet["B2:C3"].value == [[2.2, 3.3], [5.5, 6.6]]


def test_range_shortcut_index(book):
    sheet = book.sheets[0]
    assert sheet[0, 0].value == "a"
    assert sheet[0:3, 0].value == ["a", 1.1, 4.4]
    assert sheet[0:3, 2].value == ["c", 3.3, 6.6]
    assert sheet[0:3, 0:3].value == [["a", "b", "c"], [1.1, 2.2, 3.3], [4.4, 5.5, 6.6]]
    assert sheet[1:3, 1:3].value == [[2.2, 3.3], [5.5, 6.6]]


def test_range_from_range(book):
    sheet = book.sheets[0]
    assert sheet.range(sheet.range((1, 1)), sheet.range((3, 1))).value == [
        "a",
        1.1,
        4.4,
    ]
    assert sheet.range(sheet.range("C1"), sheet.range("C3")).value == ["c", 3.3, 6.6]
    assert sheet.range(sheet.range("A1"), sheet.range("C3")).value == [
        ["a", "b", "c"],
        [1.1, 2.2, 3.3],
        [4.4, 5.5, 6.6],
    ]
    assert sheet.range(sheet.range("B2"), sheet.range("C3")).value == [
        [2.2, 3.3],
        [5.5, 6.6],
    ]


def test_range_round_indexing(book):
    sheet = book.sheets[0]
    assert sheet["B2:C3"](1, 1).value == 2.2
    assert sheet["B2:C3"](1, 1).address == "$B$2"
    assert sheet["B2:C3"](2, 1).value == 5.5
    assert sheet["B2:C3"](2, 1).address == "$B$3"


def test_range_square_indexing_2d(book):
    sheet = book.sheets[0]
    assert sheet["B2:C3"][0, 0].value == 2.2
    assert sheet["B2:C3"][0, 0].address == "$B$2"
    assert sheet["B2:C3"][1, 0].value == 5.5
    assert sheet["B2:C3"][1, 0].address == "$B$3"


def test_range_square_indexing_1d(book):
    sheet1 = book.sheets[0]
    r = sheet1.range("A1:B2")
    assert r[0].address, "$A$1"
    assert r(1).address, "$A$1"


def test_range_slice1(book):
    r = book.sheets[0].range("B2:D4")
    assert r[0:, 1:].address == "$C$2:$D$4"


def test_range_resize(book):
    sheet1 = book.sheets[0]
    assert sheet1["A1"].resize(row_size=2, column_size=3).address == "$A$1:$C$2"
    assert (
        sheet1["A1"].resize(row_size=4, column_size=5).address == "$A$1:$E$4"
    )  # outside of used range


def test_range_offset(book):
    sheet1 = book.sheets[0]
    assert sheet1["A1"].offset(row_offset=2, column_offset=3).address == "$D$3"
    assert sheet1["A1"].offset(row_offset=10, column_offset=10).address == "$K$11"


def test_last_cell(book):
    sheet1 = book.sheets[0]
    assert sheet1["B3:F5"].last_cell.row == 5
    assert sheet1["B3:F5"].last_cell.column == 6


def test_expand(book):
    sheet1 = book.sheets[0]
    assert sheet1["A1"].expand().address == "$A$1:$C$3"
    assert sheet1["A1"].expand().value == [
        ["a", "b", "c"],
        [1.1, 2.2, 3.3],
        [4.4, 5.5, 6.6],
    ]
    assert sheet1["B1"].expand().address == "$B$1:$C$3"
    assert sheet1["B1"].expand().value == [["b", "c"], [2.2, 3.3], [5.5, 6.6]]
    assert sheet1["C3"].expand().address == "$C$3"
    assert sheet1["C3"].expand().value == 6.6

    # Edge case (no more rows/cols after expanded range
    sheet2 = book.sheets[1]
    assert sheet2["A1"].expand().value == [["aa", "bb"], [11.1, 22.2]]
    assert sheet2["A1"].expand().address == "$A$1:$B$2"


def test_completely_outside_usedrange(book):
    sheet = book.sheets[0]
    assert sheet["D5"].value is None
    assert sheet["D5:D6"].value == [None, None]
    assert sheet["D5:E7"].value == [[None, None], [None, None], [None, None]]


def test_partly_outside_usedrange(book):
    sheet = book.sheets[0]
    assert sheet["A4:A5"].value == [None, None]
    assert sheet["A3:A5"].value == [4.4, None, None]
    assert sheet["A4:B6"].value == [[None, None], [None, None], [None, None]]
    assert sheet["D4:F4"].value == [None, None, None]
    assert sheet["D4:F5"].value == [[None, None, None], [None, None, None]]


def test_len(book):
    assert len(book.sheets[0]["A1:C4"]) == 12


def test_count(book):
    assert len(book.sheets[0]["A1:C4"]) == book.sheets[0]["A1:C4"].count


# Conversion
@pytest.mark.skipif(not np, reason="requires NumPy")
def test_numpy_array(book):
    sheet = book.sheets[0]
    np.testing.assert_array_equal(
        sheet["B2:C3"].options(np.array).value, np.array([[2.2, 3.3], [5.5, 6.6]])
    )


@pytest.mark.skipif(not pd, reason="requires pandas")
def test_pandas_df(book):
    sheet = book.sheets[0]
    pd.testing.assert_frame_equal(
        sheet["A1:C3"].options(pd.DataFrame, index=False).value,
        pd.DataFrame(data=[[1.1, 2.2, 3.3], [4.4, 5.5, 6.6]], columns=["a", "b", "c"]),
    )


def test_read_basic_types(book):
    sheet = book.sheets[2]
    assert sheet["A1:B4"].value == [
        [None, "string"],
        [-1.1, 1.1],
        [True, False],
        [dt.datetime(2021, 10, 1, 0, 0), dt.datetime(2021, 12, 31, 23, 35)],
    ]


def test_read_basic_types_no_datetime(book):
    sheet = book.sheets[2]
    assert sheet["A1:B3"].value == [
        [None, "string"],
        [-1.1, 1.1],
        [True, False],
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.skipif(not tz, reason="requires dateutil")
def test_write_basic_types(book):
    sheet = book.sheets[0]
    sheet["Z10"].value = [
        [None, "string"],
        [-1.1, 1.1],
        [True, False],
        [
            dt.date(2021, 10, 1),
            dt.datetime(2021, 12, 31, 23, 35, tzinfo=tz.gettz("Europe/Paris")),
        ],
    ]
    assert (
        json.dumps(book.json()["actions"][0]["values"])
        == '[["", "string"], [-1.1, 1.1], [true, false], '
        '["2021-10-01", "2021-12-31 23:35:00"]]'
    )


# sheets
def test_sheet_access(book):
    assert book.sheets[0] == book.sheets["Sheet 1"]
    assert book.sheets[1] == book.sheets["Sheet2"]
    assert book.sheets[0].name == "Sheet 1"
    assert book.sheets[1].name == "Sheet2"


@pytest.mark.skipif(engine == "calamine", reason="calamine engine")
def test_sheet_active(book):
    assert book.sheets.active == book.sheets[0]


def test_sheets_iteration(book):
    for ix, sheet in enumerate(book.sheets):
        assert sheet.name == "Sheet 1" if ix == 0 else "Sheet2"


@pytest.mark.skipif(engine != "calamine", reason="requires calamine engine")
def test_sheet_used_range(book):
    assert book.sheets[0].used_range.address == "$A$1:$D$17"
    assert book.sheets[1].used_range.address == "$A$1:$B$2"


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_sheet_page_setup_print_area(book):
    assert book.sheets[0].page_setup.print_area == "$A$1:$B$3"
    # a sheet without one reports None, not an empty string
    assert book.sheets[1].page_setup.print_area is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_page_setup_print_area_setter():
    book = xw.Book(json=json.loads(json.dumps(data)))
    page_setup = book.sheets[0].page_setup
    page_setup.print_area = "$C$1:$D$5"
    action = book.json()["actions"][-1]
    assert action["func"] == "setPrintArea"
    assert action["args"] == ["$C$1:$D$5"]
    assert action["sheet_position"] == 0
    # written through, so a read-after-write in the same script is correct
    assert page_setup.print_area == "$C$1:$D$5"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_page_setup_print_area_clear():
    # The public API documents `print_area = None` as the way to clear it.
    book = xw.Book(json=json.loads(json.dumps(data)))
    page_setup = book.sheets[0].page_setup
    page_setup.print_area = None
    assert book.json()["actions"][-1]["args"] == [None]
    assert page_setup.print_area is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_page_setup_print_area_missing_from_payload():
    # Clients that predate the payload field report no print area rather than
    # raising, which is what None means anyway.
    payload = json.loads(json.dumps(data))
    del payload["sheets"][0]["print_area"]
    book = xw.Book(json=payload)
    assert book.sheets[0].page_setup.print_area is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_visible(book):
    # Office.js' "VeryHidden" maps to False like "Hidden" does, as xlwings'
    # public API is a bool.
    assert book.sheets[0].visible is True
    assert book.sheets[1].visible is False
    assert book.sheets[2].visible is False


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_visible_set_hidden(book):
    book.sheets[0].visible = False
    assert book.json()["actions"][0]["func"] == "setSheetVisibility"
    assert book.json()["actions"][0]["args"] == ["Hidden"]
    assert book.json()["actions"][0]["sheet_position"] == 0
    # written through, so a read-after-write in the same script is correct
    assert book.sheets[0].visible is False
    book.sheets[0].visible = True


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_visible_set_visible(book):
    book.sheets[1].visible = True
    assert book.json()["actions"][0]["func"] == "setSheetVisibility"
    assert book.json()["actions"][0]["args"] == ["Visible"]
    assert book.json()["actions"][0]["sheet_position"] == 1
    assert book.sheets[1].visible is True
    book.sheets[1].visible = False


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_delete_keeps_active_index_valid():
    # Deleting a sheet must leave active_sheet_index pointing at an existing
    # sheet, otherwise Sheets.active raises IndexError.
    def fresh():
        return xw.Book(json=json.loads(json.dumps(data)))

    # delete a sheet after the active one: index unchanged
    book = fresh()
    book.sheets[0].activate()
    book.sheets[2].delete()
    assert book.sheets.active.name == "Sheet 1"

    # delete a sheet before the active one: index shifts down with it
    book = fresh()
    book.sheets[2].activate()
    book.sheets[0].delete()
    assert book.sheets.active.name == "Sheet3"

    # delete the active sheet itself: the next one takes its place
    book = fresh()
    book.sheets[1].activate()
    book.sheets[1].delete()
    assert book.sheets.active.name == "Sheet3"

    # delete the active sheet when it's the last one: falls back to the
    # new last sheet rather than running off the end
    book = fresh()
    book.sheets[2].activate()
    book.sheets[2].delete()
    assert book.sheets.active.name == "Sheet2"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_objects_follow_position_changes_of_other_sheets():
    # Sheet objects held across a delete, add, or move of another sheet must
    # target their own sheet, not the position they were created with.
    def fresh():
        return xw.Book(json=json.loads(json.dumps(data)))

    book = fresh()
    first, second = book.sheets[0], book.sheets[1]
    first.delete()
    second.delete()
    assert [sheet.name for sheet in book.sheets] == ["Sheet3"]
    assert [action["sheet_position"] for action in book.json()["actions"]] == [0, 0]

    book = fresh()
    first, last = book.sheets[0], book.sheets[2]
    first.delete()
    last.delete()
    assert [sheet.name for sheet in book.sheets] == ["Sheet2"]

    book = fresh()
    last = book.sheets[2]
    book.sheets.add(name="new", before=book.sheets[0])
    assert last.index == 4
    last["A1"].value = 1
    assert book.json()["actions"][-1]["sheet_position"] == 3

    book = fresh()
    first = book.sheets[0]
    book.sheets[2].move(before=book.sheets[0])
    assert first.index == 2


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_delete_after_add_keeps_active_index_valid():
    # Sheets.add() makes the new sheet active; deleting it must restore a
    # valid index (the original IndexError repro).
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets.add(name="freshsheet")
    sheet.delete()
    assert book.sheets.active.name in ("Sheet 1", "Sheet2", "Sheet3")
    assert len(book.sheets) == 3


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_visible_added_sheet():
    # Sheets.add() seeds "visibility", so the getter works before the next
    # round-trip rather than raising KeyError. Uses its own book: adding a
    # sheet mutates the module-scoped fixture's active_sheet_index.
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets.add(name="freshsheet")
    assert sheet.visible is True
    sheet.visible = False
    assert book.json()["actions"][-1]["func"] == "setSheetVisibility"
    assert book.json()["actions"][-1]["args"] == ["Hidden"]
    assert sheet.visible is False


def _gridlines_book(payload):
    from xlwings.pro import _xlremote

    app = _xlremote.App(_xlremote.Apps(), add_book=False)
    return xw.Book(impl=app.books.open(payload))


@pytest.fixture
def gridlines_book():
    payload = json.loads(json.dumps(data))
    payload["client"] = "Office.js"
    for sheet, value in zip(payload["sheets"], [True, False, True]):
        sheet["show_gridlines"] = value
    book = _gridlines_book(payload)
    yield book
    book.close()


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_show_gridlines(gridlines_book):
    book = gridlines_book
    assert book.sheets[0].show_gridlines is True
    assert book.sheets[1].show_gridlines is False


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_show_gridlines_set(gridlines_book):
    book = gridlines_book
    book.sheets[0].show_gridlines = False
    assert book.json()["actions"][0]["func"] == "setShowGridlines"
    assert book.json()["actions"][0]["args"] == [False]
    assert book.json()["actions"][0]["sheet_position"] == 0
    # written through, so a read-after-write in the same script is correct
    assert book.sheets[0].show_gridlines is False
    book.sheets[0].show_gridlines = True


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_show_gridlines_added_sheet(gridlines_book):
    book = gridlines_book
    sheet = book.sheets.add(name="gridsheet")
    assert sheet.show_gridlines is True
    sheet.show_gridlines = False
    assert book.json()["actions"][-1]["func"] == "setShowGridlines"
    assert book.json()["actions"][-1]["args"] == [False]
    assert sheet.show_gridlines is False


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_show_gridlines_missing_key(gridlines_book):
    book = gridlines_book
    del book.sheets[0].impl.api["show_gridlines"]
    with pytest.raises(NotImplementedError):
        book.sheets[0].show_gridlines


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "client", ["Microsoft Office Scripts", "Google Apps Script", "VBA"]
)
@pytest.mark.parametrize("added_sheet", [False, True])
def test_sheet_show_gridlines_unsupported_client(client, added_sheet):
    payload = json.loads(json.dumps(data))
    payload["client"] = client
    book = _gridlines_book(payload)
    try:
        sheet = book.sheets.add() if added_sheet else book.sheets[0]
        actions = list(book.json()["actions"])
        with pytest.raises(NotImplementedError, match="Office.js"):
            sheet.show_gridlines = False
        assert book.json()["actions"] == actions
        with pytest.raises(NotImplementedError, match="Office.js"):
            sheet.show_gridlines
    finally:
        book.close()


# book name
def test_book(book):
    assert book.name == f"engines.{file_extension}"


@pytest.mark.skipif(engine in ["calamine", "excel"], reason="calamine engine")
def test_book_selection(book):
    assert book.selection.address == "$B$3:$B$4"


# pictures
@pytest.mark.skipif(engine == "calamine", reason="calamine engine")
def test_pictures_len(book):
    assert len(book.sheets[0].pictures) == 2


@pytest.mark.skipif(engine == "calamine", reason="calamine engine")
def test_pictures_name(book):
    assert book.sheets[0].pictures[0].name == "mypic1"
    assert book.sheets[0].pictures[1].name == "mypic2"
    assert book.sheets[0].pictures(1).name == "mypic1"
    assert book.sheets[0].pictures(2).name == "mypic2"


@pytest.mark.skipif(engine == "calamine", reason="calamine engine")
def test_pictures_width(book):
    assert book.sheets[0].pictures[0].width == 20
    assert book.sheets[0].pictures[1].width == 40


@pytest.mark.skipif(engine == "calamine", reason="calamine engine")
def test_pictures_height(book):
    assert book.sheets[0].pictures[0].height == 10
    assert book.sheets[0].pictures[1].height == 30


# Collections that create an object locally, so that the public API can read it
# back before the next round-trip. Each entry is the collection's attribute on
# the sheet, plus a callable that adds one. Their seeded keys have to keep
# matching the payload the client sends, which the fixture mirrors -- three
# separate getters have shipped KeyError bugs from that drifting apart, and a
# fourth (print_area) was latent.
#
# A shared seeding helper wouldn't prevent this: the dicts are genuinely
# different shapes and their values are per-class (Excel's defaults, the
# caller's arguments, or None). The failure mode is drift between two lists,
# which is what these tests are for.
_SEEDING_COLLECTIONS = [
    (
        "pictures",
        lambda sheet: sheet.pictures.add(this_dir.parent / "sample_picture.png"),
    ),
    ("tables", lambda sheet: sheet.tables.add(source=sheet["A1:B2"])),
]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("attribute,add", _SEEDING_COLLECTIONS)
def test_add_seeds_every_payload_key(attribute, add):
    """A locally created object must carry every key the client sends.

    Otherwise its getters raise KeyError until the next round-trip refreshes
    the payload -- the bug that hit Sheets.add(), Tables.add() and
    Pictures.add() in turn.
    """
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    from_payload = set(sheet.impl.api[attribute][0])
    add(sheet)
    seeded = set(sheet.impl.api[attribute][-1])
    missing = from_payload - seeded
    assert not missing, (
        f"{attribute}.add() doesn't seed {sorted(missing)}, so those getters "
        f"raise KeyError on a newly added object"
    )


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheets_add_seeds_every_payload_key():
    # Same check for sheets, whose payload entry is keyed differently (its
    # values are nested collections rather than scalars).
    book = xw.Book(json=json.loads(json.dumps(data)))
    from_payload = set(book.sheets[0].impl.api)
    sheet = book.sheets.add(name="seedcheck")
    missing = from_payload - set(sheet.impl.api)
    # used_range_address is client-only metadata, not something add() can know
    missing -= {"used_range_address"}
    assert not missing, (
        f"Sheets.add() doesn't seed {sorted(missing)}, so those getters raise "
        f"KeyError on a newly added sheet"
    )


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_copy_seeds_every_payload_key():
    # Sheet.copy() builds its entry from the source sheet's, so it inherits
    # the keys -- but pin it, since it's a separate code path.
    book = xw.Book(json=json.loads(json.dumps(data)))
    from_payload = set(book.sheets[0].impl.api)
    copied = book.sheets[0].copy()
    assert from_payload - set(copied.impl.api) == set()


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_copy_owns_its_nested_metadata():
    book = xw.Book(json=json.loads(json.dumps(data)))
    source = book.sheets[0]
    copied = source.copy()

    for key in ["values", "pictures", "shapes", "charts", "notes", "tables"]:
        assert copied.impl.api[key] is not source.impl.api[key]

    copied.charts[0].name = "copied-chart"
    assert source.charts[0].name == "mychart1"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_charts_collection(book):
    charts = book.sheets[0].charts
    assert len(charts) == 1
    assert charts[0].name == "mychart1"
    assert "mychart1" in charts


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_properties(book):
    chart = book.sheets[0].charts[0]
    # the payload carries Office.js' enum value; the getter maps it back
    assert chart.chart_type == "line"
    assert chart.left == 10
    assert chart.top == 20
    assert chart.width == 300
    assert chart.height == 200
    assert chart.parent.name == book.sheets[0].name


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "attribute,func,value,expected",
    [
        ("name", "setChartName", "renamed", "renamed"),
        ("chart_type", "setChartType", "pie", "Pie"),
        ("left", "setChartPosition", 111, 111),
        ("top", "setChartPosition", 222, 222),
        ("width", "setChartPosition", 333, 333),
        ("height", "setChartPosition", 444, 444),
    ],
)
def test_chart_setters(attribute, func, value, expected):
    book = xw.Book(json=json.loads(json.dumps(data)))
    chart = book.sheets[0].charts[0]
    setattr(chart, attribute, value)
    action = book.json()["actions"][-1]
    assert action["func"] == func
    assert expected in action["args"]
    # written through, so a read-after-write in the same script is correct
    assert getattr(chart, attribute) == value


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_type_invalid(book):
    with pytest.raises(ValueError, match="Invalid chart type"):
        book.sheets[0].charts[0].chart_type = "nonsense"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_charts_add_defers_until_source_data():
    # Office.js' charts.add() needs a type and source data together, which the
    # documented xlwings flow doesn't have at add() time -- so the chart is
    # created on the first set_source_data() instead.
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    before = len(sheet.charts)
    chart = sheet.charts.add()
    assert book.json()["actions"] == []
    assert len(sheet.charts) == before

    chart.set_source_data(sheet["A1:B2"])
    assert len(sheet.charts) == before + 1
    action = book.json()["actions"][-1]
    assert action["func"] == "addChart"
    assert action["args"][1] == "ColumnClustered"
    assert action["args"][3] == "$A$1:$B$2"
    assert action["args"][10] == 227
    assert chart.style == 227

    # ...and the documented follow-up calls work on the created chart
    chart.chart_type = "line"
    assert book.json()["actions"][-1]["func"] == "setChartType"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_charts_add_assigns_unique_default_names():
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    first = sheet.charts.add()
    second = sheet.charts.add()

    first.set_source_data(sheet["A1:B2"])
    second.set_source_data(sheet["A1:B2"])

    add_actions = [
        action for action in book.json()["actions"] if action["func"] == "addChart"
    ]
    names = [action["args"][0] for action in add_actions]
    assert len(names) == len(set(names)) == 2


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_set_source_data_on_existing_chart():
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    sheet.charts[0].set_source_data(sheet["A1:B2"])
    action = book.json()["actions"][-1]
    assert action["func"] == "setChartSourceData"
    assert action["args"] == [0, sheet.name, "$A$1:$B$2"]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_set_x_axis_values():
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    chart = sheet.charts.add(source=sheet["B1:B2"], chart_type="line")
    chart.set_x_axis_values(sheet["A2:A2"])

    assert [action["func"] for action in book.json()["actions"][-2:]] == [
        "addChart",
        "setChartXAxisValues",
    ]
    assert book.json()["actions"][-1]["args"] == [
        len(sheet.charts) - 1,
        sheet.name,
        "$A$2",
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_delete():
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    sheet.charts[0].delete()
    assert len(sheet.charts) == 0
    assert book.json()["actions"][-1]["func"] == "deleteChart"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_delete_pending_chart():
    # A chart that never got source data was never created in Excel, so
    # deleting it queues nothing.
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.sheets[0].charts.add().delete()
    assert book.json()["actions"] == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_to_png(book):
    # Queues an action that writes the file, like Range.to_png(); it lands
    # when the script returns or on the next await book.flush().
    book.sheets[0].charts[0].to_png("out.png")
    action = book.json()["actions"][-1]
    assert action["func"] == "chartToPng"
    assert action["args"] == [0, "out.png"]
    assert action["sheet_position"] == 0


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_to_png_defaults_the_path(book):
    # The public method resolves the default before reaching the impl.
    chart = book.sheets[0].charts[0]
    chart.to_png()
    assert book.json()["actions"][-1]["args"][1].endswith(f"{chart.name}.png")


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_to_png_requires_source_data_for_pending_chart(book):
    chart = book.sheets[0].charts.add()

    with pytest.raises(xw.XlwingsError, match="set_source_data"):
        chart.to_png("out.png")

    assert book.json()["actions"] == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_to_pdf_and_get_png_not_supported(book):
    chart = book.sheets[0].charts[0]
    with pytest.raises(NotImplementedError, match="has no PDF export"):
        chart.to_pdf("out.pdf")
    with pytest.raises(NotImplementedError, match="only supported in xlwings Studio"):
        asyncio.run(chart.get_png())


def _fresh_book():
    return xw.Book(json=json.loads(json.dumps(data)))


def _actions(book):
    return book.json()["actions"]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "attribute,func,value,expected_args",
    [
        ("title", "setChartTitle", "Sales", [0, "Sales"]),
        ("title", "setChartTitle", None, [0, None]),
        ("plot_by", "setChartPlotBy", "rows", [0, "Rows"]),
        ("plot_by", "setChartPlotBy", "columns", [0, "Columns"]),
        ("style", "setChartStyle", 5, [0, 5]),
    ],
)
def test_chart_format_setters(attribute, func, value, expected_args):
    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    setattr(chart, attribute, value)
    action = _actions(book)[-1]
    assert action["func"] == func
    assert action["args"] == expected_args
    assert action["sheet_position"] == 0
    # written through, so read-after-write works on this and a fresh wrapper
    assert getattr(chart, attribute) == value
    assert getattr(book.sheets[0].charts[0], attribute) == value


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_format_getters_raise_before_write():
    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    for attribute in ["title", "plot_by", "style"]:
        with pytest.raises(NotImplementedError, match="isn't supported"):
            getattr(chart, attribute)
    with pytest.raises(NotImplementedError, match="legend visibility"):
        chart.legend.visible
    with pytest.raises(NotImplementedError, match="legend position"):
        chart.legend.position
    assert _actions(book) == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "value", [0, 49, 200, 249, 12.9, 12.0, True, False, "12", None]
)
def test_chart_style_invalid(value):
    book = _fresh_book()
    with pytest.raises(ValueError, match="Invalid style"):
        book.sheets[0].charts[0].style = value
    assert _actions(book) == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_style_bounds_and_normalization():
    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    chart.style = 1
    chart.style = 48
    chart.style = 201
    chart.style = 227
    chart.style = 248
    assert _actions(book)[-1]["args"] == [0, 248]
    if np is not None:
        chart.style = np.int64(227)
        assert _actions(book)[-1]["args"] == [0, 227]
        assert isinstance(_actions(book)[-1]["args"][1], int)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_invalid_plot_by_title_and_legend_position():
    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    with pytest.raises(ValueError, match="Invalid plot_by"):
        chart.plot_by = "cols"
    with pytest.raises(ValueError, match="Invalid plot_by"):
        chart.set_source_data(book.sheets[0]["A1:B2"], plot_by="cols")
    with pytest.raises(ValueError, match="Invalid legend position"):
        chart.legend.position = "middle"
    with pytest.raises(ValueError, match="Invalid title"):
        chart.title = 1
    assert _actions(book) == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_legend_position_shows_legend():
    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    chart.legend.position = "bottom"
    assert [(a["func"], a["args"]) for a in _actions(book)] == [
        ("setChartLegend", [0, "position", "Bottom"])
    ]
    assert _actions(book)[0]["sheet_position"] == 0
    assert chart.legend.visible is True
    assert chart.legend.position == "bottom"
    assert book.sheets[0].charts[0].legend.position == "bottom"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_legend_position_then_hide():
    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    chart.legend.position = "bottom"
    chart.legend.visible = False
    assert [a["args"] for a in _actions(book)] == [
        [0, "position", "Bottom"],
        [0, "visible", False],
    ]
    assert chart.legend.visible is False
    assert chart.legend.position is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_legend_hide_then_position():
    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    chart.legend.visible = False
    chart.legend.position = "top"
    assert [a["args"] for a in _actions(book)] == [
        [0, "visible", False],
        [0, "position", "Top"],
    ]
    assert chart.legend.visible is True
    assert chart.legend.position == "top"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_legend_hide_then_show_forgets_position():
    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    chart.legend.position = "left"
    chart.legend.visible = False
    chart.legend.visible = True
    assert _actions(book)[-1]["args"] == [0, "visible", True]
    assert chart.legend.visible is True
    with pytest.raises(NotImplementedError, match="legend position"):
        chart.legend.position


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_legend_api_not_available():
    book = _fresh_book()
    with pytest.raises(NotImplementedError):
        book.sheets[0].charts[0].legend.api


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_axis_bulk_set_queues_one_action_and_writes_through():
    book = _fresh_book()
    chart = book.sheets[0].charts[0]

    chart.value_axis.set(
        title="Revenue",
        minimum_scale=0,
        maximum_scale=100,
        major_unit=20,
        number_format="$#,##0",
        visible=True,
    )

    assert [(action["func"], action["args"]) for action in _actions(book)] == [
        (
            "setChartAxis",
            [
                0,
                "value",
                {
                    "title": "Revenue",
                    "minimum_scale": 0.0,
                    "maximum_scale": 100.0,
                    "major_unit": 20.0,
                    "number_format": "$#,##0",
                    "visible": True,
                },
            ],
        )
    ]
    assert _actions(book)[0]["sheet_position"] == 0
    assert chart.value_axis.title == "Revenue"
    assert chart.value_axis.minimum_scale == 0
    assert chart.value_axis.maximum_scale == 100
    assert chart.value_axis.major_unit == 20
    assert chart.value_axis.number_format == "$#,##0"
    assert chart.value_axis.visible is True


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_axis_individual_setters_and_automatic_scale():
    book = _fresh_book()
    axis = book.sheets[0].charts[0].category_axis

    axis.title = None
    axis.minimum_scale = None

    assert [(action["func"], action["args"]) for action in _actions(book)] == [
        ("setChartAxis", [0, "category", {"title": None}]),
        ("setChartAxis", [0, "category", {"minimum_scale": None}]),
    ]
    assert axis.title is None
    with pytest.raises(NotImplementedError, match="get_minimum_scale"):
        axis.minimum_scale


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_axis_reverse_order_and_crosses():
    book = _fresh_book()
    axis = book.sheets[0].charts[0].category_axis

    axis.set(reverse_order=True, crosses="maximum")
    axis.crosses = "automatic"

    assert [(action["func"], action["args"]) for action in _actions(book)] == [
        (
            "setChartAxis",
            [0, "category", {"reverse_order": True, "crosses": "maximum"}],
        ),
        ("setChartAxis", [0, "category", {"crosses": "automatic"}]),
    ]
    assert axis.reverse_order is True
    assert axis.crosses == "automatic"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_axis_bulk_hide_uses_false_as_the_final_state():
    book = _fresh_book()
    axis = book.sheets[0].charts[0].value_axis

    axis.set(title="Revenue", visible=False)

    assert _actions(book)[-1]["args"] == [
        0,
        "value",
        {"title": "Revenue", "visible": False},
    ]
    assert axis.visible is False
    assert axis.title is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_axis_getters_and_api_raise_before_write():
    book = _fresh_book()
    axis = book.sheets[0].charts[0].value_axis

    for attribute, getter in [
        ("title", "get_title"),
        ("minimum_scale", "get_minimum_scale"),
        ("maximum_scale", "get_maximum_scale"),
        ("major_unit", "get_major_unit"),
        ("number_format", "get_number_format"),
        ("visible", "get_visible"),
        ("reverse_order", "get_reverse_order"),
        ("crosses", "get_crosses"),
    ]:
        with pytest.raises(NotImplementedError, match=getter):
            getattr(axis, attribute)
    with pytest.raises(NotImplementedError, match="ChartAxis.api"):
        axis.api
    with pytest.raises(NotImplementedError, match="only supported in xlwings Studio"):
        asyncio.run(axis.get_visible())
    assert _actions(book) == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "kwargs,match",
    [
        ({"title": 1}, "Invalid title"),
        ({"minimum_scale": float("nan")}, "Invalid minimum_scale"),
        ({"maximum_scale": float("inf")}, "Invalid maximum_scale"),
        ({"major_unit": 0}, "Invalid major_unit"),
        ({"major_unit": True}, "Invalid major_unit"),
        ({"number_format": None}, "Invalid number_format"),
        ({"visible": 1}, "Invalid visible"),
        ({"reverse_order": 1}, "Invalid reverse_order"),
        ({"crosses": "custom"}, "Invalid crosses"),
        ({"crosses": "Maximum"}, "Invalid crosses"),
    ],
)
def test_chart_axis_set_validates_before_queueing(kwargs, match):
    book = _fresh_book()
    with pytest.raises(ValueError, match=match):
        book.sheets[0].charts[0].value_axis.set(**kwargs)
    assert _actions(book) == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_secondary_axes_use_their_own_axis_type_and_state():
    book = _fresh_book()
    chart = book.sheets[0].charts[0]

    chart.value_axis.set(title="Revenue", number_format="$#,##0")
    chart.secondary_value_axis.set(title="Margin", number_format="0%")
    chart.secondary_category_axis.visible = True

    # The group is part of the axis type rather than an extra argument, so
    # older JS, which ignores extra arguments, rejects it instead of
    # formatting the primary axis.
    assert [(action["func"], action["args"]) for action in _actions(book)] == [
        ("setChartAxis", [0, "value", {"title": "Revenue", "number_format": "$#,##0"}]),
        (
            "setChartAxis",
            [0, "secondary_value", {"title": "Margin", "number_format": "0%"}],
        ),
        ("setChartAxis", [0, "secondary_category", {"visible": True}]),
    ]
    assert chart.value_axis.title == "Revenue"
    assert chart.value_axis.number_format == "$#,##0"
    assert chart.secondary_value_axis.title == "Margin"
    assert chart.secondary_value_axis.number_format == "0%"
    assert chart.secondary_category_axis.visible is True
    with pytest.raises(NotImplementedError, match="get_visible"):
        chart.category_axis.visible
    with pytest.raises(
        NotImplementedError,
        match=re.escape("chart.secondary_value_axis.get_minimum_scale()"),
    ):
        chart.secondary_value_axis.minimum_scale


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pending_chart_rejects_secondary_axes_before_queueing():
    book = _fresh_book()
    sheet = book.sheets[0]
    chart = sheet.charts.add()

    with pytest.raises(xw.XlwingsError, match="no secondary axis group"):
        chart.secondary_value_axis.set(title="Margin")
    with pytest.raises(xw.XlwingsError, match="no secondary axis group"):
        chart.secondary_category_axis.visible = True
    assert "secondary_value_axis_title" not in chart.impl.api

    chart.set_source_data(sheet["A1:B2"])
    assert [action["func"] for action in _actions(book)] == ["addChart"]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_series_type_and_axis_group_go_first_and_reset_secondary_state():
    from xlwings.pro._xlremote import ChartSeries as RemoteChartSeries

    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    chart.value_axis.title = "Revenue"
    chart.secondary_value_axis.title = "Margin"
    series = ChartSeries(impl=RemoteChartSeries(chart.impl, 2))

    series.set(line_color="#010203", axis_group="primary", chart_type="line_markers")

    assert _actions(book)[-1]["func"] == "setChartSeries"
    values = _actions(book)[-1]["args"][2]
    assert _actions(book)[-1]["args"][:2] == [0, 1]
    assert list(values) == ["chart_type", "axis_group", "line_color"]
    assert values == {
        "chart_type": "LineMarkers",
        "axis_group": "Primary",
        "line_color": "#010203",
    }
    assert series.chart_type == "line_markers"
    assert series.axis_group == "primary"
    # Moving the last series off the secondary group removes the secondary
    # axes in Excel, so the earlier write no longer describes the chart.
    with pytest.raises(NotImplementedError, match="get_title"):
        chart.secondary_value_axis.title
    assert chart.value_axis.title == "Revenue"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "kwargs,match",
    [
        ({"axis_group": "Secondary"}, "Invalid axis_group"),
        ({"axis_group": 2}, "Invalid axis_group"),
        ({"chart_type": "LineMarkers"}, "Invalid chart type"),
    ],
)
def test_chart_series_type_and_axis_group_validate_before_queueing(kwargs, match):
    from xlwings.pro._xlremote import ChartSeries as RemoteChartSeries

    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    series = ChartSeries(impl=RemoteChartSeries(chart.impl, 1))
    with pytest.raises(ValueError, match=match):
        series.set(name="Revenue", **kwargs)
    assert _actions(book) == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_series_and_secondary_axis_async_reads_map_js_values():
    import sys
    import types

    from xlwings.pro._xlremote import ChartSeries as RemoteChartSeries

    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    series = ChartSeries(impl=RemoteChartSeries(chart.impl, 2))
    calls = []

    class Result(dict):
        def to_py(self):
            return dict(self)

    async def get_series_data(sheet, chart_index, series_index, keys):
        calls.append(("series", chart_index, series_index, keys))
        return Result(chart_type="LineMarkers", axis_group="Secondary")

    async def get_axis_data(sheet, chart_index, axis_type, keys):
        calls.append(("axis", chart_index, axis_type, keys))
        return Result(number_format="0%")

    js = types.SimpleNamespace(
        xlwings=types.SimpleNamespace(
            getChartSeriesData=get_series_data, getChartAxisData=get_axis_data
        )
    )
    ffi = types.SimpleNamespace(to_js=lambda value: value)
    modules = {"js": js, "pyodide": types.ModuleType("pyodide"), "pyodide.ffi": ffi}
    with mock.patch.object(sys, "platform", "emscripten"):
        with mock.patch.dict(sys.modules, modules):
            assert asyncio.run(series.get_chart_type()) == "line_markers"
            assert asyncio.run(series.get_axis_group()) == "secondary"
            axis = chart.secondary_value_axis
            assert asyncio.run(axis.get_number_format()) == "0%"
    assert calls == [
        ("series", 0, 1, ["chart_type"]),
        ("series", 0, 1, ["axis_group"]),
        ("axis", 0, "secondary_value", ["number_format"]),
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_series_bulk_set_queues_one_action_and_writes_through():
    from xlwings.pro._xlremote import ChartSeries as RemoteChartSeries

    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    series = ChartSeries(impl=RemoteChartSeries(chart.impl, 1))

    series.set(
        name="Revenue",
        marker_style="circle",
        marker_size=8,
        marker_foreground_color=(17, 34, 51),
        marker_background_color="#445566",
        line_color=0x776655,
        fill_color=(136, 153, 170),
    )

    assert [(action["func"], action["args"]) for action in _actions(book)] == [
        (
            "setChartSeries",
            [
                0,
                0,
                {
                    "name": "Revenue",
                    "marker_style": "Circle",
                    "marker_size": 8,
                    "marker_foreground_color": "#112233",
                    "marker_background_color": "#445566",
                    "line_color": "#556677",
                    "fill_color": "#8899aa",
                },
            ],
        )
    ]
    assert series.name == "Revenue"
    assert series.marker_style == "circle"
    assert series.marker_size == 8
    assert series.marker_foreground_color == (17, 34, 51)
    assert series.marker_background_color == (68, 85, 102)
    assert series.line_color == (85, 102, 119)
    assert series.fill_color == (136, 153, 170)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "kwargs,match",
    [
        ({"name": 1}, "Invalid series name"),
        ({"name": "x" * 256}, "at most 255"),
        ({"marker_style": "picture"}, "Invalid marker_style"),
        ({"marker_size": 1}, "Invalid marker_size"),
        ({"marker_size": 2.0}, "Invalid marker_size"),
        ({"line_color": "red"}, "Invalid line_color"),
        ({"fill_color": (0, 1, 256)}, "Invalid fill_color"),
    ],
)
def test_chart_series_set_validates_before_queueing(kwargs, match):
    from xlwings.pro._xlremote import ChartSeries as RemoteChartSeries

    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    series = ChartSeries(impl=RemoteChartSeries(chart.impl, 1))
    with pytest.raises(ValueError, match=match):
        series.set(**kwargs)
    assert _actions(book) == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_series_collection_requires_async_load_and_is_integer_indexed():
    from xlwings.pro._xlremote import ChartSeriesCollection as RemoteCollection

    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    with pytest.raises(NotImplementedError, match="get_series"):
        len(chart.series)

    series = ChartSeriesCollection(impl=RemoteCollection(chart.impl, count=2))
    assert len(series) == 2
    assert [item.impl.index for item in series] == [1, 2]
    assert series[0].impl.index == 1
    assert series[-1].impl.index == 2
    with pytest.raises(KeyError):
        series("Revenue")
    with pytest.raises(NotImplementedError, match="only supported in xlwings Studio"):
        asyncio.run(chart.get_series())


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pending_chart_series_requires_source_data():
    book = _fresh_book()
    chart = book.sheets[0].charts.add()

    with pytest.raises(xw.XlwingsError, match="set_source_data"):
        chart.series


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_get_title_reads_from_client():
    import sys
    import types

    book = _fresh_book()
    sheet = book.sheets[0]
    chart = sheet.charts[0]
    with pytest.raises(NotImplementedError, match=r"await chart\.get_title\(\)"):
        chart.title
    with pytest.raises(NotImplementedError, match="only supported in xlwings Studio"):
        asyncio.run(chart.get_title())

    calls = []
    titles = iter(["Revenue by month", None])

    async def get_chart_title(sheet_name, chart_index):
        calls.append((sheet_name, chart_index))
        return next(titles)

    js = types.SimpleNamespace(
        xlwings=types.SimpleNamespace(getChartTitle=get_chart_title)
    )
    with mock.patch.object(sys, "platform", "emscripten"):
        with mock.patch.dict(sys.modules, {"js": js}):
            assert asyncio.run(chart.get_title()) == "Revenue by month"
            assert asyncio.run(chart.get_title()) is None
            with pytest.raises(xw.XlwingsError, match="set_source_data"):
                asyncio.run(sheet.charts.add().get_title())
    assert calls == [(sheet.name, 0), (sheet.name, 0)]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_series_sync_getters_and_api_raise_before_write():
    from xlwings.pro._xlremote import ChartSeries as RemoteChartSeries

    book = _fresh_book()
    chart = book.sheets[0].charts[0]
    series = ChartSeries(impl=RemoteChartSeries(chart.impl, 1))
    for attribute in [
        "name",
        "marker_style",
        "marker_size",
        "marker_foreground_color",
        "marker_background_color",
        "line_color",
        "fill_color",
        "chart_type",
        "axis_group",
    ]:
        with pytest.raises(NotImplementedError, match=f"get_{attribute}"):
            getattr(series, attribute)
    with pytest.raises(NotImplementedError, match="ChartSeries.api"):
        series.api
    with pytest.raises(NotImplementedError, match="only supported in xlwings Studio"):
        asyncio.run(series.get_name())


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pending_chart_replays_axis_formatting_after_creation():
    book = _fresh_book()
    sheet = book.sheets[0]
    chart = sheet.charts.add()
    chart.value_axis.set(title="Revenue", minimum_scale=0)
    assert _actions(book) == []

    chart.set_source_data(sheet["A1:B2"])

    assert [action["func"] for action in _actions(book)] == [
        "addChart",
        "setChartAxis",
    ]
    assert _actions(book)[1]["args"] == [
        len(sheet.charts) - 1,
        "value",
        {"title": "Revenue", "minimum_scale": 0.0},
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_charts_add_with_source_creates_immediately():
    book = _fresh_book()
    sheet = book.sheets[0]
    before = len(sheet.charts)
    chart = sheet.charts.add(
        source=sheet["A1:B2"], chart_type="line", plot_by="rows", name="Mine"
    )
    assert len(sheet.charts) == before + 1
    assert [a["func"] for a in _actions(book)] == ["addChart"]
    args = _actions(book)[0]["args"]
    assert args[0] == "Mine"
    assert args[1] == "Line"
    assert args[2] == sheet.name
    assert args[3] == "$A$1:$B$2"
    assert args[4:8] == [0, 0, 355, 211]
    assert args[8] == "Rows"
    assert args[9] is None
    assert args[10] == 227
    assert chart.name == "Mine"
    assert chart.chart_type == "line"
    assert chart.plot_by == "rows"
    assert sheet.charts["Mine"].plot_by == "rows"
    # follow-up calls address the created chart
    chart.title = "T"
    assert _actions(book)[-1]["args"] == [before, "T"]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_charts_add_explicit_name_survives_deferred_creation():
    book = _fresh_book()
    sheet = book.sheets[0]
    chart = sheet.charts.add(name="Mine")
    assert _actions(book) == []
    chart.set_source_data(sheet["A1:B2"])
    assert _actions(book)[0]["func"] == "addChart"
    assert _actions(book)[0]["args"][0] == "Mine"
    assert "setChartName" not in [a["func"] for a in _actions(book)]
    assert chart.name == "Mine"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("other_has_source", [False, True])
def test_charts_deferred_creation_rechecks_name_and_can_retry(other_has_source):
    book = _fresh_book()
    sheet = book.sheets[0]
    source = sheet["A1:B2"]
    chart = sheet.charts.add(name="Mine", anchor=sheet["D4"])
    chart.plot_by = "rows"
    chart.title = "Pending title"
    other = sheet.charts.add(name="Mine", source=source if other_has_source else None)
    if not other_has_source:
        other.set_source_data(source)

    pending_before = dict(chart.impl.api)
    formatting_before = list(chart.impl._pending_actions)
    actions_before = list(_actions(book))
    count_before = len(sheet.charts)
    with pytest.raises(xw.ShapeAlreadyExists, match="'Mine' is already present"):
        chart.set_source_data(source, plot_by="columns")

    assert len(sheet.charts) == count_before
    assert _actions(book) == actions_before
    assert chart.impl._pending is not None
    assert chart.impl.api == pending_before
    assert chart.impl._pending_actions == formatting_before

    chart.name = "Mine2"
    chart.set_source_data(source)
    assert len(sheet.charts) == count_before + 1
    assert sheet.charts["Mine"].name == other.name
    assert sheet.charts["Mine2"].title == "Pending title"
    assert chart.plot_by == "rows"
    add_action, title_action = _actions(book)[len(actions_before) :]
    assert add_action["func"] == "addChart"
    assert add_action["args"][0] == "Mine2"
    assert add_action["args"][8:] == ["Rows", "$D$4", 227]
    assert title_action["func"] == "setChartTitle"
    assert title_action["args"] == [count_before, "Pending title"]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_charts_add_existing_name_raises():
    book = _fresh_book()
    with pytest.raises(xw.ShapeAlreadyExists):
        book.sheets[0].charts.add(name="mychart1")


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_charts_add_invalid_chart_type():
    book = _fresh_book()
    with pytest.raises(ValueError, match="Invalid chart type"):
        book.sheets[0].charts.add(chart_type="nonsense")


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_charts_add_style_override_and_native_default():
    book = _fresh_book()
    sheet = book.sheets[0]

    chart = sheet.charts.add(source=sheet["A1:B2"], style=201)
    assert _actions(book)[-1]["args"][10] == 201
    assert chart.style == 201

    chart = sheet.charts.add(source=sheet["A1:B2"], style=None)
    assert _actions(book)[-1]["args"][10] is None
    with pytest.raises(NotImplementedError, match="isn't supported"):
        chart.style

    with pytest.raises(ValueError, match="Invalid style"):
        sheet.charts.add(style=49)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_charts_add_anchor():
    book = _fresh_book()
    sheet = book.sheets[0]
    chart = sheet.charts.add(source=sheet["A1:B2"], anchor=sheet["D4"])
    args = _actions(book)[-1]["args"]
    assert args[4] is None
    assert args[5] is None
    assert args[6:8] == [355, 211]
    assert args[8] is None
    assert args[9] == "$D$4"
    assert chart.left is None
    assert "anchor" not in chart.impl.api


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_charts_add_anchor_and_position_raises():
    book = _fresh_book()
    sheet = book.sheets[0]
    with pytest.raises(ValueError, match="anchor"):
        sheet.charts.add(left=10, anchor=sheet["D4"])
    with pytest.raises(ValueError, match="anchor"):
        sheet.charts.add(top=10, anchor=sheet["D4"])


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_charts_add_plot_by_requires_source():
    book = _fresh_book()
    with pytest.raises(ValueError, match="requires 'source'"):
        book.sheets[0].charts.add(plot_by="rows")


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_pending_formatting_flushes_in_order():
    book = _fresh_book()
    sheet = book.sheets[0]
    chart = sheet.charts.add()
    chart.title = "First"
    chart.title = None
    chart.legend.position = "top"
    chart.legend.visible = False
    chart.style = 3
    chart.title = "Final"
    assert _actions(book) == []
    # local state already reflects the full sequence
    assert chart.title == "Final"
    assert chart.legend.visible is False
    assert chart.legend.position is None
    assert chart.style == 3

    chart.set_source_data(sheet["A1:B2"])
    ix = len(sheet.charts) - 1
    assert [(a["func"], a["args"]) for a in _actions(book)] == [
        ("addChart", _actions(book)[0]["args"]),
        ("setChartTitle", [ix, "First"]),
        ("setChartTitle", [ix, None]),
        ("setChartLegend", [ix, "position", "Top"]),
        ("setChartLegend", [ix, "visible", False]),
        ("setChartTitle", [ix, "Final"]),
    ]
    assert _actions(book)[0]["args"][10] == 3
    # the buffer is cleared: nothing is replayed twice
    chart.style = 4
    assert _actions(book)[-1]["args"] == [ix, 4]
    assert len(_actions(book)) == 7


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_delete_pending_chart_discards_formatting():
    book = _fresh_book()
    chart = book.sheets[0].charts.add()
    chart.title = "T"
    chart.legend.position = "bottom"
    chart.delete()
    assert _actions(book) == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_pending_plot_by_rides_on_add_chart():
    book = _fresh_book()
    sheet = book.sheets[0]
    chart = sheet.charts.add()
    chart.plot_by = "rows"
    assert _actions(book) == []
    chart.set_source_data(sheet["A1:B2"])
    assert [a["func"] for a in _actions(book)] == ["addChart"]
    assert _actions(book)[0]["args"][8] == "Rows"
    assert chart.plot_by == "rows"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_pending_plot_by_overridden_by_source_data_argument():
    book = _fresh_book()
    sheet = book.sheets[0]
    chart = sheet.charts.add()
    chart.plot_by = "rows"
    chart.set_source_data(sheet["A1:B2"], plot_by="columns")
    assert [a["func"] for a in _actions(book)] == ["addChart"]
    assert _actions(book)[0]["args"][8] == "Columns"
    assert chart.plot_by == "columns"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_no_plot_by_means_auto():
    book = _fresh_book()
    sheet = book.sheets[0]
    chart = sheet.charts.add()
    chart.set_source_data(sheet["A1:B2"])
    assert _actions(book)[0]["args"][8] is None
    with pytest.raises(NotImplementedError, match="plot_by"):
        chart.plot_by


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_chart_set_source_data_plot_by_on_existing_chart():
    book = _fresh_book()
    sheet = book.sheets[0]
    chart = sheet.charts[0]
    chart.set_source_data(sheet["A1:B2"], plot_by="rows")
    assert _actions(book)[-1]["func"] == "setChartSourceData"
    assert _actions(book)[-1]["args"] == [0, sheet.name, "$A$1:$B$2", "Rows"]
    assert chart.plot_by == "rows"
    assert sheet.charts[0].plot_by == "rows"
    # replacing the data without an orientation lets Office.js pick (Auto),
    # so the cached value is gone
    chart.set_source_data(sheet["A1:B2"])
    assert _actions(book)[-1]["args"] == [0, sheet.name, "$A$1:$B$2"]
    with pytest.raises(NotImplementedError, match="plot_by"):
        chart.plot_by


@pytest.mark.skipif(engine == "calamine", reason="calamine engine")
def test_range_note(book):
    # The payload says which cells have a note, not what they say, so this is
    # answerable synchronously without carrying every note's text.
    assert book.sheets[0]["A1"].note is not None
    # a cell without one reports None, as on the other engines
    assert book.sheets[0]["B2"].note is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_note_text_sync_points_at_async(book):
    with pytest.raises(NotImplementedError, match=r"get_text\(\)"):
        book.sheets[0]["A1"].note.text
    with pytest.raises(NotImplementedError, match=r"get_author\(\)"):
        book.sheets[0]["A1"].note.author
    with pytest.raises(NotImplementedError, match=r"get_location\(\)"):
        book.sheets[0]["A1"].note.location


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_note_get_text_not_supported_off_lite(book):
    with pytest.raises(NotImplementedError, match="only supported in xlwings Studio"):
        asyncio.run(book.sheets[0]["A1"].note.get_text())


def test_note_get_text_base_impl_points_at_lite():
    with pytest.raises(NotImplementedError, match="only supported in xlwings Studio"):
        asyncio.run(Note(base_classes.Note()).get_text())


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_note_text_setter():
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.sheets[0]["A1"].note.text = "updated"
    action = book.json()["actions"][-1]
    assert action["func"] == "setNoteText"
    assert action["args"] == ["$A$1", "updated"]
    assert action["sheet_position"] == 0


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_note_delete():
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.sheets[0]["A1"].note.delete()
    action = book.json()["actions"][-1]
    assert action["func"] == "deleteNote"
    assert action["args"] == ["$A$1"]
    # gone locally too, so Range.note reports None right away
    assert book.sheets[0]["A1"].note is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_note_creation_and_collections():
    payload = json.loads(json.dumps(data))
    payload["client"] = "Office.js"
    payload["sheets"][0]["notes_supported"] = True
    payload["sheets"][1]["notes"] = [{"address": "C3"}]
    payload["sheets"][1]["notes_supported"] = True
    book = xw.Book(json=payload)
    sheet = book.sheets[0]
    assert sheet.notes.count == 1
    assert sheet.notes["A1"] is not None
    assert book.notes[sheet["A1"]] is not None
    assert len(book.notes) == 2
    assert book.notes[book.sheets[1]["C3"]] is not None
    with pytest.raises(KeyError):
        sheet.notes["B2"]
    note = sheet["B2"].add_note("Review")
    assert note is not None
    assert sheet["B2"].note is not None
    assert len(sheet.notes) == 2
    assert len(book.notes) == 3
    assert book.notes[sheet["B2"]] is not None
    action = book.json()["actions"][-1]
    assert (action["func"], action["args"], action["sheet_position"]) == (
        "addNote",
        ["$B$2", "Review"],
        0,
    )
    with pytest.raises(ValueError, match="already"):
        sheet["B2"].add_note("again")
    with pytest.raises(ValueError, match="single cell"):
        sheet["B2:C3"].add_note("x")
    with pytest.raises(TypeError, match="string"):
        sheet["C3"].add_note(42)
    with pytest.raises(ValueError, match="empty"):
        sheet["C3"].add_note("")
    note.delete()
    assert len(sheet.notes) == 1
    assert len(book.notes) == 2


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_notes_reject_unsupported_office_host():
    payload = json.loads(json.dumps(data))
    payload["client"] = "Office.js"
    payload["sheets"][0]["notes_supported"] = False
    book = xw.Book(json=payload)
    with pytest.raises(NotImplementedError, match="1.18"):
        list(book.notes)
    with pytest.raises(NotImplementedError, match="1.18"):
        book.sheets[0]["B2"].add_note("x")


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_note_missing_from_payload():
    # Clients that predate the payload field report no note rather than
    # raising, which is what None means anyway.
    payload = json.loads(json.dumps(data))
    del payload["sheets"][0]["notes"]
    book = xw.Book(json=payload)
    assert book.sheets[0]["A1"].note is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("attribute", ["shapes", "charts", "pictures", "tables"])
def test_collections_tolerate_an_older_client(attribute):
    # A client that predates one of these payload fields should report an
    # empty collection, not raise KeyError -- "no shapes" is the same answer
    # a sheet with none would give.
    payload = json.loads(json.dumps(data))
    payload["sheets"][0].pop(attribute, None)
    book = xw.Book(json=payload)
    assert len(getattr(book.sheets[0], attribute)) == 0


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shapes_collection(book):
    shapes = book.sheets[0].shapes
    assert len(shapes) == 2
    assert [shape.name for shape in shapes] == ["myshape1", "mypic1"]
    # index is impl-only on Shape, as it is on Table and Picture
    assert shapes["myshape1"].impl.index == 1
    assert "myshape1" in shapes
    assert "nope" not in shapes
    # a picture is a shape too, so it appears in both collections
    assert shapes["mypic1"].type == "picture"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shape_properties(book):
    shape = book.sheets[0].shapes[0]
    assert shape.name == "myshape1"
    # mapped to xlwings' vocabulary, as on the desktop engines
    assert shape.type == "auto_shape"
    assert shape.left == 11
    assert shape.top == 22
    assert shape.width == 33
    assert shape.height == 44
    assert shape.parent.name == book.sheets[0].name


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "attribute,func,value",
    [
        ("name", "setShapeName", "renamed"),
        ("left", "setShapeLeft", 123),
        ("top", "setShapeTop", 234),
        ("width", "setShapeWidth", 345),
        ("height", "setShapeHeight", 456),
    ],
)
def test_shape_setters(attribute, func, value):
    book = xw.Book(json=json.loads(json.dumps(data)))
    shape = book.sheets[0].shapes[0]
    setattr(shape, attribute, value)
    action = book.json()["actions"][-1]
    assert action["func"] == func
    assert action["args"] == [0, value]
    assert action["sheet_position"] == 0
    # written through, so a read-after-write in the same script is correct
    assert getattr(shape, attribute) == value


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shape_text_setter_and_getter(book):
    shape = book.sheets[0].shapes[0]
    shape.text = "hello"
    action = book.json()["actions"][-1]
    assert action["func"] == "setShapeText"
    assert action["args"] == [0, "hello"]
    # shape text is unbounded, so it's fetched on demand rather than sent
    # with every request; the sync property points at the async method
    with pytest.raises(NotImplementedError, match=r"get_text\(\)"):
        shape.text


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("reported", ["hello world", None])
def test_shape_get_text(book, reported):
    # None is what a shape without text reports, as on the desktop engines.
    shape = book.sheets[0].shapes[0]

    async def fake(self, key):
        assert key == "text"
        return reported

    with mock.patch.object(xw.pro._xlremote.Shape, "_get_shape_data", fake):
        assert asyncio.run(shape.get_text()) == reported


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shape_get_text_not_supported_off_lite(book):
    with pytest.raises(NotImplementedError, match="only supported in xlwings Studio"):
        asyncio.run(book.sheets[0].shapes[0].get_text())


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "method,relative,scale,expected",
    [
        ("scale_height", False, "scale_from_top_left", "CurrentSize"),
        ("scale_width", True, "scale_from_middle", "OriginalSize"),
    ],
)
def test_shape_scale(method, relative, scale, expected):
    book = xw.Book(json=json.loads(json.dumps(data)))
    shape = book.sheets[0].shapes[0]
    getattr(shape, method)(1.5, relative, scale)
    action = book.json()["actions"][-1]
    assert action["func"] == "scaleShape"
    assert action["args"][1] == 1.5
    assert action["args"][2] == expected
    assert action["args"][4] == method.split("_")[1]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shape_scale_updates_the_local_geometry():
    # Scaling has to be visible to a read-after-write in the same script, the
    # way the width/height setters are.
    book = xw.Book(json=json.loads(json.dumps(data)))
    shape = book.sheets[0].shapes[0]
    width, height = shape.width, shape.height

    shape.scale_width(1.5, False, "scale_from_top_left")
    shape.scale_height(2.0, False, "scale_from_top_left")
    assert shape.width == width * 1.5
    assert shape.height == height * 2.0


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shape_scale_from_original_size_leaves_geometry_alone():
    # The original size isn't something this engine knows, so that case waits
    # for the next round-trip rather than guessing.
    book = xw.Book(json=json.loads(json.dumps(data)))
    shape = book.sheets[0].shapes[0]
    width = shape.width
    shape.scale_width(1.5, True, "scale_from_top_left")
    assert shape.width == width


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shape_scale_invalid_anchor(book):
    with pytest.raises(ValueError, match="Invalid scale"):
        book.sheets[0].shapes[0].scale_height(1.5, False, "nonsense")


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shape_delete():
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    sheet.shapes[0].delete()
    assert len(sheet.shapes) == 1
    action = book.json()["actions"][-1]
    assert action["func"] == "deleteShape"
    assert action["args"] == [0]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "reported,expected",
    [
        ("Image", "picture"),
        ("GeometricShape", "auto_shape"),
        ("Group", "group"),
        ("Line", "line"),
        # no xlwings equivalent, so it passes through
        ("Unsupported", "Unsupported"),
    ],
)
def test_shape_type_uses_xlwings_names(reported, expected):
    # Office.js' ShapeType is coarser than the desktop engines', but each of
    # its members maps onto an xlwings name, so the property is portable.
    payload = json.loads(json.dumps(data))
    payload["sheets"][0]["shapes"][0]["type"] = reported
    book = xw.Book(json=payload)
    assert book.sheets[0].shapes[0].type == expected


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shape_unsupported_members(book):
    with pytest.raises(NotImplementedError, match="no way to activate"):
        book.sheets[0].shapes[0].activate()


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "item,start,length",
    [
        (slice(3, 7), 3, 4),
        (slice(None, 5), 0, 5),
        (slice(2, None), 2, None),
        (2, 2, 1),
    ],
)
def test_shape_characters_slicing(item, start, length):
    # The slice is carried as start/length, which is what getSubstring takes.
    book = xw.Book(json=json.loads(json.dumps(data)))
    characters = book.sheets[0].shapes[0].characters[item]
    characters.font.bold = True
    action = book.json()["actions"][-1]
    assert action["func"] == "setShapeFontProperty"
    assert action["args"] == [0, start, length, "bold", True]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shape_font_setter_uses_shape_action():
    # A shape's font can't use the range font action, which addresses cells.
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.sheets[0].shapes[0].font.italic = True
    action = book.json()["actions"][-1]
    assert action["func"] == "setShapeFontProperty"
    # no slice: the whole text range
    assert action["args"] == [0, None, None, "italic", True]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shape_font_and_characters_getters(book):
    shape = book.sheets[0].shapes[0]

    async def fake(self, key, start=None, length=None):
        return {
            "characters_text": "slice",
            "font": {
                "bold": True,
                "italic": False,
                "size": 12.0,
                "color": "#00ff00",
                "name": "Arial",
            },
        }[key]

    with mock.patch.object(xw.pro._xlremote.Shape, "_get_shape_data", fake):
        assert asyncio.run(shape.font.get_bold()) is True
        assert asyncio.run(shape.characters[1:4].get_text()) == "slice"
        assert asyncio.run(shape.characters[1:4].font.get_color()) == (0, 255, 0)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shape_font_getter_on_shape_without_text(book):
    # getShapeData reports null for a shape with no text; the attributes come
    # back as None rather than raising.
    shape = book.sheets[0].shapes[0]

    async def fake(self, key, start=None, length=None):
        return None

    with mock.patch.object(xw.pro._xlremote.Shape, "_get_shape_data", fake):
        assert asyncio.run(shape.font.get_bold()) is None
        assert asyncio.run(shape.font.get_color()) is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_shape_characters_sync_text_points_at_async(book):
    with pytest.raises(NotImplementedError, match=r"get_text\(\)"):
        book.sheets[0].shapes[0].characters.text


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_column_width_passes_points_through(book):
    # Points on this engine, which is what the host measures in -- no
    # conversion, so a value written is the value read back.
    book.sheets[0]["A1"].column_width = 110.5
    action = book.json()["actions"][-1]
    assert action["func"] == "setColumnWidth"
    assert action["args"] == [110.5]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("value", [-1, True, "wide", None])
def test_range_column_width_rejects_invalid(book, value):
    with pytest.raises(ValueError, match="column_width"):
        book.sheets[0]["A1"].column_width = value


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_column_width_allows_zero_and_large_values(book):
    # 0 hides the column, and points aren't capped at the 255 that bounded the
    # old character unit.
    for value in [0, 400]:
        book.sheets[0]["A1"].column_width = value
        assert book.json()["actions"][-1]["args"] == [value]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_to_png(book, monkeypatch):
    # Already worked via the rangeToPng action, unlike the other exports.
    monkeypatch.setattr("xlwings.main.PIL", None)
    book.sheets[0]["A1"].to_png("out.png")
    action = book.json()["actions"][-1]
    assert action["func"] == "rangeToPng"
    assert action["args"] == ["out.png"]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "call,match",
    [
        (lambda rng: rng.copy_picture(), "no clipboard access"),
        (lambda rng: rng.paste(), "no clipboard access"),
        (lambda rng: rng.to_pdf(), "no PDF export"),
    ],
)
def test_range_unsupported_exports(book, call, match):
    with pytest.raises(NotImplementedError, match=match):
        call(book.sheets[0]["A1"])


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_characters_not_supported(book):
    # Office.js has no character-range object for cells; only shapes have one.
    with pytest.raises(NotImplementedError, match="address a range of characters"):
        book.sheets[0]["A1"].characters


@pytest.mark.skipif(engine == "calamine", reason="calamine engine")
def test_pictures_left_top_lock_aspect_ratio(book):
    assert book.sheets[0].pictures[0].left == 50
    assert book.sheets[0].pictures[0].top == 60
    assert book.sheets[0].pictures[0].lock_aspect_ratio is True
    # the second picture is the inverse, so a getter reading the wrong
    # entry can't pass by accident
    assert book.sheets[0].pictures[1].left == 70
    assert book.sheets[0].pictures[1].top == 80
    assert book.sheets[0].pictures[1].lock_aspect_ratio is False


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "attribute,func,value",
    [
        ("left", "setPictureLeft", 123),
        ("top", "setPictureTop", 456),
        ("lock_aspect_ratio", "setPictureLockAspectRatio", False),
        ("width", "setPictureWidth", 321),
        ("height", "setPictureHeight", 654),
    ],
)
def test_pictures_geometry_setters(attribute, func, value):
    book = xw.Book(json=json.loads(json.dumps(data)))
    picture = book.sheets[0].pictures[0]
    setattr(picture, attribute, value)
    action = book.json()["actions"][-1]
    assert action["func"] == func
    assert action["args"] == [0, value]
    assert action["sheet_position"] == 0
    # written through, so a read-after-write in the same script is correct
    assert getattr(picture, attribute) == value


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pictures_add_seeds_geometry():
    # Pictures.add() seeds the new picture's api dict, so the getters work
    # before the next round-trip rather than raising KeyError.
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    picture = sheet.pictures.add(
        this_dir.parent / "sample_picture.png", name="new", left=5, top=15
    )
    assert picture.left == 5
    assert picture.top == 15
    assert picture.lock_aspect_ratio is None


@pytest.mark.skipif(engine == "calamine", reason="calamine engine")
def test_pictures_add_and_delete(book):
    sheet = book.sheets[0]
    sheet.pictures.add(this_dir.parent / "sample_picture.png", name="new")
    assert len(sheet.pictures) == 3
    assert sheet.pictures[2].name == "new"
    # assert sheet.pictures[2].impl.index == 3  # TODO: implement
    sheet.pictures["new"].delete()
    assert len(sheet.pictures) == 2


@pytest.mark.skipif(engine == "calamine", reason="calamine engine")
def test_pictures_iter(book):
    sheet = book.sheets[0]
    pic_names = []
    for pic in sheet.pictures:
        pic_names.append(pic.name)
    assert pic_names == ["mypic1", "mypic2"]


@pytest.mark.skipif(engine == "calamine", reason="calamine engine")
def test_pictures_contains(book):
    sheet = book.sheets[0]
    assert "mypic1" in sheet.pictures
    assert 1 in sheet.pictures
    assert "mypic2" in sheet.pictures
    assert 2 in sheet.pictures
    assert "no" not in sheet.pictures
    assert 3 not in sheet.pictures


@pytest.mark.skipif(engine == "calamine", reason="calamine engine")
def test_empty_pictures(book):
    assert not book.sheets[1].pictures


@pytest.mark.skipif(engine == "calamine", reason="calamine engine")
def test_picture_exists(book):
    with pytest.raises(xw.ShapeAlreadyExists):
        book.sheets[0].pictures.add(
            this_dir.parent / "sample_picture.png", name="mypic1"
        )


# Named Ranges
def test_named_range_book_scope(book):
    sheet1 = book.sheets[0]
    assert sheet1["one"].address == "$A$1"


def test_named_range_sheet_scope(book):
    sheet1 = book.sheets[0]
    assert sheet1["two"].address == "$C$7:$D$8"


@pytest.mark.skipif(engine == "excel", reason="unhandled engine error")
def test_named_range_missing(book):
    sheet1 = book.sheets[0]
    with pytest.raises(xw.NoSuchObjectError):
        sheet1["doesnt_exist"].value


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_named_range_book_change_value(book):
    sheet1 = book.sheets[0]
    assert sheet1["one"].value == "a"
    sheet1["one"].value = 1000
    assert book.json()["actions"][0]["values"] == [[1000]]
    assert book.json()["actions"][0]["sheet_position"] == 0
    assert book.json()["actions"][0]["start_row"] == 0
    assert book.json()["actions"][0]["start_column"] == 0


# Names collection
def test_names_len(book):
    assert len(book.names) == 4


def test_names_index_vs_name(book):
    assert book.names[0].name == "one"
    assert book.names["one"].name == "one"


@pytest.mark.skipif(engine == "calamine", reason="doesn't support local scope yet")
def test_name_local_scope1(book):
    assert book.names[1].name == "'Sheet 1'!two"
    assert book.names[2].name == "Sheet2!two"


@pytest.mark.skipif(engine == "calamine", reason="doesn't support local scope yet")
def test_name_local_scope2(book):
    assert book.sheets["Sheet 1"].names[0].name == "'Sheet 1'!two"
    assert book.sheets["Sheet2"].names[0].name == "Sheet2!two"


def test_name_refers_to(book):
    assert book.names[0].refers_to == "='Sheet 1'!$A$1"


def test_name_refers_to_range(book):
    assert book.names[0].refers_to_range == book.sheets[0]["A1"]
    assert book.names[1].refers_to_range == book.sheets[0]["C7:D8"]
    assert book.names[3].refers_to_range == book.sheets[1]["A1:A2"]


def test_name_contains(book):
    assert "one" in book.names


def test_names_iter(book):
    for ix, name in enumerate(book.names):
        if ix == 0:
            assert name.refers_to_range == book.sheets[0]["A1"]
        elif ix == 1:
            assert name.refers_to_range == book.sheets[0]["C7:D8"]
        elif ix == 3:
            assert name.refers_to_range == book.sheets[1]["A1:A2"]


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_range_get_name(book):
    assert book.sheets[0]["A1"].name.name == "one"
    assert book.sheets[0]["C7:D8"].name.name == "'Sheet 1'!two"
    assert book.sheets[1]["A1:A2"].name.name == "two"
    assert book.sheets[0]["X1"].name is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_set_name(book):
    book.sheets[0]["A1:C3"].name = "mytestrange"
    assert json.dumps(book.json()["actions"][0]["func"]) == '"setRangeName"'
    assert json.dumps(book.json()["actions"][0]["args"][0]) == '"mytestrange"'


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_book_names_add(book):
    book.names.add("test1", "='Sheet 1'!$A$1:$B$3")
    assert book.json()["actions"][0]["func"] == "namesAdd"
    assert book.json()["actions"][0]["args"] == ["test1", "='Sheet 1'!$A$1:$B$3"]
    assert book.json()["actions"][0]["sheet_position"] is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_names_add(book):
    book.sheets[0].names.add("test1", "='Sheet 1'!$A$1:$B$3")
    assert book.json()["actions"][0]["func"] == "namesAdd"
    assert book.json()["actions"][0]["args"] == ["test1", "='Sheet 1'!$A$1:$B$3"]
    assert book.json()["actions"][0]["sheet_position"] == 0


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_names_add_and_delete_update_the_collection():
    # A name added mid-script has to be visible to `in` and len() straight
    # away, and gone again after delete() -- not only after the next
    # round-trip refreshes the payload.
    book = xw.Book(json=json.loads(json.dumps(data)))
    before = len(book.names)

    name = book.names.add("Added", f"={book.sheets[0].name}!$A$1")
    assert "Added" in book.names
    assert len(book.names) == before + 1

    name.delete()
    assert "Added" not in book.names
    assert len(book.names) == before


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_names_add_and_delete_update_the_collection():
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    before = len(sheet.names)

    name = sheet.names.add("SheetAdded", f"={sheet.name}!$B$2")
    assert len(sheet.names) == before + 1

    name.delete()
    assert len(sheet.names) == before


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_names_add_seeds_scope_so_the_name_is_usable():
    # A name added mid-script has to be usable straight away: delete() and the
    # refers_to setter both read the scope keys, which add() didn't seed.
    book = xw.Book(json=json.loads(json.dumps(data)))

    book_scoped = book.names.add("BookScoped", f"={book.sheets[0].name}!$A$1")
    book_scoped.refers_to = f"={book.sheets[0].name}!$B$2"
    assert book.json()["actions"][-1]["args"][1:3] == [True, None]
    book_scoped.delete()
    assert book.json()["actions"][-1]["func"] == "nameDelete"

    sheet = book.sheets[0]
    sheet_scoped = sheet.names.add("SheetScoped", f"={sheet.name}!$C$3")
    sheet_scoped.refers_to = f"={sheet.name}!$D$4"
    # sheet-scoped names carry their scope index, which nameDelete needs too
    assert book.json()["actions"][-1]["args"][1:3] == [False, sheet.index - 1]
    sheet_scoped.delete()
    assert book.json()["actions"][-1]["func"] == "nameDelete"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_name_refers_to_setter():
    book = xw.Book(json=json.loads(json.dumps(data)))
    name = book.names[0]
    assert name.api["book_scope"] is True
    name.refers_to = "=Sheet2!$C$3"
    action = book.json()["actions"][-1]
    assert action["func"] == "setNameRefersTo"
    assert action["args"] == [name.api["name"], True, None, "=Sheet2!$C$3"]
    # The setter preserves the definition and updates resolved coordinates.
    # Check both the getter and refers_to_range.
    assert name.refers_to == "=Sheet2!$C$3"
    assert name.refers_to_range.sheet.name == "Sheet2"
    assert name.refers_to_range.address == "$C$3"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_name_refers_to_setter_sheet_scope():
    book = xw.Book(json=json.loads(json.dumps(data)))
    name = next(n for n in book.names if not n.api["book_scope"])
    name.refers_to = "=Sheet2!$D$4"
    action = book.json()["actions"][-1]
    assert action["func"] == "setNameRefersTo"
    # sheet-scoped names carry their scope index, as nameDelete does
    assert action["args"][1] is False
    assert action["args"][2] == name.api["scope_sheet_index"]
    assert action["args"][3] == "=Sheet2!$D$4"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_name_refers_to_setter_unknown_sheet(book):
    with pytest.raises(ValueError, match="doesn't exist"):
        book.names[0].refers_to = "=NoSuchSheet!$A$1"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("sheet_scope", [False, True])
@pytest.mark.parametrize(
    "formula",
    [
        "=LAMBDA(value,value*2)",
        "=LAMBDA(value,value+'Sheet 1'!$A$1)",
        "=42",
        '="hello!world"',
        "=SUM(Sheet2!$A$1:$A$3)",
        "=-Sheet2!$A$1",
        "=#REF!",
        "=('Sheet 1'!$A$1,Sheet2!$B$2)",
    ],
)
def test_named_formula_add_and_reload(sheet_scope, formula):
    book = xw.Book(json=json.loads(json.dumps(data)))
    parent = book.sheets[0] if sheet_scope else book
    before = len(parent.names)
    name = parent.names.add("FormulaDemo", formula)
    assert len(parent.names) == before + 1
    assert name.refers_to == formula
    assert name.api["sheet_index"] is None
    assert name.api["address"] is None
    with pytest.raises(ValueError, match="does not refer to a single range"):
        name.refers_to_range
    action = book.json()["actions"][-1]
    assert action["func"] == "namesAdd"
    assert action["args"] == ["FormulaDemo", formula]
    assert action["sheet_position"] == (0 if sheet_scope else None)

    # Simulate the next workbook snapshot with the new payload schema.
    snapshot = json.loads(json.dumps(book.impl.api))
    reloaded = xw.Book(json=snapshot)
    parent = reloaded.sheets[0] if sheet_scope else reloaded
    name = next(n for n in parent.names if n.api["name"] == "FormulaDemo")
    assert name.refers_to == formula


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("sheet_scope", [False, True])
def test_named_formula_lifecycle(sheet_scope):
    reloaded = xw.Book(json=json.loads(json.dumps(data)))
    parent = reloaded.sheets[0] if sheet_scope else reloaded
    before = len(parent.names)
    name = parent.names.add("FormulaDemo", "=LAMBDA(value,value*2)")
    name.refers_to = "=Sheet2!$C$3"
    assert name.refers_to_range == reloaded.sheets[1]["C3"]
    name.refers_to = "=LAMBDA(value,value*3)"
    assert name.refers_to == "=LAMBDA(value,value*3)"
    with pytest.raises(ValueError, match="does not refer to a single range"):
        name.refers_to_range
    assert reloaded.json()["actions"][-1]["args"] == [
        "FormulaDemo",
        not sheet_scope,
        0 if sheet_scope else None,
        "=LAMBDA(value,value*3)",
    ]
    name.delete()
    assert len(parent.names) == before
    assert all(n.api["name"] != "FormulaDemo" for n in reloaded.names)
    action = reloaded.json()["actions"][-1]
    assert action["func"] == "nameDelete"
    assert action["args"][1] == "=LAMBDA(value,value*3)"
    assert action["args"][4:] == [not sheet_scope, 0 if sheet_scope else None]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_named_reference_preserves_formula_and_resolved_coordinates():
    snapshot = json.loads(json.dumps(data))
    snapshot["names"][0]["refers_to"] = "=OFFSET('Sheet 1'!$A$1,0,0)"
    book = xw.Book(json=snapshot)
    assert book.names[0].refers_to == "=OFFSET('Sheet 1'!$A$1,0,0)"
    assert book.names[0].refers_to_range == book.sheets[0]["A1"]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_name_reference_with_escaped_sheet_name():
    snapshot = json.loads(json.dumps(data))
    snapshot["sheets"][0]["name"] = "Sales'24!"
    book = xw.Book(json=snapshot)
    name = book.names.add("Escaped", "='Sales''24!'!$A$1:$B$2")
    assert name.refers_to == "='Sales''24!'!$A$1:$B$2"
    assert name.refers_to_range == book.sheets[0]["A1:B2"]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "formula",
    ["=LAMBDA(value,value*2)", "=42", "=(Sheet2!$A$1,Sheet2!$C$3)", "=Sheet2!$Z$10"],
)
def test_name_equality_without_resolving_a_range(formula):
    book = xw.Book(json=json.loads(json.dumps(data)))
    name = book.names.add("EqualityDemo", formula)
    assert name == book.names["EqualityDemo"]
    assert name != book.names.add("DifferentName", formula)
    assert name != "EqualityDemo"
    changed = xw.Book(json=json.loads(json.dumps(book.impl.api)))
    changed.names["EqualityDemo"].refers_to = "=43"
    assert name != changed.names["EqualityDemo"]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("sheet_scope", [False, True])
@pytest.mark.parametrize("sheet_index,address", [(None, None), (None, "A1"), (0, None)])
def test_legacy_name_without_coordinates_can_be_read_and_deleted(
    sheet_scope, sheet_index, address
):
    snapshot = json.loads(json.dumps(data))
    snapshot["names"] = [
        {
            "name": "LegacyAreas",
            "sheet_index": sheet_index,
            "address": address,
            "book_scope": not sheet_scope,
            "scope_sheet_name": "Sheet 1" if sheet_scope else None,
            "scope_sheet_index": 0 if sheet_scope else None,
        }
    ]
    book = xw.Book(json=snapshot)
    parent = book.sheets[0] if sheet_scope else book
    name = parent.names[0]
    assert name.refers_to is None
    assert "LegacyAreas" in repr(name)
    with pytest.raises(ValueError, match="does not refer to a single range"):
        name.refers_to_range
    name.delete()
    assert len(parent.names) == 0
    assert len(book.names) == 0
    action = book.json()["actions"][-1]
    assert action["func"] == "nameDelete"
    assert action["args"][1] is None
    assert action["args"][2:] == [
        "LegacyAreas",
        sheet_index,
        not sheet_scope,
        0 if sheet_scope else None,
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("sheet_scope", [False, True])
@pytest.mark.parametrize("operation", ["add", "set"])
def test_lowercase_named_reference_resolves_range_name(sheet_scope, operation):
    book = xw.Book(json=json.loads(json.dumps(data)))
    parent = book.sheets[0] if sheet_scope else book
    definition = "=Sheet2!$z$10:$aa$12"
    name = parent.names.add("Lowercase", definition if operation == "add" else "=42")
    if operation == "set":
        name.refers_to = definition
    assert name.refers_to == definition
    assert name.refers_to_range == book.sheets["Sheet2"]["Z10:AA12"]
    assert book.sheets["Sheet2"]["Z10:AA12"].name.name == name.name


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("sheet_scope", [False, True])
def test_names_add_rejects_unknown_sheet_without_queuing_action(sheet_scope):
    book = xw.Book(json=json.loads(json.dumps(data)))
    parent = book.sheets[0] if sheet_scope else book
    before = len(book.names)
    with pytest.raises(ValueError, match="Sheet 'NoSuchSheet' doesn't exist"):
        parent.names.add("Typo", "=NoSuchSheet!$A$1")
    assert len(book.names) == before
    assert book.json()["actions"] == []
    # Formula syntax remains Excel's responsibility, even with sheet references.
    name = parent.names.add("Deferred", "=SUM(NoSuchSheet!$A$1:$A$3)")
    assert name.refers_to == "=SUM(NoSuchSheet!$A$1:$A$3)"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("scope", ["book", "renamed", "other"])
@pytest.mark.parametrize(
    "formula,expected",
    [
        ("=Sheet2!$A$1", "='Sales''26'!$A$1"),
        ("='Sheet2'!$A$1", "='Sales''26'!$A$1"),
        ("=sheet2!a1", "='Sales''26'!a1"),
        (
            "=LAMBDA(v,v+Sheet2!A1+OtherSheet2!A1)",
            "=LAMBDA(v,v+'Sales''26'!A1+OtherSheet2!A1)",
        ),
        (
            '=IF(Sheet2!A1="Sheet2!A1",INDIRECT("Sheet2!A1"),"a ""Sheet2!"" b")',
            '=IF(\'Sales\'\'26\'!A1="Sheet2!A1",INDIRECT("Sheet2!A1"),"a ""Sheet2!"" b")',
        ),
        (
            "=SUM('[Budget.xlsx]Sheet2'!A1,[Budget.xlsx]Sheet2!A1,Sheet2!A1)",
            "=SUM('[Budget.xlsx]Sheet2'!A1,[Budget.xlsx]Sheet2!A1,'Sales''26'!A1)",
        ),
        (
            "=SUM(Table1[Sheet2!x],Table1[[#Headers],[Sheet2!x]],Sheet2!A1)",
            "=SUM(Table1[Sheet2!x],Table1[[#Headers],[Sheet2!x]],'Sales''26'!A1)",
        ),
        (
            "=SUM(Sheet2:Last!A1,First:Sheet2!A1,'Sheet2:Last'!A1)",
            "=SUM('Sales''26:Last'!A1,'First:Sales''26'!A1,'Sales''26:Last'!A1)",
        ),
        ("=42", "=42"),
    ],
)
def test_named_formula_tracks_sheet_rename(scope, formula, expected):
    snapshot = json.loads(json.dumps(data))
    snapshot["names"] = []
    book = xw.Book(json=snapshot)
    sheet = book.sheets["Sheet2"]
    parent = {"book": book, "renamed": sheet, "other": book.sheets[0]}[scope]
    name = parent.names.add("RenameDemo", formula)
    previous_actions = len(book.json()["actions"])
    sheet.name = "Sales'26"
    assert name.refers_to == expected
    assert len(book.json()["actions"]) == previous_actions + 1
    assert book.json()["actions"][-1]["func"] == "setSheetName"
    if scope == "renamed":
        assert name.name == "'Sales''26'!RenameDemo"
        assert sheet.names[name.name].refers_to == expected
    else:
        assert name.name == (
            "RenameDemo" if scope == "book" else "'Sheet 1'!RenameDemo"
        )


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("sheet_scope", [False, True])
def test_renamed_name_can_be_updated_and_deleted(sheet_scope):
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    parent = sheet if sheet_scope else book
    name = parent.names.add("RenamedLifecycle", "='Sheet 1'!$Z$10")
    sheet.name = "Sales'26"
    name.refers_to = "='Sales''26'!$Z$11"
    assert name.refers_to_range == sheet["Z11"]
    name.delete()
    assert all(n.api["name"] != "RenamedLifecycle" for n in book.names)
    assert book.json()["actions"][-1]["args"] == [
        "'Sales''26'!RenamedLifecycle" if sheet_scope else "RenamedLifecycle",
        "='Sales''26'!$Z$11",
        "RenamedLifecycle",
        0,
        not sheet_scope,
        0 if sheet_scope else None,
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("with_definition", [False, True])
def test_named_reference_tracks_repeated_sheet_renames(with_definition):
    snapshot = json.loads(json.dumps(data))
    snapshot["names"] = [snapshot["names"][0]]
    if with_definition:
        snapshot["names"][0]["refers_to"] = "='Sheet 1'!$A$1"
    book = xw.Book(json=snapshot)
    name = book.names[0]
    sheet = book.sheets[0]
    for new_name, definition in [
        ("Sales'24!", "='Sales''24!'!$A$1"),
        ("日本", "=日本!$A$1"),
        ("Final", "=Final!$A$1"),
    ]:
        sheet.name = new_name
        assert name.refers_to == definition
        assert name.refers_to_range == sheet["A1"]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_prefixed_sheet_scope_name_tracks_sheet_rename():
    snapshot = json.loads(json.dumps(data))
    snapshot["names"] = [snapshot["names"][1]]
    snapshot["names"][0]["name"] = "'Sheet 1'!two"
    book = xw.Book(json=snapshot)
    name = book.names[0]
    book.sheets[0].name = "Sales'24"
    assert name.name == "'Sales''24'!two"
    assert book.sheets[0].names[name.name].refers_to == "='Sales''24'!$C$7:$D$8"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("sheet_scope", [False, True])
@pytest.mark.parametrize("formula", ["=LAMBDA(v,v*2)", "=42", "=(Sheet2!A1,Sheet2!C3)"])
def test_range_of_formula_name_reports_non_range(sheet_scope, formula):
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    parent = sheet if sheet_scope else book
    parent.names.add("F", formula)
    with pytest.raises(ValueError, match="does not refer to a single range"):
        sheet.range("F")


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_name_respects_scope_and_resolved_sheet():
    book = xw.Book(json=json.loads(json.dumps(data)))
    first, second = book.sheets[0], book.sheets[1]
    book.names.add("ScopedDemo", "=42")
    first.names.add("ScopedDemo", "=Sheet2!$Z$10")
    assert first.range("ScopedDemo") == second["Z10"]
    with pytest.raises(ValueError, match="does not refer to a single range"):
        second.range("ScopedDemo")
    first.names.add("OnlyLocal", "=42")
    with pytest.raises(xw.NoSuchObjectError, match="doesn't exist"):
        second.range("OnlyLocal")


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("sheet_scope", [False, True])
def test_name_collection_filters_internal_names_from_native_payload(sheet_scope):
    snapshot = json.loads(json.dumps(data))
    snapshot["names"] = []
    book = xw.Book(json=snapshot)
    parent = book.sheets[0] if sheet_scope else book
    internal = parent.names.add("_xlfn.LAMBDA", "=#NAME?")
    parent.names.add("_xlpm.value", "=#NAME?")
    user = parent.names.add("DOUBLE_VALUE", "=LAMBDA(value,value*2)")
    user.api["visible"] = False
    assert len(parent.names) == len(book.names) == 1
    assert parent.names[0].name == user.name
    assert parent.names(1).refers_to == user.refers_to
    assert list(parent.names) == [user]
    assert "_xlfn.LAMBDA" not in parent.names
    assert internal.name not in parent.names
    with pytest.raises(KeyError):
        parent.names[internal.name]
    # Filtering must not remove entries from the transport snapshot.
    assert len(book.impl.api["names"]) == 3
    del parent.names[0]
    assert len(parent.names) == 0
    assert len(book.impl.api["names"]) == 2


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_name_name_setter_not_supported(book):
    # Excel.NamedItem.name is read-only in Office.js.
    with pytest.raises(NotImplementedError, match="is read-only"):
        book.names[0].name = "newname"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_name_delete(book):
    book.names[0].delete()
    assert book.json()["actions"][0]["func"] == "nameDelete"
    assert book.json()["actions"][0]["args"] == [
        "one",
        "='Sheet 1'!$A$1",
        "one",
        0,
        True,
        None,
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_delete(book):
    book.sheets[0]["A1:B2"].delete("up")
    assert book.json()["actions"][0]["func"] == "rangeDelete"
    assert book.json()["actions"][0]["args"] == ["up"]


# Tables
@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_table_names(book):
    assert book.sheets[0].tables[0].name == "Table1"
    assert book.sheets[0].tables[1].name == "Table2"


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_table_range(book):
    assert book.sheets[0].tables[0].range == book.sheets[0]["A10:B11"]
    assert book.sheets[0].tables[1].range == book.sheets[0]["A15:C17"]


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_table_header_row_range(book):
    assert book.sheets[0].tables[0].header_row_range == book.sheets[0]["A10:B10"]
    assert book.sheets[0].tables[1].header_row_range is None


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_table_totals_row_range(book):
    assert book.sheets[0].tables[0].totals_row_range is None
    assert book.sheets[0].tables[1].totals_row_range == book.sheets[0]["A17:C17"]


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_table_show_headers(book):
    assert book.sheets[0].tables[0].show_headers is True
    assert book.sheets[0].tables[1].show_headers is False


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_table_show_totals(book):
    assert book.sheets[0].tables[0].show_totals is False
    assert book.sheets[0].tables[1].show_totals is True


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_table_table_style(book):
    assert book.sheets[0].tables[0].table_style == "TableStyleMedium2"
    assert book.sheets[0].tables[1].table_style == "TableStyleLight1"


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_table_data_body_range(book):
    assert book.sheets[0].tables[0].data_body_range == book.sheets[0]["A11:B11"]
    assert book.sheets[0].tables[1].data_body_range == book.sheets[0]["A15:C16"]


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_table_parent(book):
    assert book.sheets[0].tables[0].parent == book.sheets[0]
    assert book.sheets[0].tables[1].parent == book.sheets[0]


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_table_show_autofilter(book):
    assert book.sheets[0].tables[0].show_autofilter is True
    assert book.sheets[0].tables[1].show_autofilter is False


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_table_get_values(book):
    assert book.sheets[0].tables[0].range.value == [["Column1", "Column2"], [1.1, 2.2]]


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_range_with_table_name(book):
    assert book.sheets[0]["Table1"].value == [1.1, 2.2]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_tables_add(book):
    sheet1 = book.sheets[0]
    sheet1.tables.add(sheet1["A1:B2"], name="Table1")
    assert book.json() == {
        "actions": [
            {
                "func": "addTable",
                "args": ["$A$1:$B$2", True, "TableStyleMedium2", "Table1"],
                "values": None,
                "sheet_position": 0,
                "start_row": None,
                "start_column": None,
                "row_count": None,
                "column_count": None,
            },
        ]
    }


@pytest.mark.skipif(not pd, reason="requires pandas")
@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_tables_update(book):
    sheet1 = book.sheets[0]
    sheet1.tables[0].update(pd.DataFrame({"A": [1, 2], "B": [3, 4]}))
    assert book.json() == {
        "actions": [
            {
                "func": "resizeTable",
                "args": [0, "$A$10:$C$12"],
                "values": None,
                "sheet_position": 0,
                "start_row": None,
                "start_column": None,
                "row_count": None,
                "column_count": None,
            },
            {
                "func": "setValues",
                "args": [None],
                "values": [[" ", "A", "B"]],
                "sheet_position": 0,
                "start_row": 9,
                "start_column": 0,
                "row_count": 1,
                "column_count": 3,
            },
            {
                "func": "setValues",
                "args": [None],
                "values": [[0, 1, 3], [1, 2, 4]],
                "sheet_position": 0,
                "start_row": 10,
                "start_column": 0,
                "row_count": 2,
                "column_count": 3,
            },
        ]
    }


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_tables_resize(book):
    sheet1 = book.sheets[0]
    sheet1.tables[0].resize(sheet1["A10:C12"])
    assert book.json() == {
        "actions": [
            {
                "func": "resizeTable",
                "args": [0, "$A$10:$C$12"],
                "values": None,
                "sheet_position": 0,
                "start_row": None,
                "start_column": None,
                "row_count": None,
                "column_count": None,
            },
        ]
    }


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_table_set_name(book):
    sheet1 = book.sheets[0]
    sheet1.tables[0].name = "NewName"
    assert book.json() == {
        "actions": [
            {
                "func": "setTableName",
                "args": [0, "NewName"],
                "values": None,
                "sheet_position": 0,
                "start_row": None,
                "start_column": None,
                "row_count": None,
                "column_count": None,
            },
        ]
    }


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_table_set_show_autofilter(book):
    sheet1 = book.sheets[0]
    sheet1.tables[0].show_autofilter = False
    assert book.json() == {
        "actions": [
            {
                "func": "showAutofilterTable",
                "args": [0, False],
                "values": None,
                "sheet_position": 0,
                "start_row": None,
                "start_column": None,
                "row_count": None,
                "column_count": None,
            },
        ]
    }


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_table_set_show_headers(book):
    sheet1 = book.sheets[0]
    sheet1.tables[0].show_headers = False
    assert book.json() == {
        "actions": [
            {
                "func": "showHeadersTable",
                "args": [0, False],
                "values": None,
                "sheet_position": 0,
                "start_row": None,
                "start_column": None,
                "row_count": None,
                "column_count": None,
            },
        ]
    }


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_table_set_show_totals(book):
    sheet1 = book.sheets[0]
    sheet1.tables[0].show_totals = True
    assert book.json() == {
        "actions": [
            {
                "func": "showTotalsTable",
                "args": [0, True],
                "values": None,
                "sheet_position": 0,
                "start_row": None,
                "start_column": None,
                "row_count": None,
                "column_count": None,
            },
        ]
    }


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "attribute",
    ["cut_copy_mode", "enable_events", "interactive", "status_bar"],
)
def test_app_unsupported_read_write(book, attribute):
    # Excel.Application has no equivalent, so both accessors raise with the
    # reason rather than a bare NotImplementedError.
    with pytest.raises(NotImplementedError, match="not supported on this engine"):
        getattr(book.app, attribute)
    with pytest.raises(NotImplementedError, match="not supported on this engine"):
        setattr(book.app, attribute, True)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("attribute", ["path", "startup_path", "version"])
def test_app_unsupported_read_only(book, attribute):
    with pytest.raises(NotImplementedError, match="not supported on this engine"):
        getattr(book.app, attribute)
    # read-only in the public API, so assigning raises AttributeError here too
    with pytest.raises(AttributeError):
        setattr(book.app, attribute, "x")


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_app_quit_not_supported(book):
    with pytest.raises(NotImplementedError, match="can't close the Excel"):
        book.app.quit()


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "axis,expected",
    [
        ("rows", ["rows"]),
        ("r", ["rows"]),
        ("columns", ["columns"]),
        ("c", ["columns"]),
        (None, ["columns", "rows"]),
    ],
)
def test_sheet_autofit(axis, expected):
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.sheets[0].autofit(axis)
    actions = book.json()["actions"]
    assert [a["func"] for a in actions] == ["setSheetAutofit"] * len(expected)
    assert [a["args"][0] for a in actions] == expected
    assert all(a["sheet_position"] == 0 for a in actions)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_autofit_invalid_axis(book):
    with pytest.raises(ValueError, match="Invalid axis"):
        book.sheets[0].autofit("diagonal")


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_select():
    # Office.js has no separate select; selecting a sheet activates it.
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.sheets[1].select()
    actions = book.json()["actions"]
    assert actions[-1]["func"] == "activateSheet"
    assert book.sheets.active.name == book.sheets[1].name


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_to_html_not_supported(book):
    with pytest.raises(NotImplementedError, match="has no HTML export"):
        book.sheets[0].to_html()


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_copy():
    # The public copy() finds the new sheet by diffing names before/after, so
    # the local api list has to gain it synchronously.
    book = xw.Book(json=json.loads(json.dumps(data)))
    names_before = [sheet.name for sheet in book.sheets]
    copied = book.sheets[0].copy()
    assert copied.name == f"{names_before[0]} (2)"
    assert [sheet.name for sheet in book.sheets] == names_before + [copied.name]
    action = book.json()["actions"][-1]
    assert action["func"] == "copySheet"
    assert action["args"] == ["After", len(names_before) - 1, copied.name]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_copy_before_and_name():
    book = xw.Book(json=json.loads(json.dumps(data)))
    copied = book.sheets[0].copy(before=book.sheets[0], name="mycopy")
    assert copied.name == "mycopy"
    assert [sheet.name for sheet in book.sheets][0] == "mycopy"
    funcs = [a["func"] for a in book.json()["actions"]]
    # copied, then renamed to the requested name by the public method
    assert funcs[-2:] == ["copySheet", "setSheetName"]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_copy_before_an_earlier_sheet_targets_the_source():
    # The copy is inserted locally, shifting the source; the queued action
    # must still point at the source's original position.
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.sheets[1].copy(before=book.sheets[0], name="mycopy")
    copy_action, rename_action = book.json()["actions"][-2:]
    assert copy_action["func"] == "copySheet"
    assert copy_action["sheet_position"] == 1
    assert copy_action["args"][:2] == ["Before", 0]
    assert rename_action["func"] == "setSheetName"
    assert rename_action["sheet_position"] == 0


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_copy_increments_suffix():
    payload = json.loads(json.dumps(data))
    first = payload["sheets"][0]["name"]
    payload["sheets"].append(dict(payload["sheets"][0], name=f"{first} (2)"))
    book = xw.Book(json=payload)
    copied = book.sheets[0].copy()
    assert copied.name == f"{first} (3)"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_copy_to_other_book_not_supported():
    book = xw.Book(json=json.loads(json.dumps(data)))
    other = xw.Book(json=json.loads(json.dumps(data)))
    with pytest.raises(NotImplementedError, match="different book"):
        book.sheets[0].copy(after=other.sheets[0])


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_move_before_updates_local_snapshot_and_metadata():
    book = xw.Book(json=json.loads(json.dumps(data)))
    moved = book.sheets[2]
    name_positions_before = [
        (name.get("sheet_index"), name.get("scope_sheet_index"))
        for name in book.impl.api["names"]
    ]

    moved.move(before=book.sheets[0])

    assert [sheet.name for sheet in book.sheets] == ["Sheet3", "Sheet 1", "Sheet2"]
    assert moved.index == 1
    assert book.sheets.active.name == "Sheet 1"
    remapped = {0: 1, 1: 2, 2: 0}
    assert [
        (name.get("sheet_index"), name.get("scope_sheet_index"))
        for name in book.impl.api["names"]
    ] == [
        (
            remapped.get(sheet_index, sheet_index),
            remapped.get(scope_sheet_index, scope_sheet_index),
        )
        for sheet_index, scope_sheet_index in name_positions_before
    ]
    action = book.json()["actions"][-1]
    assert action["func"] == "setSheetPosition"
    assert action["sheet_position"] == 2
    assert action["args"] == [0]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_move_after_uses_final_zero_based_position():
    book = xw.Book(json=json.loads(json.dumps(data)))
    moved = book.sheets[0]

    moved.move(after=book.sheets[2])

    assert [sheet.name for sheet in book.sheets] == ["Sheet2", "Sheet3", "Sheet 1"]
    assert moved.index == 3
    action = book.json()["actions"][-1]
    assert action["sheet_position"] == 0
    assert action["args"] == [2]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_sheet_move_rejects_invalid_targets():
    book = xw.Book(json=json.loads(json.dumps(data)))
    other_data = json.loads(json.dumps(data))
    other_data["book"]["name"] = "other.xlsm"
    other = xw.Book(json=other_data)
    sheet = book.sheets[0]

    with pytest.raises(ValueError, match="exactly one"):
        sheet.move()
    with pytest.raises(ValueError, match="exactly one"):
        sheet.move(before=book.sheets[1], after=book.sheets[2])
    with pytest.raises(ValueError, match="relative to itself"):
        sheet.move(after=sheet)
    with pytest.raises(ValueError, match="same book"):
        sheet.move(after=other.sheets[0])


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_book_save():
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.save()
    actions = book.json()["actions"]
    assert actions[-1]["func"] == "save"
    assert actions[-1]["args"] == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_book_save_path_not_supported(book):
    # Office.js has no SaveAs, so a path must raise rather than silently
    # saving in place somewhere else.
    with pytest.raises(NotImplementedError, match="can only save the book in place"):
        book.save("/tmp/somewhere.xlsx")


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_book_save_password_not_supported(book):
    with pytest.raises(NotImplementedError, match="password"):
        book.save(password="secret")


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_book_to_pdf_not_supported(book):
    with pytest.raises(NotImplementedError, match="has no PDF export"):
        book.to_pdf()


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_app_calculation_get():
    book = xw.Book(json=json.loads(json.dumps(data)))
    assert book.app.calculation == "automatic"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "value,js_value",
    [
        ("automatic", "Automatic"),
        ("manual", "Manual"),
        ("semiautomatic", "AutomaticExceptTables"),
    ],
)
def test_app_calculation_set(value, js_value):
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.app.calculation = value
    actions = book.app.impl.books.active.json()["actions"]
    assert actions[-1]["func"] == "setCalculation"
    assert actions[-1]["args"] == [js_value]
    # written through, so a read-after-write in the same script is correct
    assert book.app.calculation == value


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_app_calculation_set_invalid():
    book = xw.Book(json=json.loads(json.dumps(data)))
    with pytest.raises(ValueError, match="Invalid calculation mode"):
        book.app.calculation = "nonsense"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_app_calculation_get_missing_from_payload():
    # Clients that predate the payload field get a pointed error rather than a
    # KeyError.
    payload = json.loads(json.dumps(data))
    del payload["book"]["calculation"]
    book = xw.Book(json=payload)
    with pytest.raises(NotImplementedError, match="newer version"):
        book.app.calculation


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_app_screen_updating():
    # Office.js can only suspend until its next sync, so the setter queues an
    # action either way and the getter raises.
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.app.screen_updating = False
    actions = book.app.impl.books.active.json()["actions"]
    assert actions[-1]["func"] == "setScreenUpdating"
    assert actions[-1]["args"] == [False]

    book.app.screen_updating = True
    actions = book.app.impl.books.active.json()["actions"]
    assert actions[-1]["args"] == [True]

    with pytest.raises(NotImplementedError, match="suspend screen updating"):
        book.app.screen_updating


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_app_calculate():
    # App queues onto books.active (the convention alert() and selection use),
    # and the App is process-global here, so other tests creating books move
    # books.active. Assert on the App's own active book rather than on a
    # specific one.
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.app.calculate()
    actions = book.app.impl.books.active.json()["actions"]
    assert actions[-1]["func"] == "calculate"
    assert actions[-1]["args"] == []
    assert actions[-1]["sheet_position"] is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_table_insert_row_range_not_supported(book):
    # Office.js has no InsertRowRange equivalent. Returning None would be
    # indistinguishable from the documented "table isn't empty" answer, so
    # this raises rather than answering wrongly.
    with pytest.raises(NotImplementedError, match="has no equivalent"):
        book.sheets[0].tables[0].insert_row_range


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_table_display_name_aliases_name():
    # Office.js' Excel.Table only has `name`, so display_name aliases it --
    # keeping scripts that use display_name portable across backends.
    book = xw.Book(json=json.loads(json.dumps(data)))
    table = book.sheets[0].tables[0]
    # not hardcoded: an earlier test renames this table, and Table.name writes
    # through to the module-level `data` dict that the fixture book wraps
    assert table.display_name == table.name

    table.display_name = "myname"
    assert table.display_name == "myname"
    assert table.name == "myname"
    # emits the same action as setting name
    assert book.json()["actions"][0]["func"] == "setTableName"
    assert book.json()["actions"][0]["args"] == [0, "myname"]


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_table_show_table_style_flags(book):
    table1 = book.sheets[0].tables[0]
    table2 = book.sheets[0].tables[1]
    assert table1.show_table_style_first_column is True
    assert table1.show_table_style_last_column is False
    assert table1.show_table_style_row_stripes is True
    assert table1.show_table_style_column_stripes is False
    # Table2 is the inverse of Table1, so a getter reading the wrong field
    # can't pass by accident.
    assert table2.show_table_style_first_column is False
    assert table2.show_table_style_last_column is True
    assert table2.show_table_style_row_stripes is False
    assert table2.show_table_style_column_stripes is True


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "attribute,func,value",
    [
        ("show_table_style_first_column", "showTableStyleFirstColumn", False),
        ("show_table_style_last_column", "showTableStyleLastColumn", True),
        ("show_table_style_row_stripes", "showTableStyleRowStripes", False),
        ("show_table_style_column_stripes", "showTableStyleColumnStripes", True),
    ],
)
def test_table_set_show_table_style_flags(book, attribute, func, value):
    table = book.sheets[0].tables[0]
    setattr(table, attribute, value)
    assert book.json() == {
        "actions": [
            {
                "func": func,
                "args": [0, value],
                "values": None,
                "sheet_position": 0,
                "start_row": None,
                "start_column": None,
                "row_count": None,
                "column_count": None,
            },
        ]
    }
    # written through, so a read-after-write in the same script is correct
    assert getattr(table, attribute) is value


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_tables_add_seeds_the_requested_values():
    # A table added mid-script has to read back as what the caller asked for,
    # not as placeholders: name was hardcoded to "" here, so table.name and
    # display_name came back empty until the next round-trip.
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    table = sheet.tables.add(
        source=sheet["A1:B2"], name="MyTable", table_style_name="TableStyleLight1"
    )
    assert table.name == "MyTable"
    assert table.display_name == "MyTable"
    assert table.range.address == "$A$1:$B$2"
    assert table.table_style == "TableStyleLight1"
    assert table.show_headers is True


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_tables_add_without_a_name_leaves_it_empty():
    # Excel assigns the name in that case, so there's nothing to seed until
    # the payload refreshes.
    book = xw.Book(json=json.loads(json.dumps(data)))
    sheet = book.sheets[0]
    assert sheet.tables.add(source=sheet["A1:B2"]).name == ""


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_table_add_seeds_show_table_style_flags():
    # Tables.add() seeds the flags with Excel's defaults, so the getters work
    # before the next round-trip rather than raising KeyError.
    book = xw.Book(json=json.loads(json.dumps(data)))
    table = book.sheets[0].tables.add(source=book.sheets[0]["A1:B2"])
    assert table.show_table_style_first_column is False
    assert table.show_table_style_last_column is False
    assert table.show_table_style_row_stripes is True
    assert table.show_table_style_column_stripes is False
    assert table.show_autofilter is True


# Lazy loading: these methods are only supported in xlwings Studio
# and should raise NotImplementedError on all other platforms/engines.


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "getter",
    [
        "get_formula_array",
        "get_number_format",
        "get_color",
        "get_wrap_text",
        "get_column_width",
        "get_row_height",
        "get_left",
        "get_top",
        "get_width",
        "get_height",
        "get_current_region",
        "get_expanded_range",
        "get_merge_area",
        "get_merge_cells",
        "get_table",
        "get_hyperlink",
    ],
)
def test_range_async_getters_not_supported(book, getter):
    # xlwings Studio-only, like get_value()/get_formula().
    with pytest.raises(NotImplementedError):
        asyncio.run(getattr(book.sheets[0].range("A1"), getter)())


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "prop,hint",
    [
        ("color", "get_color()"),
        ("column_width", "get_column_width()"),
        ("row_height", "get_row_height()"),
        ("wrap_text", "get_wrap_text()"),
        ("formula_array", "get_formula_array()"),
        ("number_format", "get_number_format()"),
        ("left", "get_left()"),
        ("top", "get_top()"),
        ("width", "get_width()"),
        ("height", "get_height()"),
        ("current_region", "get_current_region()"),
        ("merge_area", "get_merge_area()"),
        ("merge_cells", "get_merge_cells()"),
        ("table", "get_table()"),
    ],
)
def test_range_sync_getters_point_at_async(book, prop, hint):
    # The sync properties raise, but name the async method to use instead.
    with pytest.raises(NotImplementedError, match=re.escape(hint)):
        getattr(book.sheets[0].range("A1"), prop)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "getter,reported",
    [
        # COM reports None for a range whose cells don't agree; Office.js does
        # the same, so these pass it through rather than inventing a default.
        ("get_column_width", None),
        ("get_row_height", None),
        ("get_wrap_text", None),
        ("get_number_format", None),
        ("get_formula_array", None),
        ("get_color", None),
        # ...and the ordinary uniform case still comes back as-is
        ("get_row_height", 15.0),
        ("get_wrap_text", True),
        ("get_number_format", "General"),
        ("get_formula_array", "{=SUM(A1:B2)}"),
    ],
)
def test_range_group_a_getters_pass_through(book, getter, reported):
    rng = book.sheets[0].range("A1:B2")

    async def fake(self, key, method=None):
        return reported

    with mock.patch.object(type(rng.impl), "_get_range_data", fake):
        assert asyncio.run(getattr(rng, getter)()) == reported


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "axis,key", [("rows", "row_hidden"), ("columns", "column_hidden")]
)
@pytest.mark.parametrize("reported", [True, False, None])
def test_range_visibility_getters_pass_through(book, axis, key, reported):
    selection = book.sheets[0]["A1:B2"]

    async def fake(self, requested_key, method=None):
        assert requested_key == key
        return reported

    with mock.patch.object(type(selection.impl), "_get_range_data", fake):
        assert asyncio.run(getattr(selection, axis).get_hidden()) is reported


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("axis", ["rows", "columns"])
def test_range_visibility_getters_require_xlwings_lite(book, axis):
    with pytest.raises(NotImplementedError, match="xlwings Studio"):
        asyncio.run(getattr(book.sheets[0]["A1"], axis).get_hidden())


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
@pytest.mark.parametrize(
    "kwargs,expected",
    [
        ({}, "$A$1:$C$3"),
        ({"row_absolute": False}, "$A1:$C3"),
        ({"column_absolute": False}, "A$1:C$3"),
        ({"row_absolute": False, "column_absolute": False}, "A1:C3"),
        # the fixture's sheet is "Sheet 1", so Excel quotes the prefix
        ({"include_sheetname": True}, "'Sheet 1'!$A$1:$C$3"),
        ({"external": True}, "'[engines.xlsm]Sheet 1'!$A$1:$C$3"),
    ],
)
def test_range_get_address(book, kwargs, expected):
    # Purely local: the engine already knows the coordinates.
    assert book.sheets[0].range((1, 1), (3, 3)).get_address(**kwargs) == expected


@pytest.mark.skipif(engine == "calamine", reason="unsupported by calamine")
def test_range_get_address_single_cell(book):
    rng = book.sheets[0].range((1, 1))
    assert rng.get_address() == "$A$1"
    assert rng.get_address(False, False) == "A1"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_get_address_matches_address(book):
    # The address property is the get_address() default.
    for arg1, arg2 in [((1, 1), None), ((1, 1), (3, 3)), ((2, 3), (5, 7))]:
        rng = book.sheets[0].range(arg1, arg2) if arg2 else book.sheets[0].range(arg1)
        assert rng.address == rng.get_address()


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_get_address_quotes_names_with_spaces():
    # Excel quotes the prefix when the book or sheet name contains a space.
    payload = json.loads(json.dumps(data))
    payload["book"]["name"] = "My Book.xlsx"
    book = xw.Book(json=payload)
    rng = book.sheets[0].range((1, 1))
    assert rng.get_address(external=True) == "'[My Book.xlsx]Sheet 1'!$A$1"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_hyperlink_sync_points_at_async(book):
    # The public hyperlink property reads .formula first, so it raises that
    # property's message; both point at an async method to use instead.
    with pytest.raises(NotImplementedError, match=r"get_formula\(\)"):
        book.sheets[0].range("A1").hyperlink
    # The impl property names get_hyperlink() for anyone reaching it directly.
    with pytest.raises(NotImplementedError, match=r"get_hyperlink\(\)"):
        book.sheets[0].range("A1").impl.hyperlink


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "formula,hyperlink,expected",
    [
        # set pragmatically: comes from the cell's hyperlink object
        ("plain text", "http://xlwings.org", "http://xlwings.org"),
        # a HYPERLINK() formula keeps the target in the formula string
        ('=HYPERLINK("http://xlwings.org","xlwings")', None, "http://xlwings.org"),
    ],
)
def test_range_get_hyperlink(book, formula, hyperlink, expected):
    rng = book.sheets[0].range("A1")
    fetched = {"formulas": [[formula]], "hyperlink": hyperlink}

    async def fake(self, key, method=None):
        return fetched[key]

    with mock.patch.object(type(rng.impl), "_get_range_data", fake):
        assert asyncio.run(rng.get_hyperlink()) == expected


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "formula,hyperlink",
    [
        ("plain text", None),  # no hyperlink at all
        ("=SUM(A1:B2)", None),  # a formula, but not a HYPERLINK() one
    ],
)
def test_range_get_hyperlink_raises_without_one(book, formula, hyperlink):
    # The desktop engines raise rather than returning None, so this does too.
    rng = book.sheets[0].range("A1")
    fetched = {"formulas": [[formula]], "hyperlink": hyperlink}

    async def fake(self, key, method=None):
        return fetched[key]

    with mock.patch.object(type(rng.impl), "_get_range_data", fake):
        with pytest.raises(Exception, match="doesn't seem to contain a hyperlink"):
            asyncio.run(rng.get_hyperlink())


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_scalar_getters_are_not_matrices(book):
    # number_format and formula_array are single strings on every engine, so
    # they must not go through the value-shaping stage.
    rng = book.sheets[0].range("A1:B2")

    async def fake(self, key, method=None):
        return "General" if key == "number_format" else "{=SUM(A1:B2)}"

    with mock.patch.object(type(rng.impl), "_get_range_data", fake):
        assert asyncio.run(rng.get_number_format()) == "General"
        assert asyncio.run(rng.get_formula_array()) == "{=SUM(A1:B2)}"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_matrix_getters_apply_ndim(book):
    # The matrix-valued getters reuse the stage .value goes through, so the
    # shape rules and options(ndim=...) match reading values.
    rng = book.sheets[0].range("A1:B2")

    async def fake(self):
        return [["#,##0", "0.00"], ["General", "General"]]

    with mock.patch.object(type(rng.impl), "get_formula", fake, create=True):
        assert asyncio.run(rng.get_formula()) == [
            ["#,##0", "0.00"],
            ["General", "General"],
        ]

    single = book.sheets[0].range("A1")

    async def fake_single(self):
        return [["#,##0"]]

    with mock.patch.object(type(single.impl), "get_formula", fake_single, create=True):
        # a single cell squeezes to a scalar...
        assert asyncio.run(single.get_formula()) == "#,##0"
        # ...unless ndim asks otherwise
        assert asyncio.run(single.options(ndim=2).get_formula()) == [["#,##0"]]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_rows_and_columns(book):
    # rows/columns are built from the range itself in main.py and never touch
    # the impl, so they already work on this engine.
    rng = book.sheets[0].range("A1:B3")
    assert len(rng.rows) == 3
    assert len(rng.columns) == 2
    assert rng.rows[0].address == "$A$1:$B$1"
    assert rng.columns[1].address == "$B$1:$B$3"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_group_b_getters_build_objects(book):
    # These fetch an address (or a name) and build the object locally.
    rng = book.sheets[0].range("A1")
    # not hardcoded: an earlier test renames this table, and Table.name writes
    # through to the module-level `data` dict the fixture book wraps
    table_name = book.sheets[0].tables[0].name
    fetched = {
        "current_region": "$A$1:$C$5",
        "merge_area": "$A$1:$B$1",
        "merge_cells": True,
        "table": table_name,
    }

    async def fake(self, key, method=None):
        return fetched[key]

    with mock.patch.object(type(rng.impl), "_get_range_data", fake):
        assert asyncio.run(rng.get_current_region()).address == "$A$1:$C$5"
        assert asyncio.run(rng.get_merge_area()).address == "$A$1:$B$1"
        assert asyncio.run(rng.get_merge_cells()) is True
        assert asyncio.run(rng.get_table()).name == table_name


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("reported", [True, False, None])
def test_range_merge_cells_is_tristate(book, reported):
    # Mirrors COM's Range.MergeCells: True when the whole range is merged,
    # False when none of it is, None when it's only partly merged.
    rng = book.sheets[0].range("A1:C1")

    async def fake(self, key, method=None):
        return reported

    with mock.patch.object(type(rng.impl), "_get_range_data", fake):
        assert asyncio.run(rng.get_merge_cells()) is reported


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_merge_area_and_table_fall_back(book):
    # An unmerged cell reports no merged area; xlwings returns the cell itself.
    # A range outside any table reports no table; xlwings returns None.
    rng = book.sheets[0].range("A1")

    async def fake(self, key, method=None):
        return None

    with mock.patch.object(type(rng.impl), "_get_range_data", fake):
        assert asyncio.run(rng.get_merge_area()).address == "$A$1"
        assert asyncio.run(rng.get_table()) is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "attribute,value",
    [
        ("bold", True),
        ("italic", True),
        ("size", 13),
        ("color", "#ff0000"),
        ("name", "Calibri"),
    ],
)
def test_font_setters(book, attribute, value):
    setattr(book.sheets[0].range("A1").font, attribute, value)
    action = book.json()["actions"][-1]
    assert action["func"] == "setFontProperty"
    assert action["args"] == [attribute, value]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "value,expected",
    [
        # the forms the public API documents, matching the desktop engines
        ((255, 255, 255), "#ffffff"),
        ((255, 0, 0), "#ff0000"),
        ("#FFA500", "#FFA500"),
        ("FFA500", "#FFA500"),  # a missing "#" is normalized
        (255, "#ff0000"),  # Excel color constant (little-endian int)
    ],
)
def test_range_color_setter_accepts_every_form(value, expected):
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.sheets[0].range("A1").color = value
    action = book.json()["actions"][-1]
    assert action["func"] == "setRangeColor"
    assert action["args"] == [expected]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_color_setter_none_clears():
    # Documented: setting None removes the background.
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.sheets[0].range("A1").color = None
    assert book.json()["actions"][-1]["args"] == [None]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("value", [(1, 2), (1, 2, 3, 4), object()])
def test_range_color_setter_rejects_invalid(book, value):
    with pytest.raises(ValueError, match="Color must be an RGB tuple"):
        book.sheets[0].range("A1").color = value


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "value,expected",
    [((255, 0, 0), "#ff0000"), ("#00ff00", "#00ff00")],
)
def test_font_color_setter_accepts_tuple_and_hex(value, expected):
    book = xw.Book(json=json.loads(json.dumps(data)))
    book.sheets[0].range("A1").font.color = value
    action = book.json()["actions"][-1]
    assert action["func"] == "setFontProperty"
    assert action["args"] == ["color", expected]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_font_color_setter_rejects_invalid(book):
    with pytest.raises(ValueError, match="Color must be an RGB tuple"):
        book.sheets[0].range("A1").font.color = (1, 2)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "getter,expected",
    [
        ("get_bold", True),
        ("get_italic", False),
        ("get_size", 13.0),
        ("get_color", (255, 0, 0)),
        ("get_name", "Calibri"),
    ],
)
def test_font_async_getters(book, getter, expected):
    # All five come from one Office.js object, so they're fetched together.
    font = book.sheets[0].range("A1").font

    async def fake(self, key, method=None):
        assert key == "font"
        return {
            "bold": True,
            "italic": False,
            "size": 13.0,
            "color": "#ff0000",
            "name": "Calibri",
        }

    with mock.patch.object(xw.pro._xlremote.Range, "_get_range_data", fake):
        assert asyncio.run(getattr(font, getter)()) == expected


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_font_color_none_when_unset(book):
    font = book.sheets[0].range("A1").font

    async def fake(self, key, method=None):
        return {
            "bold": None,
            "italic": None,
            "size": None,
            "color": None,
            "name": None,
        }

    with mock.patch.object(xw.pro._xlremote.Range, "_get_range_data", fake):
        # None is also what a range whose cells disagree reports
        assert asyncio.run(font.get_color()) is None
        assert asyncio.run(font.get_bold()) is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "prop,hint",
    [
        ("bold", "get_bold()"),
        ("italic", "get_italic()"),
        ("size", "get_size()"),
        ("color", "get_color()"),
        ("name", "get_name()"),
    ],
)
def test_font_sync_getters_point_at_async(book, prop, hint):
    with pytest.raises(NotImplementedError, match=re.escape(hint)):
        getattr(book.sheets[0].range("A1").font, prop)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_font_on_non_range_parent_raises(book):
    # Shape.font and Characters.font would land here; Office.js only exposes
    # font attributes through a Range on this engine.
    from xlwings.pro._xlremote import Font

    font = Font(parent=object(), api={})
    with pytest.raises(NotImplementedError, match="only supported on a Range"):
        font.bold = True
    with pytest.raises(NotImplementedError, match="only supported on a Range"):
        asyncio.run(font.get_bold())


# Borders

BORDER_GRID_SIDES = list(base_classes.BORDER_GRID_SIDES)
BORDER_SIDES = list(base_classes.BORDER_SIDES)


def _border_actions(book):
    """The queued setBorderProperty actions as (side, attribute, value)."""
    return [
        tuple(action["args"])
        for action in book.json()["actions"]
        if action["func"] == "setBorderProperty"
    ]


def _fake_borders(overrides=None):
    """A fake _get_range_data("borders") payload: all eight sides uniform,
    except for the given per-side overrides."""
    borders = {
        side: {"line_style": "continuous", "weight": "thin", "color": "#ff0000"}
        for side in BORDER_SIDES
    }
    for side, values in (overrides or {}).items():
        borders[side].update(values)

    async def fake(self, key, method=None):
        assert key == "borders"
        return borders

    return fake


@pytest.mark.skipif(engine != "calamine", reason="requires calamine engine")
def test_borders_not_supported_on_calamine(book):
    with pytest.raises(NotImplementedError):
        book.sheets[0].range("A1").borders


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("side", BORDER_SIDES)
@pytest.mark.parametrize(
    "attribute,value,expected",
    [
        ("line_style", "double", "double"),
        ("weight", "thick", "thick"),
        ("color", "#ff0000", "#ff0000"),
    ],
)
def test_border_setters(book, side, attribute, value, expected):
    setattr(book.sheets[0].range("A1").borders[side], attribute, value)
    actions = book.json()["actions"]
    assert len(actions) == 1
    assert actions[0]["func"] == "setBorderProperty"
    assert actions[0]["args"] == [str(side), attribute, expected]
    # plain strings, JSON-serializable as-is
    assert json.loads(json.dumps(actions[0]["args"])) == actions[0]["args"]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("value", [None, "none"])
def test_border_line_style_removal_forms(book, value):
    book.sheets[0].range("A1").borders["edge_top"].line_style = value
    assert _border_actions(book) == [("edge_top", "line_style", None)]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "value,expected",
    [
        ((255, 0, 0), "#ff0000"),
        ([0, 255, 0], "#00ff00"),
        ("#FFA500", "#ffa500"),
        ("FFA500", "#ffa500"),  # a missing "#" is fine
        (255, "#ff0000"),  # Excel color constant (little-endian int)
    ],
)
def test_border_color_setter_accepts_every_form(book, value, expected):
    book.sheets[0].range("A1").borders["edge_top"].color = value
    assert _border_actions(book) == [("edge_top", "color", expected)]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "value", [(1, 2), (1, 2, 3, 4), (256, 0, 0), "#ff00", "red", True, object()]
)
def test_border_color_setter_rejects_invalid(book, value):
    with pytest.raises(ValueError, match="Color must be an RGB tuple"):
        book.sheets[0].range("A1").borders["edge_top"].color = value
    assert book.json()["actions"] == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_border_color_none_is_rejected(book):
    # Unlike a fill, there's no "no color": removal is line_style's job
    borders = book.sheets[0].range("A1").borders
    with pytest.raises(ValueError, match="line_style=None"):
        borders["edge_top"].color = None
    with pytest.raises(ValueError, match="line_style=None"):
        borders.color = None
    with pytest.raises(ValueError, match="line_style=None"):
        borders.set("all", color=None)
    assert book.json()["actions"] == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_border_weight_none_is_rejected(book):
    borders = book.sheets[0].range("A1").borders
    with pytest.raises(ValueError, match="line_style=None"):
        borders["edge_top"].weight = None
    with pytest.raises(ValueError, match="line_style=None"):
        borders.weight = None
    with pytest.raises(ValueError, match="line_style=None"):
        borders.set("all", weight=None)
    assert book.json()["actions"] == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "attribute,value,options",
    [
        ("line_style", "dashed", "'continuous', 'dash'"),
        ("line_style", 1, "'continuous', 'dash'"),
        ("weight", "bold", "'hairline', 'thin', 'medium', 'thick'"),
        ("weight", 2, "'hairline', 'thin', 'medium', 'thick'"),
    ],
)
def test_border_invalid_values_name_the_options(book, attribute, value, options):
    with pytest.raises(ValueError, match=re.escape(options)):
        setattr(book.sheets[0].range("A1").borders["edge_top"], attribute, value)
    with pytest.raises(ValueError, match=re.escape(options)):
        book.sheets[0].range("A1").borders.set("all", **{attribute: value})
    assert book.json()["actions"] == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "key", ["outside", "inside", "all", "everything", "top", "EdgeTop", 8, None]
)
def test_borders_getitem_rejects_groups_and_invalid_sides(book, key):
    # __getitem__ always returns a single Border, so groups aren't accepted
    with pytest.raises(ValueError, match="'edge_top'"):
        book.sheets[0].range("A1").borders[key]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_borders_iteration(book):
    borders = book.sheets[0].range("A1").borders
    assert len(borders) == 8
    assert [border.impl.side for border in borders] == BORDER_SIDES


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "attribute,value,expected",
    [
        ("line_style", "continuous", "continuous"),
        ("line_style", None, None),
        ("weight", "thin", "thin"),
        ("color", (0, 0, 255), "#0000ff"),
    ],
)
def test_borders_property_setter_is_set_all(book, attribute, value, expected):
    # The collection property is a wrapper over set("all", ...): the six grid
    # sides in table order, no diagonals
    borders = book.sheets[0].range("A1:C3").borders
    setattr(borders, attribute, value)
    via_property = _border_actions(book)
    book.impl._json = {"actions": []}
    borders.set("all", **{attribute: value})
    assert via_property == _border_actions(book)
    assert via_property == [(side, attribute, expected) for side in BORDER_GRID_SIDES]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "which,expected_sides",
    [
        ("edge_top", ["edge_top"]),
        ("diagonal_up", ["diagonal_up"]),
        (["edge_left", "edge_right"], ["edge_left", "edge_right"]),
        # lists keep the caller's order and drop duplicates
        (["edge_right", "edge_left", "edge_right"], ["edge_right", "edge_left"]),
        (("edge_top", "inside_vertical"), ["edge_top", "inside_vertical"]),
        ("outside", ["edge_top", "edge_bottom", "edge_left", "edge_right"]),
        ("inside", ["inside_vertical", "inside_horizontal"]),
        ("all", BORDER_GRID_SIDES),
        ("everything", BORDER_SIDES),
    ],
)
def test_borders_set_selectors(book, which, expected_sides):
    book.sheets[0].range("A1:C3").borders.set(which, weight="thin")
    assert _border_actions(book) == [
        (side, "weight", "thin") for side in expected_sides
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_borders_set_defaults_to_all(book):
    book.sheets[0].range("A1:C3").borders.set(weight="thin")
    assert [side for side, _, _ in _border_actions(book)] == BORDER_GRID_SIDES


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "which", [None, "top", ["edge_top", "outside"], ["nope"], 8, ["edge_top", None]]
)
def test_borders_invalid_selector_queues_nothing(book, which):
    borders = book.sheets[0].range("A1").borders
    with pytest.raises(ValueError):
        borders.set(which, weight="thin")
    with pytest.raises(ValueError):
        borders.clear(which)
    assert book.json()["actions"] == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_borders_set_attribute_order_is_fixed(book):
    # color, weight, line style per side, whatever the keyword order
    borders = book.sheets[0].range("A1:C3").borders
    expected = []
    for side in ["edge_top", "edge_bottom", "edge_left", "edge_right"]:
        expected += [
            (side, "color", "#ff0000"),
            (side, "weight", "medium"),
            (side, "line_style", "double"),
        ]
    borders.set("outside", line_style="double", color="#ff0000", weight="medium")
    assert _border_actions(book) == expected
    book.impl._json = {"actions": []}
    borders.set("outside", weight="medium", color="#ff0000", line_style="double")
    assert _border_actions(book) == expected


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_borders_set_omitted_attributes_queue_nothing(book):
    borders = book.sheets[0].range("A1").borders
    borders.set("outside")
    borders.set()
    assert book.json()["actions"] == []
    borders.set("edge_top", weight="thin")
    assert _border_actions(book) == [("edge_top", "weight", "thin")]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_borders_set_invalid_value_leaves_queue_unchanged(book):
    borders = book.sheets[0].range("A1").borders
    borders.set("edge_top", weight="thin")
    before = book.json()["actions"]
    with pytest.raises(ValueError):
        borders.set("outside", color="#ff0000", weight="bold")
    assert book.json()["actions"] == before


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_borders_set_removal_comes_after_weight(book):
    book.sheets[0].range("A1").borders.set("edge_top", weight="thin", line_style=None)
    assert _border_actions(book) == [
        ("edge_top", "weight", "thin"),
        ("edge_top", "line_style", None),
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_borders_set_never_serializes_unset(book):
    book.sheets[0].range("A1").borders.set("everything", weight="hairline")
    dumped = json.dumps(book.json())
    assert "object object" not in dumped
    assert all(value == "hairline" for _, _, value in _border_actions(book))


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "args,expected_sides",
    [
        ((), BORDER_SIDES),
        (("everything",), BORDER_SIDES),
        (("all",), BORDER_GRID_SIDES),
        (("inside",), ["inside_vertical", "inside_horizontal"]),
        ((["edge_top", "edge_bottom"],), ["edge_top", "edge_bottom"]),
    ],
)
def test_borders_clear(book, args, expected_sides):
    borders = book.sheets[0].range("A1:C3").borders
    borders.clear(*args)
    expected = [(side, "line_style", None) for side in expected_sides]
    assert _border_actions(book) == expected
    # clear() is exactly set(which, line_style=None)
    book.impl._json = {"actions": []}
    borders.set(*(args or ("everything",)), line_style=None)
    assert _border_actions(book) == expected


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "getter,expected",
    [
        ("get_line_style", "continuous"),
        ("get_weight", "thin"),
        ("get_color", (255, 0, 0)),
    ],
)
def test_border_async_getters(book, getter, expected):
    border = book.sheets[0].range("A1").borders["edge_bottom"]
    with mock.patch.object(xw.pro._xlremote.Range, "_get_range_data", _fake_borders()):
        assert asyncio.run(getattr(border, getter)()) == expected


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_border_async_getters_slice_their_side(book):
    # All eight sides come from one read; each Border picks its own
    fake = _fake_borders(
        {
            "edge_left": {
                "line_style": "double",
                "weight": "thick",
                "color": "#00ff00",
            },
            "diagonal_up": {"line_style": "none", "weight": None, "color": None},
        }
    )
    borders = book.sheets[0].range("A1").borders
    with mock.patch.object(xw.pro._xlremote.Range, "_get_range_data", fake):
        assert asyncio.run(borders["edge_left"].get_line_style()) == "double"
        assert asyncio.run(borders["edge_left"].get_weight()) == "thick"
        assert asyncio.run(borders["edge_left"].get_color()) == (0, 255, 0)
        assert asyncio.run(borders["edge_bottom"].get_weight()) == "thin"
        assert asyncio.run(borders["diagonal_up"].get_line_style()) == "none"
        assert asyncio.run(borders["diagonal_up"].get_weight()) is None
        assert asyncio.run(borders["diagonal_up"].get_color()) is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "getter,expected",
    [
        ("get_line_style", "continuous"),
        ("get_weight", "thin"),
        ("get_color", (255, 0, 0)),
    ],
)
def test_borders_async_getters_ignore_diagonals(book, getter, expected):
    fake = _fake_borders(
        {
            "diagonal_down": {"line_style": "none", "weight": None, "color": None},
            "diagonal_up": {
                "line_style": "dash",
                "weight": "thick",
                "color": "#0000ff",
            },
        }
    )
    borders = book.sheets[0].range("A1:C3").borders
    with mock.patch.object(xw.pro._xlremote.Range, "_get_range_data", fake):
        assert asyncio.run(getattr(borders, getter)()) == expected


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "address,missing_sides",
    [
        ("A1", ["inside_vertical", "inside_horizontal"]),
        ("A1:C1", ["inside_horizontal"]),
        ("A1:A3", ["inside_vertical"]),
    ],
)
@pytest.mark.parametrize(
    "getter,expected",
    [
        ("get_line_style", "continuous"),
        ("get_weight", "thin"),
        ("get_color", (255, 0, 0)),
    ],
)
def test_borders_async_getters_ignore_nonexistent_inside_borders(
    book, address, missing_sides, getter, expected
):
    fake = _fake_borders(
        {
            side: {"line_style": "none", "weight": None, "color": None}
            for side in missing_sides
        }
    )
    borders = book.sheets[0].range(address).borders
    with mock.patch.object(xw.pro._xlremote.Range, "_get_range_data", fake):
        assert asyncio.run(getattr(borders, getter)()) == expected


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "getter,override",
    [
        ("get_line_style", {"line_style": "double"}),
        ("get_weight", {"weight": "thick"}),
        ("get_color", {"color": "#00ff00"}),
    ],
)
@pytest.mark.parametrize("side", BORDER_GRID_SIDES)
def test_borders_async_getters_none_when_grid_sides_differ(
    book, getter, override, side
):
    fake = _fake_borders({side: override})
    borders = book.sheets[0].range("A1:C3").borders
    with mock.patch.object(xw.pro._xlremote.Range, "_get_range_data", fake):
        assert asyncio.run(getattr(borders, getter)()) is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_borders_async_getters_none_when_unset(book):
    # None is also what a range whose cells disagree reports
    fake = _fake_borders(
        {
            side: {"line_style": None, "weight": None, "color": None}
            for side in BORDER_SIDES
        }
    )
    borders = book.sheets[0].range("A1:C3").borders
    with mock.patch.object(xw.pro._xlremote.Range, "_get_range_data", fake):
        assert asyncio.run(borders.get_line_style()) is None
        assert asyncio.run(borders.get_weight()) is None
        assert asyncio.run(borders.get_color()) is None
        assert asyncio.run(borders["edge_top"].get_color()) is None


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "prop,hint",
    [
        ("line_style", "await myrange.borders['edge_top'].get_line_style()"),
        ("weight", "await myrange.borders['edge_top'].get_weight()"),
        ("color", "await myrange.borders['edge_top'].get_color()"),
    ],
)
def test_border_sync_getters_point_at_async(book, prop, hint):
    with pytest.raises(NotImplementedError, match=re.escape(hint)):
        getattr(book.sheets[0].range("A1").borders["edge_top"], prop)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "prop,hint",
    [
        ("line_style", "await myrange.borders.get_line_style()"),
        ("weight", "await myrange.borders.get_weight()"),
        ("color", "await myrange.borders.get_color()"),
    ],
)
def test_borders_sync_getters_point_at_async(book, prop, hint):
    with pytest.raises(NotImplementedError, match=re.escape(hint)):
        getattr(book.sheets[0].range("A1").borders, prop)


# Alignment

_HORIZONTAL_ALIGNMENTS = [
    ("general", "General"),
    ("left", "Left"),
    ("center", "Center"),
    ("right", "Right"),
    ("fill", "Fill"),
    ("justify", "Justify"),
    ("center_across_selection", "CenterAcrossSelection"),
    ("distributed", "Distributed"),
]
_VERTICAL_ALIGNMENTS = [
    ("top", "Top"),
    ("center", "Center"),
    ("bottom", "Bottom"),
    ("justify", "Justify"),
    ("distributed", "Distributed"),
]


def _officejs_book():
    payload = json.loads(json.dumps(data))
    payload["client"] = "Office.js"
    return xw.Book(json=payload)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_range_autofilter_actions():
    book = _officejs_book()
    autofilter = book.sheets[0].range("A1:C8").autofilter
    autofilter.apply_values(2, ["East", 3, True])
    autofilter.apply_comparison(3, "between", 10, 20)
    autofilter.apply_comparison(
        2, "between", dt.date(2026, 1, 2), dt.datetime(2026, 3, 4, 5, 6, 7)
    )
    autofilter.apply_top_items(3, 10)
    autofilter.apply_bottom_percent(2, 12.5)
    autofilter.apply_comparison(1, "equal_to", None)
    autofilter.clear(2)
    autofilter.clear()

    actions = book.json()["actions"]
    assert [(action["func"], action["args"]) for action in actions] == [
        (
            "applyAutoFilterRange",
            [2, {"type": "values", "values": ["East", "3", "TRUE"]}],
        ),
        (
            "applyAutoFilterRange",
            [
                3,
                {
                    "type": "comparison",
                    "operator": "between",
                    "value1": "10",
                    "value2": "20",
                },
            ],
        ),
        (
            "applyAutoFilterRange",
            [
                2,
                {
                    "type": "comparison",
                    "operator": "between",
                    "value1": {"type": "date", "value": "2026-01-02"},
                    "value2": {
                        "type": "datetime",
                        "value": "2026-03-04T05:06:07",
                    },
                },
            ],
        ),
        (
            "applyAutoFilterRange",
            [3, {"type": "top_items", "value": 10}],
        ),
        (
            "applyAutoFilterRange",
            [2, {"type": "bottom_percent", "value": 12.5}],
        ),
        (
            "applyAutoFilterRange",
            [
                1,
                {
                    "type": "comparison",
                    "operator": "equal_to",
                    "value1": None,
                },
            ],
        ),
        ("clearAutoFilterRange", [2]),
        ("clearAutoFilterRange", [None]),
    ]
    assert all(action["start_row"] == 0 for action in actions)
    assert all(action["start_column"] == 0 for action in actions)
    assert all(action["row_count"] == 8 for action in actions)
    assert all(action["column_count"] == 3 for action in actions)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_table_autofilter_actions_include_table_and_range_targets():
    book = _officejs_book()
    autofilter = book.sheets[0].tables[0].autofilter
    autofilter.apply_comparison(2, "not_equal_to", None)
    autofilter.apply_bottom_items(1, 5)
    autofilter.apply_top_percent(2, 25)
    autofilter.clear()

    actions = book.json()["actions"]
    assert [(action["func"], action["args"]) for action in actions] == [
        (
            "applyAutoFilterTable",
            [
                0,
                2,
                {
                    "type": "comparison",
                    "operator": "not_equal_to",
                    "value1": None,
                },
            ],
        ),
        (
            "applyAutoFilterTable",
            [0, 1, {"type": "bottom_items", "value": 5}],
        ),
        (
            "applyAutoFilterTable",
            [0, 2, {"type": "top_percent", "value": 25.0}],
        ),
        ("clearAutoFilterTable", [0, None]),
    ]
    assert all(action["start_row"] == 9 for action in actions)
    assert all(action["start_column"] == 0 for action in actions)
    assert all(action["row_count"] == 2 for action in actions)
    assert all(action["column_count"] == 2 for action in actions)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "call,error",
    [
        (lambda af: af.apply_values(0, ["East"]), (ValueError, "between 1")),
        (lambda af: af.apply_values(1, []), (ValueError, "must not be empty")),
        (lambda af: af.apply_values(1, "East"), (TypeError, "sequence")),
        (lambda af: af.apply_values(1, [float("nan")]), (ValueError, "finite")),
        (
            lambda af: af.apply_comparison(1, "between", 1),
            (ValueError, "requires value1 and value2"),
        ),
        (
            lambda af: af.apply_comparison(1, "equal_to", 1, 2),
            (ValueError, "does not accept value2"),
        ),
        (
            lambda af: af.apply_comparison(1, "greater_than", None),
            (ValueError, "None is only supported"),
        ),
        (
            lambda af: af.apply_comparison(1, "approximately", 1),
            (ValueError, "operator must be one of"),
        ),
        (
            lambda af: af.apply_comparison(
                1,
                "equal_to",
                dt.datetime(2026, 1, 1, tzinfo=dt.timezone.utc),
            ),
            (ValueError, "timezone-naive"),
        ),
        (lambda af: af.apply_top_items(1, True), (TypeError, "integer")),
        (lambda af: af.apply_bottom_items(1, 256), (ValueError, "1 and 255")),
        (lambda af: af.apply_top_percent(1, True), (TypeError, "number")),
        (lambda af: af.apply_bottom_percent(1, 101), (ValueError, "0 and 100")),
    ],
)
def test_autofilter_validation_does_not_queue_actions(call, error):
    book = _officejs_book()
    autofilter = book.sheets[0].range("A1:C8").autofilter
    with pytest.raises(error[0], match=error[1]):
        call(autofilter)
    assert book.json()["actions"] == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_autofilter_rejects_non_officejs_clients():
    book = xw.Book(json=json.loads(json.dumps(data)))
    with pytest.raises(NotImplementedError, match="Office.js"):
        book.sheets[0].range("A1:C8").autofilter.clear()
    assert book.json()["actions"] == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_autofilter_sync_criteria_points_at_async():
    book = _officejs_book()
    with pytest.raises(NotImplementedError, match=r"await autofilter\.get_criteria"):
        book.sheets[0].range("A1:C8").autofilter.criteria


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("value,expected", _HORIZONTAL_ALIGNMENTS)
def test_horizontal_alignment_setter(value, expected):
    book = _officejs_book()
    book.sheets[0].range("B3:C4").horizontal_alignment = value
    action = book.json()["actions"][-1]
    assert action["func"] == "setHorizontalAlignment"
    assert action["args"] == [expected]
    assert action["sheet_position"] == 0
    # B3:C4, zero-based
    assert action["start_row"] == 2
    assert action["start_column"] == 1
    assert action["row_count"] == 2
    assert action["column_count"] == 2


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("value,expected", _VERTICAL_ALIGNMENTS)
def test_vertical_alignment_setter(value, expected):
    book = _officejs_book()
    book.sheets[0].range("B3:C4").vertical_alignment = value
    action = book.json()["actions"][-1]
    assert action["func"] == "setVerticalAlignment"
    assert action["args"] == [expected]
    assert action["sheet_position"] == 0
    # B3:C4, zero-based
    assert action["start_row"] == 2
    assert action["start_column"] == 1
    assert action["row_count"] == 2
    assert action["column_count"] == 2


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "client", ["Microsoft Office Scripts", "Google Apps Script", "VBA"]
)
@pytest.mark.parametrize(
    "attribute,value",
    [("horizontal_alignment", "center"), ("vertical_alignment", "top")],
)
def test_alignment_setters_unsupported_client(client, attribute, value):
    # Only the Office.js client implements these callbacks; the others must
    # raise rather than queue an action that would fail in the client.
    payload = json.loads(json.dumps(data))
    payload["client"] = client
    book = xw.Book(json=payload)
    rng = book.sheets[0].range("A1")
    actions = list(book.json()["actions"])
    with pytest.raises(NotImplementedError, match="Office.js"):
        setattr(rng, attribute, value)
    assert book.json()["actions"] == actions


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "attribute,valid_values",
    [
        ("horizontal_alignment", _HORIZONTAL_ALIGNMENTS),
        ("vertical_alignment", _VERTICAL_ALIGNMENTS),
    ],
)
@pytest.mark.parametrize("value", [None, 1, True, [], {}, "centre", "Center"])
def test_alignment_invalid_values_do_not_queue_actions(attribute, valid_values, value):
    book = _officejs_book()
    rng = book.sheets[0].range("A1")
    with pytest.raises(ValueError, match=f"Invalid {attribute}") as exc:
        setattr(rng, attribute, value)
    for name, _ in valid_values:
        assert repr(name) in str(exc.value)
    assert book.json()["actions"] == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "attribute,hint",
    [
        ("horizontal_alignment", "await myrange.get_horizontal_alignment()"),
        ("vertical_alignment", "await myrange.get_vertical_alignment()"),
    ],
)
def test_alignment_sync_getters_point_at_async(book, attribute, hint):
    with pytest.raises(NotImplementedError, match=re.escape(hint)):
        getattr(book.sheets[0].range("A1"), attribute)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "getter,key,js_value,expected",
    [
        ("get_horizontal_alignment", "horizontal_alignment", js, py)
        for py, js in _HORIZONTAL_ALIGNMENTS
    ]
    + [
        ("get_vertical_alignment", "vertical_alignment", js, py)
        for py, js in _VERTICAL_ALIGNMENTS
    ]
    # a range whose cells disagree reports None
    + [
        ("get_horizontal_alignment", "horizontal_alignment", None, None),
        ("get_vertical_alignment", "vertical_alignment", None, None),
    ],
)
def test_alignment_async_getters(book, getter, key, js_value, expected):
    requested = []

    async def fake(self, attr):
        requested.append(attr)
        return js_value

    rng = book.sheets[0].range("A1:B2")
    with mock.patch.object(xw.pro._xlremote.Range, "_get_range_data", fake):
        assert asyncio.run(getattr(rng, getter)()) == expected
    assert requested == [key]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize(
    "getter", ["get_horizontal_alignment", "get_vertical_alignment"]
)
def test_alignment_async_getters_require_lite(book, getter):
    # Without the mock, _get_range_data raises the xlwings Studio-only error off-Emscripten
    with pytest.raises(
        NotImplementedError,
        match=re.escape(f"{getter}() is only supported in xlwings Studio"),
    ):
        asyncio.run(getattr(book.sheets[0].range("A1"), getter)())


def test_get_value_not_supported(book):
    with pytest.raises(NotImplementedError):
        asyncio.run(book.sheets[0].range("A1").get_value())


def test_sheet_load_not_supported(book):
    with pytest.raises(NotImplementedError):
        asyncio.run(book.sheets[0].load())


def test_book_load_not_supported(book):
    with pytest.raises(NotImplementedError):
        asyncio.run(book.load())


def test_books_get_active_not_supported(book):
    with pytest.raises(NotImplementedError):
        asyncio.run(book.app.books.get_active())


def test_sheets_get_active_not_supported(book):
    with pytest.raises(NotImplementedError):
        asyncio.run(book.sheets.get_active())


def test_app_get_selection_not_supported(book):
    with pytest.raises(NotImplementedError):
        asyncio.run(book.app.get_selection())


# Pipeline.async_call()


def test_pipeline_async_call_mixed_stages():
    """Pipeline.async_call() handles both sync and async stages in order."""
    from xlwings.conversion.framework import Pipeline

    log = []

    class SyncStage:
        def __call__(self, ctx):
            log.append("sync")
            ctx["value"] += 1

    class AsyncStage:
        async def __call__(self, ctx):
            log.append("async")
            ctx["value"] += 10

    pipeline = Pipeline([SyncStage(), AsyncStage(), SyncStage()])
    ctx = {"value": 0}
    asyncio.run(pipeline.async_call(ctx))
    assert ctx["value"] == 12
    assert log == ["sync", "async", "sync"]


# --- pivot tables (Office.js only) ---


def _pivot_payload():
    payload = json.loads(json.dumps(data))
    payload["client"] = "Office.js"
    for sheet in payload["sheets"]:
        sheet["pivot_tables"] = []
    payload["sheets"][0]["pivot_tables"] = [
        {
            "name": "PivotTable1",
            "field_names": ["Region", "Product", "Year", "Sales", "Qty"],
            "rows": ["Region"],
            "columns": ["Year"],
            "filters": [],
            "values": [
                {
                    "name": "Sum of Sales",
                    "source_field": "Sales",
                    "function": "Sum",
                    "number_format": "General",
                },
                {
                    "name": "Count of Qty",
                    "source_field": "Qty",
                    "function": "Automatic",
                    "number_format": "0",
                },
            ],
            "layout": "Compact",
            "show_row_grand_totals": True,
            "show_column_grand_totals": True,
        },
        {
            "name": "PivotTable2",
            "field_names": ["a", "b"],
            "rows": [],
            "columns": [],
            "filters": [],
            "values": [],
            # Office.js reports null for mixed layouts
            "layout": None,
            "show_row_grand_totals": False,
            "show_column_grand_totals": True,
        },
    ]
    return payload


@pytest.fixture
def pivot_book():
    book = _gridlines_book(_pivot_payload())
    yield book
    book.close()


def _actions(book, start=0):
    return book.json()["actions"][start:]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pivot_tables_collection(pivot_book):
    sheet = pivot_book.sheets[0]
    pts = sheet.pivot_tables
    assert len(pts) == 2
    assert [pt.name for pt in pts] == ["PivotTable1", "PivotTable2"]
    assert pts[0].name == "PivotTable1"
    assert pts[-1].name == "PivotTable2"
    assert pts["PivotTable2"].name == "PivotTable2"
    assert pts(1).name == "PivotTable1"
    assert "PivotTable1" in pts
    assert "PivotTable9" not in pts
    assert pts.parent == sheet
    assert pts[0].parent == sheet
    assert pts[0] == pts["PivotTable1"]
    assert pts[0] != pts[1]
    assert repr(pts[0]) == "<PivotTable 'PivotTable1' in Sheet 1>"
    with pytest.raises(KeyError):
        pts["nope"]
    assert len(pivot_book.sheets[1].pivot_tables) == 0
    assert _actions(pivot_book) == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pivot_table_getters(pivot_book):
    pt = pivot_book.sheets[0].pivot_tables[0]
    assert pt.field_names == ["Region", "Product", "Year", "Sales", "Qty"]
    assert [f.name for f in pt.rows] == ["Region"]
    assert [f.name for f in pt.columns] == ["Year"]
    assert list(pt.filters) == []
    assert len(pt.rows) == 1
    assert "Region" in pt.rows
    assert pt.rows["Region"].name == "Region"
    assert pt.rows[0].parent == pt
    assert repr(pt.rows[0]) == "<PivotField 'Region' in 'PivotTable1'>"
    with pytest.raises(KeyError):
        pt.rows["Year"]
    values = pt.values
    assert len(values) == 2
    assert [v.name for v in values] == ["Sum of Sales", "Count of Qty"]
    assert values["Sum of Sales"].source_field == "Sales"
    assert values[0].function == "sum"
    assert values[0].number_format == "General"
    # "Automatic" only says that Excel picked the function
    assert values[1].function is None
    assert values[1].number_format == "0"
    assert "Count of Qty" in values
    assert values[0].parent == pt
    assert pt.layout == "compact"
    assert pt.show_row_grand_totals is True
    assert pt.show_column_grand_totals is True
    pt2 = pivot_book.sheets[0].pivot_tables[1]
    assert pt2.layout is None
    assert pt2.show_row_grand_totals is False
    assert list(pt2.values) == []
    with pytest.raises(NotImplementedError):
        pt.range
    with pytest.raises(NotImplementedError):
        pt.data_body_range
    with pytest.raises(NotImplementedError):
        pt.rows[0].api
    assert _actions(pivot_book) == []


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pivot_table_setters(pivot_book):
    pt = pivot_book.sheets[0].pivot_tables[0]
    pt.name = "Sales"
    assert pt.name == "Sales"
    assert pivot_book.sheets[0].pivot_tables["Sales"].name == "Sales"
    pt.layout = "tabular"
    assert pt.layout == "tabular"
    pt.show_row_grand_totals = False
    assert pt.show_row_grand_totals is False
    pt.show_column_grand_totals = False
    pt.refresh()
    with pytest.raises(ValueError, match="Invalid layout"):
        pt.layout = "fancy"
    actions = _actions(pivot_book)
    assert [(a["func"], a["args"], a["sheet_position"]) for a in actions] == [
        ("setPivotTableName", [0, "Sales"], 0),
        ("setPivotLayout", [0, "layout", "Tabular"], 0),
        ("setPivotLayout", [0, "show_row_grand_totals", False], 0),
        ("setPivotLayout", [0, "show_column_grand_totals", False], 0),
        ("refreshPivotTable", [0], 0),
    ]
    assert [(a["pivot_id"], a["pivot_name"]) for a in actions] == [
        (None, "PivotTable1"),
        (None, "Sales"),
        (None, "Sales"),
        (None, "Sales"),
        (None, "Sales"),
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pivot_action_keeps_loaded_id(pivot_book):
    pt = pivot_book.sheets[0].pivot_tables[0]
    pt.api["id"] = "stable-pivot-id"
    pt.refresh()
    action = _actions(pivot_book)[0]
    assert action["pivot_id"] == "stable-pivot-id"
    assert action["pivot_name"] == "PivotTable1"


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pivot_fields_add_move_remove(pivot_book):
    pt = pivot_book.sheets[0].pivot_tables[0]
    field = pt.rows.add("Product")
    assert field.name == "Product"
    assert [f.name for f in pt.rows] == ["Region", "Product"]
    # already there: no-op, position kept
    pt.rows.add("Region")
    assert [f.name for f in pt.rows] == ["Region", "Product"]
    assert len(_actions(pivot_book)) == 1
    # moving between areas
    year = pt.columns["Year"]
    pt.rows.add("Year")
    assert [f.name for f in pt.rows] == ["Region", "Product", "Year"]
    assert list(pt.columns) == []
    pt.filters.add("Year")
    assert [f.name for f in pt.filters] == ["Year"]
    assert [f.name for f in pt.rows] == ["Region", "Product"]
    # a retained wrapper follows the field and removes it from where it is
    year.remove()
    assert list(pt.filters) == []
    year.remove()  # already gone: no-op
    pt.rows["Product"].remove()
    assert [f.name for f in pt.rows] == ["Region"]
    assert [(a["func"], a["args"]) for a in _actions(pivot_book)] == [
        ("addPivotField", [0, "rows", "Product"]),
        ("addPivotField", [0, "rows", "Year"]),
        ("addPivotField", [0, "filters", "Year"]),
        ("removePivotField", [0, "filters", "Year"]),
        ("removePivotField", [0, "rows", "Product"]),
    ]
    with pytest.raises(TypeError):
        pt.rows.add(1)


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pivot_value_fields_add(pivot_book):
    pt = pivot_book.sheets[0].pivot_tables[0]
    count = pt.values.add("Sales", function="count")
    assert len(pt.values) == 3
    assert count.source_field == "Sales"
    assert count.function == "count"
    # Excel picks the caption, which isn't known until the next payload
    with pytest.raises(NotImplementedError):
        count.name
    with pytest.raises(NotImplementedError):
        count.number_format
    assert repr(count) == "<PivotValueField '?' in 'PivotTable1'>"
    assert pt.values[2].source_field == "Sales"
    with pytest.raises(KeyError):
        pt.values["Count of Sales"]
    count.number_format = "0.0"
    assert count.number_format == "0.0"
    count.name = "Sales Count"
    assert count.name == "Sales Count"
    assert pt.values["Sales Count"].function == "count"
    # an explicit name survives a function change
    count.function = "average"
    assert count.name == "Sales Count"
    full = pt.values.add("Qty", function="sum", name="Total Qty", number_format="#,##0")
    assert full.name == "Total Qty"
    assert full.number_format == "#,##0"
    assert full.function == "sum"
    plain = pt.values.add("Qty")
    assert plain.function is None
    # an automatic caption changes with the function, so it's unknown now
    auto = pt.values["Sum of Sales"]
    auto.function = "max"
    with pytest.raises(NotImplementedError):
        auto.name
    with pytest.raises(ValueError, match="Invalid function"):
        pt.values.add("Qty", function="total")
    with pytest.raises(ValueError, match="Invalid function"):
        auto.function = "total"
    assert [(a["func"], a["args"]) for a in _actions(pivot_book)] == [
        ("addPivotValueField", [0, "Sales", "Count", None, None]),
        ("setPivotValueField", [0, 2, "number_format", "0.0"]),
        ("setPivotValueField", [0, 2, "name", "Sales Count"]),
        ("setPivotValueField", [0, 2, "function", "Average"]),
        ("addPivotValueField", [0, "Qty", "Sum", "Total Qty", "#,##0"]),
        ("addPivotValueField", [0, "Qty", None, None, None]),
        ("setPivotValueField", [0, 0, "function", "Max"]),
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pivot_value_field_remove(pivot_book):
    pt = pivot_book.sheets[0].pivot_tables[0]
    first, second = pt.values[0], pt.values[1]
    alias = pt.values["Sum of Sales"]
    first.remove()
    assert [v.name for v in pt.values] == ["Count of Qty"]
    # the retained wrapper resolves its shifted position
    second.number_format = "0.00"
    assert pt.values[0].number_format == "0.00"
    with pytest.raises(KeyError):
        alias.name = "x"
    with pytest.raises(KeyError):
        first.remove()
    assert [(a["func"], a["args"]) for a in _actions(pivot_book)] == [
        ("removePivotValueField", [0, 0]),
        ("setPivotValueField", [0, 0, "number_format", "0.00"]),
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pivot_table_delete(pivot_book):
    sheet = pivot_book.sheets[0]
    first, second = sheet.pivot_tables[0], sheet.pivot_tables["PivotTable2"]
    row_field = first.rows[0]
    first.delete()
    assert [pt.name for pt in sheet.pivot_tables] == ["PivotTable2"]
    # the retained wrapper of the other pivot table resolves its new index
    second.name = "Remaining"
    assert sheet.pivot_tables[0].name == "Remaining"
    for fn in (lambda: first.delete(), lambda: setattr(first, "name", "x")):
        with pytest.raises(KeyError):
            fn()
    with pytest.raises(KeyError):
        row_field.remove()
    assert [(a["func"], a["args"]) for a in _actions(pivot_book)] == [
        ("deletePivotTable", [0]),
        ("setPivotTableName", [0, "Remaining"]),
    ]


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pivot_tables_add(pivot_book):
    report = pivot_book.sheets[0]
    source = pivot_book.sheets[1]["A1:C3"]
    pt = report.pivot_tables.add(source=source, destination=report["E3"])
    assert pt.name == "PivotTable3"
    assert pt.parent == report
    assert len(report.pivot_tables) == 3
    assert pt.field_names == []
    assert pt.layout == "compact"
    assert pt.show_row_grand_totals is True
    assert list(pt.rows) == []
    # default names are unique across the workbook
    pivot_book.sheets[1].api["pivot_tables"].append({"name": "pivottable4"})
    pt2 = report.pivot_tables.add(
        source=report.tables[0],
        destination=report["H3"],
        rows="Region",
        columns=["Year"],
        filters="Product",
        values={"Sales": "sum", "Qty": None},
        layout="outline",
    )
    assert pt2.name == "PivotTable5"
    assert [f.name for f in pt2.rows] == ["Region"]
    assert [f.name for f in pt2.columns] == ["Year"]
    assert [f.name for f in pt2.filters] == ["Product"]
    assert [v.source_field for v in pt2.values] == ["Sales", "Qty"]
    assert pt2.layout == "outline"
    pt3 = report.pivot_tables.add(
        source,
        report["K3"],
        name="Twice",
        values=[("Sales", "sum"), ("Sales", "count")],
    )
    assert [(v.source_field, v.function) for v in pt3.values] == [
        ("Sales", "sum"),
        ("Sales", "count"),
    ]
    actions = [
        (a["func"], a["args"], a["sheet_position"]) for a in _actions(pivot_book)
    ]
    assert actions[0] == (
        "addPivotTable",
        ["PivotTable3", "range", "'Sheet2'!$A$1:$C$3", "$E$3"],
        0,
    )
    assert actions[1] == (
        "addPivotTable",
        ["PivotTable5", "table", report.tables[0].name, "$H$3"],
        0,
    )
    # pt2 is the fourth pivot table on the sheet
    assert [a[:2] for a in actions[2:8]] == [
        ("addPivotField", [3, "rows", "Region"]),
        ("addPivotField", [3, "columns", "Year"]),
        ("addPivotField", [3, "filters", "Product"]),
        ("addPivotValueField", [3, "Sales", "Sum", None, None]),
        ("addPivotValueField", [3, "Qty", None, None, None]),
        ("setPivotLayout", [3, "layout", "Outline"]),
    ]
    assert actions[8] == (
        "addPivotTable",
        ["Twice", "range", "'Sheet2'!$A$1:$C$3", "$K$3"],
        0,
    )
    # a source on a sheet with a quote-worthy name
    pt4 = pivot_book.sheets[1].pivot_tables.add(
        report["A1:B2"], pivot_book.sheets[1]["A10"]
    )
    assert pt4.parent == pivot_book.sheets[1]
    last = _actions(pivot_book)[-1]
    assert last["args"][2] == "'Sheet 1'!$A$1:$B$2"
    assert last["sheet_position"] == 1


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pivot_tables_add_errors(pivot_book):
    from xlwings import XlwingsError

    report = pivot_book.sheets[0]
    source = pivot_book.sheets[1]["A1:C3"]
    with pytest.raises(ValueError, match="destination"):
        report.pivot_tables.add(source, pivot_book.sheets[1]["A3"])
    with pytest.raises(XlwingsError, match="already exists"):
        report.pivot_tables.add(source, report["E3"], name="PivotTable1")
    with pytest.raises(TypeError):
        report.pivot_tables.add("A1:C3", report["E3"])
    with pytest.raises(ValueError, match="Invalid function"):
        report.pivot_tables.add(source, report["E3"], values={"Sales": "total"})
    with pytest.raises(ValueError, match="Invalid layout"):
        report.pivot_tables.add(source, report["E3"], layout="wide")
    with pytest.raises(TypeError):
        report.pivot_tables.add(source, report["E3"], rows=[1])
    for values in ({42: "sum"}, [("Sales", "sum"), (42, "sum")], [(None, None)]):
        with pytest.raises(TypeError, match="field name must be a string"):
            report.pivot_tables.add(source, report["E3"], values=values)
    assert _actions(pivot_book) == []
    assert len(report.pivot_tables) == 2


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pivot_tables_added_sheet(pivot_book):
    sheet = pivot_book.sheets.add("fresh")
    assert len(sheet.pivot_tables) == 0
    pt = sheet.pivot_tables.add(pivot_book.sheets[0]["A1:B2"], sheet["A1"])
    assert pt.name == "PivotTable3"
    assert _actions(pivot_book)[-1]["sheet_position"] == sheet.index - 1


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
@pytest.mark.parametrize("client", ["Microsoft Office Scripts", "Google Apps Script"])
def test_pivot_tables_unsupported_client(client):
    payload = json.loads(json.dumps(data))
    payload["client"] = client
    book = _gridlines_book(payload)
    try:
        for sheet in (book.sheets[0], book.sheets.add()):
            with pytest.raises(NotImplementedError, match="Office.js"):
                sheet.pivot_tables
        assert book.json()["actions"][-1]["func"] == "addSheet"
    finally:
        book.close()


@pytest.mark.skipif(engine != "remote", reason="requires remote engine")
def test_pivot_tables_unsupported_excel():
    # the client sends null when Excel lacks the ExcelApi 1.8 pivot API
    payload = _pivot_payload()
    payload["sheets"][0]["pivot_tables"] = None
    book = _gridlines_book(payload)
    try:
        with pytest.raises(NotImplementedError, match="1.8"):
            book.sheets[0].pivot_tables
        assert len(book.sheets[1].pivot_tables) == 0
    finally:
        book.close()
