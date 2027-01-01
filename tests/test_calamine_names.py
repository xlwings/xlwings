"""Defined names on worksheets whose name contains an apostrophe (calamine engine)."""

from types import SimpleNamespace

import pytest

import xlwings as xw
from xlwings.pro import _xlcalamine


def _patch_reader(monkeypatch, sheet_names, defined_names):
    monkeypatch.setattr(
        _xlcalamine.xlwingslib, "get_sheet_names", lambda filename: sheet_names
    )
    monkeypatch.setattr(
        _xlcalamine.xlwingslib, "get_defined_names", lambda filename: defined_names
    )


def test_defined_names_with_quoted_sheet_names(monkeypatch, tmp_path):
    # xw.Book() requires the file to exist; the reader bindings are patched.
    path = tmp_path / "book.xlsx"
    path.write_bytes(b"")
    _patch_reader(
        monkeypatch,
        ["Bob's data", "Sheet2"],
        [("MyName", "'Bob''s data'!$A$1:$B$2"), ("Other", "Sheet2!$C$3")],
    )
    book = xw.Book(str(path), mode="r")
    try:
        assert [(name.name, name.refers_to) for name in book.names] == [
            ("MyName", "='Bob''s data'!$A$1:$B$2"),
            ("Other", "=Sheet2!$C$3"),
        ]
        assert book.names["MyName"].refers_to_range.address == "$A$1:$B$2"
    finally:
        book.close()


@pytest.mark.parametrize(
    ("sheet_name", "ref"),
    [
        ("'quoted'", "'''quoted'''!$A$1"),
        ("Bob's", "'Bob''s'!$B$2"),
        ("Wow!", "'Wow!'!$C$1"),
        ("Sheet 1", "'Sheet 1'!$D$4"),
        ("Sheet1", "Sheet1!$E$5"),
    ],
)
def test_quoted_sheet_references_round_trip(monkeypatch, sheet_name, ref):
    _patch_reader(monkeypatch, [sheet_name], [("MyName", ref)])
    books = _xlcalamine.Books(app=SimpleNamespace(pid=1))
    book = books.open("book.xlsx")
    name = book.names("MyName")
    assert name.refers_to == f"={ref}"
    assert book.api["names"][0]["sheet_index"] == 0
    assert book.api["names"][0]["address"] == ref.rpartition("!")[2]


def test_defined_names_without_sheet_are_still_skipped(monkeypatch):
    _patch_reader(
        monkeypatch,
        ["Sheet1"],
        [("MyConst", "42"), ("MyRange", "Sheet1!$A$1")],
    )
    books = _xlcalamine.Books(app=SimpleNamespace(pid=1))
    book = books.open("book.xlsx")
    assert len(book.names) == 1
    assert book.names("MyRange").refers_to == "=Sheet1!$A$1"
