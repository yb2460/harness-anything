import pytest

from cli_anything.wps.core import calc, document


def test_grid_edges():
    p = document.create_document("calc")
    assert calc.set_cell(p, "xfd1048576", 1)["ref"] == "XFD1048576"
    for bad in ("A0", "XFE1", "B1048577", "A1\n"):
        with pytest.raises(ValueError):
            calc.set_cell(p, bad, 1)


def test_invalid_batch_is_atomic():
    p = document.create_document("calc")
    for data in ([[1], "ab"], [[1], [None, {}]], {"x": 1}):
        with pytest.raises(ValueError):
            calc.set_range(p, "A1", data)
        assert not p["sheets"][0]["cells"]


def test_batch_edges():
    p = document.create_document("calc")
    for start in ("XFD1", "A1048576"):
        with pytest.raises(ValueError):
            calc.set_range(p, start, [[1, 2], [3]])
    assert not p["sheets"][0]["cells"]
    calc.set_range(p, "Z1", [[1, 2], [3]])
    assert calc.get_cell(p, "AA1")["value"] == 2


def test_bool_is_not_a_number():
    p = document.create_document("calc")
    assert calc.set_cell(p, "A1", False)["type"] == "boolean"
    calc.set_range(p, "B1", [[True, 0]])
    assert calc.get_cell(p, "B1")["type"] == "boolean"
    assert calc.get_cell(p, "C1")["type"] == "float"


def test_invalid_sheet_names():
    p = document.create_document("calc")
    for bad in (" ", "x" * 32, "a/b", "a\\b", "'x", "x]"):
        with pytest.raises(ValueError):
            calc.add_sheet(p, bad)
        with pytest.raises(ValueError):
            calc.rename_sheet(p, 0, bad)
    assert p["sheets"] == [{"name": "Sheet1", "cells": {}}]


def test_unique_tabs():
    p = document.create_document("calc")
    calc.add_sheet(p)
    assert calc.add_sheet(p)["name"] == "Sheet2"
    with pytest.raises(ValueError):
        calc.add_sheet(p, "SHEET1")
    with pytest.raises(ValueError):
        calc.rename_sheet(p, 1, "sheet1")
    assert calc.rename_sheet(p, 0, "sheet1")["name"] == "sheet1"


def test_last_sheet():
    p = document.create_document("calc")
    with pytest.raises(ValueError):
        calc.remove_sheet(p, 0)
    calc.set_cell(p, "A1", "still usable")


def test_merge_intersections():
    p = document.create_document("calc")
    calc.merge_cells(p, "Z1", "AA3")
    calc.merge_cells(p, "z1", "aa3")
    for start, end in (("Y2", "AB2"), ("AA3", "AB5"), ("C2", "A3"), ("A1", "A1")):
        with pytest.raises(ValueError):
            calc.merge_cells(p, start, end)
    calc.merge_cells(p, "AB1", "AB3")
    assert len(p["sheets"][0]["merged_cells"]) == 2
