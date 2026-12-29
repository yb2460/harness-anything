import pytest

from cli_anything.wps.core import calc, document


def test_grid_edges():
    p = document.create_document("calc")
    assert calc.set_cell(p, "xfd1048576", 1)["ref"] == "XFD1048576"
    for bad in ("A0", "XFE1", "B1048577", "A1\n"):
        with pytest.raises(ValueError):
            calc.set_cell(p, bad, 1)
