import pytest

from cli_anything.wps.core import document, styles, writer


def test_table_shape_and_ownership():
    p = document.create_document()
    with pytest.raises(ValueError):
        writer.add_table(p, 1, 1, [["x", "y"]])
    assert not p["content"]
    row = ["x"]
    table = writer.add_table(p, 2, 1, [row, row])
    table["data"][0][0] = "y"
    assert row == table["data"][1] == ["x"]
