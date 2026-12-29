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


def test_replace_only_text():
    p = document.create_document()
    table = writer.add_table(p, 1, 2, [[12, "12"]])
    with pytest.raises(ValueError):
        writer.find_replace(p, "", "x")
    writer.find_replace(p, "1", "a")
    assert table["data"] == [[12, "a2"]]


def test_count_matches_per_location():
    p = document.create_document()
    writer.add_paragraph(p, "xx")
    writer.add_list(p, ["xxx"])
    writer.add_table(p, 1, 1, [["xx"]])
    assert writer.find_replace(p, "x", "x")["replaced"] == 0
    result = writer.find_replace(p, "x", "y")
    assert result["replaced"] == 7
    assert len(result["details"]) == 3


def test_create_preserves_original():
    p = document.create_document()
    props = {"bold": True}
    styles.create_style(p, "Body", properties=props)
    props.clear()
    with pytest.raises(ValueError):
        styles.create_style(p, "Body")
    assert styles.get_style(p, "Body")["properties"]["bold"]


def test_failed_modify_preserves_properties():
    p = document.create_document()
    styles.create_style(p, "Body")
    with pytest.raises(ValueError):
        styles.modify_style(p, "Body", {"bold": True}, family="invalid")
    assert not styles.get_style(p, "Body")["properties"]


def test_style_cascade():
    p = document.create_document()
    writer.add_paragraph(p, "body")
    styles.create_style(p, "A", properties={"bold": True, "italic": True})
    styles.create_style(p, "B", parent="A")
    styles.create_style(p, "C", parent="B", properties={"bold": False})
    styles.apply_style(p, "C", 0)
    assert p["content"][0]["style"] == {"italic": True, "bold": False}
    p["styles"]["A"]["parent"] = "C"
    with pytest.raises(ValueError):
        styles.apply_style(p, "C", 0)


def test_parent_integrity():
    p = document.create_document()
    with pytest.raises(ValueError):
        styles.create_style(p, "B", parent="A")
    styles.create_style(p, "A")
    styles.create_style(p, "B", parent="A")
    with pytest.raises(ValueError):
        styles.modify_style(p, "A", parent="B")
    with pytest.raises(ValueError):
        styles.remove_style(p, "A")
    styles.modify_style(p, "B", parent="")
    assert styles.remove_style(p, "A")["removed"]
