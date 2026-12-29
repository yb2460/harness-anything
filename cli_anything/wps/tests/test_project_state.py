import pytest

from cli_anything.wps.core import document, session


def test_windows_json(tmp_path):
    path = tmp_path / "报告.JSON"
    document.save_document(document.create_document(name="中文"), path)
    path.write_bytes(b"\xef\xbb\xbf" + path.read_bytes())
    assert document.open_document(path)["name"] == "中文"
