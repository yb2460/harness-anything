import pytest

from cli_anything.wps.core import document, session


def test_windows_json(tmp_path):
    path = tmp_path / "报告.JSON"
    document.save_document(document.create_document(name="中文"), path)
    path.write_bytes(b"\xef\xbb\xbf" + path.read_bytes())
    assert document.open_document(path)["name"] == "中文"


def test_malformed_project(tmp_path):
    path = tmp_path / "broken.json"
    for raw in ("null", '{"version":"1","type":"writer","content":[1]}',
                '{"version":"1","type":"calc","sheets":[{"cells":[]}]}',
                '{"version":"1","type":"impress","slides":[],"metadata":null}'):
        path.write_text(raw, encoding="utf-8")
        with pytest.raises(ValueError):
            document.open_document(path)


def test_save_failure_keeps_state(tmp_path):
    s = session.Session()
    p = document.create_document()
    s.set_project(p, "original.json")
    s.snapshot("edit")
    before = p["metadata"]["modified"]
    with pytest.raises(OSError):
        s.save_session(str(tmp_path))
    assert p["metadata"]["modified"] == before
    assert s.is_modified() and s.project_path == "original.json"


def test_history_round_trip():
    s = session.Session()
    s.set_project(document.create_document())
    s.snapshot("rename")
    s.project["name"] = "v2"
    history = s.list_history()
    assert s.undo() == s.redo() == "rename"
    assert s.list_history() == history
    assert s.undo() == "rename"


def test_saved_revision(tmp_path):
    s = session.Session()
    s.set_project(document.create_document())
    s.snapshot("first")
    s.project["name"] = "v2"
    s.undo()
    assert not s.is_modified()
    s.redo()
    s.save_session(str(tmp_path / "p.json"))
    s.undo()
    assert s.status()["modified"]
    s.redo()
    assert not s.is_modified()
    s.undo()
    s.snapshot("different")
    s.project["name"] = "v3"
    assert s.is_modified() and not s.status()["redo_count"]
