import builtins
from pathlib import Path
from zipfile import BadZipFile

import pytest
from pyexcel_xlsx import get_data
from pyexcel_xlsx.xlsxr import XLSXBook


def test_eager_read_closes_owned_path(tmp_path, monkeypatch):
    source_path = "tests/fixtures/date_field.xlsx"
    path = tmp_path / "test.xlsx"
    path.write_bytes(Path(source_path).read_bytes())
    opened = []

    def tracked_open(filename, mode):
        stream = builtins.open(filename, mode)
        opened.append(stream)
        return stream

    monkeypatch.setattr("pyexcel_xlsx.xlsxr.open", tracked_open, raising=False)

    assert "Sheet1" in get_data(str(path), library="pyexcel-xlsx")
    assert len(opened) == 1
    assert opened[0].closed


def test_reader_closes_owned_path_when_loading_fails(tmp_path, monkeypatch):
    path = tmp_path / "invalid.xlsx"
    path.write_bytes(b"not an xlsx file")
    opened = []

    def tracked_open(filename, mode):
        stream = builtins.open(filename, mode)
        opened.append(stream)
        return stream

    monkeypatch.setattr("pyexcel_xlsx.xlsxr.open", tracked_open, raising=False)

    with pytest.raises(BadZipFile):
        XLSXBook(path, "xlsx")

    assert opened[0].closed


def test_reader_does_not_close_caller_owned_stream():
    with open("tests/fixtures/date_field.xlsx", "rb") as stream:
        book = XLSXBook(stream, "xlsx")
        book.close()
        assert not stream.closed
