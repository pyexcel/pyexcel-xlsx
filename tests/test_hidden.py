import os
from io import BytesIO
from unittest.mock import patch

from openpyxl import Workbook
from pyexcel_xlsx import get_data
from pyexcel_xlsx.xlsxr import SlowSheet

from .nose_tools import eq_


def test_hidden_row():
    data = get_data(
        os.path.join("tests", "fixtures", "hidden.xlsx"),
        skip_hidden_row_and_column=True,
        library="pyexcel-xlsx",
    )
    expected = [[1, 2], [7, 9]]
    eq_(data["Sheet1"], expected)


def test_complex_hidden_sheets():
    data = get_data(
        os.path.join("tests", "fixtures", "complex_hidden_sheets.xlsx"),
        skip_hidden_row_and_column=True,
        library="pyexcel-xlsx",
    )
    expected = [[1, 3, 5, 7, 9], [31, 33, 35, 37, 39], [61, 63, 65, 67]]
    eq_(data["Sheet1"], expected)


def test_grouped_hidden_columns(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.append(list(range(1, 31)))
    sheet.append(list(range(31, 61)))
    sheet.column_dimensions["B"].width = 13
    sheet.column_dimensions.group("B", "D", hidden=True)
    sheet.column_dimensions["Z"].width = 13
    sheet.column_dimensions.group("Z", "AB", hidden=True)
    sheet.column_dimensions["F"].width = 13
    sheet.column_dimensions["F"].hidden = True
    path = tmp_path / "grouped-hidden.xlsx"
    book.save(path)
    book.close()

    result = get_data(
        str(path), skip_hidden_row_and_column=True, library="pyexcel-xlsx"
    )
    visible = [i for i in range(1, 31) if i not in (2, 3, 4, 6, 26, 27, 28)]
    eq_(result["Sheet"], [visible, [i + 30 for i in visible]])
    result = get_data(
        str(path), skip_hidden_row_and_column=False, library="pyexcel-xlsx"
    )
    eq_(result["Sheet"], [list(range(1, 31)), list(range(31, 61))])


def test_visible_column_overrides_hidden_group(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.append([1, 2, 3, 4, 5])
    sheet.column_dimensions["B"].width = 13
    sheet.column_dimensions.group("B", "D", hidden=True)
    sheet.column_dimensions["C"].width = 13
    sheet.column_dimensions["C"].hidden = False
    path = tmp_path / "visible-override.xlsx"
    book.save(path)
    book.close()

    eq_(get_data(str(path), library="pyexcel-xlsx")["Sheet"], [[1, 3, 5]])


def test_hidden_group_with_merged_cells():
    book = Workbook()
    sheet = book.active
    sheet.append(["visible", "hidden", None, None, "last"])
    sheet.merge_cells("B1:D2")
    sheet.column_dimensions["B"].width = 13
    sheet.column_dimensions.group("B", "D", hidden=True)
    stream = BytesIO()
    book.save(stream)
    book.close()
    result = get_data(
        file_content=stream.getvalue(),
        afile=None,
        file_type="xlsx",
        detect_merged_cells=True,
        library="pyexcel-xlsx",
    )
    eq_(result["Sheet"], [["visible", "last"], []])


def test_hidden_groups_are_not_rescanned_for_each_row():
    sheet = Workbook().active
    sheet.append([1, 2, 3, 4, 5])
    sheet.append([6, 7, 8, 9, 10])
    dimensions = sheet.column_dimensions
    dimensions.group("B", "D", hidden=True)
    dimensions["C"].hidden = False

    with patch.object(dimensions, "values", wraps=dimensions.values) as scans:
        reader = SlowSheet(sheet)
        rows = reader.row_iterator()
        eq_(list(reader.column_iterator(next(rows))), [1, 3, 5])
        first_row_scans = scans.call_count
        assert first_row_scans <= 1
        eq_(list(reader.column_iterator(next(rows))), [6, 8, 10])
        eq_(scans.call_count, first_row_scans)

    dimensions["C"].hidden = True
    dimensions["B"].max = 3
    first_row = next(reader.row_iterator())
    eq_(list(reader.column_iterator(first_row)), [1, 4, 5])


def test_read_only_hidden_sheets_without_sheet_state(monkeypatch):
    # Before openpyxl 3.0.4, read-only worksheets lacked sheet_state.
    from openpyxl.reader.excel import ExcelReader

    read_worksheets = ExcelReader.read_worksheets

    def read_without_state(reader):
        read_worksheets(reader)
        assert reader.read_only
        for sheet in reader.wb:
            if hasattr(sheet, "sheet_state"):
                del sheet.sheet_state

    monkeypatch.setattr(ExcelReader, "read_worksheets", read_without_state)
    path = os.path.join("tests", "fixtures", "hidden_sheets.xlsx")
    data = get_data(
        path, skip_hidden_row_and_column=False, library="pyexcel-xlsx"
    )
    assert data == {"shown": [["A", "B"]]}

    data = get_data(
        path,
        skip_hidden_row_and_column=False,
        skip_hidden_sheets=False,
        library="pyexcel-xlsx",
    )
    assert data["hidden"] == [["a", "b"]]
