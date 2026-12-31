import os
from io import BytesIO

from openpyxl import Workbook

from pyexcel_xlsx import get_data
from pyexcel_xlsx.xlsxr import MergedCell
from openpyxl.worksheet.cell_range import CellRange

from .nose_tools import eq_


def test_merged_cells():
    data = get_data(
        get_fixture("merged-cell-sheet.xlsx"),
        detect_merged_cells=True,
        library="pyexcel-xlsx",
    )
    expected = [[1, 2, 3], [1, 5, 6], [1, 8, 9], [10, 11, 11]]
    eq_(data["Sheet1"], expected)


def test_formulas_are_read_as_values_with_merged_cells():
    # the last column has formulas: =ROUND(C1*D1/360*(B1-A1),2)
    file_name = get_fixture("test8.xlsx")
    options = {"library": "pyexcel-xlsx"}
    expected = get_data(file_name, **options)
    eq_(round(expected["CNY"][0][4], 2), 13.89)
    for skip_hidden in (True, False):
        data = get_data(
            file_name,
            detect_merged_cells=True,
            skip_hidden_row_and_column=skip_hidden,
            **options
        )
        eq_(data["CNY"], expected["CNY"])


def test_complex_merged_cells():
    data = get_data(
        get_fixture("complex-merged-cells-sheet.xlsx"),
        detect_merged_cells=True,
        library="pyexcel-xlsx",
    )
    expected = [
        [1, 1, 2, 3, 15, 16, 22, 22, 24, 24],
        [1, 1, 4, 5, 15, 17, 22, 22, 24, 24],
        [6, 7, 8, 9, 15, 18, 22, 22, 24, 24],
        [10, 11, 11, 12, 19, 19, 23, 23, 24, 24],
        [13, 11, 11, 14, 20, 20, 23, 23, 24, 24],
        [21, 21, 21, 21, 21, 21, 23, 23, 24, 24],
        [25, 25, 25, 25, 25, 25, 25, 25, 25, 25],
        [25, 25, 25, 25, 25, 25, 25, 25, 25, 25],
    ]
    eq_(data["Sheet1"], expected)


def test_exploration():
    data = get_data(
        get_fixture("merged-sheet-exploration.xlsx"),
        detect_merged_cells=True,
        library="pyexcel-xlsx",
    )
    expected_sheet1 = [
        [1, 1, 1, 1, 1, 1],
        [2],
        [2],
        [2],
        [2],
        [2],
        [2],
        [2],
        [2],
        [2],
    ]
    eq_(data["Sheet1"], expected_sheet1)
    expected_sheet2 = [[3], [3], [3], [3, 4, 4, 4, 4, 4, 4], [3], [3], [3]]
    eq_(data["Sheet2"], expected_sheet2)
    expected_sheet3 = [
        ["", "", "", "", "", 2, 2, 2],
        [],
        [],
        [],
        ["", "", "", 5],
        ["", "", "", 5],
        ["", "", "", 5],
        ["", "", "", 5],
        ["", "", "", 5],
    ]
    eq_(data["Sheet3"], expected_sheet3)


def test_merged_cell_class():
    test_dict = {}
    merged_cell = MergedCell(CellRange(range_string="A7:J8"))
    merged_cell.register_cells(test_dict)
    keys = sorted(list(test_dict.keys()))
    expected = [
        "7-1",
        "7-10",
        "7-2",
        "7-3",
        "7-4",
        "7-5",
        "7-6",
        "7-7",
        "7-8",
        "7-9",
        "8-1",
        "8-10",
        "8-2",
        "8-3",
        "8-4",
        "8-5",
        "8-6",
        "8-7",
        "8-8",
        "8-9",
    ]
    eq_(keys, expected)
    eq_(merged_cell, test_dict["7-1"])
    eq_(merged_cell.bottom_row(), 8)
    eq_(merged_cell.right_column(), 10)


def get_fixture(file_name):
    return os.path.join("tests", "fixtures", file_name)


def test_merged_zero_and_false_keep_their_types():
    stream = BytesIO()
    book = Workbook()
    sheet = book.active
    sheet.merge_cells("A1:B2")
    sheet.merge_cells("C1:D2")
    sheet["A1"] = 0
    sheet["C1"] = False
    book.save(stream)
    stream.seek(0)

    data = get_data(stream, detect_merged_cells=True, library="pyexcel-xlsx")
    rows = data[sheet.title]
    eq_(rows, [[0, 0, False, False], [0, 0, False, False]])
    for row in rows:
        assert row[2] is False and row[3] is False
