import os
from io import BytesIO

from openpyxl import Workbook
from pyexcel_xlsx import get_data
from openpyxl.chart import BarChart, Reference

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


def test_read_worksheet_names_and_visibility_with_a_chartsheet():
    workbook = Workbook()
    first = workbook.active
    first.title = "First"
    first.append([1])
    chart = BarChart()
    chart.add_data(Reference(first, min_col=1, min_row=1))
    workbook.create_chartsheet("Chart").add_chart(chart)
    private = workbook.create_sheet("Private")
    private.sheet_state = "veryHidden"
    private.append([3])
    workbook.create_sheet("Last").append([2])
    stream = BytesIO()
    workbook.save(stream)

    for skip_hidden in (True, False):
        for skip_hidden_rows in (True, False):
            data = get_data(
                BytesIO(stream.getvalue()),
                file_type="xlsx",
                skip_hidden_sheets=skip_hidden,
                skip_hidden_row_and_column=skip_hidden_rows,
                library="pyexcel-xlsx",
            )
            expected = (
                ["First", "Last"]
                if skip_hidden
                else ["First", "Private", "Last"]
            )
            eq_(list(data), expected)
            eq_(data["Last"], [[2]])
            if not skip_hidden:
                eq_(data["Private"], [[3]])
