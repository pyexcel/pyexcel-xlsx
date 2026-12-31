import os
from io import BytesIO
from unittest import TestCase

from pyexcel_xlsx import get_data
from pyexcel_xlsx.xlsxw import XLSXWriter as Writer

from . import base


def test_lowercase_sheet_name():
    stream = BytesIO()
    writer = Writer(stream, "xlsx")
    writer.write({"sheet": [[42]]})
    writer.close()

    stream.seek(0)
    assert get_data(stream) == {"sheet": [[42]]}


class TestNativeXLSXWriter(TestCase):
    def test_write_book(self):
        self.content = {
            "Sheet1": [[1, 1, 1, 1], [2, 2, 2, 2], [3, 3, 3, 3]],
            "Sheet2": [[4, 4, 4, 4], [5, 5, 5, 5], [6, 6, 6, 6]],
            "Sheet3": [["X", "Y", "Z"], [1, 4, 7], [2, 5, 8], [3, 6, 9]],
        }
        self.testfile = "writer.xlsx"
        writer = Writer(self.testfile, "xlsx")
        writer.write(self.content)
        writer.close()
        content = get_data(self.testfile, library="pyexcel-xlsx")
        for key in content.keys():
            content[key] = list(content[key])
        assert content == self.content

    def tearDown(self):
        if os.path.exists(self.testfile):
            os.unlink(self.testfile)


class TestxlsxnCSVWriter(base.PyexcelWriterBase):
    def setUp(self):
        self.testfile = "test.xlsx"
        self.testfile2 = "test.csv"

    def tearDown(self):
        if os.path.exists(self.testfile):
            os.unlink(self.testfile)
        if os.path.exists(self.testfile2):
            os.unlink(self.testfile2)


class TestxlsxHatWriter(base.PyexcelHatWriterBase):
    def setUp(self):
        self.testfile = "test.xlsx"

    def tearDown(self):
        if os.path.exists(self.testfile):
            os.unlink(self.testfile)
