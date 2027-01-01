import os

import pytest
from openpyxl import Workbook, load_workbook
from pyexcel_xlsx import get_data
from pyexcel_xlsx.book import Book

from .nose_tools import eq_


def test_book():
    test_file = "book_test.xlsx"
    book = Book(os.path.join("tests", "fixtures", "date_field.xlsx"))
    sheet = book["Sheet2"]
    sheet["A1"] = "Test"
    book.save(test_file)
    book.close()

    data = get_data(test_file)
    eq_(data["Sheet2"], [["Test"]])
    os.unlink(test_file)


def test_create_new_sheet():
    test_file = "book_test.xlsx"
    book = Book(os.path.join("tests", "fixtures", "date_field.xlsx"))
    sheet = book["alien"]
    sheet["A1"] = "Test"
    book.save(test_file)
    book.close()

    data = get_data(test_file)
    eq_(data["alien"], [["Test"]])
    os.unlink(test_file)


def test_create_append_new_data():
    test_file = "book_test.xlsx"
    book = Book(os.path.join("tests", "fixtures", "date_field.xlsx"))
    sheet = book["alien"]
    sheet.append([1, 2, 3])
    sheet.append([3, 4, 5])
    book.save(test_file)
    book.close()

    data = get_data(test_file)
    eq_(data["alien"], [[1, 2, 3], [3, 4, 5]])
    os.unlink(test_file)


def test_existing_sheet_lookup_ignores_title_case(tmp_path):
    path = tmp_path / "sales.xlsx"
    original = Workbook()
    original.active.title = "Sales"
    original.active["A1"] = 7
    original.save(path)
    original.close()
    book = Book(path)
    try:
        sheet = book["sales"]
        assert sheet["A1"].value == 7
        sheet["B1"] = 11
        book.save(path)
    finally:
        book.close()
    result = load_workbook(path)
    try:
        assert result.sheetnames == ["Sales"]
        assert result["Sales"]["B1"].value == 11
    finally:
        result.close()


def test_delete_existing_sheet_ignores_title_case(tmp_path):
    path = tmp_path / "case-delete.xlsx"
    original = Workbook()
    original.active.title = "Sales"
    original.create_sheet("Keep")
    original.save(path)
    original.close()

    book = Book(path)
    try:
        del book["sales"]
        with pytest.raises(KeyError):
            del book["missing"]
        assert book.xlsx_book.sheetnames == ["Keep"]
        book.save(path)
    finally:
        book.close()

    result = load_workbook(path)
    try:
        assert result.sheetnames == ["Keep"]
    finally:
        result.close()
