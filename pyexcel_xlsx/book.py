"""
pyexcel_xlsx.book
~~~~~~~~~~~~~~~~~~~

Read xlsx file format using openpyxl

:copyright: (c) 2025 by Onni Software Ltd & its contributors
:license: New BSD License
"""

import openpyxl


class Sheet(object):
    def __init__(self, xlsx_sheet):
        self.xlsx_sheet = xlsx_sheet

    def __getitem__(self, cell):
        return self.xlsx_sheet[cell]

    def __setitem__(self, cell, value):
        self.xlsx_sheet[cell] = value

    def append(self, data):
        self.xlsx_sheet.append(data)


class Book(object):
    def __init__(self, file_name):
        self.xlsx_book = openpyxl.load_workbook(
            filename=file_name,
        )

    def save(self, file_name):
        self.xlsx_book.save(file_name)

    def close(self):
        self.xlsx_book.close()

    def _find_sheet(self, key):
        # Excel sheet titles are case-insensitive, but openpyxl lookup is not.
        lookup = key.lower()
        for title in self.xlsx_book.sheetnames:
            if title.lower() == lookup:
                return self.xlsx_book[title]

    def __getitem__(self, key):
        sheet = self._find_sheet(key)
        if sheet is None:
            sheet = self.xlsx_book.create_sheet(key)
        return Sheet(sheet)

    def __delitem__(self, other):
        sheet = self._find_sheet(other) if isinstance(other, str) else None
        if sheet is None:
            raise KeyError("Worksheet {0} does not exist.".format(other))
        self.xlsx_book.remove(sheet)
