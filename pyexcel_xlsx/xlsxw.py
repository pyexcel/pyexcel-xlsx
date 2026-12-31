"""
pyexcel_xlsx.xlsxw
~~~~~~~~~~~~~~~~~~~

Write xlsx file format using openpyxl

:copyright: (c) 2015-2025 by Onni Software Ltd & its contributors
:license: New BSD License
"""

import datetime

import openpyxl
from pyexcel_io import constants
from pyexcel_io.plugin_api import IWriter, ISheetWriter


def _drop_timezone(cell):
    """
    Excel has no time zones, so keep the local date and time
    """
    if isinstance(cell, (datetime.datetime, datetime.time)) and cell.tzinfo:
        return cell.replace(tzinfo=None)
    return cell


class XLSXSheetWriter(ISheetWriter):
    """
    Write data into xlsx sheet
    """

    def __init__(self, xlsx_sheet, sheet_name=constants.DEFAULT_SHEET_NAME):
        self._xlsx_sheet = xlsx_sheet
        self._xlsx_sheet.title = sheet_name

    def write_row(self, array):
        """
        write a row into the file
        """
        self._xlsx_sheet.append([_drop_timezone(cell) for cell in array])

    def close(self):
        pass


class XLSXWriter(IWriter):
    """
    Write data in write only mode
    """

    def __init__(self, file_alike_object, _, **keywords):
        self._file_alike_object = file_alike_object
        self._native_book = openpyxl.Workbook(write_only=True)

    def create_sheet(self, name):
        # Renaming the default "Sheet" to "sheet" makes it collide with itself.
        sheet = self._native_book.create_sheet(title=name)
        return XLSXSheetWriter(sheet, sheet.title if name else name)

    def close(self):
        """
        This call actually save the file
        """
        self._native_book.save(filename=self._file_alike_object)
