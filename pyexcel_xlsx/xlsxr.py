"""
pyexcel_xlsx.xlsxr
~~~~~~~~~~~~~~~~~~~

Read xlsx file format using openpyxl

:copyright: (c) 2015-2025 by Onni Software Ltd & its contributors
:license: New BSD License
"""

import os
from io import BytesIO
from bisect import bisect_left, bisect_right
from contextlib import ExitStack

import openpyxl
from openpyxl.reader.excel import ExcelReader
from pyexcel_io.plugin_api import ISheet, IReader, NamedContent


class FastSheet(ISheet):
    """
    Iterate through rows
    """

    def __init__(self, sheet, **_):
        self.xlsx_sheet = sheet

    def row_iterator(self):
        """
        openpyxl row iterator

        http://openpyxl.readthedocs.io/en/default/optimized.html
        """
        for row in self.xlsx_sheet.rows:
            yield row

    def column_iterator(self, row):
        """
        a generator for the values in a row
        """
        for cell in row:
            yield cell.value


class MergedCell(object):
    def __init__(self, cell_ranges):
        self.__cl, self.__rl, self.__ch, self.__rh = cell_ranges.bounds
        self.value = None

    def register_cells(self, registry):
        for rowx in range(self.__rl, self.__rh + 1):
            for colx in range(self.__cl, self.__ch + 1):
                key = "%s-%s" % (rowx, colx)
                registry[key] = self

    def bottom_row(self):
        return self.__rh

    def right_column(self):
        return self.__ch


class SlowSheet(FastSheet):
    """
    This sheet will be slower because it does not use readonly sheet
    """

    def __init__(self, sheet, skip_hidden_row_and_column=True, **keywords):
        self.xlsx_sheet = sheet
        self._skip_hidden_row_and_column = skip_hidden_row_and_column
        self._keywords = keywords
        self._hidden_by_column = {}
        self._hidden_groups = None
        self.__merged_cells = {}
        self.max_row = 0
        self.max_column = 0
        self.__sheet_max_row = sheet.max_row
        self.__sheet_max_column = sheet.max_column
        for ranges in list(sheet.merged_cells.ranges)[:]:
            merged_cells = MergedCell(ranges)
            # the first cell holds the value, but it can be in a hidden row or
            # column that is never read
            merged_cells.value = sheet.cell(
                ranges.min_row, ranges.min_col
            ).value
            merged_cells.register_cells(self.__merged_cells)
            if self.max_row < merged_cells.bottom_row():
                self.max_row = merged_cells.bottom_row()
            if self.max_column < merged_cells.right_column():
                self.max_column = merged_cells.right_column()

    def row_iterator(self):
        """
        skip hidden rows
        """
        self._hidden_by_column.clear()
        self._hidden_groups = None
        for row_index, row in enumerate(self.xlsx_sheet.rows, 1):
            if (
                not self._skip_hidden_row_and_column
                or self.xlsx_sheet.row_dimensions[row_index].hidden is False
            ):
                yield (row, row_index)
        if self.max_row > self.__sheet_max_row:
            for i in range(self.__sheet_max_row, self.max_row):
                data = [None] * self.__sheet_max_column
                yield (data, i + 1)

    def column_iterator(self, row_struct):
        """
        skip hidden columns
        """
        row, row_index = row_struct
        for column_index, cell in enumerate(row, 1):
            if not (
                self._skip_hidden_row_and_column
                and self._is_column_hidden(column_index)
            ):
                if cell:
                    value = cell.value
                else:
                    value = ""
                if value is None:
                    value = ""
                value = self._merged_cells(row_index, column_index, value)
                yield value
        if self.max_column > self.__sheet_max_column:
            for i in range(self.__sheet_max_column, self.max_column):
                if not self._is_column_hidden(i + 1):
                    value = self._merged_cells(row_index, i + 1, "")
                    yield value

    def _is_column_hidden(self, column_index):
        hidden = self._hidden_by_column
        if column_index not in hidden:
            hidden[column_index] = self._lookup_column_hidden(column_index)
        return hidden[column_index]

    def _lookup_column_hidden(self, column_index):
        dimensions = self.xlsx_sheet.column_dimensions
        letter = openpyxl.utils.get_column_letter(column_index)
        dimension = dimensions.get(letter)
        if dimension is not None:
            return dimension.hidden
        if self._hidden_groups is None:
            starts, ends = [], []
            for group in dimensions.values():
                if (
                    group.hidden
                    and group.min is not None
                    and group.max is not None
                    and group.min <= group.max
                ):
                    starts.append(group.min)
                    ends.append(group.max)
            self._hidden_groups = sorted(starts), sorted(ends)
        starts, ends = self._hidden_groups
        # A group covers this column if more groups have started than
        # ended strictly before it. This also handles overlapping groups.
        return bisect_right(starts, column_index) > bisect_left(
            ends, column_index
        )

    def _merged_cells(self, row, column, value):
        ret = value
        if self.__merged_cells:
            merged_cell = self.__merged_cells.get("%s-%s" % (row, column))
            if merged_cell:
                if merged_cell.value is not None:
                    ret = merged_cell.value
                else:
                    merged_cell.value = value
        return ret


class XLSXBook(IReader):
    """
    Open xlsx as read only mode
    """

    def __init__(
        self,
        file_alike_object,
        file_type,
        skip_hidden_sheets=True,
        detect_merged_cells=False,
        skip_hidden_row_and_column=True,
        **keywords
    ):
        self.skip_hidden_sheets = skip_hidden_sheets
        self.skip_hidden_row_and_column = skip_hidden_row_and_column
        self.detect_merged_cells = detect_merged_cells
        self.keywords = keywords
        self._resources = ExitStack()
        if isinstance(file_alike_object, (str, bytes, os.PathLike)):
            file_alike_object = self._resources.enter_context(
                open(file_alike_object, "rb")
            )
        try:
            self._load_the_excel_file(file_alike_object)
        except BaseException:
            self._resources.close()
            raise

    def read_sheet(self, sheet_index):
        native_sheet = self.content_array[sheet_index].payload
        if self.skip_hidden_row_and_column or self.detect_merged_cells:
            sheet = SlowSheet(
                native_sheet,
                skip_hidden_row_and_column=self.skip_hidden_row_and_column,
                **self.keywords
            )
        else:
            sheet = FastSheet(native_sheet, **self.keywords)
        return sheet

    def close(self):
        try:
            if self.xlsx_book is not None:
                self.xlsx_book.close()
        finally:
            self.xlsx_book = None
            self._resources.close()

    def _load_the_excel_file(self, file_alike_object):
        read_only_flag = True
        if self.skip_hidden_row_and_column or self.detect_merged_cells:
            read_only_flag = False
        reader = ExcelReader(
            file_alike_object,
            data_only=True,
            read_only=read_only_flag,
        )
        reader.read()
        self.xlsx_book = reader.wb
        states = None
        self.content_array = []
        for sheet_name, sheet in zip(
            self.xlsx_book.sheetnames, self.xlsx_book
        ):
            # openpyxl < 3.0.4 omits sheet_state on read-only worksheets.
            if self.skip_hidden_sheets and not hasattr(sheet, "sheet_state"):
                if states is None:
                    states = {s.name: s.state for s in reader.parser.sheets}
                sheet.sheet_state = states[sheet.title]
            if self.skip_hidden_sheets and sheet.sheet_state == "hidden":
                continue
            self.content_array.append(NamedContent(sheet_name, sheet))


class XLSXBookInContent(XLSXBook):
    """
    Open xlsx as read only mode
    """

    def __init__(self, file_content, file_type, **keywords):
        io = BytesIO(file_content)
        super().__init__(io, file_type, **keywords)
