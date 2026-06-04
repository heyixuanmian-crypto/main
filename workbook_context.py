from pathlib import Path

import xlsxwriter


DEFAULT_COLUMN_WIDTH = 10
MAX_COLUMN_WIDTH = 40


class WorkbookContext:
    def __init__(self, output_path):
        self.output_path = str(Path(output_path))
        self.workbook = xlsxwriter.Workbook(self.output_path)
        self.sheets = {}
        self.max_rows = {}
        self.max_cols = {}
        self.col_values = {}
        self._init_formats()

    def _init_formats(self):
        wb = self.workbook

        self.fmt_header = wb.add_format({
            "bold": True,
            "align": "center",
            "valign": "vcenter",
            "bg_color": "#D9EAF7",
            "border": 1,
            "text_wrap": True,
        })
        self.fmt_border = wb.add_format({"border": 1})
        self.fmt_center_border = wb.add_format({
            "border": 1,
            "align": "center",
            "valign": "vcenter",
        })
        self.fmt_int_border = wb.add_format({
            "border": 1,
            "num_format": "0",
        })
        self.fmt_float_border = wb.add_format({
            "border": 1,
            "num_format": "0.00",
        })
        self.fmt_datetime_border = wb.add_format({
            "border": 1,
            "num_format": "yyyy-mm-dd hh:mm:ss",
        })
        self.fmt_title = wb.add_format({
            "bold": True,
            "align": "center",
            "valign": "vcenter",
        })

    def add_sheet(self, sheet_name):
        if sheet_name in self.sheets:
            return self.sheets[sheet_name]

        sheet = self.workbook.add_worksheet(sheet_name)
        self.sheets[sheet_name] = sheet
        self.max_rows[sheet_name] = 0
        self.max_cols[sheet_name] = 0
        self.col_values[sheet_name] = {}
        return sheet

    def get_sheet(self, sheet_name):
        return self.sheets.get(sheet_name)

    def _track_cell(self, sheet_name, row, col, value):
        self.max_rows[sheet_name] = max(self.max_rows.get(sheet_name, 0), row)
        self.max_cols[sheet_name] = max(self.max_cols.get(sheet_name, 0), col)
        self.col_values.setdefault(sheet_name, {}).setdefault(col, []).append(value)

    def _calc_col_width(self, sheet_name, col_idx):
        values = self.col_values.get(sheet_name, {}).get(col_idx, [])
        if not values:
            return DEFAULT_COLUMN_WIDTH

        valid_values = [value for value in values if value is not None]
        if not valid_values:
            return DEFAULT_COLUMN_WIDTH

        return max(len(str(value)) for value in valid_values)

    def close(self):
        for sheet_name, sheet in self.sheets.items():
            max_col = self.max_cols.get(sheet_name, -1)
            for col_idx in range(max_col + 1):
                width = self._calc_col_width(sheet_name, col_idx)
                sheet.set_column(col_idx, col_idx, min(width + 2, MAX_COLUMN_WIDTH))
        self.workbook.close()

    def write(self, sheet_name, row, col, value, cell_format=None):
        sheet = self.add_sheet(sheet_name)
        sheet.write(row, col, value, cell_format)
        self._track_cell(sheet_name, row, col, value)

    def write_number(self, sheet_name, row, col, value, cell_format=None):
        sheet = self.add_sheet(sheet_name)
        sheet.write_number(row, col, value, cell_format)
        self._track_cell(sheet_name, row, col, value)

    def write_formula(self, sheet_name, row, col, formula, cell_format=None):
        sheet = self.add_sheet(sheet_name)
        sheet.write_formula(row, col, formula, cell_format)
        self._track_cell(sheet_name, row, col, formula)

    def write_dynamic_array_formula(self, sheet_name, first_row, first_col, last_row, last_col, formula, cell_format=None):
        sheet = self.add_sheet(sheet_name)
        sheet.write_dynamic_array_formula(first_row, first_col, last_row, last_col, formula, cell_format)
        self._track_cell(sheet_name, first_row, first_col, formula)

    def write_blank(self, sheet_name, row, col, value=None, cell_format=None):
        sheet = self.add_sheet(sheet_name)
        sheet.write_blank(row, col, value, cell_format)
        self._track_cell(sheet_name, row, col, "")

    def write_row(self, sheet_name, row, col, data, cell_format=None):
        sheet = self.add_sheet(sheet_name)
        sheet.write_row(row, col, data, cell_format)
        for offset, value in enumerate(data):
            self._track_cell(sheet_name, row, col + offset, value)

    def merge_range(self, sheet_name, first_row, first_col, last_row, last_col, data, cell_format=None):
        sheet = self.add_sheet(sheet_name)
        sheet.merge_range(first_row, first_col, last_row, last_col, data, cell_format)
        self._track_cell(sheet_name, first_row, first_col, data)

    def set_row(self, sheet_name, row, height):
        self.add_sheet(sheet_name).set_row(row, height)

    def set_column(self, sheet_name, first_col, last_col, width):
        self.add_sheet(sheet_name).set_column(first_col, last_col, width)

    def fill_blank_with_border(self, sheet_name, min_row, max_row, min_col, max_col, cell_format=None):
        sheet = self.add_sheet(sheet_name)
        for row_idx in range(min_row, max_row + 1):
            for col_idx in range(min_col, max_col + 1):
                sheet.write_blank(row_idx, col_idx, None, cell_format)
                self._track_cell(sheet_name, row_idx, col_idx, "")

    def autofilter(self, sheet_name, first_row, first_col, last_row, last_col):
        self.add_sheet(sheet_name).autofilter(first_row, first_col, last_row, last_col)
