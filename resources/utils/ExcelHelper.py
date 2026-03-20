import json
import os
from copy import copy
from datetime import datetime

from openpyxl import load_workbook
from robot.api import logger


COLUMN_MAP = {
    "test_name": None,
    "base_url": None,
    "endpoint": None,
    "method": None,
    "headers": None,
    "payload": None,
    "expected_status": None,
    "expected_response": None,
    "actual_status": None,
    "response_body": None,
    "test_result": None,
    "error_message": None,
}

RESULT_COLUMNS = ["actual_status", "response_body", "test_result", "error_message"]


class ExcelHelper:

    ROBOT_LIBRARY_SCOPE = 'GLOBAL'

    def __init__(self):
        self._workbook = None
        self._sheet = None
        self._filepath = None
        self._column_index = {}
        self._data_rows = []

    def open_excel(self, filepath, sheet_name="TestCases"):
        abs_path = os.path.abspath(filepath)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"Excel file not found: {abs_path}")
        self._filepath = abs_path
        self._workbook = load_workbook(abs_path)
        self._sheet = self._workbook[sheet_name]
        self._build_column_index()
        self._read_data_rows()
        logger.info(f"Opened Excel: {abs_path}, sheet: {sheet_name}, rows: {len(self._data_rows)}")

    def _build_column_index(self):
        header_row = self._sheet[1]
        for cell in header_row:
            name = str(cell.value).strip().lower() if cell.value else ""
            if name in COLUMN_MAP:
                self._column_index[name] = cell.column
        missing = [k for k in ["test_name", "endpoint", "method", "expected_status"] if k not in self._column_index]
        if missing:
            raise ValueError(f"Missing required columns in Excel: {missing}")

    def _read_data_rows(self):
        self._data_rows = []
        for row_num in range(2, self._sheet.max_row + 1):
            test_name = self._get_cell_value(row_num, "test_name")
            if not test_name:
                continue
            self._data_rows.append(row_num)

    def get_test_count(self):
        return len(self._data_rows)

    def get_test_data(self, index):
        """Return a dictionary for the test case at the given 0-based index."""
        row_num = self._data_rows[int(index)]
        data = {}
        for col_name in COLUMN_MAP:
            data[col_name] = self._get_cell_value(row_num, col_name) or ""
        data["_row_num"] = row_num
        return data

    def write_result(self, index, actual_status, response_body, test_result, error_message=""):
        row_num = self._data_rows[int(index)]
        self._set_cell_value(row_num, "actual_status", str(actual_status))
        body_text = self._truncate(str(response_body), 30000)
        self._set_cell_value(row_num, "response_body", body_text)
        self._set_cell_value(row_num, "test_result", test_result)
        self._set_cell_value(row_num, "error_message", str(error_message) if error_message else "")

    def save_excel(self):
        if self._workbook and self._filepath:
            self._workbook.save(self._filepath)
            logger.info(f"Saved Excel: {self._filepath}")

    def close_excel(self):
        if self._workbook:
            self._workbook.close()
            self._workbook = None

    def _get_cell_value(self, row, col_name):
        col_idx = self._column_index.get(col_name)
        if col_idx is None:
            return None
        value = self._sheet.cell(row=row, column=col_idx).value
        return str(value).strip() if value is not None else None

    def _set_cell_value(self, row, col_name, value):
        col_idx = self._column_index.get(col_name)
        if col_idx is None:
            for col_n in RESULT_COLUMNS:
                if col_n not in self._column_index:
                    next_col = self._sheet.max_column + 1
                    self._sheet.cell(row=1, column=next_col, value=col_n)
                    self._column_index[col_n] = next_col
            col_idx = self._column_index.get(col_name)
        if col_idx:
            self._sheet.cell(row=row, column=col_idx, value=value)

    @staticmethod
    def parse_json_safe(json_string):
        """Parse a JSON string safely; return empty dict on failure."""
        if not json_string or str(json_string).strip() == "":
            return {}
        try:
            return json.loads(str(json_string))
        except (json.JSONDecodeError, TypeError) as e:
            logger.warn(f"Failed to parse JSON: {e} | raw: {json_string}")
            return {}

    @staticmethod
    def _truncate(text, max_len=30000):
        if len(text) > max_len:
            return text[:max_len] + "...[TRUNCATED]"
        return text
