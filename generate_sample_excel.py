"""Generate sample Excel test data for API automation framework."""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

OUTPUT_PATH = "data/api_test_data.xlsx"
SHEET_NAME = "TestCases"

HEADERS = [
    "test_name",
    "base_url",
    "endpoint",
    "method",
    "headers",
    "payload",
    "expected_status",
    "expected_response",
    "actual_status",
    "response_body",
    "test_result",
    "error_message",
]

SAMPLE_DATA = [
    {
        "test_name": "Get All Posts",
        "base_url": "",
        "endpoint": "/posts",
        "method": "GET",
        "headers": json.dumps({"Content-Type": "application/json"}),
        "payload": "",
        "expected_status": "200",
        "expected_response": "",
    },
    {
        "test_name": "Get Single Post",
        "base_url": "",
        "endpoint": "/posts/1",
        "method": "GET",
        "headers": json.dumps({"Content-Type": "application/json"}),
        "payload": "",
        "expected_status": "200",
        "expected_response": json.dumps({"id": 1, "userId": 1}),
    },
    {
        "test_name": "Create New Post",
        "base_url": "",
        "endpoint": "/posts",
        "method": "POST",
        "headers": json.dumps({"Content-Type": "application/json"}),
        "payload": json.dumps({"title": "Test Post", "body": "This is a test", "userId": 1}),
        "expected_status": "201",
        "expected_response": "",
    },
    {
        "test_name": "Update Post",
        "base_url": "",
        "endpoint": "/posts/1",
        "method": "PUT",
        "headers": json.dumps({"Content-Type": "application/json"}),
        "payload": json.dumps({"id": 1, "title": "Updated Title", "body": "Updated body", "userId": 1}),
        "expected_status": "200",
        "expected_response": json.dumps({"id": 1}),
    },
    {
        "test_name": "Delete Post",
        "base_url": "",
        "endpoint": "/posts/1",
        "method": "DELETE",
        "headers": json.dumps({"Content-Type": "application/json"}),
        "payload": "",
        "expected_status": "200",
        "expected_response": "",
    },
    {
        "test_name": "Get Users",
        "base_url": "",
        "endpoint": "/users",
        "method": "GET",
        "headers": json.dumps({"Content-Type": "application/json"}),
        "payload": "",
        "expected_status": "200",
        "expected_response": "",
    },
    {
        "test_name": "Get Non-Existent Resource",
        "base_url": "",
        "endpoint": "/posts/99999",
        "method": "GET",
        "headers": json.dumps({"Content-Type": "application/json"}),
        "payload": "",
        "expected_status": "404",
        "expected_response": "",
    },
    {
        "test_name": "Custom Base URL Test",
        "base_url": "https://jsonplaceholder.typicode.com",
        "endpoint": "/comments?postId=1",
        "method": "GET",
        "headers": json.dumps({"Content-Type": "application/json"}),
        "payload": "",
        "expected_status": "200",
        "expected_response": "",
    },
]


def create_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME

    header_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    for col_idx, header in enumerate(HEADERS, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    for row_idx, row_data in enumerate(SAMPLE_DATA, 2):
        for col_idx, header in enumerate(HEADERS, 1):
            value = row_data.get(header, "")
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    col_widths = {
        "test_name": 28,
        "base_url": 35,
        "endpoint": 25,
        "method": 10,
        "headers": 40,
        "payload": 50,
        "expected_status": 15,
        "expected_response": 40,
        "actual_status": 15,
        "response_body": 40,
        "test_result": 12,
        "error_message": 35,
    }
    for col_idx, header in enumerate(HEADERS, 1):
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = col_widths.get(header, 15)

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"

    wb.save(OUTPUT_PATH)
    print(f"Sample Excel created: {OUTPUT_PATH}")
    print(f"Total test cases: {len(SAMPLE_DATA)}")


if __name__ == "__main__":
    create_excel()
