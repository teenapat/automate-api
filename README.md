# Robot Framework API Automation (Data-Driven from Excel)

A scalable, data-driven API test automation framework built with **Robot Framework**. Test cases are defined in an Excel file — no need to modify `.robot` files when adding new API test cases.

---

## Project Structure

```
project-root/
├── tests/
│   └── api_tests.robot              # Main test suite
├── resources/
│   ├── keywords/
│   │   └── api_keywords.robot        # Reusable keywords
│   ├── utils/
│   │   └── excel_helper.py           # Python helper for Excel I/O
│   └── config/
│       └── config.yaml               # Environment configuration
├── data/
│   └── api_test_data.xlsx            # Test cases (Excel)
├── results/                          # Auto-generated reports
├── generate_sample_excel.py          # Script to create sample Excel
├── requirements.txt                  # Python dependencies
└── README.md
```

---

## Installation

### 1. Prerequisites

- Python 3.9+
- pip

### 2. Install Dependencies

```bash
pip install -r requirements.txt
```

### 3. Generate Sample Excel (first time only)

```bash
python generate_sample_excel.py
```

This creates `data/api_test_data.xlsx` with 8 sample test cases using [JSONPlaceholder](https://jsonplaceholder.typicode.com) as the target API.

---

## Running Tests

### Basic Run

```bash
robot --outputdir results tests/api_tests.robot
```

### Run with Specific Log Level

```bash
robot --outputdir results --loglevel DEBUG tests/api_tests.robot
```

### Run with Custom Config Path (if needed)

Edit `tests/api_tests.robot` variable `${CONFIG_PATH}` or pass via command line:

```bash
robot --outputdir results --variable CONFIG_PATH:resources/config/config.yaml tests/api_tests.robot
```

---

## Excel Format

The Excel file (`data/api_test_data.xlsx`) must have a sheet named **TestCases** with the following columns:

| Column | Required | Description |
|---|---|---|
| `test_name` | Yes | Name of the test case |
| `base_url` | No | Override base URL (uses config if empty) |
| `endpoint` | Yes | API endpoint path (e.g., `/posts/1`) |
| `method` | Yes | HTTP method: `GET`, `POST`, `PUT`, `DELETE`, `PATCH` |
| `headers` | No | JSON string for headers |
| `payload` | No | JSON string for request body |
| `expected_status` | Yes | Expected HTTP status code |
| `expected_response` | No | Partial JSON to validate in response |
| `actual_status` | Auto | Filled by framework after execution |
| `response_body` | Auto | Filled by framework after execution |
| `test_result` | Auto | `PASS` or `FAIL` |
| `error_message` | Auto | Error details if test failed |

### Sample Row

| test_name | base_url | endpoint | method | headers | payload | expected_status | expected_response |
|---|---|---|---|---|---|---|---|
| Get Single Post | | /posts/1 | GET | {"Content-Type": "application/json"} | | 200 | {"id": 1} |
| Create Post | | /posts | POST | {"Content-Type": "application/json"} | {"title": "New", "body": "Test", "userId": 1} | 201 | |

---

## Environment Configuration

Edit `resources/config/config.yaml` to configure environments:

```yaml
environments:
  DEV:
    base_url: https://dev-api.example.com
  UAT:
    base_url: https://uat-api.example.com
  PROD:
    base_url: https://api.example.com

active_environment: DEV
```

Switch environments by changing `active_environment`. The `base_url` from Excel rows takes priority over the config if provided.

---

## Features

- **Data-Driven**: All test cases defined in Excel — add new tests by adding rows
- **Dynamic Execution**: Supports GET, POST, PUT, DELETE, PATCH
- **Result Write-Back**: Actual results written back to the same Excel file
- **Error Handling**: Graceful handling of invalid JSON, network errors, timeouts
- **Environment Config**: YAML-based environment switching (DEV/UAT/PROD)
- **Response Validation**: Validate status codes and partial JSON response matching
- **Logging**: Detailed logging for each test step

---

## Troubleshooting

| Issue | Solution |
|---|---|
| `FileNotFoundError` for Excel | Run `python generate_sample_excel.py` first |
| Import errors | Run `pip install -r requirements.txt` |
| Permission error on Excel | Close the Excel file in any editor before running |
| SSL errors | Set `verify=${False}` in `Create Session` keyword |
