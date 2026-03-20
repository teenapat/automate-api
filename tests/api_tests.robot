*** Settings ***
Resource          ../resources/keywords/api_keywords.robot
Suite Setup       Suite Initialize
Suite Teardown    Suite Cleanup

*** Variables ***
${CONFIG_PATH}        resources/config/config.yaml

*** Test Cases ***
Run All API Test Cases From Excel
    [Documentation]    Read all test cases from Excel and execute them dynamically
    ${count}=    Get Test Count
    Log    Total test cases found: ${count}    INFO

    FOR    ${index}    IN RANGE    ${count}
        ${data}=    Get Test Data    ${index}
        ${test_name}=    Set Variable    ${data}[test_name]
        Log    --- Running [${index}]: ${test_name} ---    INFO

        ${status}    ${body}    ${result}    ${error}=    Execute API Test Case
        ...    index=${index}
        ...    config_base_url=${BASE_URL}

        Write Result    ${index}    ${status}    ${body}    ${result}    ${error}
        Log    Result: ${result} | Status: ${status}    INFO

        Run Keyword If    '${result}' == 'FAIL'
        ...    Log    FAILED: ${test_name} - ${error}    WARN
    END

    Save Excel

*** Keywords ***
Suite Initialize
    [Documentation]    Load config and open Excel file
    ${config}    ${base_url}=    Load Config    ${CONFIG_PATH}
    Set Suite Variable    ${BASE_URL}    ${base_url}
    ${excel_file}=    Set Variable    ${config}[excel][input_file]
    ${sheet}=    Set Variable    ${config}[excel][sheet_name]
    Open Excel    ${excel_file}    ${sheet}
    Log    Suite initialized with base_url: ${base_url}    INFO

Suite Cleanup
    [Documentation]    Save and close Excel
    Run Keyword And Ignore Error    Save Excel
    Run Keyword And Ignore Error    Close Excel
    Log    Suite cleanup complete    INFO
