*** Settings ***
Library           RequestsLibrary
Library           Collections
Library           String
Library           OperatingSystem
Library           ../utils/ExcelHelper.py

*** Keywords ***
Load Config
    [Documentation]    Load config.yaml and return active environment base_url
    [Arguments]    ${config_path}=resources/config/config.yaml
    ${content}=    Get File    ${config_path}
    ${config}=    Evaluate    yaml.safe_load($content)    modules=yaml
    ${env_name}=    Set Variable    ${config}[active_environment]
    ${base_url}=    Set Variable    ${config}[environments][${env_name}][base_url]
    Log    Active environment: ${env_name} | base_url: ${base_url}    INFO
    RETURN    ${config}    ${base_url}

Execute API Test Case
    [Documentation]    Execute a single API test case from Excel row data
    [Arguments]    ${index}    ${config_base_url}
    ${data}=    Get Test Data    ${index}
    ${test_name}=    Set Variable    ${data}[test_name]
    ${base_url}=    Set Variable If    '${data}[base_url]' != ''    ${data}[base_url]    ${config_base_url}
    ${endpoint}=    Set Variable    ${data}[endpoint]
    ${method}=    Convert To Upper Case    ${data}[method]
    ${headers}=    Parse Json Safe    ${data}[headers]
    ${payload}=    Parse Json Safe    ${data}[payload]
    ${expected_status}=    Set Variable    ${data}[expected_status]
    ${expected_response}=    Set Variable    ${data}[expected_response]

    Log    ========== Test: ${test_name} ==========    INFO
    Log    ${method} ${base_url}${endpoint}    INFO

    ${status}    ${body}    ${error}=    Call API Dynamically
    ...    base_url=${base_url}
    ...    endpoint=${endpoint}
    ...    method=${method}
    ...    headers=${headers}
    ...    payload=${payload}

    ${result}=    Validate Response
    ...    actual_status=${status}
    ...    expected_status=${expected_status}
    ...    response_body=${body}
    ...    expected_response=${expected_response}
    ...    error=${error}

    RETURN    ${status}    ${body}    ${result}[test_result]    ${result}[error_message]

Call API Dynamically
    [Documentation]    Dynamically call API based on method, endpoint, headers, payload
    [Arguments]    ${base_url}    ${endpoint}    ${method}    ${headers}    ${payload}
    ${status}=    Set Variable    ${EMPTY}
    ${body}=    Set Variable    ${EMPTY}
    ${error}=    Set Variable    ${EMPTY}

    TRY
        Create Session    api_session    ${base_url}    verify=${True}

        IF    '${method}' == 'GET'
            ${response}=    GET On Session    api_session    ${endpoint}    headers=${headers}    expected_status=any
        ELSE IF    '${method}' == 'POST'
            ${response}=    POST On Session    api_session    ${endpoint}    json=${payload}    headers=${headers}    expected_status=any
        ELSE IF    '${method}' == 'PUT'
            ${response}=    PUT On Session    api_session    ${endpoint}    json=${payload}    headers=${headers}    expected_status=any
        ELSE IF    '${method}' == 'DELETE'
            ${response}=    DELETE On Session    api_session    ${endpoint}    headers=${headers}    expected_status=any
        ELSE IF    '${method}' == 'PATCH'
            ${response}=    PATCH On Session    api_session    ${endpoint}    json=${payload}    headers=${headers}    expected_status=any
        ELSE
            FAIL    Unsupported HTTP method: ${method}
        END

        ${status}=    Convert To String    ${response.status_code}
        ${body}=    Convert To String    ${response.text}
        Log    Response Status: ${status}    INFO
    EXCEPT    AS    ${err}
        ${error}=    Set Variable    ${err}
        Log    API call failed: ${err}    ERROR
    FINALLY
        Delete All Sessions
    END

    RETURN    ${status}    ${body}    ${error}

Parse Json Safe
    [Documentation]    Safely parse a JSON string; returns empty dict on failure
    [Arguments]    ${json_string}
    ${is_empty}=    Evaluate    not $json_string or str($json_string).strip() == '' or str($json_string) == 'None'
    IF    ${is_empty}
        ${result}=    Create Dictionary
        RETURN    ${result}
    END
    TRY
        ${result}=    Evaluate    json.loads($json_string)    modules=json
        RETURN    ${result}
    EXCEPT    AS    ${err}
        Log    JSON parse failed: ${err} | raw: ${json_string}    WARN
        ${result}=    Create Dictionary
        RETURN    ${result}
    END

Validate Response
    [Documentation]    Validate actual response against expected values
    [Arguments]    ${actual_status}    ${expected_status}    ${response_body}    ${expected_response}    ${error}
    ${test_result}=    Set Variable    PASS
    ${error_message}=    Set Variable    ${EMPTY}

    IF    $error != ''
        ${test_result}=    Set Variable    FAIL
        ${error_message}=    Set Variable    API Error: ${error}
        &{early_result}=    Create Dictionary    test_result=${test_result}    error_message=${error_message}
        RETURN    &{early_result}
    END

    ${expected_str}=    Convert To String    ${expected_status}
    ${actual_str}=    Convert To String    ${actual_status}

    IF    $actual_str != $expected_str
        ${test_result}=    Set Variable    FAIL
        ${error_message}=    Set Variable    Status mismatch: expected ${expected_str}, got ${actual_str}
    END

    ${has_expected}=    Evaluate    len($expected_response) > 0 if $expected_response else False
    IF    ${has_expected} and $test_result == 'PASS'
        TRY
            ${expected_json}=    Evaluate    json.loads($expected_response)    modules=json
            ${actual_json}=    Evaluate    json.loads($response_body)    modules=json
            ${match}=    Validate Expected Fields    ${expected_json}    ${actual_json}
            IF    not ${match}[is_match]
                ${test_result}=    Set Variable    FAIL
                ${error_message}=    Set Variable    Response mismatch: ${match}[details]
            END
        EXCEPT    AS    ${parse_err}
            ${body_str}=    Convert To String    ${response_body}
            ${exp_str}=    Convert To String    ${expected_response}
            ${contains}=    Evaluate    $exp_str in $body_str
            IF    not ${contains}
                ${test_result}=    Set Variable    FAIL
                ${error_message}=    Set Variable    Response does not contain expected text: ${expected_response}
            END
        END
    END

    &{dict_result}=    Create Dictionary    test_result=${test_result}    error_message=${error_message}
    RETURN    &{dict_result}

Validate Expected Fields
    [Documentation]    Check that all keys in expected exist in actual with matching values
    [Arguments]    ${expected}    ${actual}
    ${is_match}=    Set Variable    ${True}
    ${details}=    Set Variable    ${EMPTY}

    ${keys}=    Evaluate    list(${expected}.keys()) if isinstance(${expected}, dict) else []
    FOR    ${key}    IN    @{keys}
        ${exp_val}=    Evaluate    ${expected}.get('${key}')
        ${act_val}=    Evaluate    ${actual}.get('${key}', '__MISSING__')
        IF    '${act_val}' == '__MISSING__'
            ${is_match}=    Set Variable    ${False}
            ${details}=    Set Variable    ${details}Key '${key}' missing in response. 
        ELSE IF    '${exp_val}' != '${act_val}'
            ${is_match}=    Set Variable    ${False}
            ${details}=    Set Variable    ${details}Key '${key}': expected '${exp_val}', got '${act_val}'. 
        END
    END

    &{result}=    Create Dictionary    is_match=${is_match}    details=${details}
    RETURN    &{result}
