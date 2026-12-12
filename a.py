"""Run Sign up cases from Excel and save actual browser results to Excel."""

from datetime import datetime
from pathlib import Path
from uuid import uuid4

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from selenium import webdriver
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "TestCaseInput.xlsx"
EXPECTED_FILE = BASE_DIR / "TestCaseOutput.xlsx"
RESULT_FILE = BASE_DIR / "TestResult.xlsx"
URL = "https://www.practiceqaautomation.com/apps/lms"
FIELD_IDS = ("signup-name", "signup-email", "signup-password", "signup-confirm")
INPUT_COLUMNS = (
    "case_id",
    "test_case",
    "scenario",
    "name",
    "email",
    "password",
    "confirm_password",
    "agree_terms",
)
EXPECTED_COLUMNS = (
    "case_id",
    "expected_password_strength",
    "expected_result",
)
RESULT_COLUMNS = (
    "run_at",
    "case_id",
    "test_case",
    "email_used",
    "expected_status",
    "actual_status",
    "expected_password_strength",
    "actual_password_strength",
    "result",
    "detail",
)
CASE_TEST_TYPES = {
    "SI-001": "CREATE_ACCOUNT",
    "SI-035": "CREATE_ACCOUNT",
    "SI-037": "CREATE_ACCOUNT",
    "SI-042": "DOUBLE_SUBMIT",
    "SI-007": "PASSWORD_STRENGTH",
    "SI-008": "PASSWORD_STRENGTH",
    "SI-009": "PASSWORD_STRENGTH",
    "SI-010": "PASSWORD_STRENGTH",
    "SI-017": "OBSERVE",
    "SI-018": "OBSERVE",
    "SI-019": "OBSERVE",
    "SI-020": "OBSERVE",
    "SI-023": "OBSERVE",
    "SI-024": "OBSERVE",
    "SI-025": "OBSERVE",
    "SI-026": "OBSERVE",
    "SI-027": "OBSERVE",
    "SI-028": "OBSERVE",
    "SI-029": "OBSERVE",
    "SI-030": "OBSERVE",
    "SI-031": "OBSERVE",
    "SI-032": "OBSERVE",
    "SI-033": "OBSERVE",
    "SI-034": "OBSERVE",
}
EXPECTED_STATUSES = {
    "CREATE_ACCOUNT": "SUCCESS",
    "DOUBLE_SUBMIT": "ONE_ACCOUNT",
    "VALIDATION": "REJECTED",
    "PASSWORD_STRENGTH": "FEEDBACK",
    "OBSERVE": "OBSERVED",
}


def read_excel_rows(path, required_columns):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = workbook.active.iter_rows(values_only=True)
        headers = next(rows, None)
        if headers is None:
            raise ValueError(f"{path.name} is empty")

        header_names = [str(value).strip() if value is not None else "" for value in headers]
        missing_columns = set(required_columns) - set(header_names)
        if missing_columns:
            raise ValueError(
                f"{path.name} is missing columns: "
                + ", ".join(sorted(missing_columns))
            )

        positions = {name: index for index, name in enumerate(header_names)}
        return [
            {
                name: (
                    str(values[positions[name]])
                    if positions[name] < len(values)
                    and values[positions[name]] is not None
                    else ""
                )
                for name in required_columns
            }
            for values in rows
            if any(value is not None for value in values)
        ]
    finally:
        workbook.close()


def enrich_expectation(row):
    test_type = CASE_TEST_TYPES.get(row["case_id"], "VALIDATION")
    return {
        **row,
        "test_type": test_type,
        "expected_status": EXPECTED_STATUSES[test_type],
    }


def style_worksheet(worksheet):
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for column in worksheet.columns:
        width = max((len(str(cell.value or "")) for cell in column), default=10)
        worksheet.column_dimensions[column[0].column_letter].width = min(
            max(width + 2, 14), 60
        )


def save_results(results):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Test Results"
    worksheet.append(RESULT_COLUMNS)
    for result in results:
        worksheet.append([result[column] for column in RESULT_COLUMNS])
    style_worksheet(worksheet)

    try:
        workbook.save(RESULT_FILE)
        return RESULT_FILE
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        fallback_file = RESULT_FILE.with_name(
            f"{RESULT_FILE.stem}_{timestamp}{RESULT_FILE.suffix}"
        )
        workbook.save(fallback_file)
        return fallback_file


def is_signed_in(driver):
    return (
        "/courses" in driver.current_url
        and bool(
            driver.find_elements(
                By.XPATH, "//button[normalize-space()='Log out']"
            )
        )
    )


def visible_feedback(driver, previous_main_text=""):
    feedback = [
        element.text.strip()
        for element in driver.find_elements(
            By.CSS_SELECTOR,
            "[role='alert'], [role='status'], [aria-live='polite'], "
            "[aria-live='assertive']",
        )
        if element.text.strip()
    ]
    validation_messages = driver.execute_script(
        "return arguments[0].map((element) => element.validationMessage)"
        ".filter((message) => message);",
        [
            element
            for field_id in FIELD_IDS
            for element in driver.find_elements(By.ID, field_id)
        ],
    )
    feedback.extend(validation_messages)

    current_main_text = driver.find_element(By.TAG_NAME, "main").text
    old_lines = {line.strip() for line in previous_main_text.splitlines()}
    new_lines = [
        line.strip()
        for line in current_main_text.splitlines()
        if line.strip() and line.strip() not in old_lines
    ]
    feedback.extend(new_lines)
    return " | ".join(dict.fromkeys(feedback))


def prepare_signup_form(driver, wait, case, email_used):
    driver.get(URL)
    driver.set_window_size(1522, 812)

    logout_buttons = driver.find_elements(
        By.XPATH, "//button[normalize-space()='Log out']"
    )
    if logout_buttons:
        logout_buttons[0].click()
        wait.until(EC.element_to_be_clickable((By.XPATH, "//*[@role='tab']")))

    signup_tab = wait.until(
        EC.element_to_be_clickable(
            (By.XPATH, "//*[@role='tab' and normalize-space()='Sign up']")
        )
    )
    signup_tab.click()

    field_values = (
        case["name"],
        email_used,
        case["password"],
        case["confirm_password"],
    )
    for field_id, value in zip(FIELD_IDS, field_values):
        field = wait.until(EC.visibility_of_element_located((By.ID, field_id)))
        field.clear()
        if value:
            field.send_keys(value)

    terms = wait.until(
        EC.element_to_be_clickable((By.ID, "signup-terms"))
    )
    should_agree = case["agree_terms"].strip().casefold() in (
        "có",
        "co",
        "yes",
        "true",
        "1",
    )
    if terms.is_selected() != should_agree:
        terms.click()


def read_password_strength(driver):
    password = driver.find_element(By.ID, "signup-password")
    label_text = driver.execute_script(
        "return arguments[0].parentElement.innerText;", password
    )
    lines = [line.strip() for line in label_text.splitlines() if line.strip()]
    return lines[-1] if lines else ""


def new_test_email(case_id):
    unique_id = uuid4().hex[:12]
    case_number = case_id.replace("SI-", "")
    if case_id == "SI-037":
        return f"ktpm+si{case_number}-{unique_id}@example.com"
    return f"ktpm-si{case_number}-{unique_id}@example.com"


def run_case(driver, wait, case, expected, run_at, create_account_confirmed):
    email_used = case["email"]
    if expected["test_type"] in ("CREATE_ACCOUNT", "DOUBLE_SUBMIT"):
        if not create_account_confirmed:
            return {
                "run_at": run_at,
                "case_id": case["case_id"],
                "test_case": case["test_case"],
                "email_used": "",
                "expected_status": expected["expected_status"],
                "actual_status": "SKIPPED",
                "expected_password_strength": expected[
                    "expected_password_strength"
                ],
                "actual_password_strength": "",
                "result": "SKIPPED",
                "detail": "Bạn không xác nhận tạo tài khoản; không gửi form hợp lệ.",
            }
        email_used = new_test_email(case["case_id"])

    prepare_signup_form(driver, wait, case, email_used)
    actual_strength = read_password_strength(driver)
    test_type = expected["test_type"]

    if test_type == "PASSWORD_STRENGTH":
        passed = actual_strength == expected["expected_password_strength"]
        actual_status = "FEEDBACK"
        result = "PASS" if passed else "FAIL"
        detail = f"Nhãn độ mạnh trên giao diện: {actual_strength or '(trống)'}."
    elif test_type == "OBSERVE":
        actual_status = "OBSERVED"
        result = "OBSERVED"
        detail = (
            "Đã điền form nhưng không gửi để tránh tạo tài khoản ngoài ý muốn. "
            f"Nhãn độ mạnh: {actual_strength or '(trống)'}."
        )
    elif test_type == "DOUBLE_SUBMIT":
        submit = wait.until(
            EC.element_to_be_clickable(
                (By.XPATH, "//button[normalize-space()='Create account']")
            )
        )
        driver.execute_script(
            "arguments[0].click(); arguments[0].click();", submit
        )
        try:
            WebDriverWait(driver, 5).until(
                lambda current_driver: is_signed_in(current_driver)
                or bool(visible_feedback(current_driver))
            )
        except TimeoutException:
            pass
        actual_status = "OBSERVED"
        result = "OBSERVED"
        detail = (
            "Đã phát hai sự kiện click liên tiếp. Giao diện không đủ để xác minh "
            "số tài khoản được lưu ở backend; cần kiểm tra dữ liệu tài khoản."
        )
    else:
        main_before_submit = driver.find_element(By.TAG_NAME, "main").text
        submit = wait.until(
            EC.element_to_be_clickable(
                (By.XPATH, "//button[normalize-space()='Create account']")
            )
        )
        submit.click()

        try:
            WebDriverWait(driver, 5).until(
                lambda current_driver: is_signed_in(current_driver)
                or bool(visible_feedback(current_driver, main_before_submit))
            )
        except TimeoutException:
            pass

        feedback = visible_feedback(driver, main_before_submit)
        if is_signed_in(driver):
            actual_status = "SUCCESS"
            detail = "Đã chuyển tới Courses và trạng thái tài khoản đã đăng nhập."
        elif feedback:
            actual_status = "REJECTED"
            detail = feedback
        else:
            actual_status = "NO_FEEDBACK"
            detail = (
                "Không thấy chuyển trang thành công hoặc thông báo validation."
            )

        passed = actual_status == expected["expected_status"]
        result = "PASS" if passed else "FAIL"

    return {
        "run_at": run_at,
        "case_id": case["case_id"],
        "test_case": case["test_case"],
        "email_used": email_used,
        "expected_status": expected["expected_status"],
        "actual_status": actual_status,
        "expected_password_strength": expected[
            "expected_password_strength"
        ],
        "actual_password_strength": actual_strength,
        "result": result,
        "detail": detail,
    }


def confirm_account_creation():
    print(
        "SI-001, SI-035, SI-037 và SI-042 có thể gửi form hợp lệ và tạo "
        "tài khoản trên practiceqaautomation.com. Email kiểm thử dùng miền "
        "example.com; SI-042 phát hai sự kiện click liên tiếp."
    )
    try:
        answer = input("Tiếp tục tạo tài khoản kiểm thử? [y/N]: ")
    except EOFError:
        return False
    return answer.strip().casefold() in ("y", "yes")


def main():
    cases = read_excel_rows(INPUT_FILE, INPUT_COLUMNS)
    expected_cases = [
        enrich_expectation(row)
        for row in read_excel_rows(EXPECTED_FILE, EXPECTED_COLUMNS)
    ]
    expected_by_id = {row["case_id"]: row for row in expected_cases}
    case_ids = [case["case_id"] for case in cases]
    if len(case_ids) != len(set(case_ids)):
        raise ValueError("TestCaseInput.xlsx contains duplicate case_id values")
    if set(case_ids) != set(expected_by_id):
        raise ValueError(
            "Input and output workbooks must contain the same case_id values"
        )
    create_account_confirmed = confirm_account_creation()
    run_at = datetime.now().astimezone().isoformat(timespec="seconds")
    results = []
    try:
        driver = webdriver.Firefox()
    except Exception as error:
        for case in cases:
            expected = expected_by_id[case["case_id"]]
            results.append(
                {
                    "run_at": run_at,
                    "case_id": case["case_id"],
                    "test_case": case["test_case"],
                    "email_used": "",
                    "expected_status": expected["expected_status"],
                    "actual_status": "ERROR",
                    "expected_password_strength": expected[
                        "expected_password_strength"
                    ],
                    "actual_password_strength": "",
                    "result": "ERROR",
                    "detail": f"{type(error).__name__}: {error}",
                }
            )
    else:
        try:
            wait = WebDriverWait(driver, 10)
            for case in cases:
                expected = expected_by_id[case["case_id"]]
                try:
                    results.append(
                        run_case(
                            driver,
                            wait,
                            case,
                            expected,
                            run_at,
                            create_account_confirmed,
                        )
                    )
                except Exception as error:
                    results.append(
                        {
                            "run_at": run_at,
                            "case_id": case["case_id"],
                            "test_case": case["test_case"],
                            "email_used": case["email"],
                            "expected_status": expected["expected_status"],
                            "actual_status": "ERROR",
                            "expected_password_strength": expected[
                                "expected_password_strength"
                            ],
                            "actual_password_strength": "",
                            "result": "ERROR",
                            "detail": f"{type(error).__name__}: {error}",
                        }
                    )
        finally:
            driver.quit()

    saved_file = save_results(results)
    counts = {
        status: sum(row["result"] == status for row in results)
        for status in ("PASS", "FAIL", "ERROR", "SKIPPED", "OBSERVED")
    }
    print(
        f"Cases: {len(results)}; "
        + ", ".join(f"{status}: {count}" for status, count in counts.items())
    )
    if saved_file == RESULT_FILE:
        print(f"Results saved to {saved_file}")
    else:
        print(
            f"{RESULT_FILE.name} may be open in Excel; results saved to "
            f"{saved_file.name} instead."
        )


if __name__ == "__main__":
    main()
