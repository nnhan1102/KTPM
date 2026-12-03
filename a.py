"""Run data-driven signup form checks exported from the Selenium IDE flow."""

import csv
from pathlib import Path
from datetime import datetime

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait


BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "TestCaseInput.txt"
EXPECTED_FILE = BASE_DIR / "TestCaseOutput.txt"
RESULT_FILE = BASE_DIR / "TestResult.txt"
URL = "https://www.practiceqaautomation.com/apps/lms"
FIELD_IDS = ("signup-name", "signup-email", "signup-password", "signup-confirm")


def read_tsv(path, required_columns):
    with path.open("r", encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file, delimiter="\t")
        if not reader.fieldnames or not set(required_columns).issubset(reader.fieldnames):
            raise ValueError(
                f"{path.name} must have these tab-separated columns: "
                + ", ".join(required_columns)
            )
        return list(reader)


def main():
    cases = read_tsv(
        INPUT_FILE,
        ("case_id", "name", "email", "password", "confirm_password"),
    )
    expected_cases = read_tsv(EXPECTED_FILE, ("case_id", "expected_valid"))
    expected_by_id = {row["case_id"]: row for row in expected_cases}

    driver = None
    results = [
        f"Run started: {datetime.now().astimezone().isoformat(timespec='seconds')}",
        f"Test cases: {len(cases)}",
        "",
    ]

    try:
        driver = webdriver.Firefox()
        wait = WebDriverWait(driver, 10)

        for case in cases:
            case_id = case["case_id"]
            try:
                expected = expected_by_id.get(case_id)
                if expected is None:
                    raise ValueError(f"No expected output found for case_id={case_id}")
                expected_valid_text = expected["expected_valid"].strip().lower()
                if expected_valid_text not in ("true", "false"):
                    raise ValueError(
                        f"expected_valid for {case_id} must be true or false"
                    )

                driver.get(URL)
                driver.set_window_size(1522, 812)

                # This is the signup-tab click recorded by the Selenium IDE export.
                wait.until(
                    EC.element_to_be_clickable(
                        (By.CSS_SELECTOR, ".rounded-lg:nth-child(2)")
                    )
                ).click()

                field_values = (
                    case["name"],
                    case["email"],
                    case["password"],
                    case["confirm_password"],
                )
                for field_id, value in zip(FIELD_IDS, field_values):
                    field = wait.until(
                        EC.visibility_of_element_located((By.ID, field_id))
                    )
                    field.clear()
                    field.send_keys(value)

                field_validities = driver.execute_script(
                    "return arguments[0].map((id) => "
                    "document.getElementById(id).checkValidity());",
                    list(FIELD_IDS),
                )
                actual_valid = all(field_validities)
                expected_valid = expected_valid_text == "true"
                status = "PASS" if actual_valid == expected_valid else "FAIL"

                results.append(
                    f"{case_id}: {status} "
                    f"(expected_valid={str(expected_valid).lower()}, "
                    f"actual_valid={str(actual_valid).lower()})"
                )
            except Exception as error:
                results.append(f"{case_id}: ERROR ({type(error).__name__}: {error})")
    except Exception as error:
        results.append(f"RUN ERROR ({type(error).__name__}: {error})")
    finally:
        if driver is not None:
            driver.quit()

    passed = sum(": PASS " in line for line in results)
    failed = sum(
        ": FAIL " in line or ": ERROR " in line or line.startswith("RUN ERROR ")
        for line in results
    )
    results.extend(("", f"Passed: {passed}", f"Failed/errors: {failed}"))
    RESULT_FILE.write_text("\n".join(results) + "\n", encoding="utf-8")
    print(f"Results written to {RESULT_FILE}")


if __name__ == "__main__":
    main()

