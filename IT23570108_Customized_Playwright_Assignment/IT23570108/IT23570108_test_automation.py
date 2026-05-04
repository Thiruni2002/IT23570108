from pathlib import Path
import argparse
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

# ============================================================
# Student Details
# ============================================================

STUDENT_ID = "IT23570108"
STUDENT_NAME = "A.G.T.N Wijesinghe"

# ============================================================
# File Paths
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_EXCEL = BASE_DIR / "IT23570108_Assignment 1 - Test cases.xlsx"
SCREENSHOT_DIR = BASE_DIR / "evidence" / "screenshots"


# ============================================================
# Helper Functions
# ============================================================

def normalize_header(value):
    if value is None:
        return ""
    return str(value).strip().lower().replace("_", " ")


def normalize_text(value):
    if value is None:
        return ""
    return " ".join(str(value).strip().split())


def find_column(headers, possible_names):
    for name in possible_names:
        key = normalize_header(name)
        if key in headers:
            return headers[key]
    return None


def language_to_code(language_name):
    if language_name is None:
        return "si"

    lang = str(language_name).strip().lower()

    language_map = {
        "sinhala": "si",
        "sinhalese": "si",
        "si": "si",
        "tamil": "ta",
        "ta": "ta",
        "english": "en",
        "en": "en",
        "hindi": "hi",
        "hi": "hi",
        "french": "fr",
        "fr": "fr",
        "german": "de",
        "de": "de",
        "spanish": "es",
        "es": "es",
        "arabic": "ar",
        "ar": "ar",
        "japanese": "ja",
        "ja": "ja",
        "korean": "ko",
        "ko": "ko",
        "chinese": "zh-CN",
        "zh": "zh-CN",
    }

    return language_map.get(lang, "si")


def prepare_excel(excel_path):
    workbook = load_workbook(excel_path)
    sheet = workbook["Test Cases"]

    headers = {}

    for col in range(1, sheet.max_column + 1):
        header_value = sheet.cell(row=1, column=col).value
        if header_value:
            headers[normalize_header(header_value)] = col

    tc_col = find_column(headers, [
        "test case id",
        "tc id",
        "test id",
        "testcase id",
        "case id"
    ])

    input_col = find_column(headers, [
        "input text",
        "source text",
        "test data",
        "input",
        "text to translate",
        "source",
        "english text"
    ])

    expected_col = find_column(headers, [
        "expected output",
        "expected result",
        "expected translation",
        "expected"
    ])

    target_lang_col = find_column(headers, [
        "target language",
        "to language",
        "translated language",
        "language"
    ])

    actual_col = find_column(headers, [
        "actual output",
        "actual result",
        "actual translation"
    ])

    status_col = find_column(headers, [
        "status",
        "result",
        "test status"
    ])

    screenshot_col = find_column(headers, [
        "screenshot path",
        "screenshot",
        "evidence",
        "evidence path"
    ])

    if input_col is None:
        raise RuntimeError(
            "Could not find the input column in Excel. "
            "Make sure your sheet has a column like 'Input Text', 'Source Text', or 'Test Data'."
        )

    next_col = sheet.max_column + 1

    if actual_col is None:
        actual_col = next_col
        sheet.cell(row=1, column=actual_col).value = "Actual Output"
        next_col += 1

    if status_col is None:
        status_col = next_col
        sheet.cell(row=1, column=status_col).value = "Status"
        next_col += 1

    if screenshot_col is None:
        screenshot_col = next_col
        sheet.cell(row=1, column=screenshot_col).value = "Screenshot Path"

    rows = []

    for row in range(2, sheet.max_row + 1):
        input_value = sheet.cell(row=row, column=input_col).value

        if input_value is None or str(input_value).strip() == "":
            continue

        if tc_col:
            tc_id = sheet.cell(row=row, column=tc_col).value
        else:
            tc_id = f"TC{row - 1:03d}"

        expected_value = ""
        if expected_col:
            expected_value = sheet.cell(row=row, column=expected_col).value

        target_language = "sinhala"
        if target_lang_col:
            target_language = sheet.cell(row=row, column=target_lang_col).value

        rows.append({
            "row_number": row,
            "tc_id": str(tc_id).strip(),
            "input_text": str(input_value).strip(),
            "expected_output": normalize_text(expected_value),
            "target_language_code": language_to_code(target_language)
        })

    return workbook, sheet, rows, actual_col, status_col, screenshot_col


def accept_google_popup(page):
    button_names = [
        "Accept all",
        "I agree",
        "Agree",
        "Accept",
        "Reject all"
    ]

    for name in button_names:
        try:
            page.get_by_role("button", name=name).click(timeout=2000)
            page.wait_for_timeout(1000)
            return
        except Exception:
            pass


def get_translation_output(page):
    output_selectors = [
        "span[jsname='W297wb']",
        "span.ryNqvb",
        "div[data-result-index='0'] span",
        "div[role='region'] span"
    ]

    for selector in output_selectors:
        try:
            texts = page.locator(selector).all_inner_texts()
            cleaned_texts = []

            for text in texts:
                text = normalize_text(text)
                if text and text not in cleaned_texts:
                    cleaned_texts.append(text)

            if cleaned_texts:
                return " ".join(cleaned_texts)

        except Exception:
            continue

    return "No output captured"


def translate_with_google(page, input_text, target_language_code, wait_ms, type_delay_ms):
    translate_url = f"https://translate.google.com/?sl=auto&tl={target_language_code}&op=translate"

    page.goto(translate_url, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(3000)

    accept_google_popup(page)

    input_box = page.locator("textarea").first
    input_box.wait_for(state="visible", timeout=20000)

    input_box.click()
    input_box.fill("")

    if type_delay_ms > 0:
        input_box.type(input_text, delay=type_delay_ms)
    else:
        input_box.fill(input_text)

    page.wait_for_timeout(wait_ms)

    return get_translation_output(page)


def decide_status(expected_output, actual_output):
    expected = normalize_text(expected_output)
    actual = normalize_text(actual_output)

    if actual == "" or actual == "No output captured":
        return "FAIL"

    if expected == "":
        return "COMPLETED - CHECK MANUALLY"

    if expected in actual or actual in expected:
        return "PASS"

    return "COMPLETED - CHECK MANUALLY"


# ============================================================
# Main Program
# ============================================================

def main():
    parser = argparse.ArgumentParser(
        description=f"Playwright translation automation for {STUDENT_ID} - {STUDENT_NAME}"
    )

    parser.add_argument(
        "--excel",
        default=str(DEFAULT_EXCEL),
        help="Path to the Excel test case file"
    )

    parser.add_argument(
        "--url",
        default="https://translate.google.com/?sl=auto&tl=si&op=translate",
        help="Kept for compatibility. This script uses Google Translate automatically."
    )

    parser.add_argument(
        "--wait-ms",
        type=int,
        default=8000,
        help="Waiting time after typing input text"
    )

    parser.add_argument(
        "--retry-wait-ms",
        type=int,
        default=2000,
        help="Kept for compatibility with old command"
    )

    parser.add_argument(
        "--retries",
        type=int,
        default=15,
        help="Kept for compatibility with old command"
    )

    parser.add_argument(
        "--type-delay-ms",
        type=int,
        default=100,
        help="Typing delay in milliseconds"
    )

    parser.add_argument(
        "--slow-mo-ms",
        type=int,
        default=300,
        help="Slow motion delay for Playwright browser"
    )

    parser.add_argument(
        "--save-every",
        type=int,
        default=1,
        help="Save Excel after this many test cases"
    )

    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run browser in headless mode"
    )

    args = parser.parse_args()

    excel_path = Path(args.excel)

    if not excel_path.exists():
        raise FileNotFoundError(f"Excel file not found: {excel_path}")

    SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)

    workbook, sheet, rows, actual_col, status_col, screenshot_col = prepare_excel(excel_path)

    print("=" * 70)
    print(f"Student ID   : {STUDENT_ID}")
    print(f"Student Name : {STUDENT_NAME}")
    print(f"Excel File   : {excel_path}")
    print(f"Test Cases   : {len(rows)}")
    print("=" * 70)

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(
            headless=args.headless,
            slow_mo=args.slow_mo_ms
        )

        page = browser.new_page(
            viewport={"width": 1366, "height": 768}
        )

        for index, test_case in enumerate(rows, start=1):
            row_number = test_case["row_number"]
            tc_id = test_case["tc_id"]
            input_text = test_case["input_text"]
            expected_output = test_case["expected_output"]
            target_language_code = test_case["target_language_code"]

            screenshot_file = SCREENSHOT_DIR / f"{tc_id}.png"

            print(f"\nRunning {tc_id}")
            print(f"Input: {input_text}")

            try:
                actual_output = translate_with_google(
                    page=page,
                    input_text=input_text,
                    target_language_code=target_language_code,
                    wait_ms=args.wait_ms,
                    type_delay_ms=args.type_delay_ms
                )

                status = decide_status(expected_output, actual_output)

                page.screenshot(
                    path=str(screenshot_file),
                    full_page=True
                )

            except Exception as error:
                actual_output = f"Error: {error}"
                status = "FAIL"

                try:
                    page.screenshot(
                        path=str(screenshot_file),
                        full_page=True
                    )
                except Exception:
                    pass

            sheet.cell(row=row_number, column=actual_col).value = actual_output
            sheet.cell(row=row_number, column=status_col).value = status
            sheet.cell(row=row_number, column=screenshot_col).value = str(screenshot_file)

            print(f"Actual Output: {actual_output}")
            print(f"Status: {status}")
            print(f"Screenshot: {screenshot_file}")

            if index % args.save_every == 0:
                workbook.save(excel_path)

        workbook.save(excel_path)
        browser.close()

    print("\n" + "=" * 70)
    print("Automation completed successfully.")
    print(f"Updated Excel saved at: {excel_path}")
    print(f"Screenshots saved at: {SCREENSHOT_DIR}")
    print("=" * 70)


if __name__ == "__main__":
    main()