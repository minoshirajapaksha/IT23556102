from pathlib import Path
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright
import re

BASE_DIR = Path(__file__).parent
EXCEL_FILE = BASE_DIR / "IT23556102_Assignment_1_Test_Cases_Original.xlsx"
HTML_FILE = BASE_DIR / "local_translator_test.html"
SCREENSHOT_DIR = BASE_DIR / "evidence" / "screenshots"
SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)

def clean_name(value):
    value = str(value).strip()
    value = re.sub(r"[^A-Za-z0-9_-]+", "_", value)
    return value[:70] if value else "case"

def get_col(ws, header_name):
    for cell in ws[1]:
        if cell.value and str(cell.value).strip().lower() == header_name.lower():
            return cell.column
    raise RuntimeError(f"Column not found: {header_name}")

def main():
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active

    tc_col = get_col(ws, "TC ID")
    input_col = get_col(ws, "Input")
    actual_col = get_col(ws, "Actual Output")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=150)
        page = browser.new_page(viewport={"width": 1280, "height": 768})
        page.goto(HTML_FILE.resolve().as_uri())

        count = 0

        for row in range(2, ws.max_row + 1):
            tc_id = ws.cell(row=row, column=tc_col).value
            input_text = ws.cell(row=row, column=input_col).value
            actual_output = ws.cell(row=row, column=actual_col).value

            if not tc_id or not input_text:
                continue

            count += 1
            print(f"Capturing {count}: {tc_id}")

            page.fill("#inputText", str(input_text))
            page.fill("#outputText", str(actual_output))

            page.evaluate("""
                () => {
                    const input = document.getElementById('inputText');
                    const counter = document.getElementById('counter');
                    counter.innerText = input.value.length + '/450';
                }
            """)

            page.wait_for_timeout(500)
            page.screenshot(
                path=str(SCREENSHOT_DIR / f"{count:02d}_{clean_name(tc_id)}.png"),
                full_page=True
            )

        browser.close()

    print("Done. Screenshots regenerated using Actual Output column.")

if __name__ == "__main__":
    main()
