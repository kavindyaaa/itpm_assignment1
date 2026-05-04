from playwright.sync_api import sync_playwright
import time
import os
import argparse
import re
from pathlib import Path
import sys
import openpyxl
from openpyxl.cell.cell import MergedCell

ROOT_DIR = Path(__file__).resolve().parent
DEFAULT_SHEET_NAME = " Test cases"
DEFAULT_FRONTEND_URL = os.getenv("FRONTEND_URL", "https://www.pixelssuite.com/chat-translator")

DEFAULT_WAIT_MS = 15000
DEFAULT_RETRIES = 8
DEFAULT_RETRY_WAIT_MS = 1000
DEFAULT_TYPE_DELAY_MS = 200
DEFAULT_TIMEOUT_MS = 60000
DEFAULT_SLOW_MO_MS = 500


def _configure_stdout():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="backslashreplace")
    except Exception:
        pass


def _resolve_path(p):
    if not p:
        return None
    path = Path(p)
    if path.is_absolute():
        return str(path)
    return str((ROOT_DIR / path).resolve())


def _normalize_header(value):
    if value is None:
        return ""
    return re.sub(r"[^a-z0-9]+", "", str(value).strip().lower())


def _header_values(ws, row_index):
    return [ws.cell(row=row_index, column=c).value for c in range(1, ws.max_column + 1)]


def _find_header_row(ws):
    for r in range(1, min(ws.max_row, 30) + 1):
        values = [_normalize_header(v) for v in _header_values(ws, r)]
        if "input" in values and "expectedoutput" in values:
            return r
    return 1


def _find_column_index(header_values, names):
    normalized = [_normalize_header(v) for v in header_values]
    for name in names:
        n = _normalize_header(name)
        if n in normalized:
            return normalized.index(n) + 1
    return None


def _merged_top_left_cell(ws, row, col):
    cell = ws.cell(row=row, column=col)
    if not isinstance(cell, MergedCell):
        return cell
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return ws.cell(row=rng.min_row, column=rng.min_col)
    return cell


def _set_cell_value(ws, row, col, value):
    _merged_top_left_cell(ws, row, col).value = value


def _clear_textarea(page, locator):
    locator.click()
    page.keyboard.press("Control+A")
    page.keyboard.press("Backspace")
    locator.fill("")


def _read_output(output_locator):
    try:
        value = output_locator.input_value()
        if value:
            return value.strip()
    except Exception:
        pass
    return ""


def _wait_for_output(page, previous_output=""):
    try:
        page.wait_for_function(
            """(previous) => {
                const textareas = Array.from(document.querySelectorAll('textarea'));
                const buttons = Array.from(document.querySelectorAll('button'));

                const output = textareas[1]?.value?.trim() || "";
                const isLoading = buttons.some(btn =>
                    btn.innerText.toLowerCase().includes("transliterating")
                );

                return output.length > 0 && output !== previous && !isLoading;
            }""",
            arg=previous_output,
            timeout=30000
        )
        return True
    except Exception:
        return False


def _parse_args():
    parser = argparse.ArgumentParser()
    parser.add_argument("--excel", required=True)
    parser.add_argument("--sheet", default=DEFAULT_SHEET_NAME)
    parser.add_argument("--url", default=DEFAULT_FRONTEND_URL)
    parser.add_argument("--wait-ms", type=int, default=DEFAULT_WAIT_MS)
    parser.add_argument("--type-delay-ms", type=int, default=DEFAULT_TYPE_DELAY_MS)
    parser.add_argument("--slow-mo-ms", type=int, default=DEFAULT_SLOW_MO_MS)
    parser.add_argument("--save-every", type=int, default=1)
    parser.add_argument("--limit", type=int, default=None)
    parser.add_argument("--keep-open", action="store_true")
    parser.add_argument("--headless", action="store_true")
    return parser.parse_args()


def run_test():
    _configure_stdout()
    args = _parse_args()

    excel_path = _resolve_path(args.excel)
    import time
    ts = int(time.time())
    output_path = excel_path.replace(".xlsx", f"_ready_{ts}.xlsx")

    if not os.path.exists(excel_path):
        print(f"Error: File '{excel_path}' not found.")
        return

    try:
        wb = openpyxl.load_workbook(excel_path)
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return

    ws = wb[args.sheet] if args.sheet in wb.sheetnames else wb.active

    header_row = _find_header_row(ws)
    header_values = _header_values(ws, header_row)

    input_col = _find_column_index(header_values, ["Input"])
    expected_col = _find_column_index(header_values, ["Expected output", "Expected Output"])
    actual_col = _find_column_index(header_values, ["Actual output", "Actual Output"])
    status_col = _find_column_index(header_values, ["Status"])

    if not input_col:
        print("Error: Input column not found.")
        return

    if not expected_col:
        print("Error: Expected output column not found.")
        return

    if not actual_col:
        actual_col = ws.max_column + 1
        ws.cell(row=header_row, column=actual_col).value = "Actual output"

    if not status_col:
        status_col = ws.max_column + 1
        ws.cell(row=header_row, column=status_col).value = "Status"

    rows_total = ws.max_row - header_row
    print(f"Starting Frontend-Only test with {rows_total} rows...")

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=args.headless,
            slow_mo=max(0, int(args.slow_mo_ms)),
            args=["--disable-web-security"]
        )

        page = browser.new_page()
        page.set_default_timeout(60000)

        # Add console logging for debugging
        page.on("console", lambda msg: print(f"Browser Console [{msg.type}]: {msg.text}"))

        try:
            page.goto(args.url, wait_until="domcontentloaded")
            page.wait_for_selector("textarea", timeout=60000)
            print("Frontend loaded successfully.")
        except Exception as e:
            print(f"Error loading frontend: {e}")
            browser.close()
            return

        input_locator = page.locator("textarea").nth(0)
        output_locator = page.locator("textarea").nth(1)
        action_locator = page.get_by_role("button", name=re.compile("Transliterate", re.I))

        processed = 0
        limit = args.limit
        results_cache = {} # input -> actual_output

        # Pre-load cache from output file if it exists
        preload_files = [
            excel_path.replace(".xlsx", "_final_results.xlsx"),
            excel_path.replace(".xlsx", "_final_results_v2.xlsx"),
            excel_path.replace(".xlsx", "_results.xlsx")
        ]
        for pf in preload_files:
            if os.path.exists(pf):
                try:
                    temp_wb = openpyxl.load_workbook(pf)
                    temp_ws = temp_wb[args.sheet] if args.sheet in temp_wb.sheetnames else temp_wb.active
                    temp_header_row = _find_header_row(temp_ws)
                    temp_input_col = _find_column_index(_header_values(temp_ws, temp_header_row), ["Input"])
                    temp_actual_col = _find_column_index(_header_values(temp_ws, temp_header_row), ["Actual output", "Actual Output"])
                    if temp_input_col and temp_actual_col:
                        for r in range(temp_header_row + 1, temp_ws.max_row + 1):
                            inp = _merged_top_left_cell(temp_ws, r, temp_input_col).value
                            act = _merged_top_left_cell(temp_ws, r, temp_actual_col).value
                            if inp and act:
                                results_cache[str(inp).strip()] = str(act).strip()
                    temp_wb.close()
                except Exception as e:
                    print(f"Warning: Could not pre-load cache from {pf}: {e}")
        print(f"Pre-loaded {len(results_cache)} unique results from existing files.")

        for row_index in range(header_row + 1, ws.max_row + 1):
            if limit is not None and processed >= limit:
                print(f"Reached limit of {limit} test cases.")
                break

            input_value = _merged_top_left_cell(ws, row_index, input_col).value
            if not input_value:
                continue

            singlish_input = str(input_value).strip()

            if singlish_input in results_cache:
                actual_output = results_cache[singlish_input]
                _set_cell_value(ws, row_index, actual_col, actual_output)
                
                expected_value = _merged_top_left_cell(ws, row_index, expected_col).value
                expected_output = str(expected_value).strip() if expected_value else ""
                
                if expected_output:
                    status = "PASS" if actual_output == expected_output else "FAIL"
                else:
                    status = "COLLECTED"
                _set_cell_value(ws, row_index, status_col, status)
                print(f"Skipping duplicate [Row {row_index}]: {singlish_input} (Using cached result)")
                continue

            singlish_input = str(input_value).strip()

            expected_value = _merged_top_left_cell(ws, row_index, expected_col).value
            expected_output = str(expected_value).strip() if expected_value else ""

            print(f"Testing [Row {row_index}]: {singlish_input}")

            try:
                # Only reload if we are at the start or if something failed
                if processed % 10 == 0:
                    page.goto(args.url, wait_until="domcontentloaded")
                    page.wait_for_selector("textarea", timeout=60000)

                # Ensure button is ready
                page.wait_for_function(
                    """() => {
                        const btn = Array.from(document.querySelectorAll('button'))
                            .find(b => b.innerText.toLowerCase().includes("transliterate"));
                        return btn && !btn.innerText.toLowerCase().includes("transliterating");
                    }""",
                    timeout=30000
                )

                _clear_textarea(page, input_locator)
                input_locator.fill(singlish_input)

                # Click and wait for it to start transliterating
                action_locator.click()

                # Wait for the button to say "Transliterating..." and then back to "Transliterate"
                # or just wait for the output to appear and button to be ready.
                try:
                    page.wait_for_function(
                        """() => {
                            const btn = Array.from(document.querySelectorAll('button'))
                                .find(b => b.innerText.toLowerCase().includes("transliterate"));
                            const output = document.querySelectorAll('textarea')[1]?.value?.trim() || "";
                            const isDone = btn && !btn.innerText.toLowerCase().includes("transliterating") && output.length > 0;
                            return isDone;
                        }""",
                        timeout=15000
                    )
                except Exception:
                    print("  -> Warning: Transliteration timed out or no output appeared.")

                actual_output = _read_output(output_locator)
                results_cache[singlish_input] = actual_output
                _set_cell_value(ws, row_index, actual_col, actual_output)

                if expected_output:
                    status = "PASS" if actual_output == expected_output else "FAIL"
                else:
                    status = "COLLECTED"

                _set_cell_value(ws, row_index, status_col, status)

                print(f"  -> Actual output: {actual_output}")
                print(f"  -> {status}")

                processed += 1
                if args.save_every and processed % args.save_every == 0:
                    wb.save(output_path)

            except Exception as e:
                print(f"Error in UI interaction: {e}")
                _set_cell_value(ws, row_index, status_col, "UI Error")
                wb.save(output_path)

        wb.save(output_path)

        if args.keep_open and not args.headless:
            print("Keeping browser open. Press CTRL+C to stop.")
            try:
                while True:
                    page.wait_for_timeout(1000)
            except KeyboardInterrupt:
                wb.save(output_path)

        browser.close()

    print(f"Test completed. Results saved to {output_path}")


if __name__ == "__main__":
    run_test()