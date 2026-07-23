import time
import json
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Alignment
from playwright.sync_api import sync_playwright, expect, TimeoutError as PlaywrightTimeoutError

# Define constants
BASE_DIR = Path(__file__).resolve().parent
FILEPATH = BASE_DIR / "contacts.xlsx"
RUN_DATE = datetime.now().strftime("%Y-%m-%d")
JSON_REPORT = BASE_DIR / f"whatsapp_report_{RUN_DATE}.json"
XLSX_REPORT = BASE_DIR / f"whatsapp_report_{RUN_DATE}.xlsx"

# Load the Excel file

def read_contacts_from_excel(path):
    wb = load_workbook(path)
    ws = wb.active

    headers = [str(c.value).strip() if c.value else "" for c in ws[1]]

    if "Fetched Message" not in headers:
        ws.cell(row=1, column=len(headers) + 1, value="Fetched Message")
        headers.append("Fetched Message")
        wb.save(path)

    idx = {name: i for i, name in enumerate(headers)}

    rows = []
    for excel_row, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        name = row[idx["Name"]] if "Name" in idx else None
        phone = row[idx["Phone Number"]] if "Phone Number" in idx else None
        message = row[idx["Message"]] if "Message" in idx else None
        fetched_message = row[idx["Fetched Message"]] if "Fetched Message" in idx and idx["Fetched Message"] < len(row) else None

        if name or phone:
            rows.append({
                "excel_row": excel_row,
                "name": str(name).strip() if name else "",
                "phone": str(phone).strip() if phone else "",
                "message": str(message).strip() if message else "",
                "fetched_message": str(fetched_message).strip() if fetched_message else ""
            })

    return wb, ws, idx, rows


def send_message():
    wb, ws, idx, contacts = read_contacts_from_excel(FILEPATH)
    run_report = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context()
        page = context.new_page()
        page.goto("https://web.whatsapp.com")
        page.screenshot(path=str(BASE_DIR / "whatsappweb.png"))
        
        search_box = page.get_by_role("textbox", name="Search or start a new chat")
        search_box.wait_for(state="visible", timeout=120000)

        fetched_col = idx["Fetched Message"] + 1

        for item in contacts:
            excel_row = item["excel_row"]
            name = item["name"]
            phone = item["phone"]
            message = item["message"]

            search_value = name if name else phone
            result_value = name if name else phone

            try:
                search_box = page.get_by_role("textbox", name="Search or start a new chat")
                search_box.click()
                search_box.fill("")
                search_box.fill(search_value)
                page.wait_for_timeout(2000)
                chat = page.get_by_text(result_value, exact=False).first
                chat.wait_for(state="visible", timeout=5000)
                chat.click()
                time.sleep(2)
                page.screenshot(path=str(BASE_DIR / "searchcontact.png"))

                if message:
                    message_box = page.locator('[data-testid="conversation-compose-box-input"]')
                    message_box.wait_for(state="visible", timeout=10000)
                    message_box.click()
                    message_box.fill(message)
                    page.screenshot(path=str(BASE_DIR / "typemessage.png"))
                    message_box.press("Enter")
                    page.wait_for_timeout(3000)
                    run_report.append({
                        "excel_row": excel_row,
                        "name": name,
                        "phone": phone,
                        "action": "send",
                        "status": "success",
                        "message": message,
                        "fetched_message": ""
                    })
                else:
                    message_rows = page.locator('[data-testid^="conv-msg-"]')
                    message_rows.last.wait_for(state="visible", timeout=10000)

                    texts = [t.strip() for t in message_rows.all_inner_texts() if t.strip()]
                    last_3 = texts[-3:] if len(texts) >= 3 else texts

                    fetched_text = "\n".join(last_3)

                    cell = ws.cell(row=excel_row, column=fetched_col)
                    cell.value = fetched_text
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
                    ws.row_dimensions[excel_row].height = 45
                    page.screenshot(path=str(BASE_DIR / "fetched_messages.png"))
                    wb.save(FILEPATH)

                    run_report.append({
                        "excel_row": excel_row,
                        "name": name,
                        "phone": phone,
                        "action": "fetch",
                        "status": "success",
                        "message": "",
                        "fetched_message": fetched_text
                    })

                    
            except PlaywrightTimeoutError:
                print(f"Chat not found for contact '{search_value}'. Skipping to the next contact.")
                ws.cell(row=excel_row, column=fetched_col).value = "Chat not found"
                wb.save(FILEPATH)
                run_report.append({
                    "excel_row": excel_row,
                    "name": name,
                    "phone": phone,
                    "action": "send" if message else "fetch",
                    "status": "failed",
                    "message": message,
                    "fetched_message": "Chat not found",
                    "error": f"Chat not found for contact '{search_value}'"
                })
        with open(JSON_REPORT, "w", encoding="utf-8") as f:
            json.dump(run_report, f, ensure_ascii=False, indent=4)

        summary_wb = Workbook()
        summary_ws = summary_wb.active
        summary_ws.title = "Summary"
        summary_ws.append(["Excel Row", "Name", "Phone Number", "Action", "Status"])

        for item in run_report:
            summary_ws.append([
                item["excel_row"],
                item["name"],
                item["phone"],
                item["action"],
                item["status"]
            ])

        summary_wb.save(XLSX_REPORT)
        context.close()
        browser.close()

if __name__ == "__main__":
    send_message()
