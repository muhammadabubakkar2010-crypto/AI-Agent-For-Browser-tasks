"""
run_browser_agent.py - Amazon Product Research Agent

WHO DOES WHAT:
  SOC + gemma3:12b (Ollama CLOUD) -> browser control + screen reading
  pyautogui -> screenshots only
  openpyxl -> Excel writing
  os.system -> launches Edge

CLOUD ONLY — no local models used at all.
"""

import os
import sys
import time
import json
import re
import base64
import io
import requests
import openpyxl
import subprocess
from datetime import datetime
import pyautogui
import pyperclip

# ── SOC ───────────────────────────────────────────────────────────────────────
from operate.operate import main as soc_main

# ── OLLAMA CLOUD CONFIG ───────────────────────────────────────────────────────
CLOUD_URL   = "https://ollama.com/v1/chat/completions"
CLOUD_KEY   = "6cfa9e952d424dadbabce9d1c5e7036f.KhFrtES8CXpmfIU7aJFdvGMI"
CLOUD_MODEL = "gemma3:12b"

# ── PATHS ─────────────────────────────────────────────────────────────────────
DESKTOP_PATH = os.path.join(os.path.expanduser("~"), "Desktop")
EXCEL_PATH   = os.path.join(DESKTOP_PATH, "ProductSearch.xlsx")

pyautogui.FAILSAFE = False


# ══════════════════════════════════════════════════════════════════════════════
#  PATCH SOC TO USE CLOUD — before anything else runs
#  This makes SOC use gemma3:12b on Ollama Cloud instead of any local model
# ══════════════════════════════════════════════════════════════════════════════

from operate.config import Config
from operate.models import apis as _apis
import operate.models.apis as _apis_module

def _call_cloud_soc(messages):
    """
    SOC-compatible function that uses gemma3:12b on Ollama Cloud.
    Takes screenshot, sends to cloud, returns operations list.
    """
    from operate.utils.screenshot import capture_screen_with_cursor
    from operate.models.prompts import get_user_prompt, get_user_first_message_prompt
    from operate.models.apis import clean_json

    screenshots_dir = "screenshots"
    os.makedirs(screenshots_dir, exist_ok=True)
    screenshot_filename = os.path.join(screenshots_dir, "screenshot.png")
    capture_screen_with_cursor(screenshot_filename)

    with open(screenshot_filename, "rb") as f:
        img_b64 = base64.b64encode(f.read()).decode("utf-8")

    user_prompt = get_user_first_message_prompt() if len(messages) == 1 else get_user_prompt()

    vision_message = {
        "role": "user",
        "content": [
            {"type": "text", "text": user_prompt},
            {"type": "image_url", "image_url": {
                "url": f"data:image/png;base64,{img_b64}"
            }}
        ]
    }
    messages.append(vision_message)

    try:
        r = requests.post(
            CLOUD_URL,
            json={"model": CLOUD_MODEL, "messages": messages, "stream": False},
            headers={"Authorization": f"Bearer {CLOUD_KEY}"},
            timeout=60
        )
        r.raise_for_status()
        content = r.json()["choices"][0]["message"]["content"]
        content = clean_json(content)
        messages.append({"role": "assistant", "content": content})
        return json.loads(content)
    except Exception as e:
        print(f"[Cloud SOC error] {e}")
        return [{"operation": "press", "keys": ["escape"], "thought": "cloud error fallback"}]


# Patch call_ollama_llava in apis.py to use our cloud function
_apis_module.call_ollama_llava = _call_cloud_soc
print("[OK] SOC patched to use gemma3:12b on Ollama Cloud.")


# ══════════════════════════════════════════════════════════════════════════════
#  SOC STEP — uses cloud gemma3:12b via patched SOC
# ══════════════════════════════════════════════════════════════════════════════

def soc_step(instruction):
    """SOC step using gemma3:12b on Ollama Cloud."""
    print(f"\n[SOC Cloud] {instruction[:70]}")
    try:
        soc_main(
            model="llava",  # routes to our patched cloud function
            terminal_prompt=instruction,
            voice_mode=False,
            verbose_mode=True
        )
        time.sleep(3)
    except SystemExit:
        time.sleep(2)
    except KeyboardInterrupt:
        sys.exit(0)
    except Exception as e:
        print(f"[SOC error] {e}")
        time.sleep(2)


# ══════════════════════════════════════════════════════════════════════════════
#  CLOUD SCREEN READER — gemma3:12b reads Amazon screen for product data
# ══════════════════════════════════════════════════════════════════════════════

def cloud_read_screen(query):
    """Send screenshot to gemma3:12b cloud, extract product data."""
    print(f"\n[Cloud] Reading Amazon screen for '{query}'...")

    shot = pyautogui.screenshot()
    buf = io.BytesIO()
    shot.save(buf, format="PNG")
    b64 = base64.b64encode(buf.getvalue()).decode("utf-8")

    prompt = (
        f"Look at this Amazon search results page for '{query}'. "
        f"Find the first 3 products visible on screen. "
        f"Extract exact product name and price for each. "
        f"Return ONLY a JSON array: "
        f'[{{"name":"Full Product Name","price":"$XX.XX","url":"Not visible"}}] '
        f"No markdown. No explanation. JSON only."
    )

    payload = {
        "model": CLOUD_MODEL,
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {"type": "image_url", "image_url": {
                        "url": f"data:image/png;base64,{b64}"
                    }}
                ]
            }
        ],
        "stream": False
    }

    try:
        r = requests.post(
            CLOUD_URL,
            json=payload,
            headers={"Authorization": f"Bearer {CLOUD_KEY}"},
            timeout=60
        )
        r.raise_for_status()
        text = r.json()["choices"][0]["message"]["content"].strip()
        print(f"[Cloud reply] {text[:300]}")
        text = re.sub(r'```[a-z]*', '', text).replace('```', '').strip()
        match = re.search(r'\[.*?\]', text, re.DOTALL)
        if match:
            data = json.loads(match.group())
            return data if isinstance(data, list) else [data]
    except Exception as e:
        print(f"[Cloud read error] {e}")

    return [{"name": "Cloud read failed", "price": "N/A", "url": "N/A"}]


# ══════════════════════════════════════════════════════════════════════════════
#  EXCEL — setup and live writing
# ══════════════════════════════════════════════════════════════════════════════

def setup_excel():
    if not os.path.exists(EXCEL_PATH):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "ProductSearch"
        ws.append(["Site", "Product Name", "Price", "URL", "Time", "Query"])
        for col, width in zip(["A","B","C","D","E","F"], [12,50,15,60,20,25]):
            ws.column_dimensions[col].width = width
        try:
            from openpyxl.styles import Font, PatternFill
            for col in range(1, 7):
                ws.cell(row=1, column=col).font = Font(bold=True, color="FFFFFF")
                ws.cell(row=1, column=col).fill = PatternFill("solid", fgColor="1F4E79")
        except Exception:
            pass
        wb.save(EXCEL_PATH)
        wb.close()
        print(f"[Excel] Created: {EXCEL_PATH}")
    else:
        print(f"[Excel] Ready: {EXCEL_PATH}")


def write_row_live(site, name, price, url, query):
    """Write one row to Excel. Close Excel, write, reopen so user sees it live."""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # Kill Excel so openpyxl can write
    subprocess.call(["taskkill", "/F", "/IM", "EXCEL.EXE"],
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    time.sleep(1)

    # Write row
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb.active
    row = ws.max_row + 1
    ws.cell(row=row, column=1, value=site)
    ws.cell(row=row, column=2, value=name)
    ws.cell(row=row, column=3, value=price)
    ws.cell(row=row, column=4, value=url)
    ws.cell(row=row, column=5, value=timestamp)
    ws.cell(row=row, column=6, value=query)
    wb.save(EXCEL_PATH)
    wb.close()
    print(f"[Excel LIVE] Row {row}: {site} | {name[:40]} | {price}")

    # Reopen Excel — user sees new row appear
    os.startfile(EXCEL_PATH)
    time.sleep(3)
    pyautogui.hotkey('win', 'up')
    time.sleep(0.5)
    pyautogui.hotkey('ctrl', 'end')
    time.sleep(0.3)


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN WORKFLOW
# ══════════════════════════════════════════════════════════════════════════════

def run_workflow(query):
    # Step 1: Open Edge with direct Amazon search URL
    print(f"\n[Browser] Opening Amazon for '{query}'...")
    url = f"https://www.amazon.com/s?k={query.replace(' ', '+')}"
    os.system(f'start msedge "{url}"')
    time.sleep(10)

    # Step 2: SOC (cloud) maximizes window
    soc_step("Press Windows key and Up arrow together to maximize the browser window.")

    # Step 3: SOC (cloud) scrolls down
    soc_step("Press the Page Down key once to scroll down and see more products.")

    # Step 4: Cloud reads screen for products
    products = cloud_read_screen(query)
    print(f"\n[Found] {len(products)} product(s).")

    # Step 5: SOC (cloud) closes browser
    soc_step("Press Ctrl and W together to close the current browser tab.")
    time.sleep(1)
    soc_step("Press Ctrl and W together to close any remaining browser tabs.")
    time.sleep(2)

    # Step 6: Write each product to Excel live
    for product in products:
        write_row_live(
            site="Amazon",
            name=product.get("name", "Unknown"),
            price=product.get("price", "N/A"),
            url=product.get("url", "Not visible"),
            query=query
        )
        time.sleep(0.5)

    print(f"\n[Done] Results saved to: {EXCEL_PATH}")


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    print("\n" + "="*55)
    print("  AMAZON RESEARCH AGENT")
    print("  SOC + gemma3:12b Ollama Cloud -> ALL control")
    print("  CLOUD ONLY — no local models")
    print("="*55 + "\n")

    # Check Ollama Cloud
    try:
        r = requests.get(
            "https://ollama.com/v1/models",
            headers={"Authorization": f"Bearer {CLOUD_KEY}"},
            timeout=10
        )
        r.raise_for_status()
        print("[OK] Ollama Cloud reachable.")
    except Exception as e:
        print(f"[ERROR] Cannot reach Ollama Cloud: {e}")
        sys.exit(1)

    setup_excel()

    query = input("\nWhat product to search on Amazon? ").strip()
    if not query:
        sys.exit(1)

    print(f"\nSearching: {query}")
    print("Watch your screen — SOC + Cloud controlling live.\n")
    time.sleep(2)

    run_workflow(query)

    print("\n" + "="*55)
    print("  DONE — ProductSearch.xlsx saved to Desktop")
    print("="*55 + "\n")