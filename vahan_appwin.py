# ============================================================
# VAHAN SCRAPER – ALL-IN-ONE (WINDOWS)
# ------------------------------------------------------------
# ✅ FIXED: Desktop path issue (works with OneDrive Desktop too)
# ✅ GUI: Resizable + Scrollable (bottom buttons never hidden)
# ✅ Audio: pyttsx3 via dedicated TTS thread/queue (stable)
# ============================================================

import FreeSimpleGUI as sg
import threading
import queue
import time
import os
import datetime
import pandas as pd

import pyttsx3

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill


# ======================================================
# GLOBAL CONFIG
# ======================================================

TARGET_MAKERS = [
    "AAHANA COMMERCE PVT LTD", "BIGBULL TRADER PVT LTD", "CHAMPION POLY PLAST",
    "DILLI ELECTRIC AUTO PVT LTD", "ENERGY ELECTRIC VEHICLES", "FEDE INDUSTRIES PVT LTD",
    "HOOGHLY MOTORS PVT LTD", "HOTAGE CORPORATION INDIA", "J.S AUTO (P) LTD",
    "JAJODIA COMMODITIES PVT LTD", "KHALSA E-VEHICLES PVT LTD", "MINI METRO EV LLP",
    "MOVE STONE SERVICES PVT LTD", "RICHFORD ALLIANZ PVT LTD", "SAERA ELECTRIC AUTO PVT LTD",
    "SAHNIANAND E VEHICLES PVT LTD", "SHRI BARSANA E VEHICLES", "SKS TRADE INDIA PVT LTD",
    "TERRA MOTOR INDIA PVT LTD", "THUKRAL ELECTRIC BIKES PVT LTD", "UNIQUE INTERNATIONAL",
    "VANI ELECTRIC VEHICLES PVT LTD", "YC ELECTRIC VEHICLE", "ZENIAK INNOVATION INDIA LTD"
]

MONTH_CODES = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]

MONTH_MAP = {
    "JAN": 2, "FEB": 3, "MAR": 4, "APR": 5, "MAY": 6, "JUN": 7,
    "JUL": 8, "AUG": 9, "SEP": 10, "OCT": 11, "NOV": 12, "DEC": 13
}


# ======================================================
# OUTPUT PATH (FIX: Desktop detection)
# ======================================================

def get_desktop_path() -> str:
    """
    Reliable Desktop path finder for Windows:
    - Works for normal profiles
    - Works for OneDrive redirected Desktop
    - Falls back to Documents / CWD if needed
    """
    # 1) OneDrive Desktop (common on many PCs)
    for key in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
        od = os.environ.get(key)
        if od:
            p = os.path.join(od, "Desktop")
            if os.path.isdir(p):
                return p

    # 2) Regular Desktop
    home = os.path.expanduser("~")
    p = os.path.join(home, "Desktop")
    if os.path.isdir(p):
        return p

    # 3) Documents fallback
    p = os.path.join(home, "Documents")
    if os.path.isdir(p):
        return p

    # 4) Last resort
    return os.getcwd()


# ======================================================
# WINDOWS AUDIO (pyttsx3) – stable via single TTS thread
# ======================================================

_tts_queue = queue.Queue()
_tts_thread = None
_tts_stop = threading.Event()

def _tts_worker():
    engine = None
    while not _tts_stop.is_set():
        try:
            item = _tts_queue.get(timeout=0.2)
        except queue.Empty:
            continue

        if item is None:
            break

        text, rate, volume, voice_id = item
        try:
            if engine is None:
                engine = pyttsx3.init()
            engine.setProperty("rate", rate)
            engine.setProperty("volume", volume)
            if voice_id:
                engine.setProperty("voice", voice_id)
            engine.say(text)
            engine.runAndWait()
        except:
            pass

def init_tts():
    global _tts_thread
    if _tts_thread and _tts_thread.is_alive():
        return
    _tts_stop.clear()
    _tts_thread = threading.Thread(target=_tts_worker, daemon=True)
    _tts_thread.start()

def shutdown_tts():
    try:
        _tts_stop.set()
        _tts_queue.put(None)
    except:
        pass

def speak(text: str, enabled: bool = True, rate: int = 175, volume: float = 1.0, voice_id: str = ""):
    if not enabled or not text:
        return
    try:
        _tts_queue.put((str(text), int(rate), float(volume), str(voice_id)))
    except:
        pass


# ======================================================
# NAME NORMALIZATION + SAFE MATCHING
# ======================================================

def clean_name(name: str) -> str:
    if not name:
        return ""
    n = name.upper()
    removals = [
        "PVT", "PVT.", "LTD", "LTD.", "PRIVATE", "LIMITED",
        "CORPORATION", "CORP", "COMPANY", "CO.", "CO",
        "INDIA", "ELECTRIC", "E-VEHICLES", "E VEHICLES", "EV",
        ".", ",", "(", ")", "&", "-", "_", "/", "\\", "  ", "   "
    ]
    for r in removals:
        n = n.replace(r, "")
    n = n.replace(" ", "")
    return n.strip()

def get_value_for_target_maker(target_maker: str, scraped_data: dict) -> int:
    t_norm = clean_name(target_maker)

    # 1) exact normalized match
    exact_sum = 0
    for raw_name, cnt in scraped_data.items():
        if clean_name(raw_name) == t_norm:
            exact_sum += cnt
    if exact_sum > 0:
        return exact_sum

    # 2) conservative fallback (substring + length ratio)
    best_val = 0
    best_score = 0.0
    for raw_name, cnt in scraped_data.items():
        n_norm = clean_name(raw_name)
        if not n_norm:
            continue
        if t_norm in n_norm or n_norm in t_norm:
            ratio = min(len(t_norm), len(n_norm)) / max(len(t_norm), len(n_norm))
            if ratio > best_score:
                best_score = ratio
                best_val = cnt

    return best_val if best_score >= 0.7 else 0


# ======================================================
# SCREEN HELPERS
# ======================================================

def get_duration_from_screen(driver, user_input_month: str) -> str:
    try:
        year_xpath = ("//label[contains(text(), 'Year')]/following::div"
                      "[contains(@class,'ui-selectonemenu')][1]//label")
        year_text = driver.find_element(By.XPATH, year_xpath).text.strip()
        if "TOTAL" in user_input_month.upper():
            return f"TOTAL YEAR {year_text}"
        return f"{user_input_month.upper()} {year_text}"
    except:
        return user_input_month.upper().strip() if user_input_month else "TOTAL"

def select_dropdown(driver, label_text, search_text, log_func):
    log_func(f"Selecting '{search_text}' in '{label_text}' dropdown...")
    try:
        trigger_xpath = (f"//label[contains(text(), '{label_text}')]/following::div"
                         "[contains(@class,'ui-selectonemenu')][1]")
        trigger = WebDriverWait(driver, 12).until(
            EC.element_to_be_clickable((By.XPATH, trigger_xpath))
        )
        trigger.click()
        time.sleep(1.0)

        filter_input = None
        try:
            panel = driver.find_element(By.CSS_SELECTOR, "div.ui-selectonemenu-panel[style*='display']")
            filter_input = panel.find_element(By.TAG_NAME, "input")
            filter_input.clear()
            filter_input.send_keys(search_text)
            time.sleep(1.5)
        except:
            pass

        items = driver.find_elements(By.CSS_SELECTOR, "li.ui-selectonemenu-item")
        best = None
        for item in items:
            if not item.is_displayed():
                continue
            txt = driver.execute_script("return arguments[0].textContent;", item).strip().upper()
            if search_text.upper() in txt:
                best = item
                if "RTA" in txt or "RTO" in txt:
                    break

        if best:
            full_name = driver.execute_script("return arguments[0].textContent;", best).strip()
            log_func(f"Found match: '{full_name}'. Clicking...")
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", best)
            time.sleep(0.2)
            try:
                best.click()
            except:
                driver.execute_script("arguments[0].click();", best)
            time.sleep(2.0)
            return True, full_name

        if filter_input is not None:
            log_func("No clickable match; pressing ENTER as fallback.")
            filter_input.send_keys(Keys.ENTER)
            time.sleep(2.0)
            return True, search_text

        return False, None

    except Exception as e:
        log_func(f"Error selecting dropdown '{label_text}': {e}")
        return False, None


# ======================================================
# TABLE SCRAPERS
# ======================================================

def scrape_any_table_on_page(driver, target_months):
    found_data = {}
    try:
        tables = driver.find_elements(By.TAG_NAME, "table")
    except:
        return found_data

    for tbl in tables:
        try:
            rows = tbl.find_elements(By.TAG_NAME, "tr")
            if len(rows) < 2:
                continue

            for row in rows:
                cols = row.find_elements(By.TAG_NAME, "td")
                if len(cols) < 3:
                    continue

                c0 = cols[0].text.strip()
                c1 = cols[1].text.strip()
                maker = c1 if c0.isdigit() else c0
                maker = (maker or "").strip()
                if len(maker) <= 2:
                    continue

                maker_u = maker.upper().strip()

                total = 0
                valid = False

                if "TOTAL" in target_months:
                    val_text = cols[-1].text.strip().replace(",", "")
                    if val_text.isdigit():
                        total = int(val_text)
                        valid = True
                else:
                    for m in target_months:
                        idx = MONTH_MAP.get(m)
                        if idx is None or idx >= len(cols):
                            continue
                        try:
                            driver.execute_script("arguments[0].scrollIntoView();", cols[idx])
                        except:
                            pass
                        val_text = cols[idx].text.strip().replace(",", "")
                        if val_text.isdigit():
                            total += int(val_text)
                            valid = True

                if valid:
                    found_data[maker_u] = total

        except:
            continue

    return found_data

def paginate_and_scrape(driver, target_months, log_func, label=""):
    aggregated = {}
    page_num = 1

    while True:
        log_func(f"Reading {label} Page {page_num}..." if label else f"Reading Page {page_num}...")
        page_data = scrape_any_table_on_page(driver, target_months)
        for mk, val in page_data.items():
            aggregated[mk] = aggregated.get(mk, 0) + val

        try:
            next_btn = driver.find_element(By.CSS_SELECTOR, ".ui-paginator-next")
            cls = next_btn.get_attribute("class") or ""
            if "ui-state-disabled" in cls:
                break
            next_btn.click()
            time.sleep(1.5)
            page_num += 1
        except:
            break

    return aggregated


# ======================================================
# STATE WORKER
# ======================================================

def run_state_worker(state_list, target_months, headless, pause_for_manual, audio_on,
                     log_q, cmd_q, result_q):
    def log(msg): log_q.put(msg)

    log("Launching Chrome (STATE mode)...")
    options = webdriver.ChromeOptions()
    if headless:
        options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")

    try:
        driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
    except Exception as e:
        log(f"CRITICAL ERROR launching Chrome: {e}")
        result_q.put((None, str(e)))
        return

    try:
        driver.maximize_window()
        driver.get("https://vahan.parivahan.gov.in/vahan4dashboard/vahan/view/reportview.xhtml")
        time.sleep(3)

        log("ACTION REQUIRED IN BROWSER:")
        log("1. Set Y-Axis to 'MAKER'")
        log("2. Set X-Axis to 'Month Wise'")
        log("3. Set Year and Vehicle Class")
        log("4. Keep State as 'All Vahan4 Running Offices'")
        log(">> Click 'Confirm Initial Setup' in the GUI when done.")
        speak("Set initial filters and click confirm.", audio_on)

        if pause_for_manual and not headless:
            token = cmd_q.get()
            if token != "CONFIRM_INITIAL":
                log(f"Warning: Unexpected token {token}")

        log("--------------------------------------------------")
        log("Click Refresh in browser to load All-India table.")
        log(">> Click 'Confirm All-India Loaded' in the GUI when table appears.")
        speak("Refresh for all India, then click confirm.", audio_on)

        if pause_for_manual and not headless:
            _ = cmd_q.get()

        all_india_data = paginate_and_scrape(driver, target_months, log, label="All-India")

        master_data = {m: {"TOTAL": 0, "STATES": {}} for m in TARGET_MAKERS}
        for target in TARGET_MAKERS:
            master_data[target]["TOTAL"] = get_value_for_target_maker(target, all_india_data)

        for state_name in state_list:
            log("--------------------------------------------------")
            log(f"Selecting State automatically: {state_name}")
            ok, full_state = select_dropdown(driver, "State", state_name, log)
            if not ok:
                log(f"ERROR: Could not select state '{state_name}'. Skipping.")
                continue

            log(f"ACTION: Please click 'Refresh' in browser for {full_state} to load the table.")
            log(">> Then click 'Confirm State Loaded' in the GUI.")
            speak(f"Refresh for {full_state}, then click confirm.", audio_on)

            if pause_for_manual and not headless:
                _ = cmd_q.get()

            st_data = paginate_and_scrape(driver, target_months, log, label=full_state)

            for target in TARGET_MAKERS:
                master_data[target]["STATES"][state_name] = get_value_for_target_maker(target, st_data)

        driver.quit()

        rows = []
        for idx, maker in enumerate(TARGET_MAKERS, start=1):
            row = {"S.NO": idx, "Maker": maker}
            total_india = master_data[maker]["TOTAL"]

            st_sum = 0
            for st in state_list:
                val = master_data[maker]["STATES"].get(st, 0)
                row[st.upper()] = val
                st_sum += val

            other_states = total_india - st_sum
            row["OTHER STATES"] = 0 if other_states < 0 else other_states
            row["TOTAL (All India)"] = total_india
            rows.append(row)

        df = pd.DataFrame(rows)

        today_str = datetime.date.today().strftime("%d-%b-%Y")
        out_dir = get_desktop_path()
        filename = f"Vahan_State_Report_{today_str}.xlsx"
        path = os.path.join(out_dir, filename)

        df.to_excel(path, index=False, startrow=1)

        wb = load_workbook(path)
        ws = wb.active

        header_text = f"STATE SALES REPORT - {today_str}"
        ws["A1"] = header_text
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df.columns))

        cell = ws["A1"]
        cell.font = Font(bold=True, size=14, color="FFFFFF")
        cell.fill = PatternFill(start_color="4F81BD", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.column_dimensions["A"].width = 8
        ws.column_dimensions["B"].width = 35

        wb.save(path)

        try:
            os.startfile(path)
        except:
            pass

        result_q.put((path, df))

    except Exception as e:
        try:
            driver.quit()
        except:
            pass
        log(f"CRITICAL ERROR IN STATE WORKER: {e}")
        result_q.put((None, str(e)))


# ======================================================
# DISTRICT WORKER
# ======================================================

def run_district_worker(parent_state, rto_list, user_month, headless, audio_on,
                        log_q, cmd_q, result_q):
    def log(msg): log_q.put(msg)

    log("Launching Chrome (DISTRICT mode)...")
    options = webdriver.ChromeOptions()
    if headless:
        options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")

    try:
        driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
    except Exception as e:
        log(f"CRITICAL ERROR launching Chrome: {e}")
        result_q.put((None, str(e)))
        return

    try:
        driver.maximize_window()
        driver.get("https://vahan.parivahan.gov.in/vahan4dashboard/vahan/view/reportview.xhtml")
        time.sleep(3)

        log("----------------------------------------------")
        log("ACTION REQUIRED IN BROWSER:")
        log("  1. Set Y-Axis: 'MAKER'")
        log("  2. Set X-Axis: 'Month Wise'")
        log("  3. Select the desired Year")
        log("  4. DO NOT choose State / RTO yet")
        log("----------------------------------------------")
        log(">> Click 'Confirm Initial Setup' in GUI.")
        speak("Set initial filters and click confirm.", audio_on)

        cmd = cmd_q.get()
        if cmd != "CONFIRM_INITIAL":
            driver.quit()
            result_q.put((None, "Cancelled"))
            return

        duration_str = get_duration_from_screen(driver, user_month)
        log(f"Detected duration: {duration_str}")

        t = (user_month or "").strip().upper()
        if "TOTAL" in t:
            target_months = ["TOTAL"]
        else:
            code = t[:3]
            if code not in MONTH_MAP:
                code = "JAN"
            target_months = [code]

        log(f"Selecting parent State: {parent_state}")
        ok, full_state = select_dropdown(driver, "State", parent_state, log)
        if not ok:
            driver.quit()
            result_q.put((None, f"Could not select state: {parent_state}"))
            return
        log(f"Using state: {full_state}")

        district_sheets = {}

        for rto in rto_list:
            log("==============================================")
            log(f"Processing RTO / District: {rto}")

            ok, full_rto = select_dropdown(driver, "RTO", rto, log)
            if not ok:
                log(f"ERROR: Could not find RTO for '{rto}'. Skipping.")
                continue

            log(f"Selected RTO: {full_rto}")
            log("ACTION: Tick required checkboxes and click Refresh to load table.")
            log(">> Then click 'Confirm Checkboxes & Scrape' in GUI.")
            speak("After selecting checkboxes and refreshing, click confirm.", audio_on)

            cmd2 = cmd_q.get()
            if cmd2 != "CONFIRM_CHECKBOX":
                log(f"Unexpected command: {cmd2}, skipping this RTO.")
                continue

            log(f"Scraping data for {full_rto} ({user_month}) ...")
            rto_data = paginate_and_scrape(driver, target_months, log, label=full_rto)
            if not rto_data:
                log(f"No rows found for {full_rto}.")
                continue

            total_sales = sum(rto_data.values())

            rows = []
            for maker in TARGET_MAKERS:
                val = get_value_for_target_maker(maker, rto_data)
                share = round((val / total_sales) * 100, 2) if total_sales > 0 else 0.0
                rows.append({"Maker": maker, "Count": val, "Share %": share})

            df = pd.DataFrame(rows).sort_values(by="Maker")

            safe = "".join([c for c in full_rto if c.isalnum() or c in " -_"])
            if not safe.strip():
                safe = f"RTO_{rto}"
            district_sheets[safe[:30]] = df

        driver.quit()

        if not district_sheets:
            result_q.put((None, "No data scraped for any RTO"))
            return

        out_dir = get_desktop_path()
        clean_dur = duration_str.replace(" ", "_").replace(":", "")
        fname = f"District_Report_{parent_state}_{clean_dur}.xlsx"
        path = os.path.join(out_dir, fname)

        log(f"Saving Excel file to: {path}")

        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            for sname, frame in district_sheets.items():
                frame.to_excel(writer, sheet_name=sname, index=False, startrow=1)

        wb = load_workbook(path)
        for sname in wb.sheetnames:
            ws = wb[sname]
            header_title = f"DATA FOR {sname} ({duration_str})"
            ws["A1"] = header_title
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
            cell = ws["A1"]
            cell.font = Font(bold=True, color="FFFFFF", size=12)
            cell.fill = PatternFill(start_color="4F81BD", fill_type="solid")
            cell.alignment = Alignment(horizontal="center")
            ws.column_dimensions["A"].width = 35

        wb.save(path)

        try:
            os.startfile(path)
        except:
            pass

        result_q.put((path, "Success"))

    except Exception as e:
        try:
            driver.quit()
        except:
            pass
        log(f"CRITICAL ERROR IN DISTRICT WORKER: {e}")
        result_q.put((None, str(e)))


# ======================================================
# STATE GUI WINDOW (SCROLLABLE)
# ======================================================

def state_gui():
    sg.theme("SystemDefault")

    content = [
        [sg.Text("Vahan AI Agent - STATE (Windows)", font=("Helvetica", 16, "bold"), text_color="#1c4e80")],
        [sg.Text("All-India + State-wise maker data.", font=("Helvetica", 10))],
        [sg.HorizontalSeparator()],

        [sg.Text("States to Scrape (comma separated):", font=("Helvetica", 10, "bold"))],
        [sg.Input(key="-STATES-", size=(60, 1), default_text="Delhi, Uttar Pradesh, Haryana", expand_x=True)],

        [sg.Text("Select Months (Empty = TOTAL column):", font=("Helvetica", 10, "bold"))],
        [sg.Listbox(values=MONTH_CODES, select_mode=sg.LISTBOX_SELECT_MODE_MULTIPLE,
                    size=(60, 6), key="-MONTHS-", expand_x=True)],

        [sg.Frame("Settings", [
            [sg.Checkbox("Run Chrome Headless (Hidden Browser)", key="-HEADLESS-", default=False),
             sg.Checkbox("Enable Voice Prompts", key="-AUDIO-", default=True),
             sg.Button("Test Voice", key="-TESTVOICE-", size=(10, 1))]
        ], expand_x=True)],

        [sg.Button("Start Scraper", key="-RUN-", size=(15, 1), button_color=("white", "#007bff")),
         sg.Button("Back to Menu", key="-BACK-", size=(12, 1))],

        [sg.HorizontalSeparator()],
        [sg.Text("Process Log:", font=("Helvetica", 10, "bold"))],
        [sg.Multiline("", size=(90, 14), key="-LOG-", autoscroll=True, disabled=True,
                      font=("Consolas", 9), expand_x=True, expand_y=True)],

        [sg.Frame("Interactive Controls (Click when prompted in Log)", [
            [sg.Button("Confirm Initial Setup", key="-CONFIRM_INITIAL-", disabled=True, size=(22, 1)),
             sg.Button("Confirm All-India Loaded", key="-CONFIRM_ALLINDIA-", disabled=True, size=(22, 1))],
            [sg.Button("Confirm State Loaded", key="-CONFIRM_STATE-", disabled=True, size=(46, 1))]
        ], element_justification="center", expand_x=True)],

        [sg.Text("Output File:", font=("Helvetica", 10, "bold")),
         sg.Text("Not created yet", key="-RESULT_PATH-", text_color="gray", expand_x=True)]
    ]

    layout = [[
        sg.Column(
            content,
            scrollable=True,
            vertical_scroll_only=True,
            expand_x=True,
            expand_y=True,
            size=(950, 720)
        )
    ]]

    window = sg.Window(
        "Vahan AI Agent - State (Windows)",
        layout,
        finalize=True,
        resizable=True
    )

    log_queue = queue.Queue()
    cmd_queue = queue.Queue()
    result_queue = queue.Queue()

    while True:
        event, values = window.read(timeout=100)

        if event in (sg.WIN_CLOSED, "-BACK-"):
            break

        if event == "-TESTVOICE-":
            init_tts()
            speak("Audio test successful.", values["-AUDIO-"])

        if event == "-RUN-":
            init_tts()

            states_input = values["-STATES-"]
            state_list = [s.strip() for s in states_input.split(",") if s.strip()]
            if not state_list:
                sg.popup_error("Please enter at least one state.")
                continue

            months_selected = values["-MONTHS-"]
            target_months = months_selected if months_selected else ["TOTAL"]

            headless = values["-HEADLESS-"]
            audio_on = values["-AUDIO-"]
            pause = True

            window["-RUN-"].update(disabled=True)
            window["-CONFIRM_INITIAL-"].update(disabled=False)
            window["-CONFIRM_ALLINDIA-"].update(disabled=False)
            window["-CONFIRM_STATE-"].update(disabled=False)
            window["-LOG-"].update("")
            window["-RESULT_PATH-"].update("Running...", text_color="orange")

            worker = threading.Thread(
                target=run_state_worker,
                args=(state_list, target_months, headless, pause, audio_on,
                      log_queue, cmd_queue, result_queue),
                daemon=True
            )
            worker.start()

        if event == "-CONFIRM_INITIAL-":
            cmd_queue.put("CONFIRM_INITIAL")
            log_queue.put("[USER]: Initial setup confirmed.")

        if event == "-CONFIRM_ALLINDIA-":
            cmd_queue.put("CONFIRM_ALLINDIA")
            log_queue.put("[USER]: All-India loaded confirmed.")

        if event == "-CONFIRM_STATE-":
            cmd_queue.put("CONFIRM_STATE")
            log_queue.put("[USER]: State loaded confirmed.")

        try:
            while True:
                msg = log_queue.get_nowait()
                window["-LOG-"].print(msg)
        except queue.Empty:
            pass

        try:
            path, df_or_status = result_queue.get_nowait()
            window["-RUN-"].update(disabled=False)
            window["-CONFIRM_INITIAL-"].update(disabled=True)
            window["-CONFIRM_ALLINDIA-"].update(disabled=True)
            window["-CONFIRM_STATE-"].update(disabled=True)

            if path:
                window["-RESULT_PATH-"].update(path, text_color="green")
                window["-LOG-"].print(f"\nSUCCESS! Saved:\n{path}")
                sg.popup(f"Done!\nFile saved to:\n{path}")
            else:
                window["-RESULT_PATH-"].update("Failed", text_color="red")
                sg.popup_error(f"Error: {df_or_status}")
        except queue.Empty:
            pass

    window.close()


# ======================================================
# DISTRICT GUI WINDOW (SCROLLABLE)
# ======================================================

def district_gui():
    sg.theme("SystemDefault")

    content = [
        [sg.Text("Vahan District Scraper (Windows)", font=("Helvetica", 16, "bold"), text_color="#1c4e80")],
        [sg.Text("Scrapes Maker-wise data for specific RTOs within a state.", font=("Helvetica", 10))],
        [sg.HorizontalSeparator()],

        [sg.Text("Parent State (e.g. Haryana):", size=(25, 1)),
         sg.Input(key="-STATE-", size=(35, 1), expand_x=True)],

        [sg.Text("RTO / Districts (comma separated):", size=(25, 1)),
         sg.Input(key="-RTOS-", size=(60, 1), tooltip="Example: HISAR, KARNAL", expand_x=True)],

        [sg.Text("Month (e.g. NOVEMBER, TOTAL):", size=(25, 1)),
         sg.Input(key="-MONTH-", size=(18, 1), default_text="NOVEMBER")],

        [sg.Frame("Settings", [
            [sg.Checkbox("Headless Chrome (hidden browser)", key="-HEADLESS-", default=False),
             sg.Checkbox("Enable Voice Prompts", key="-AUDIO-", default=True),
             sg.Button("Test Voice", key="-TESTVOICE-", size=(10, 1))]
        ], expand_x=True)],

        [sg.Button("Start Scraper", key="-RUN-", size=(15, 1), button_color=("white", "#007bff")),
         sg.Button("Back to Menu", key="-BACK-", size=(12, 1))],

        [sg.HorizontalSeparator()],
        [sg.Text("Status Log:", font=("Helvetica", 10, "bold"))],
        [sg.Multiline("", size=(95, 16), key="-LOG-", autoscroll=True, disabled=True,
                      font=("Consolas", 9), expand_x=True, expand_y=True)],

        [sg.Frame("Interactive Controls", [
            [sg.Button("1. Confirm Initial Setup", key="-BTN_INIT-", disabled=True, size=(25, 1)),
             sg.Button("2. Confirm Checkboxes & Scrape", key="-BTN_CHECK-", disabled=True, size=(30, 1))]
        ], element_justification="center", expand_x=True)],

        [sg.Text("Result:", font=("Helvetica", 10, "bold")),
         sg.Text("", key="-RESULT-", text_color="green", expand_x=True)]
    ]

    layout = [[
        sg.Column(
            content,
            scrollable=True,
            vertical_scroll_only=True,
            expand_x=True,
            expand_y=True,
            size=(980, 760)
        )
    ]]

    window = sg.Window(
        "Vahan District Scraper (Windows)",
        layout,
        finalize=True,
        resizable=True
    )

    log_q = queue.Queue()
    cmd_q = queue.Queue()
    result_q = queue.Queue()

    while True:
        event, values = window.read(timeout=100)

        if event in (sg.WIN_CLOSED, "-BACK-"):
            break

        if event == "-TESTVOICE-":
            init_tts()
            speak("Audio test successful.", values["-AUDIO-"])

        if event == "-RUN-":
            init_tts()

            parent_state = values["-STATE-"].strip()
            rto_list = [x.strip() for x in values["-RTOS-"].split(",") if x.strip()]
            month = values["-MONTH-"].strip()
            headless = values["-HEADLESS-"]
            audio_on = values["-AUDIO-"]

            if not parent_state:
                sg.popup_error("Please enter a parent state.")
                continue
            if not rto_list:
                sg.popup_error("Please enter at least one RTO / district.")
                continue

            window["-RUN-"].update(disabled=True)
            window["-BTN_INIT-"].update(disabled=False)
            window["-LOG-"].update("")
            window["-RESULT-"].update("Running...", text_color="orange")

            worker = threading.Thread(
                target=run_district_worker,
                args=(parent_state, rto_list, month, headless, audio_on, log_q, cmd_q, result_q),
                daemon=True
            )
            worker.start()

        if event == "-BTN_INIT-":
            cmd_q.put("CONFIRM_INITIAL")
            log_q.put("[USER]: Initial setup confirmed.")
            window["-BTN_INIT-"].update(disabled=True)
            window["-BTN_CHECK-"].update(disabled=False)

        if event == "-BTN_CHECK-":
            cmd_q.put("CONFIRM_CHECKBOX")
            log_q.put("[USER]: Checkboxes confirmed. Scraping...")

        try:
            while True:
                msg = log_q.get_nowait()
                window["-LOG-"].print(msg)
        except queue.Empty:
            pass

        try:
            path, status = result_q.get_nowait()
            window["-RUN-"].update(disabled=False)
            window["-BTN_INIT-"].update(disabled=True)
            window["-BTN_CHECK-"].update(disabled=True)

            if path:
                window["-RESULT-"].update(f"Saved: {os.path.basename(path)}", text_color="green")
                sg.popup(f"Done!\nFile saved to:\n{path}")
            else:
                window["-RESULT-"].update("Failed", text_color="red")
                sg.popup_error(f"Error: {status}")
        except queue.Empty:
            pass

    window.close()


# ======================================================
# MAIN MENU
# ======================================================

def main_menu():
    sg.theme("SystemDefault")
    init_tts()

    content = [
        [sg.Text("Vahan Scraper Launcher (Windows)", font=("Helvetica", 16, "bold"), text_color="#1c4e80")],
        [sg.Text("Choose which mode you want to run:", font=("Helvetica", 10))],
        [sg.HorizontalSeparator()],
        [sg.Radio("State-wise (All-India + States)", "MODE", key="-STATE-", default=True)],
        [sg.Radio("District-wise (RTO)", "MODE", key="-DIST-")],
        [sg.HorizontalSeparator()],
        [sg.Button("Run", key="-RUN-", size=(10, 1), button_color=("white", "#007bff")),
         sg.Button("Exit", size=(10, 1)),
         sg.Button("Test Voice", key="-TESTVOICE-", size=(10, 1))]
    ]

    layout = [[sg.Column(content, expand_x=True, expand_y=True, size=(520, 260))]]

    window = sg.Window("Vahan Scraper Menu", layout, finalize=True, resizable=True)

    while True:
        event, values = window.read()
        if event in (sg.WIN_CLOSED, "Exit"):
            break

        if event == "-TESTVOICE-":
            speak("Audio test successful.", True)

        if event == "-RUN-":
            window.hide()
            if values["-STATE-"]:
                state_gui()
            else:
                district_gui()
            window.un_hide()

    window.close()
    shutdown_tts()


if __name__ == "__main__":
    main_menu()