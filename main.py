#!/usr/bin/env python3
# -*- coding:utf-8 -*-

# nuitka-project: --show-progress
# nuitka-project: --show-memory
# nuitka-project: --standalone
# nuitka-project: --windows-console-mode=disable
# nuitka-project: --windows-icon-from-ico=icon.ico
# nuitka-project: --output-dir=build

# 启用插件
# nuitka-project: --enable-plugin=tk-inter
# nuitka-project: --enable-plugin=upx

# 移除不必要的导入
# nuitka-project: --nofollow-import-to=numpy
# nuitka-project: --nofollow-import-to=pandas
"""
@author: Hsin-ming Chen
@license: MIT
@file: main.py
@time: 2026/06/24
@contact: hsinming.chen@gmail.com
@software: Claude Code
"""
import colorsys
import json
import logging
import os
import re
import subprocess
import traceback
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from datetime import datetime
from time import monotonic, sleep
import threading
from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX
from helium import start_chrome, click, wait_until, find_all, kill_browser, write, Text, TextField, Button, RadioButton, CheckBox, Alert
from selenium.webdriver import ChromeOptions
from selenium.common.exceptions import SessionNotCreatedException, TimeoutException, WebDriverException
import tkinter as tk
from tkinter import ttk, filedialog, StringVar, BooleanVar

# --- Global Constants ---
VERSION = "1.8.1"
EMEDICAL_URL = 'https://www.emedical.immi.gov.au/eMedUI/eMedical'
CFT_BUILDS_URL = 'https://googlechromelabs.github.io/chrome-for-testing/latest-patch-versions-per-build-with-downloads.json'

# --- Logging Setup ---
log_file = Path("log.txt")
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s', handlers=[
    logging.FileHandler(log_file, mode='a', encoding='utf-8'),
    logging.StreamHandler()
])

# --- Global Event ---
stop_event = threading.Event()

# --- Class Definitions ---

class ExcelProcessor:
    def __init__(self):
        pass

    @staticmethod
    def _theme_rgbs(wb):
        """Theme colours in Excel index order (lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink)."""
        if not wb.loaded_theme:
            return []
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        scheme = ET.fromstring(wb.loaded_theme).find(".//a:clrScheme", ns)
        if scheme is None:
            return []
        rgbs = []
        for slot in scheme:
            srgb, sys_clr = slot.find("a:srgbClr", ns), slot.find("a:sysClr", ns)
            rgbs.append(srgb.get("val") if srgb is not None else sys_clr.get("lastClr") if sys_clr is not None else None)
        # 檔案順序是 dk1, lt1, dk2, lt2；Excel 的 theme index 是 lt1, dk1, lt2, dk2
        rgbs[0:4] = [rgbs[i] if i < len(rgbs) else None for i in (1, 0, 3, 2)]
        return rgbs

    @staticmethod
    def _resolve_rgb(color, theme_rgbs):
        """Return the colour as 'RRGGBB' as Excel shows it, or None when it cannot be resolved."""
        if color.type == "rgb":
            rgb = color.rgb if isinstance(color.rgb, str) else None
        elif color.type == "theme":
            rgb = theme_rgbs[color.theme] if color.theme < len(theme_rgbs) else None
        elif color.type == "indexed":
            rgb = COLOR_INDEX[color.indexed] if color.indexed < len(COLOR_INDEX) else None
        else:
            return None
        if not rgb or len(rgb) not in (6, 8):
            return None
        rgb = rgb[-6:].upper()  # Excel 忽略 alpha
        if color.tint:
            # Excel 的 tint 調整 HLS 的亮度
            h, lum, s = colorsys.rgb_to_hls(*(int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4)))
            lum = lum * (1 + color.tint) if color.tint < 0 else lum * (1 - color.tint) + color.tint
            rgb = "".join(f"{round(v * 255):02X}" for v in colorsys.hls_to_rgb(h, lum, s))
        return rgb

    def extract_emedical_no(self, file_path):
        return self.read_cases(file_path)[0]

    def read_cases(self, file_path):
        """Return (readable eMed Nos., Flagged Cases), both in sheet order."""
        # Flagged Case：非黑字或有底色要人工處理；無法判斷的格式一律當成 Flagged Case (fail-safe)
        def is_black_font(cell):
            color = cell.font.color if cell.font else None
            if color is None or color.type == "auto":
                return True
            return self._resolve_rgb(color, theme_rgbs) == "000000"

        def is_no_fill(cell):
            fill_type = getattr(cell.fill, "fill_type", "gradient")
            if fill_type is None:
                return True
            if fill_type != "solid" or cell.fill.fgColor is None:
                return False
            return self._resolve_rgb(cell.fill.fgColor, theme_rgbs) == "FFFFFF"

        if not Path(file_path).exists():
            logging.error(f"Excel file not found: {file_path}")
            return [], []

        try:
            wb = load_workbook(file_path, data_only=True)
        except Exception as e:
            logging.error(f"Error reading Excel: {e}")
            return [], []

        theme_rgbs = self._theme_rgbs(wb)

        all_emedical_nos = []
        flagged = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            found_header = False
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str) and cell.value.strip() == "eMedical No.":
                        found_header = True
                        col_idx = cell.column
                        for r in range(cell.row + 1, ws.max_row + 1):
                            target_cell = ws.cell(row=r, column=col_idx)
                            if not target_cell.value:
                                continue
                            value = str(target_cell.value)
                            if is_black_font(target_cell) and is_no_fill(target_cell):
                                all_emedical_nos.append(value)
                            elif any(ch.isdigit() for ch in value):  # 事務員的說明列沒有數字，不算病例
                                flagged.append(value)

            if not found_header:
                logging.warning(f"'eMedical No.' field not found in sheet {sheet_name}")

        wb.close()

        if len(all_emedical_nos) == 0:
            logging.warning("No valid eMedical No. read.")

        return all_emedical_nos, flagged

@dataclass
class CxrResult:
    """Result of one CXR form flow run: success, the last step, and why it was skipped or failed."""
    success: bool
    step: str
    skip_reason: str | None = None
    error_type: str | None = None
    error_message: str | None = None
    traceback: str | None = None


def curl_download(url, dest):
    # curl.exe 用 Windows 的 Schannel：醫院網路會重設 Python 與 Selenium Manager 的 TLS 連線
    subprocess.run(["curl.exe", "-sSfL", "--max-time", "120", "-o", str(dest), url], check=True,
                   capture_output=True, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


def fetch_chromedriver(chrome_version, driver_dir, download=curl_download):
    """Return drivers/<build>/chromedriver.exe for this Chrome build; download it from Chrome for Testing if missing."""
    build = chrome_version.rsplit(".", 1)[0]  # 157.0.8103.79 → 157.0.8103: a driver fits every patch of its build
    target = Path(driver_dir) / build / "chromedriver.exe"
    if target.exists():
        return target
    target.parent.mkdir(parents=True, exist_ok=True)
    listing, archive = target.parent / "builds.json", target.parent / "chromedriver.zip"
    download(CFT_BUILDS_URL, listing)
    downloads = json.loads(listing.read_text(encoding="utf-8"))["builds"][build]["downloads"]["chromedriver"]
    download(next(d["url"] for d in downloads if d["platform"] == "win64"), archive)
    with zipfile.ZipFile(archive) as z:
        part = target.with_suffix(".part")
        part.write_bytes(z.read("chromedriver-win64/chromedriver.exe"))
    part.replace(target)  # 寫完才改名，中斷的下載不會留下壞掉的 chromedriver.exe
    listing.unlink()
    archive.unlink()
    return target


class EmedicalWebAutomator:
    def __init__(self, base_url):
        self.base_url = base_url
        self.options = ChromeOptions()
        self._setup_chrome_options()

    def _setup_chrome_options(self):
        self.options.add_argument("--disable-extensions")
        self.options.add_argument("--incognito")
        self.options.add_argument("--no-sandbox")
        self.options.add_argument("--disable-gpu")
        self.options.add_argument("--disable-background-networking")
        self.options.add_argument("--disable-component-update")
        self.options.add_argument("--disable-features=NetworkService,NetworkServiceInProcess")

    def login(self):
        try:
            logging.info("Starting browser, waiting for manual login")
            try:
                start_chrome(self.base_url, options=self.options)
            except SessionNotCreatedException as e:
                # Selenium Manager 下載不到相符的 ChromeDriver 時用了舊的快取版本：自己下載相符的版本再試一次
                match = re.search(r"Current browser version is (\d+(?:\.\d+){3})", e.msg or "")
                if not match:
                    raise
                driver = fetch_chromedriver(match[1], log_file.parent / "drivers")
                logging.info(f"Using {driver} for Chrome {match[1]}")
                os.environ["SE_CHROMEDRIVER"] = str(driver.resolve())  # Selenium 讀這個變數，略過 Selenium Manager
                start_chrome(self.base_url, options=self.options)
            wait_until(Text('Case search').exists, timeout_secs=300)
            logging.info("Login successful!")
            return True
        except TimeoutException:
            logging.error("Timed out waiting for manual login")
            return False
        except WebDriverException as e:
            logging.error(f"Browser error: {e}")
            return False
        except (OSError, subprocess.SubprocessError, ValueError, KeyError, StopIteration, zipfile.BadZipFile) as e:
            logging.error(f"ChromeDriver download failed: {type(e).__name__}: {e}")
            return False

    def automate_cxr_exam(self, emed_no: str, country: str) -> bool:
        # 測試相容 shim：#5 的表單流程測試仍呼叫此 bool 介面；workflow 改用 run_cxr_exam
        return self.run_cxr_exam(emed_no, country).success

    def open_case(self, emed_no: str, set_step: Callable[[str], None]) -> None:
        """搜尋 eMed No. 並進入 Manage Case；表單流程與 Smoke Test 共用。每步先呼叫 set_step 以便失敗時記錄 step。"""
        set_step("選擇 Health Case Identifier")
        if not RadioButton('Using Health Case Identifier').is_selected():
            click(RadioButton('Using Health Case Identifier'))

        set_step("輸入 ID 並搜尋")
        write(emed_no, into=TextField('ID'))
        click(Button('Search', to_right_of=Button('Reset')))
        wait_until(Text('Select:').exists)
        sleep(1)

        set_step("選取 All 並進入 Manage Case")
        click(Button('All'))
        click(Button('Manage Case'))
        wait_until(Text('Pre exam: Health case details').exists)

    def run_smoke_test(self, emed_no: str) -> CxrResult:
        """唯讀 Smoke Test：登入、open_case、檢查 502 是否存在、Close。只允許 tests/test_smoke.py 列出的動作。"""
        if not emed_no.strip():
            return CxrResult(False, "初始化", error_message="empty eMed No.")
        emed_no = EmedicalWorkflowManager._normalize_emed_no(emed_no)
        step = "登入"

        def set_step(name: str) -> None:
            nonlocal step
            step = name

        try:
            if not self.login():
                return CxrResult(False, step, error_message="login timed out or browser error")
            self.open_case(emed_no, set_step)
            step = "檢查 502 Chest X-Ray Examination"
            if not Text('502 Chest X-Ray Examination').exists():
                raise LookupError("missing 502 Chest X-Ray Examination")
            step = "Close"
            click(Button('Close'))
            return CxrResult(True, step)
        except Exception as e:
            return self._fail("Smoke Test failed", emed_no, step, e)

    @staticmethod
    def _fail(what: str, emed_no: str, step: str, e: Exception) -> CxrResult:
        """記錄錯誤、若 Close 存在且可用則關閉 case，回傳 failed CxrResult。"""
        logging.error(f"{what}: {emed_no} | step: {step} | {type(e).__name__}: {e}")
        try:
            if Button('Close').exists() and Button('Close').is_enabled():
                click(Button('Close'))
        except Exception:
            pass
        return CxrResult(False, step, error_type=type(e).__name__, error_message=str(e),
                         traceback="".join(traceback.format_exception(e)))

    def run_cxr_exam(self, emed_no: str, country: str) -> CxrResult:
        step = "初始化"

        def set_step(name: str) -> None:
            nonlocal step
            step = name

        try:
            self.open_case(emed_no, set_step)

            if not Text('502 Chest X-Ray Examination').exists():
                logging.warning(f"{emed_no}: 找不到 '502 Chest X-Ray Examination'，跳過")
                click(Button('Close'))
                return CxrResult(False, step, skip_reason="missing 502 Chest X-Ray Examination")

            step = "點選 502 Chest X-Ray Examination"
            click(Text('502 Chest X-Ray Examination'))

            if country == "美國":
                step = "美國流程：Findings"
                click(Text('Findings'))
                wait_until(Text('502 Chest X-Ray Examination: Findings').exists)
                if not RadioButton('Normal', to_right_of=Text('Findings')).is_selected():
                    click(RadioButton('Normal', to_right_of=Text('Findings')))
                logging.debug(f"{emed_no}: Findings = Normal")
            else:
                step = "Detailed radiology findings"
                click(Text('Detailed radiology findings'))
                wait_until(Text('Detailed question').exists)

                step = "選取所有 Normal"
                for normal_button in find_all(RadioButton('Normal')):
                    if not normal_button.is_selected():
                        click(normal_button)

                step = "選取 Absent"
                if not RadioButton('Absent').is_selected():
                    click(RadioButton('Absent'))

                step = "第 7 題選 No"
                if not RadioButton('No',
                                   to_right_of=RadioButton('Not selected', to_right_of=Text('7. Are there strong suspicions of active Tuberculosis (TB)?'))).is_selected():
                    click(RadioButton('No',
                                      to_right_of=RadioButton('Not selected', to_right_of=Text('7. Are there strong suspicions of active Tuberculosis (TB)?'))))

                if country == "加拿大":
                    step = "加拿大流程：Special findings"
                    click(Button('Next'))
                    wait_until(Text('Special findings').exists)
                    if not RadioButton('None of the following are present').is_selected():
                        click(RadioButton('None of the following are present'))
                    logging.debug(f"{emed_no}: Special findings = None of the following are present")

            step = "Next → Review exam details"
            click(Button('Next'))
            wait_until(Text('502 Chest X-Ray Examination: Review exam details').exists)
            sleep(1)

            step = "Next → Declaration/Grading 頁面"
            click(Button('Next'))

            if country == "美國":
                wait_until(Text('502 Chest X-Ray Examination: Examiner Declaration').exists)
                step = "Prepare for declaration"
                if Button('Prepare for declaration').exists() and Button('Prepare for declaration').is_enabled():
                    click(Button('Prepare for declaration'))
            else:
                wait_until(Text('502 Chest X-Ray Examination: Grading & Examiner Declaration').exists)
                step = "Prepare for grading"
                if Button('Prepare for grading').exists() and Button('Prepare for grading').is_enabled():
                    click(Button('Prepare for grading'))

            step = "勾選 Examiner declaration"
            wait_until(Text('Examiner declaration').exists)
            if not CheckBox('I declare that the chest X-ray examination report is a true and correct record of my findings.').is_checked():
                click(CheckBox('I declare that the chest X-ray examination report is a true and correct record of my findings.'))

            if country != "美國":
                step = "選取 Grade A"
                if not RadioButton('A - No evidence of active TB, or changes consistent with old or inactive TB, or changes suggestive of other significant diseases identified.').is_selected():
                    click(RadioButton('A - No evidence of active TB, or changes consistent with old or inactive TB, or changes suggestive of other significant diseases identified.'))

            step = "Submit Exam"
            if Button('Submit Exam').exists() and Button('Submit Exam').is_enabled():
                click(Button('Submit Exam'))
                wait_until(Alert().exists)
                Alert().accept()
                wait_until(Text('Success').exists)

            step = "Close"
            click(Button('Close'))
            logging.info(f"Successfully processed ({country}): {emed_no}")
            return CxrResult(True, step)

        except Exception as e:  # 非 Selenium 例外也記為 failed case，批次繼續
            return self._fail("Automation failed for", emed_no, step, e)

class EmedicalWorkflowManager:
    """
    A class to orchestrate the overall eMedical automation workflow.
    """
    def __init__(self, excel_processor, web_automator):
        self.excel_processor = excel_processor
        self.web_automator = web_automator
        # Callbacks for GUI updates
        self.update_status_callback = None
        self.update_emed_no_listbox_callback = None
        self.update_success_listbox_callback = None
        self.update_failure_listbox_callback = None
        self.update_counts_callback = None
        self.clear_listboxes_callback = None
        self.update_flagged_listbox_callback = None
        self._run_log = None
        self._running = False

    def set_gui_callbacks(self, update_status, update_emed_no_listbox, update_success_listbox, update_failure_listbox, update_counts, clear_listboxes, update_flagged_listbox=None):
        """Set the callback functions for GUI updates."""
        self.update_status_callback = update_status
        self.update_emed_no_listbox_callback = update_emed_no_listbox
        self.update_success_listbox_callback = update_success_listbox
        self.update_failure_listbox_callback = update_failure_listbox
        self.update_counts_callback = update_counts
        self.clear_listboxes_callback = clear_listboxes
        self.update_flagged_listbox_callback = update_flagged_listbox

    def preview_cases(self, excel_path):
        """Show the readable eMed Nos. and Flagged Cases of a file without opening the browser."""
        if self._running:  # 批次執行中：不動清單，保留該批次的標示與結果
            self.update_status_callback("Running: list not refreshed")
            return
        emedical_numbers, flagged = self.excel_processor.read_cases(Path(excel_path))
        self.clear_listboxes_callback()
        self.update_flagged_listbox_callback(flagged)
        for emed_no in emedical_numbers:
            self.update_emed_no_listbox_callback(emed_no)
        self.update_counts_callback()
        if emedical_numbers:
            self.update_status_callback(f"Read {len(emedical_numbers)} eMedical No., {len(flagged)} flagged")
        else:
            self.update_status_callback("No eMedical No. read.")

    def start_workflow(self, excel_path, close_browser):
        """Start the eMedical automation workflow."""
        self._running = True
        try:
            self._run_workflow(excel_path, close_browser)
        finally:
            self._running = False

    def _run_workflow(self, excel_path, close_browser):
        if not self.update_status_callback:
            logging.error("GUI update callbacks are not set.")
            return

        # Run Log：每批一個 JSON Lines 檔，放在 log.txt 旁的 run_logs 資料夾
        started = datetime.now()
        run_start = monotonic()
        counts = {"success": 0, "failed": 0, "skipped": 0}
        self._run_log = log_file.parent / "run_logs" / f"run_{started:%Y%m%d_%H%M%S}.jsonl"

        def write_run_start(case_count):
            self._write_run_log(kind="run_start", version=VERSION, excel_file=Path(excel_path).name,
                                case_count=case_count, start_time=started.isoformat(timespec="seconds"))

        def write_run_end(login_failed=False):
            # 讀 stop_event 而非迴圈旗標，才能記到最後一筆處理中按下的 Stop
            self._write_run_log(kind="run_end", counts=counts, duration=monotonic() - run_start,
                                stopped_by_user=stop_event.is_set(), login_failed=login_failed)

        self.update_status_callback(f"Reading eMedical No. from {excel_path}")
        if not Path(excel_path).exists():
            self.update_status_callback(f"Error: File {excel_path} not found")
            write_run_start(0)
            write_run_end()
            return

        # 只清一次：之後再清會把 Flagged 清單清掉
        if self.clear_listboxes_callback:
            self.clear_listboxes_callback()
        if self.update_flagged_listbox_callback:
            emedical_numbers, flagged = self.excel_processor.read_cases(Path(excel_path))
            # Flagged Case 在登入前顯示，讓使用者先看到要人工處理的病例
            self.update_flagged_listbox_callback(flagged)
        else:  # 沒有 Flagged 清單的呼叫者 (舊的 callback 組合)
            emedical_numbers = self.excel_processor.extract_emedical_no(Path(excel_path))
        if not emedical_numbers:
            self.update_status_callback("No eMedical No. read.")
            write_run_start(0)
            write_run_end()
            return
        self.update_status_callback(f"Read {len(emedical_numbers)} eMedical No.")

        # Populate the eMedical No. listbox
        for emed_no in emedical_numbers:
            if self.update_emed_no_listbox_callback:
                self.update_emed_no_listbox_callback(emed_no)

        write_run_start(len(emedical_numbers))

        self.update_status_callback("請在瀏覽器中完成登入與認證，等待進入 Case search 頁面…")
        if not self.web_automator.login():
            self.update_status_callback("Login failed or timed out (see log.txt)")
            write_run_end(login_failed=True)
            return

        for index, emed_no in enumerate(emedical_numbers):
            if stop_event.is_set():
                self.update_status_callback("Processing stopped by user")
                break
            case_start = monotonic()

            self.update_status_callback(f'Processing: {emed_no}')
            logging.info(f'Processing: {emed_no}')

            if self.update_emed_no_listbox_callback:
                self.update_emed_no_listbox_callback(emed_no, index=index, highlight=True)

            emed_no_normalized = self._normalize_emed_no(emed_no)
            country = self._get_country(emed_no_normalized)
            if country == "未知國家":
                logging.warning(f"Unknown country for eMedical No.: {emed_no}")
                result = CxrResult(False, "初始化", skip_reason="unknown Country")
            else:
                result = self.web_automator.run_cxr_exam(emed_no_normalized, country)

            outcome = "success" if result.success else "skipped" if result.skip_reason else "failed"
            counts[outcome] += 1
            self._write_run_log(kind="case", emed_no=emed_no, country=country, outcome=outcome, step=result.step,
                                skip_reason=result.skip_reason, error_type=result.error_type,
                                error_message=result.error_message, traceback=result.traceback,
                                duration=monotonic() - case_start)

            if self.update_emed_no_listbox_callback:
                self.update_emed_no_listbox_callback(emed_no, index=index, highlight=False)

            if result.success:
                if self.update_success_listbox_callback:
                    self.update_success_listbox_callback(emed_no)
            else:
                if self.update_failure_listbox_callback:
                    self.update_failure_listbox_callback(emed_no)

            if self.update_counts_callback:
                self.update_counts_callback()

        if self.update_counts_callback:
            self.update_counts_callback() # Ensure final counts are updated on GUI

        write_run_end()
        self.update_status_callback("Processing complete!")
        logging.info("Processing complete!")

        if close_browser:
            logging.info("Closing browser")
            kill_browser()

    def _write_run_log(self, **record):
        """Append one Run Log record; opening per record flushes it so a crash keeps earlier records."""
        try:
            self._run_log.parent.mkdir(exist_ok=True)
            with open(self._run_log, "a", encoding="utf-8") as f:
                f.write(json.dumps(record, ensure_ascii=False) + "\n")
        except OSError as e:  # Run Log 寫入失敗不可中止批次，只記到 log.txt
            logging.error(f"Run Log write failed: {type(e).__name__}: {e}")

    def stop_workflow(self):
        """Trigger the stop event to halt the processing."""
        stop_event.set()

    @staticmethod
    def _normalize_emed_no(emed_no: str) -> str:
        """Insert a space between the letter prefix and digits if missing (e.g. HAP47994319 → HAP 47994319)."""
        normalized = re.sub(r'^([A-Za-z]+)(\d)', r'\1 \2', emed_no.strip())
        if normalized != emed_no:
            logging.info(f"Normalized eMedical No.: {emed_no!r} → {normalized!r}")
        return normalized

    def _get_country(self, emed_no):
        """Determine the country based on the eMedical No. prefix."""
        prefix_to_country = {
            "HAP": "澳大利亞",
            "TRN": "澳大利亞",
            "NZER": "紐西蘭",
            "NZHR": "紐西蘭",
            "IME": "加拿大",
            "UMI": "加拿大",
            "UCI": "加拿大",
            "CEAC": "美國",
        }

        for prefix, country in prefix_to_country.items():
            if emed_no.startswith(prefix):
                return country

        return "未知國家"

class EmedicalGUI:
    """
    A class to manage the Tkinter GUI for the eMedical automation tool.
    """
    def __init__(self, master, workflow_manager):
        self.master = master
        self.workflow_manager = workflow_manager

        # Tkinter variables
        self.excel_path_var = StringVar()
        self.close_browser_var = BooleanVar()
        self.status_var = StringVar()

        # Listbox and Label references
        self.emed_no_listbox = None
        self.success_listbox = None
        self.failure_listbox = None
        self.flagged_listbox = None
        self.success_label = None
        self.failure_label = None
        self.flagged_label = None

        # Pass GUI update methods as callbacks to the workflow manager
        self.workflow_manager.set_gui_callbacks(
            update_status=self.update_status,
            update_emed_no_listbox=self.update_emed_no_listbox,
            update_success_listbox=self.update_success_listbox,
            update_failure_listbox=self.update_failure_listbox,
            update_counts=self.update_counts,
            clear_listboxes=self.clear_listboxes,
            update_flagged_listbox=self.update_flagged_listbox,
        )

    def setup_ui(self):
        """Build the entire GUI interface."""
        self.master.title(f"eMedical Automation v{VERSION} By HsinMing Chen")
        self.master.geometry("500x820")
        self.master.minsize(500, 820)
        self.master.resizable(True, True)

        style = ttk.Style()
        style.configure("TButton", font=("Arial", 12))
        style.configure("TLabel", font=("Arial", 11))
        style.configure("TEntry", font=("Arial", 11))

        main_frame = ttk.Frame(self.master, padding=10)
        main_frame.grid(row=0, column=0, sticky="nsew")

        self.master.columnconfigure(0, weight=1)
        self.master.rowconfigure(0, weight=1)

        for i in range(8):
            main_frame.rowconfigure(i, weight=1)
        main_frame.columnconfigure(0, weight=1)

        # Excel File Frame
        file_frame = ttk.LabelFrame(main_frame, text="Excel File", padding=10)
        file_frame.grid(row=0, column=0, sticky="nsew", pady=5)
        file_entry = ttk.Entry(file_frame, textvariable=self.excel_path_var)
        file_entry.grid(row=0, column=0, sticky="ew", padx=5)
        ttk.Button(file_frame, text="Browse", command=self._select_file).grid(row=0, column=1, padx=5, sticky="e")
        file_frame.columnconfigure(0, weight=1)

        # Options Frame
        options_frame = ttk.LabelFrame(main_frame, text="Options", padding=10)
        options_frame.grid(row=1, column=0, sticky="nsew", pady=5)
        ttk.Checkbutton(options_frame, text="Kill Browser After Completion", variable=self.close_browser_var).grid(row=0, column=0, sticky="w")

        # Status Label
        ttk.Label(main_frame, textvariable=self.status_var, foreground='blue').grid(row=2, column=0, pady=5, sticky="w")

        # eMedical No. Listbox Frame
        list_frame = ttk.LabelFrame(main_frame, text="eMedical No. 清單", padding=10)
        list_frame.grid(row=3, column=0, sticky="nsew", pady=5)
        self.emed_no_listbox = tk.Listbox(list_frame, height=5)
        emed_no_scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.emed_no_listbox.yview)
        self.emed_no_listbox.config(yscrollcommand=emed_no_scrollbar.set)
        self.emed_no_listbox.grid(row=0, column=0, sticky="nsew")
        emed_no_scrollbar.grid(row=0, column=1, sticky="ns")
        list_frame.rowconfigure(0, weight=1)
        list_frame.columnconfigure(0, weight=1)

        # Results Frame
        result_frame = ttk.LabelFrame(main_frame, text="Processing Results", padding=10)
        result_frame.grid(row=4, column=0, sticky="nsew", pady=5)
        self.success_label = ttk.Label(result_frame, text="成功的 eMedical No. (數量: 0)")
        self.success_label.grid(row=0, column=0, sticky="w")
        self.success_listbox = tk.Listbox(result_frame, height=5)
        self.success_listbox.grid(row=1, column=0, sticky="nsew", padx=5, pady=2)
        self.failure_label = ttk.Label(result_frame, text="失敗的 eMedical No. (數量: 0)")
        self.failure_label.grid(row=2, column=0, sticky="w")
        self.failure_listbox = tk.Listbox(result_frame, height=5)
        self.failure_listbox.grid(row=3, column=0, sticky="nsew", padx=5, pady=2)
        self.flagged_label = ttk.Label(result_frame, text="Flagged (manual) 要人工處理的 eMedical No. (數量: 0)")
        self.flagged_label.grid(row=4, column=0, sticky="w")
        self.flagged_listbox = tk.Listbox(result_frame, height=5)
        self.flagged_listbox.grid(row=5, column=0, sticky="nsew", padx=5, pady=2)
        result_frame.rowconfigure(1, weight=1)
        result_frame.rowconfigure(3, weight=1)
        result_frame.rowconfigure(5, weight=1)
        result_frame.columnconfigure(0, weight=1)

        # Button Frame
        button_frame = ttk.Frame(main_frame, padding=10)
        button_frame.grid(row=5, column=0, sticky="nsew", pady=5)
        ttk.Button(button_frame, text="Start", command=self._start_automation_thread).grid(row=0, column=0, sticky="ew")
        ttk.Button(button_frame, text="Stop", command=self._stop_automation).grid(row=0, column=1, sticky="ew")
        button_frame.columnconfigure(0, weight=1)
        button_frame.columnconfigure(1, weight=1)

    def _select_file(self):
        """Open a file dialog to select an Excel file."""
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if not file_path:  # 取消：保留原本的路徑與清單
            return
        self.excel_path_var.set(file_path)
        self.workflow_manager.preview_cases(file_path)

    def _start_automation_thread(self):
        """Start the automation workflow in a separate thread."""
        excel_path = self.excel_path_var.get()
        close_browser = self.close_browser_var.get()

        if not excel_path:
            self.update_status("Please select an Excel file!")
            return

        self.clear_listboxes()
        self.update_counts()
        self.update_status("Processing...")

        threading.Thread(
            target=self.workflow_manager.start_workflow,
            args=(excel_path, close_browser),
            daemon=True
        ).start()

    def _stop_automation(self):
        """Stop the current automation process."""
        self.workflow_manager.stop_workflow()
        self.update_status("Processing stopped")

    # --- GUI Update Callbacks ---
    def update_status(self, msg):
        """Update the status label."""
        self.status_var.set(msg)
        self.master.after(100, lambda: self.master.update_idletasks())

    def update_emed_no_listbox(self, emed_no, index=None, highlight=False):
        """Update the eMedical No. listbox."""
        if index is None:
            self.emed_no_listbox.insert(tk.END, emed_no)
        else:
            self.emed_no_listbox.itemconfig(index, {'bg': 'blue' if highlight else 'white', 'fg': 'white' if highlight else 'black'})

    def update_success_listbox(self, emed_no):
        """Add an item to the success listbox."""
        self.success_listbox.insert(tk.END, emed_no)

    def update_failure_listbox(self, emed_no):
        """Add an item to the failure listbox."""
        self.failure_listbox.insert(tk.END, emed_no)

    def update_flagged_listbox(self, cases):
        """Show the Flagged Cases, which a human must process."""
        for emed_no in cases:
            self.flagged_listbox.insert(tk.END, emed_no)
        self.update_counts()

    def update_counts(self):
        """Update the success/failure count labels."""
        success_count = self.success_listbox.size()
        failure_count = self.failure_listbox.size()
        self.success_label.config(text=f"成功的 eMedical No. (數量: {success_count})")
        self.failure_label.config(text=f"失敗的 eMedical No. (數量: {failure_count})")
        self.flagged_label.config(text=f"Flagged (manual) 要人工處理的 eMedical No. (數量: {self.flagged_listbox.size()})")

    def clear_listboxes(self):
        """Clear all listboxes."""
        self.emed_no_listbox.delete(0, tk.END)
        self.success_listbox.delete(0, tk.END)
        self.failure_listbox.delete(0, tk.END)
        self.flagged_listbox.delete(0, tk.END)

# --- Main Execution ---
if __name__ == "__main__":
    import argparse
    import sys
    parser = argparse.ArgumentParser()
    parser.add_argument("--smoke", metavar="EMED_NO", help="read-only Smoke Test on the Live Portal")
    args, _ = parser.parse_known_args()  # GUI 啟動時忽略其他 argv
    if args.smoke is not None:
        r = EmedicalWebAutomator(EMEDICAL_URL).run_smoke_test(args.smoke)
        detail = ": ".join(x for x in (r.error_type, r.skip_reason or r.error_message) if x)
        line = f"{'PASS' if r.success else 'FAIL'} | step: {r.step}" + (f" | {detail}" if detail else "")
        logging.info(f"Smoke Test: {line}")
        print(line)
        sys.exit(0 if r.success else 1)

    root = tk.Tk()
    excel_processor = ExcelProcessor()
    web_automator = EmedicalWebAutomator(EMEDICAL_URL)
    workflow_manager = EmedicalWorkflowManager(excel_processor, web_automator)
    app_gui = EmedicalGUI(root, workflow_manager)
    app_gui.setup_ui()
    root.mainloop()
