# -*- coding: utf-8 -*-
"""
GUI (Tkinter) + Playwright + Excel

Excel:
- Ищем лист по имени (case-insensitive), по умолчанию: "нет в опс"
- Треки: колонка A начиная со START_ROW (по умолчанию 2) до первой пустой
- Кыргызстан/Азербайджан/Беларусь -> колонка C
- Узбекистан -> колонка E
- Автосохранение Excel каждые 5 строк (и при STOP)

Троттлинг:
- Между запросами: 5 секунд
- Каждые 5 запросов: пауза 60 секунд ТОЛЬКО ДЛЯ БЕЛАРУСИ

GUI:
- Выбор файла
- Выбор листа
- Выбор стартовой строки (по умолчанию 2)
- Dropdown страны
- Headless
- Кнопка Пуск
- Кнопка Стоп (останавливает после текущей итерации, сохраняет файл)

Браузер:
- Запуск установленного Google Chrome (channel="chrome") в persistent профиле (pw_profile рядом с программой)
- Если Chrome не удалось — локальный Chromium: chromium/chrome-win64/chrome.exe
"""

import asyncio
import os
import re
import sys
import threading
import tkinter as tk
import time
from dataclasses import dataclass
from tkinter import filedialog, messagebox, ttk
from typing import Dict, Optional, Tuple
from urllib.parse import quote

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from playwright.async_api import async_playwright, Page, TimeoutError as PWTimeoutError

# ======================================================
# STOP FLAG (thread-safe enough for our loop)
# ======================================================
STOP_REQUESTED = False

def request_stop():
    global STOP_REQUESTED
    STOP_REQUESTED = True

def clear_stop():
    global STOP_REQUESTED
    STOP_REQUESTED = False

def stop_requested() -> bool:
    return STOP_REQUESTED

# ======================================================
# PATH HELPERS
# ======================================================

def app_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

def find_local_chromium() -> str:
    rel = os.path.join("chromium", "chrome-win64", "chrome.exe")
    p1 = os.path.join(app_dir(), rel)
    if os.path.exists(p1):
        return p1
    mp = getattr(sys, "_MEIPASS", None)
    if mp:
        p2 = os.path.join(mp, rel)
        if os.path.exists(p2):
            return p2
    return p1

LOCAL_CHROMIUM_PATH = find_local_chromium()

# ======================================================
# EXCEL
# ======================================================

@dataclass
class ExcelConfig:
    path: str
    sheet_name_required: str = "нет в опс"
    track_col: str = "A"
    status_col_default: str = "C"
    uz_status_col: str = "E"
    start_row: int = 2

def normalize_track(track: str) -> str:
    return re.sub(r"\s+", "", (track or "").strip())

def find_sheet_case_insensitive(wb, required_name: str) -> Worksheet:
    target = (required_name or "").casefold()
    for name in wb.sheetnames:
        if (name or "").casefold() == target:
            return wb[name]
    raise KeyError(f"Лист '{required_name}' не найден (без учета регистра). Доступно: {wb.sheetnames}")

def iter_tracks(ws: Worksheet, cfg: ExcelConfig):
    row = cfg.start_row
    while True:
        v = ws[f"{cfg.track_col}{row}"].value
        if v is None or str(v).strip() == "":
            break
        yield row, normalize_track(str(v))
        row += 1

def write_status(ws: Worksheet, cfg: ExcelConfig, row: int, status: str, mode: str):
    if mode == "uz":
        ws[f"{cfg.uz_status_col}{row}"].value = status
    else:
        ws[f"{cfg.status_col_default}{row}"].value = status

# ======================================================
# THROTTLING
# ======================================================

@dataclass
class ThrottleConfig:
    per_request_sleep_sec: int = 5
    burst_size: int = 5
    burst_cooldown_sec: int = 60

async def throttle_sleep(processed: int, thrott: ThrottleConfig, log_cb):
    # always sleep between requests
    if thrott.per_request_sleep_sec > 0:
        await asyncio.sleep(thrott.per_request_sleep_sec)

    # every N requests: long cooldown
    if thrott.burst_size > 0 and (processed % thrott.burst_size == 0):
        log_cb(f"[THROTTLE] {thrott.burst_size} запросов -> пауза {thrott.burst_cooldown_sec} сек")
        await asyncio.sleep(thrott.burst_cooldown_sec)

# ======================================================
# GOOGLE TRANSLATE (AZ)
# ======================================================

async def translate_google(page: Page, text: str, sl: str, tl: str) -> Tuple[str, str]:
    text = (text or "").strip()
    if not text:
        return text, ""

    url = f"https://translate.google.com/?sl={sl}&tl={tl}&text={quote(text)}&op=translate"
    try:
        await page.goto(url, wait_until="domcontentloaded", timeout=45000)

        candidates = [
            "span[jsname='W297wb']",
            "span.ryNqvb",
            "div[data-testid='results-container'] span",
        ]
        for sel in candidates:
            try:
                await page.wait_for_selector(sel, timeout=12000)
                parts = await page.locator(sel).all_text_contents()
                parts = [p.strip() for p in parts if p and p.strip()]
                if parts:
                    return max(parts, key=len), ""
            except PWTimeoutError:
                continue

        return text, "Google Translate: не найден результат (возможна капча/consent)."
    except Exception:
        return text, "Google Translate: ошибка/недоступно."

async def translate_az_to_ru(page_translate: Page, text: str, log_cb) -> str:
    translated, info = await translate_google(page_translate, text, sl="az", tl="ru")
    if info:
        log_cb(f"[AZ translate] {info} (оставляю оригинал)")
        return text
    return translated

# ======================================================
# KYRGYZSTAN
# ======================================================

KG_URL = "https://post.kg/language/ru/main/"
KG_INPUT = "#input__barcode"
KG_BUTTON = "#hs-home-tracking-section > div:nth-child(2) > div.col-lg-61 > div > button"
KG_ITEM = "div._parcel_tracking_page_item_title__1GlMe"

async def fetch_kg(page: Page, track: str) -> str:
    await page.goto(KG_URL, wait_until="domcontentloaded", timeout=45000)
    await page.wait_for_selector(KG_INPUT, state="visible", timeout=30000)
    await page.fill(KG_INPUT, track)
    await page.click(KG_BUTTON)

    try:
        await page.wait_for_selector(KG_ITEM, timeout=30000)
    except PWTimeoutError:
        return "НЕ НАЙДЕНО / НЕТ РЕЗУЛЬТАТА"

    items = page.locator(KG_ITEM)
    n = await items.count()
    if n == 0:
        return "НЕ НАЙДЕНО / ПУСТО"
    return (await items.nth(n - 1).inner_text()).strip()

# ======================================================
# AZERBAIJAN
# ======================================================

AZ_URL = "https://www.azerpost.az/ru/uslugi/otslezivanie-otpravlenii?package_id=#packageFollow"
AZ_INPUT = "#packageFollow > div > div > form > div > input"
AZ_BUTTON = "#packageFollow > div > div > form > div > button"
AZ_ROWS = "#packageFollow > div > div > div > table > tbody > tr"

async def fetch_az(page: Page, tr_page: Page, track: str, log_cb) -> str:
    await page.goto(AZ_URL, wait_until="domcontentloaded", timeout=45000)

    await page.wait_for_selector(AZ_INPUT, state="visible", timeout=30000)
    inp = page.locator(AZ_INPUT)

    await inp.click()
    await page.keyboard.press("Control+A")
    await page.keyboard.press("Backspace")
    await inp.fill(track)

    await page.click(AZ_BUTTON)

    try:
        await page.wait_for_selector(AZ_ROWS, timeout=30000)
    except PWTimeoutError:
        return "НЕ НАЙДЕНО / НЕТ ТАБЛИЦЫ"

    rows = page.locator(AZ_ROWS)
    n = await rows.count()

    if n == 0:
        return "НЕ НАЙДЕНО / ПУСТО"

    # Берём самую новую запись (последняя строка)
    last_row = rows.nth(n - 1)
    tds = last_row.locator("td")
    td_count = await tds.count()

    if td_count < 3:
        return "НЕ НАЙДЕНО / ПУСТО"

    best_status = (await tds.nth(2).inner_text()).strip()
    best_place = (await tds.nth(3).inner_text()).strip() if td_count > 3 else ""

    if not best_status:
        return "НЕ НАЙДЕНО / ПУСТО"

    status_ru = await translate_az_to_ru(tr_page, best_status, log_cb)
    return f"{status_ru} | {best_place}" if best_place else status_ru
# ======================================================
# BELARUS (belpost.by)
# ======================================================

BY_URL = "https://www.belpost.by/Otsleditotpravleniye?number="
BY_INPUT = "#shell-content > app-pages > app-track > main > div > section:nth-child(1) > form > div > div > input"
BY_BUTTON = "#shell-content > app-pages > app-track > main > div > section:nth-child(1) > form > div > div > button"
BY_OUTPUT = "#shell-content > app-pages > app-track > main > div > section:nth-child(2) > div > div > div.col-lg-7.item > div > div > app-track-item > article > header > h4"

async def fetch_by(page: Page, track: str, log_cb) -> str:
    await page.goto(BY_URL, wait_until="domcontentloaded", timeout=45000)

    try:
        await page.wait_for_selector(BY_INPUT, state="visible", timeout=30000)
    except PWTimeoutError:
        return "НЕТ ДОСТУПА / НЕ НАШЕЛ INPUT"

    inp = page.locator(BY_INPUT).first
    await inp.click()
    await page.keyboard.press("Control+A")
    await page.keyboard.press("Backspace")
    await inp.fill(track)

    try:
        await page.wait_for_selector(BY_BUTTON, state="attached", timeout=20000)
        await page.click(BY_BUTTON)
    except PWTimeoutError:
        return "НЕТ ДОСТУПА / НЕ НАШЕЛ BUTTON"

    # ждём 15 секунд (по требованию)
    await page.wait_for_timeout(15000)

    out_loc = page.locator(BY_OUTPUT)
    if await out_loc.count() == 0:
        return "НЕТ ДАННЫХ"

    text = (await out_loc.first.inner_text()).strip()
    return text if text else "НЕТ ДАННЫХ"

# ======================================================
# UZBEKISTAN
# ======================================================

UZ_TRACK_URL_TMPL = "https://uz.post/ru/tracking/{track}/"
UZ_RES = "#combinedTracking > li:nth-child(1) > a > span.fz-12.fw-500.inter.title.d-block"
# ✅ ДОБАВЛЕНО: доп. селектор
UZ_EXTRA = "#combinedTracking > li:nth-child(1) > a > span:nth-child(6) > span"
UZ_RETRY_BTN = "#app > section > div > div.row.justify-content-center > div > div > form > button"

async def _uz_wait_result(page: Page, timeout_ms: int = 20000) -> Optional[str]:
    try:
        await page.wait_for_selector(UZ_RES, state="attached", timeout=timeout_ms)
        main_txt = (await page.locator(UZ_RES).first.inner_text()).strip()

        extra_txt = ""
        extra_loc = page.locator(UZ_EXTRA)
        if await extra_loc.count() > 0:
            extra_txt = (await extra_loc.first.inner_text()).strip()

        if not main_txt and not extra_txt:
            return None

        if main_txt and extra_txt:
            return f"{main_txt} | {extra_txt}"
        return main_txt or extra_txt
    except Exception:
        return None

async def fetch_uz(page: Page, track: str, log_cb) -> str:
    url = UZ_TRACK_URL_TMPL.format(track=track)
    await page.goto(url, wait_until="domcontentloaded", timeout=45000)

    txt = await _uz_wait_result(page, timeout_ms=20000)
    if txt:
        return txt

    log_cb("[UZ] Retry...")
    try:
        await page.wait_for_selector(UZ_RETRY_BTN, state="attached", timeout=15000)
        await page.click(UZ_RETRY_BTN)
    except PWTimeoutError:
        return "НЕ НАЙДЕНО / НЕТ КНОПКИ"
    except Exception as e:
        return f"UZ ERROR(click): {type(e).__name__}: {e}"

    txt = await _uz_wait_result(page, timeout_ms=25000)
    return txt if txt else "НЕ НАЙДЕНО / НЕТ РЕЗУЛЬТАТА"

# ======================================================
# MODES
# ======================================================

MODES: Dict[str, str] = {
    "Кыргызстан": "kg",
    "Азербайджан": "az",
    "Беларусь": "by",
    "Узбекистан": "uz",
}

# ======================================================
# BROWSER LAUNCH
# ======================================================

async def launch_persistent_context(p, headless: bool, log_cb):
    profile_dir = os.path.join(app_dir(), "pw_profile")
    os.makedirs(profile_dir, exist_ok=True)

    # 1) Try system Google Chrome
    try:
        log_cb("[SYS] Launching Google Chrome (persistent profile)...")
        ctx = await p.chromium.launch_persistent_context(
            user_data_dir=profile_dir,
            channel="chrome",
            headless=headless,
            timeout=60000,
            args=[
                "--no-first-run",
                "--no-default-browser-check",
                "--disable-extensions",
                "--disable-background-networking",
                "--disable-component-update",
                "--disable-sync",
                "--disable-breakpad",
            ],
        )
        return ctx
    except Exception as e:
        log_cb(f"[SYS] Chrome persistent failed: {type(e).__name__}. Fallback to local Chromium...")

    if not os.path.exists(LOCAL_CHROMIUM_PATH):
        raise FileNotFoundError(
            "Не удалось запустить Chrome и не найден локальный Chromium.\n"
            f"Ожидал: {LOCAL_CHROMIUM_PATH}\n"
            "Положи chromium/chrome-win64/chrome.exe рядом с программой."
        )

    ctx = await p.chromium.launch_persistent_context(
        user_data_dir=profile_dir,
        executable_path=LOCAL_CHROMIUM_PATH,
        headless=headless,
        timeout=60000,
        args=[
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-extensions",
            "--disable-background-networking",
            "--disable-component-update",
            "--disable-sync",
            "--disable-breakpad",
        ],
    )
    return ctx

# ======================================================
# CORE
# ======================================================

async def run_job(cfg: ExcelConfig, mode_label: str, headless: bool, log_cb):
    if mode_label not in MODES:
        raise ValueError("Неизвестный режим")
    mode = MODES[mode_label]

    if not os.path.exists(cfg.path):
        raise FileNotFoundError(f"Excel файл не найден: {cfg.path}")

    wb = load_workbook(cfg.path)
    ws = find_sheet_case_insensitive(wb, cfg.sheet_name_required)

    # ✅ 60 сек антиспам включаем ТОЛЬКО для Беларуси
    if mode == "by":
        thrott = ThrottleConfig(per_request_sleep_sec=5, burst_size=5, burst_cooldown_sec=60)
    else:
        thrott = ThrottleConfig(per_request_sleep_sec=5, burst_size=0, burst_cooldown_sec=0)

    start = time.time()
    processed = 0
    last_saved_processed = 0

    async with async_playwright() as p:
        ctx = await launch_persistent_context(p, headless, log_cb)
        page = await ctx.new_page()
        tr_page = await ctx.new_page()

        for row, track in iter_tracks(ws, cfg):
            if stop_requested():
                log_cb("[STOP] Запрошена остановка. Сохраняю файл и выхожу...")
                break

            try:
                if mode == "kg":
                    res = await fetch_kg(page, track)
                elif mode == "az":
                    res = await fetch_az(page, tr_page, track, log_cb)
                elif mode == "by":
                    res = await fetch_by(page, track, log_cb)
                else:
                    res = await fetch_uz(page, track, log_cb)
            except Exception as e:
                res = f"ERROR: {type(e).__name__}: {e}"

            write_status(ws, cfg, row, res, mode)
            processed += 1
            log_cb(f"[{row}] {track} -> {res}")

            # автосохранение каждые 5 строк
            if processed % 5 == 0 and processed != last_saved_processed:
                try:
                    wb.save(cfg.path)
                    last_saved_processed = processed
                    log_cb(f"[SAVE] Автосохранение на {processed} строках.")
                except Exception as e:
                    log_cb(f"[SAVE] Ошибка сохранения: {type(e).__name__}: {e}")

            await throttle_sleep(processed, thrott, log_cb)

        # финальное сохранение
        try:
            wb.save(cfg.path)
            log_cb("[SAVE] Финальное сохранение выполнено.")
        except Exception as e:
            log_cb(f"[SAVE] Ошибка финального сохранения: {type(e).__name__}: {e}")

        await ctx.close()

    elapsed = time.time() - start
    log_cb(f"ГОТОВО: обработано {processed} строк за {int(elapsed//60)}м {int(elapsed%60)}с")

# ======================================================
# GUI
# ======================================================

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Трекинг почты")
        self.geometry("1060x700")

        self.file = tk.StringVar()
        self.mode = tk.StringVar(value="Кыргызстан")
        self.sheet = tk.StringVar(value="нет в опс")
        self.start_row_var = tk.StringVar(value="2")
        self.headless = tk.BooleanVar(value=True)

        self.running = False
        self.build()

    def build(self):
        pad = dict(padx=10, pady=6)

        f1 = ttk.Frame(self); f1.pack(fill="x", **pad)
        ttk.Label(f1, text="Excel:").pack(side="left")
        ttk.Entry(f1, textvariable=self.file, width=78).pack(side="left", padx=5, fill="x", expand=True)
        ttk.Button(f1, text="Обзор", command=self.pick).pack(side="left")

        f2 = ttk.Frame(self); f2.pack(fill="x", **pad)
        ttk.Label(f2, text="Лист:").pack(side="left")
        ttk.Entry(f2, textvariable=self.sheet, width=22).pack(side="left", padx=5)
        ttk.Label(f2, text="(без учета регистра)").pack(side="left", padx=6)

        frow = ttk.Frame(self); frow.pack(fill="x", **pad)
        ttk.Label(frow, text="Стартовая строка:").pack(side="left")
        ttk.Entry(frow, textvariable=self.start_row_var, width=8).pack(side="left", padx=5)
        ttk.Label(frow, text="(по умолчанию 2)").pack(side="left", padx=6)

        f3 = ttk.Frame(self); f3.pack(fill="x", **pad)
        ttk.Label(f3, text="Страна:").pack(side="left")
        self.mode_combo = ttk.Combobox(
            f3,
            textvariable=self.mode,
            values=list(MODES.keys()),
            state="readonly",
            width=16
        )
        self.mode_combo.pack(side="left", padx=5)

        ttk.Checkbutton(f3, text="Без окна", variable=self.headless).pack(side="left", padx=8)

        self.start_btn = ttk.Button(f3, text="Пуск", command=self.start)
        self.start_btn.pack(side="left", padx=10)

        self.stop_btn = ttk.Button(f3, text="Стоп", command=self.stop, state="disabled")
        self.stop_btn.pack(side="left", padx=6)

        self.status = ttk.Label(f3, text="Ожидание")
        self.status.pack(side="left", padx=10)

        finfo = ttk.Frame(self); finfo.pack(fill="x", **pad)
        ttk.Label(finfo, text="Local Chromium:").pack(side="left")
        ttk.Label(finfo, text=LOCAL_CHROMIUM_PATH).pack(side="left", padx=8)

        self.logbox = tk.Text(self)
        self.logbox.pack(fill="both", expand=True, padx=10, pady=10)

        self.log("Автосохранение: каждые 5 строк + финальное сохранение + сохранение при STOP.")
        self.log("Троттлинг: 5 сек между запросами (все страны).")
        self.log("Антиспам 60 сек каждые 5 запросов: ТОЛЬКО Беларусь.")
        self.log("Беларусь: belpost.by, ожидание 15 сек после клика; пусто -> НЕТ ДАННЫХ.")
        self.log("Узбекистан: UZ_RES + UZ_EXTRA (склейка через ' | ').")

    def pick(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if p:
            self.file.set(p)

    def log(self, s: str):
        self.logbox.insert("end", s + "\n")
        self.logbox.see("end")

    def _set_running(self, r: bool):
        self.running = r
        self.start_btn.configure(state=("disabled" if r else "normal"))
        self.stop_btn.configure(state=("normal" if r else "disabled"))
        self.mode_combo.configure(state=("disabled" if r else "readonly"))
        self.status.configure(text=("Работаю..." if r else "Ожидание"))

    def stop(self):
        if not self.running:
            return
        request_stop()
        self.log("[STOP] Запрос остановки отправлен. Остановка после текущей строки...")

    def start(self):
        if self.running:
            return

        if not self.file.get():
            messagebox.showerror("Ошибка", "Выбери Excel файл")
            return

        # start row validation
        try:
            sr = int(self.start_row_var.get().strip())
            if sr < 1:
                raise ValueError()
        except Exception:
            messagebox.showerror("Ошибка", "Стартовая строка должна быть числом >= 1")
            return

        clear_stop()
        cfg = ExcelConfig(
            path=self.file.get(),
            sheet_name_required=self.sheet.get(),
            start_row=sr,
        )

        self._set_running(True)
        self.log(
            f"Старт: файл={cfg.path} | лист='{cfg.sheet_name_required}' | стартовая строка={cfg.start_row} | "
            f"страна={self.mode.get()} | headless={self.headless.get()}"
        )

        t = threading.Thread(target=self.worker, args=(cfg,), daemon=True)
        t.start()

    def worker(self, cfg):
        def log_cb(s: str):
            self.after(0, lambda: self.log(s))

        try:
            asyncio.run(run_job(cfg, self.mode.get(), self.headless.get(), log_cb))
            self.after(0, lambda: messagebox.showinfo("OK", "Готово (или остановлено)."))
        except Exception as e:
            self.after(0, lambda: messagebox.showerror("Ошибка", str(e)))
            self.after(0, lambda: self.log(f"FATAL: {type(e).__name__}: {e}"))
        finally:
            self.after(0, lambda: self._set_running(False))

if __name__ == "__main__":
    App().mainloop()