import ctypes
import json
import os
import random
import re
import shutil
import subprocess
import threading
import time
from datetime import datetime
from difflib import SequenceMatcher
from tkinter import messagebox

import customtkinter as ctk
import openpyxl
import pythoncom
import win32api
import win32clipboard
import win32com.client
import win32con
import win32print
import win32timezone
import xlrd
from num2words import num2words
from pywinauto import Desktop, mouse


# =============================================================================
# НАСТРОЙКИ ПО УМОЛЧАНИЮ
# =============================================================================
CFG = {
    "company_name": 'ООО "ПЕЧАТНЫЕ ПЛАТЫ"',
    "employee_name": "Мамонтова Людмила Давыдовна",
    "1c_exe": r"C:\Program Files\1cv8\common\1cestart.exe",
    "1c_base_args": 'ENTERPRISE /S"DB01\\pp_buh_new" /N"МамонтоваЛД" /P"mamon123"',
    "specs_root": r"\\Fs01\obmen\ВП\Спецификации 2019 Новая форма",
    "calc_root": r"\\Fs01\obmen\РАСЧЕТЫ",
    "label_forms_root": r"\\fs01\obmen\Качество\Форма этикеток",
    "label_issued_root": r"\\Fs01\obmen\Качество\Выданные этикетки",
    "mars_default_form_folder": "МАРС новый вариант",
    "folder_mapping": {"Электроприбор": "Elektropribor_K"},
}

SETTINGS_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "SpecBuilder")
SETTINGS_FILE = os.path.join(SETTINGS_DIR, "settings.json")
HISTORY_FILE = os.path.join(SETTINGS_DIR, "history.json")

MONTHS_RU_NOM = [
    "", "январь", "февраль", "март", "апрель", "май", "июнь",
    "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь",
]


# =============================================================================
# 7 ТЕМ ОФОРМЛЕНИЯ
# =============================================================================
THEMES = {
    "Тёмная ночь": {
        "mode": "dark", "bg_app": "#0f1216", "bg_sidebar": "#13171d", "bg_card": "#181d24",
        "bg_input": "#10141a", "border": "#262d38", "accent": "#10b981", "accent_hover": "#059669",
        "accent_text": "#052e16", "sel_bg": "#0d2e22", "sel_text": "#34d399", "hover": "#1f2937",
        "neon_border": "#00ffaa", "title_accent1": "#f59e0b", "title_accent2": "#38bdf8", "title_accent3": "#10b981",
        "text_main": "#f1f5f9", "text_muted": "#94a3b8", "badge_bg": "#1d2430",
        "toggle_off_bg": "#1e3a5f", "toggle_off_hover": "#254b7a", "toggle_off_border": "#38bdf8",
        "toggle_off_text": "#e0f2fe", "toggle_on_bg": "#d97706", "toggle_on_hover": "#b45309",
        "toggle_on_border": "#fbbf24", "toggle_on_text": "#ffffff",
    },
    "Светлая классика": {
        "mode": "light", "bg_app": "#f1f5f9", "bg_sidebar": "#ffffff", "bg_card": "#ffffff",
        "bg_input": "#f8fafc", "border": "#cbd5e1", "accent": "#16a34a", "accent_hover": "#15803d",
        "accent_text": "#ffffff", "sel_bg": "#dcfce7", "sel_text": "#15803d", "hover": "#e2e8f0",
        "neon_border": "#16a34a", "title_accent1": "#d97706", "title_accent2": "#0284c7", "title_accent3": "#16a34a",
        "text_main": "#0f172a", "text_muted": "#475569", "badge_bg": "#f1f5f9",
        "toggle_off_bg": "#e0f2fe", "toggle_off_hover": "#bae6fd", "toggle_off_border": "#0284c7",
        "toggle_off_text": "#0c4a6e", "toggle_on_bg": "#d97706", "toggle_on_hover": "#b45309",
        "toggle_on_border": "#b45309", "toggle_on_text": "#ffffff",
    },
    "Изумруд СДЭК": {
        "mode": "dark", "bg_app": "#0b1410", "bg_sidebar": "#0f1c16", "bg_card": "#13241c",
        "bg_input": "#0c1712", "border": "#1f3b2e", "accent": "#1ab248", "accent_hover": "#15963c",
        "accent_text": "#04210c", "sel_bg": "#113821", "sel_text": "#4ade80", "hover": "#1a3327",
        "neon_border": "#22ff66", "title_accent1": "#4ade80", "title_accent2": "#34d399", "title_accent3": "#1ab248",
        "text_main": "#ecfdf5", "text_muted": "#86efac", "badge_bg": "#163024",
        "toggle_off_bg": "#1e3a5f", "toggle_off_hover": "#254b7a", "toggle_off_border": "#38bdf8",
        "toggle_off_text": "#e0f2fe", "toggle_on_bg": "#d97706", "toggle_on_hover": "#b45309",
        "toggle_on_border": "#fbbf24", "toggle_on_text": "#ffffff",
    },
    "Глубокий океан": {
        "mode": "dark", "bg_app": "#0a1320", "bg_sidebar": "#0e1a2b", "bg_card": "#132238",
        "bg_input": "#0b1626", "border": "#1e3554", "accent": "#0ea5e9", "accent_hover": "#0284c7",
        "accent_text": "#082f49", "sel_bg": "#0f2e4a", "sel_text": "#38bdf8", "hover": "#1b2e4a",
        "neon_border": "#00d4ff", "title_accent1": "#38bdf8", "title_accent2": "#818cf8", "title_accent3": "#22d3ee",
        "text_main": "#f0f9ff", "text_muted": "#94a3b8", "badge_bg": "#172942",
        "toggle_off_bg": "#312e81", "toggle_off_hover": "#3730a3", "toggle_off_border": "#818cf8",
        "toggle_off_text": "#e0e7ff", "toggle_on_bg": "#d97706", "toggle_on_hover": "#b45309",
        "toggle_on_border": "#fbbf24", "toggle_on_text": "#ffffff",
    },
    "Графит и золото": {
        "mode": "dark", "bg_app": "#17171a", "bg_sidebar": "#1e1e22", "bg_card": "#242429",
        "bg_input": "#19191d", "border": "#36363d", "accent": "#eab308", "accent_hover": "#ca8a04",
        "accent_text": "#1c1917", "sel_bg": "#332a12", "sel_text": "#facc15", "hover": "#2d2d34",
        "neon_border": "#ffd700", "title_accent1": "#facc15", "title_accent2": "#fbbf24", "title_accent3": "#eab308",
        "text_main": "#fafaf9", "text_muted": "#a8a29e", "badge_bg": "#2b2b31",
        "toggle_off_bg": "#1e3a5f", "toggle_off_hover": "#254b7a", "toggle_off_border": "#38bdf8",
        "toggle_off_text": "#e0f2fe", "toggle_on_bg": "#16a34a", "toggle_on_hover": "#15803d",
        "toggle_on_border": "#4ade80", "toggle_on_text": "#ffffff",
    },
    "Чёрное золото": {
        "mode": "dark", "bg_app": "#09090b", "bg_sidebar": "#111114", "bg_card": "#16161a",
        "bg_input": "#0d0d10", "border": "#2e2718", "accent": "#d4af37", "accent_hover": "#b8952a",
        "accent_text": "#09090b", "sel_bg": "#261f0e", "sel_text": "#f3d267", "hover": "#221e15",
        "neon_border": "#ffdf5d", "title_accent1": "#f3d267", "title_accent2": "#d4af37", "title_accent3": "#eab308",
        "text_main": "#fefce8", "text_muted": "#a1a1aa", "badge_bg": "#1d1a12",
        "toggle_off_bg": "#1e3a5f", "toggle_off_hover": "#254b7a", "toggle_off_border": "#38bdf8",
        "toggle_off_text": "#e0f2fe", "toggle_on_bg": "#16a34a", "toggle_on_hover": "#15803d",
        "toggle_on_border": "#4ade80", "toggle_on_text": "#ffffff",
    },
    "Тёплый песок": {
        "mode": "light", "bg_app": "#f5efe6", "bg_sidebar": "#fbf8f3", "bg_card": "#fffdf9",
        "bg_input": "#f7f1e8", "border": "#dfd3c3", "accent": "#b45309", "accent_hover": "#92400e",
        "accent_text": "#ffffff", "sel_bg": "#f3e5d0", "sel_text": "#78350f", "hover": "#ede2d2",
        "neon_border": "#d97706", "title_accent1": "#b45309", "title_accent2": "#0f766e", "title_accent3": "#92400e",
        "text_main": "#292524", "text_muted": "#78716c", "badge_bg": "#f2e8da",
        "toggle_off_bg": "#e0f2fe", "toggle_off_hover": "#bae6fd", "toggle_off_border": "#0284c7",
        "toggle_off_text": "#0c4a6e", "toggle_on_bg": "#15803d", "toggle_on_hover": "#166534",
        "toggle_on_border": "#16a34a", "toggle_on_text": "#ffffff",
    },
}


def load_user_settings() -> dict:
    try:
        if os.path.exists(SETTINGS_FILE):
            with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return data
    except Exception:
        pass
    return {
        "theme": "Тёмная ночь",
        "folder_mapping": dict(CFG["folder_mapping"]),
        "label_issued_mapping": {},
        "label_forms_mapping": {},
        "mars_issued_file": "",
        "mars_form_folder": CFG["mars_default_form_folder"],
    }


def save_user_settings(data: dict):
    try:
        os.makedirs(SETTINGS_DIR, exist_ok=True)
        with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def load_history() -> list:
    try:
        if os.path.exists(HISTORY_FILE):
            with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list):
                    return data
    except Exception:
        pass
    return []


def save_history(hist: list):
    try:
        os.makedirs(SETTINGS_DIR, exist_ok=True)
        with open(HISTORY_FILE, "w", encoding="utf-8") as f:
            json.dump(hist[:500], f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def append_history_entry(client: str, spec_num, invoice_num: str, filepath: str, kind: str = "spec", files: list = None):
    now = datetime.now()
    entry = {
        "kind": kind,
        "date": now.strftime("%d.%m.%Y"),
        "time": now.strftime("%H:%M:%S"),
        "client": client,
        "spec_num": spec_num,
        "invoice_num": str(invoice_num),
        "file": filepath,
        "files": list(files or []),
    }
    hist = load_history()
    hist.insert(0, entry)
    save_history(hist)


# =============================================================================
# КЛАВИАТУРА, COM-RETRY И БУФЕР ОБМЕНА
# =============================================================================
class KEYBDINPUT(ctypes.Structure):
    _fields_ = [
        ("wVk", ctypes.c_ushort), ("wScan", ctypes.c_ushort),
        ("dwFlags", ctypes.c_ulong), ("time", ctypes.c_ulong),
        ("dwExtraInfo", ctypes.POINTER(ctypes.c_ulong)),
    ]


class _INPUT_UNION(ctypes.Union):
    _fields_ = [("ki", KEYBDINPUT), ("pad", ctypes.c_ubyte * 28)]


class INPUT(ctypes.Structure):
    _fields_ = [("type", ctypes.c_ulong), ("union", _INPUT_UNION)]


def com_retry(func, retries: int = 4, delay: float = 0.25):
    """Защита от временных COM-сбоев Excel (-2146777998 / занятый буфер обмена)."""
    last_err = None
    for attempt in range(retries):
        try:
            return func()
        except Exception as e:
            last_err = e
            if attempt < retries - 1:
                time.sleep(delay * (attempt + 1))
    raise last_err


def type_unicode_text(text: str):
    extra = ctypes.c_ulong(0)
    for ch in text:
        code = ord(ch)
        inp_down = INPUT(type=1)
        inp_down.union.ki = KEYBDINPUT(0, code, 0x0004, 0, ctypes.pointer(extra))
        inp_up = INPUT(type=1)
        inp_up.union.ki = KEYBDINPUT(0, code, 0x0004 | 0x0002, 0, ctypes.pointer(extra))
        ctypes.windll.user32.SendInput(1, ctypes.byref(inp_down), ctypes.sizeof(INPUT))
        ctypes.windll.user32.SendInput(1, ctypes.byref(inp_up), ctypes.sizeof(INPUT))
        time.sleep(0.03)


def press_ctrl_key(vk_code: int):
    win32api.keybd_event(win32con.VK_CONTROL, 0, 0, 0)
    time.sleep(0.05)
    win32api.keybd_event(vk_code, 0, 0, 0)
    time.sleep(0.05)
    win32api.keybd_event(vk_code, 0, win32con.KEYEVENTF_KEYUP, 0)
    time.sleep(0.05)
    win32api.keybd_event(win32con.VK_CONTROL, 0, win32con.KEYEVENTF_KEYUP, 0)


def press_vk(vk_code: int):
    win32api.keybd_event(vk_code, 0, 0, 0)
    time.sleep(0.05)
    win32api.keybd_event(vk_code, 0, win32con.KEYEVENTF_KEYUP, 0)


def clear_focused_input():
    press_ctrl_key(0x41)
    time.sleep(0.08)
    press_vk(win32con.VK_BACK)
    time.sleep(0.05)
    press_vk(win32con.VK_END)
    time.sleep(0.05)
    for _ in range(25):
        press_vk(win32con.VK_BACK)
    time.sleep(0.1)


def get_clipboard_text() -> str:
    for _ in range(5):
        try:
            win32clipboard.OpenClipboard()
            try:
                if win32clipboard.IsClipboardFormatAvailable(win32clipboard.CF_UNICODETEXT):
                    return win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT) or ""
                return ""
            finally:
                win32clipboard.CloseClipboard()
        except Exception:
            time.sleep(0.15)
    return ""


def set_clipboard_text(text: str):
    for _ in range(5):
        try:
            win32clipboard.OpenClipboard()
            try:
                win32clipboard.EmptyClipboard()
                win32clipboard.SetClipboardData(win32clipboard.CF_UNICODETEXT, text)
                return
            finally:
                win32clipboard.CloseClipboard()
        except Exception:
            time.sleep(0.15)


def clear_clipboard():
    for _ in range(5):
        try:
            win32clipboard.OpenClipboard()
            try:
                win32clipboard.EmptyClipboard()
                return
            finally:
                win32clipboard.CloseClipboard()
        except Exception:
            time.sleep(0.15)


# =============================================================================
# ТРАНСЛИТЕРАЦИЯ И АВТОПОДБОР ПАПОК/ФАЙЛОВ
# =============================================================================
TRANSLIT_MAP = {
    "а": "a", "б": "b", "в": "v", "г": "g", "д": "d", "е": "e", "ё": "e",
    "ж": "zh", "з": "z", "и": "i", "й": "y", "к": "k", "л": "l", "м": "m",
    "н": "n", "о": "o", "п": "p", "р": "r", "с": "s", "т": "t", "у": "u",
    "ф": "f", "х": "h", "ц": "c", "ч": "ch", "ш": "sh", "щ": "sch",
    "ъ": "", "ы": "y", "ь": "", "э": "e", "ю": "yu", "я": "ya",
}


def translit_ru(text: str) -> str:
    s = text.lower().replace("кс", "ks")
    return "".join(TRANSLIT_MAP.get(ch, ch) for ch in s)


def normalize_latin(text: str) -> str:
    s = translit_ru(text)
    s = s.replace("x", "ks").replace("w", "v").replace("q", "k")
    s = s.replace("ph", "f").replace("kh", "h").replace("ts", "c").replace("tz", "c")
    s = s.replace("shch", "sch").replace("yu", "u").replace("ju", "u").replace("ya", "a").replace("ja", "a")
    s = s.replace("yo", "e").replace("je", "e").replace("ye", "e")
    s = s.replace("j", "i").replace("y", "i")
    return re.sub(r"[^a-z0-9]+", "", s)


def normalize_raw(text: str) -> str:
    return re.sub(r"[^a-zа-я0-9]+", "", text.lower().replace("ё", "е"))


def score_folder_match(client_name: str, candidate_name: str) -> float:
    base = os.path.splitext(candidate_name)[0]
    c_raw, f_raw = normalize_raw(client_name), normalize_raw(base)
    if not c_raw or not f_raw:
        return 0.0
    if c_raw == f_raw:
        return 1.0
    c_lat, f_lat = normalize_latin(client_name), normalize_latin(base)
    if not c_lat or not f_lat:
        return 0.0
    if c_lat == f_lat:
        return 0.99
    if f_lat.startswith(c_lat) and len(c_lat) >= 3:
        return 0.90 + 0.08 * (len(c_lat) / len(f_lat))
    if c_lat.startswith(f_lat) and len(f_lat) >= 3:
        return 0.85 + 0.08 * (len(f_lat) / len(c_lat))
    if c_lat in f_lat and len(c_lat) >= 4:
        return 0.82 + 0.06 * (len(c_lat) / len(f_lat))
    if f_lat in c_lat and len(f_lat) >= 4:
        return 0.80 + 0.06 * (len(f_lat) / len(c_lat))
    return SequenceMatcher(None, c_lat, f_lat).ratio()


def guess_best_entry(client_name: str, entries: list, mapping: dict, fallback_map: dict = None) -> str:
    mapped = mapping.get(client_name) or (fallback_map or {}).get(client_name)
    if mapped and mapped in entries:
        return mapped
    best_item, best_score = "(не выбрана)", 0.0
    for item in entries:
        sc = score_folder_match(client_name, item)
        if sc > best_score:
            best_score, best_item = sc, item
    return best_item if best_score >= 0.72 else "(не выбрана)"


def guess_calc_folder(client_name: str, calc_folders: list, mapping: dict) -> str:
    return guess_best_entry(client_name, calc_folders, mapping, CFG.get("folder_mapping", {}))


# =============================================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# =============================================================================
def resolve_1c_exe(configured_path: str) -> str:
    for path in (
        configured_path,
        r"C:\Program Files\1cv8\common\1cestart.exe",
        r"C:\Program Files (x86)\1cv8\common\1cestart.exe",
    ):
        if path and os.path.exists(path):
            return path
    raise FileNotFoundError("Не найден 1cestart.exe на этом компьютере.")


def clean_invoice_number(raw: str) -> str:
    return re.sub(r"^(?:сч[её]т|сч\.?|№)\s*", "", raw.strip(), flags=re.IGNORECASE).strip()


def format_1c_invoice_search(invoice_num: str) -> str:
    s = str(invoice_num).strip()
    return f"0000-{s.zfill(6)}" if re.fullmatch(r"\d{1,6}", s) else s


def strip_1c_tags(s: str) -> str:
    return re.sub(r"<[^>]+>", "", s or "").strip()


def parse_number(val) -> float:
    if isinstance(val, (int, float)):
        return float(val)
    if val is None:
        return 0.0
    s = str(val).replace("\xa0", "").replace(" ", "").replace("руб", "")
    if s.count(".") > 1:
        s = s.replace(".", "", s.count(".") - 1)
    s = s.replace(",", ".")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else 0.0


def looks_like_number(val: str) -> bool:
    s = str(val).replace("\xa0", "").replace(" ", "").replace(",", ".")
    return bool(re.fullmatch(r"-?\d+(?:\.\d+)?", s))


def format_rub_text(amount: float, with_suffix: bool = True) -> str:
    formatted = f"{amount:,.2f}".replace(",", "\xa0").replace(".", ",")
    return f"{formatted}\xa0руб" if with_suffix else formatted


def decline(n: int, form1: str, form2: str, form5: str) -> str:
    n = abs(n) % 100
    if 11 <= n <= 19:
        return form5
    n %= 10
    if n == 1:
        return form1
    if 2 <= n <= 4:
        return form2
    return form5


def amount_in_words(amount: float) -> str:
    rub = int(amount)
    kop = int(round((amount - rub) * 100))
    if kop == 100:
        rub += 1
        kop = 0
    rub_words = num2words(rub, lang="ru").capitalize()
    return f"{rub_words} {decline(rub, 'рубль', 'рубля', 'рублей')} {kop:02d} {decline(kop, 'копейка', 'копейки', 'копеек')}"


def split_board_and_ps(raw_name: str):
    s = raw_name.strip()
    m = re.search(r"\bps\s*(\d+)\b", s, flags=re.IGNORECASE)
    if not m:
        return s, ""
    ps_num = m.group(1).strip()
    before = s[:m.start()].strip()
    after = s[m.end():].strip(" -–—")
    combined = " ".join(part for part in (before, after) if part).strip()
    return combined, ps_num


def split_label_file_and_designation(board_name: str):
    clean = re.sub(
        r"^(?:печ\.?\s*плат[аы]|плата\s+печатная|печатная\s+плата)\s+",
        "",
        board_name.strip(),
        flags=re.IGNORECASE,
    ).strip()
    m = re.search(r"\(([^()]+)\)", clean)
    if m:
        designation = m.group(1).strip()
        file_name = (clean[:m.start()] + clean[m.end():]).strip(" -–—,;")
        return clean, (file_name or clean), designation
    return clean, clean, ""


def make_unique_path(folder: str, stem: str, ext: str, party_num=None) -> str:
    """Подбирает свободное имя файла, чтобы никогда не перезаписывать занятые/чужие файлы."""
    candidate = os.path.join(folder, f"{stem}{ext}")
    if not os.path.exists(candidate):
        return candidate
    if party_num is not None:
        base_stem = f"{stem}-{party_num}"
        candidate = os.path.join(folder, f"{base_stem}{ext}")
        if not os.path.exists(candidate):
            return candidate
    else:
        base_stem = stem
    n = 2
    while True:
        candidate = os.path.join(folder, f"{base_stem}_{n}{ext}")
        if not os.path.exists(candidate):
            return candidate
        n += 1


def find_latest_spec(spec_folder: str):
    patterns = [
        re.compile(r"сп\.?\s*(?:№\s*)?(\d+)", re.IGNORECASE),
        re.compile(r"спец(?:ификация)?\.?\s*(?:№\s*)?(\d+)", re.IGNORECASE),
    ]
    matched, all_excel = [], []
    for fname in os.listdir(spec_folder):
        if fname.startswith("~$") or not fname.lower().endswith((".xls", ".xlsx")):
            continue
        full_path = os.path.join(spec_folder, fname)
        if not os.path.isfile(full_path):
            continue
        mtime = os.path.getmtime(full_path)
        year = datetime.fromtimestamp(mtime).year
        all_excel.append((mtime, full_path))
        for pat in patterns:
            m = pat.search(fname)
            if m:
                matched.append((year, int(m.group(1)), mtime, full_path))
                break
    if matched:
        matched.sort(key=lambda x: (x[0], x[1], x[2]), reverse=True)
        return matched[0][1], matched[0][3]
    if all_excel:
        all_excel.sort(key=lambda x: x[0], reverse=True)
        return 0, all_excel[0][1]
    raise FileNotFoundError(f"В папке {spec_folder} нет файлов Excel (.xls / .xlsx).")


def bring_excel_to_front(excel, filepath: str):
    shown = False
    try:
        excel.Visible = True
        try:
            excel.ActiveWindow.Visible = True
        except Exception:
            pass
        hwnd = int(excel.Hwnd)
        if hwnd:
            ctypes.windll.user32.ShowWindow(hwnd, 9)
            ctypes.windll.user32.SetForegroundWindow(hwnd)
            shown = True
    except Exception:
        pass
    if not shown:
        try:
            os.startfile(filepath)
        except Exception:
            pass


# =============================================================================
# ПЕЧАТЬ ЭТИКЕТОК (WORD И EXCEL — ВСЕ СРАЗУ ИЛИ ПО ОДНОЙ)
# =============================================================================
def get_installed_printers():
    printers = []
    default_printer = ""
    try:
        default_printer = win32print.GetDefaultPrinter() or ""
    except Exception:
        pass
    try:
        flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        for p in win32print.EnumPrinters(flags):
            name = p[2]
            if name and name not in printers:
                printers.append(name)
    except Exception:
        pass
    if default_printer and default_printer not in printers:
        printers.insert(0, default_printer)
    if not printers:
        printers = ["(Принтер по умолчанию)"]
    if not default_printer:
        default_printer = printers[0]
    return printers, default_printer


def print_label_files(filepaths: list, printer_name: str, copies: int, mode: str, progress_cb=None):
    valid_files = [fp for fp in filepaths if fp and os.path.isfile(fp)]
    if not valid_files:
        raise RuntimeError("Файлы для печати не найдены на диске.")

    copies = max(1, int(copies))
    use_printer = printer_name if (printer_name and printer_name != "(Принтер по умолчанию)") else ""

    pythoncom.CoInitialize()
    try:
        if mode == "word":
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            try:
                if use_printer:
                    try:
                        word.ActivePrinter = use_printer
                    except Exception:
                        pass
                total = len(valid_files)
                for idx, fp in enumerate(valid_files, start=1):
                    if progress_cb:
                        progress_cb(idx, total, fp, "printing")
                    doc = word.Documents.Open(fp, ReadOnly=True)
                    try:
                        doc.PrintOut(Background=False, Copies=copies)
                    finally:
                        doc.Close(False)
                    if progress_cb:
                        progress_cb(idx, total, fp, "done")
            finally:
                try:
                    word.Quit(False)
                except Exception:
                    pass
        else:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            try:
                total = len(valid_files)
                for idx, fp in enumerate(valid_files, start=1):
                    if progress_cb:
                        progress_cb(idx, total, fp, "printing")
                    wb = excel.Workbooks.Open(fp, ReadOnly=True)
                    try:
                        ws = wb.Sheets(1)
                        if use_printer:
                            try:
                                ws.PrintOut(Copies=copies, ActivePrinter=use_printer)
                            except Exception:
                                ws.PrintOut(Copies=copies)
                        else:
                            ws.PrintOut(Copies=copies)
                    finally:
                        wb.Close(False)
                    if progress_cb:
                        progress_cb(idx, total, fp, "done")
            finally:
                try:
                    excel.Quit()
                except Exception:
                    pass
    finally:
        pythoncom.CoUninitialize()


# =============================================================================
# РАБОТА С 1С
# =============================================================================
def find_1c_window():
    for w in Desktop(backend="uia").windows():
        title = w.window_text()
        if "БП_рабочая база" in title or ("1С:Предприятие" in title and "Запуск" not in title):
            return w
    return None


def get_el_text_all(el) -> str:
    parts = []
    try:
        t = el.window_text()
        if t:
            parts.append(str(t))
    except Exception:
        pass
    try:
        v = el.legacy_properties().get("Value")
        if v:
            parts.append(str(v))
    except Exception:
        pass
    return " ".join(parts).strip()


def has_exact_invoice_doc_open(win_1c, invoice_number: str) -> bool:
    num_clean = str(invoice_number).strip().lstrip("0") or "0"
    full_num = format_1c_invoice_search(invoice_number).lower()
    num_pat = re.compile(rf"(?:^|[-0]){re.escape(num_clean)}(?:\b|\s|от)")
    has_doc_toolbar = has_matching_header = False
    try:
        win_rect = win_1c.rectangle()
        for el in win_1c.descendants():
            txt = strip_1c_tags(get_el_text_all(el)).lower()
            if not txt:
                continue
            r = el.rectangle()
            if r.width() < 15 or r.height() < 10:
                continue
            if txt == "провести и закрыть":
                has_doc_toolbar = True
            if win_rect.top + 25 < r.top < win_rect.top + 320:
                if ("счет покупателю" in txt and num_pat.search(txt)) or txt == full_num:
                    has_matching_header = True
    except Exception:
        pass
    return has_doc_toolbar and has_matching_header


def wait_for_invoice_doc_open(win_1c, invoice_number: str, timeout: float = 5.0) -> bool:
    deadline = time.time() + timeout
    while time.time() < deadline:
        if has_exact_invoice_doc_open(win_1c, invoice_number):
            return True
        time.sleep(0.5)
    return False


def has_open_print_form(win_1c) -> bool:
    try:
        for el in win_1c.descendants():
            txt = (el.window_text() or "").strip().lower()
            if txt == "печать документа" or txt.startswith("копий"):
                r = el.rectangle()
                if r.width() > 15 and r.height() > 10:
                    return True
    except Exception:
        pass
    return False


def click_1c_element_by_name(win_1c, exact_or_part: str, timeout: float = 8.0, exact_only: bool = False) -> bool:
    deadline = time.time() + timeout
    needle = exact_or_part.lower().replace("ё", "е")
    while time.time() < deadline:
        try:
            for el in win_1c.descendants():
                txt = (el.window_text() or "").strip().lower().replace("ё", "е")
                matched = (txt == needle) if exact_only else (txt == needle or (len(needle) >= 5 and needle in txt))
                if matched:
                    rect = el.rectangle()
                    if rect.width() > 5 and rect.height() > 5:
                        el.click_input()
                        return True
        except Exception:
            pass
        time.sleep(0.4)
    return False


def click_1c_popup_item(win_1c, text_query: str, timeout: float = 2.5, partial: bool = False) -> bool:
    deadline = time.time() + timeout
    needle = text_query.lower().replace("ё", "е")
    pid_1c = win_1c.process_id()
    desktop = Desktop(backend="uia")
    while time.time() < deadline:
        try:
            windows_to_scan = list(desktop.windows(process=pid_1c))
            if win_1c not in windows_to_scan:
                windows_to_scan.append(win_1c)
            for w in windows_to_scan:
                for el in w.descendants():
                    txt = strip_1c_tags(get_el_text_all(el)).lower().replace("ё", "е")
                    if not txt:
                        continue
                    if (needle in txt) if partial else (txt == needle):
                        rect = el.rectangle()
                        if rect.width() > 5 and rect.height() > 5:
                            el.click_input()
                            return True
        except Exception:
            pass
        time.sleep(0.25)
    return False


def switch_to_open_invoice_tab(win_1c, invoice_number: str) -> bool:
    num_clean = str(invoice_number).strip().lstrip("0") or "0"
    num_pat = re.compile(rf"(?:^|[-0]){re.escape(num_clean)}(?:\b|\s|от)")
    try:
        win_rect = win_1c.rectangle()
        for el in win_1c.descendants():
            txt = (el.window_text() or "").strip().lower()
            if "счет покупателю" in txt and num_pat.search(txt):
                r = el.rectangle()
                if r.width() > 20 and r.height() > 10 and r.top < win_rect.top + 95:
                    el.click_input()
                    time.sleep(0.7)
                    return True
    except Exception:
        pass
    return False


def read_visible_areas_from_uia(win_1c, table_top_y: int):
    by_idx, by_ps = {}, {}
    cells = []
    try:
        for el in win_1c.descendants():
            r = el.rectangle()
            if r.top < table_top_y or r.width() < 10 or r.height() < 10 or r.height() > 60:
                continue
            raw_t = strip_1c_tags(get_el_text_all(el))
            if not raw_t:
                continue
            cells.append((r.top, r.left, raw_t))
    except Exception:
        return by_idx, by_ps

    cells.sort(key=lambda x: (x[0], x[1]))
    rows = []
    for top, left, txt in cells:
        if rows and abs(rows[-1][0] - top) <= 12:
            rows[-1][1].append((left, txt))
        else:
            rows.append([top, [(left, txt)]])

    for _, row_cells in rows:
        area_val = 0.0
        row_num = None
        ps_num = ""
        for _, txt in row_cells:
            low = txt.lower()
            if "площад" in low:
                m_num = re.search(r"(\d+(?:[.,]\d+)?)", txt)
                if m_num:
                    v = parse_number(m_num.group(1))
                    if v > 0:
                        area_val = v
            if not ps_num:
                m_ps = re.search(r"\bps\s*(\d+)\b", txt, flags=re.IGNORECASE)
                if m_ps:
                    ps_num = m_ps.group(1)
            if row_num is None:
                m_n = re.fullmatch(r"(\d{1,3})(?:\s*(?:n|№|номер))?", low)
                if m_n:
                    row_num = int(m_n.group(1))

        if area_val > 0:
            if ps_num:
                by_ps[ps_num] = area_val
            if row_num is not None:
                by_idx[row_num] = area_val

    return by_idx, by_ps


def grab_doc_extras_from_open_invoice(win_1c, log_cb) -> dict:
    result = {"areas_by_idx": {}, "areas_by_ps": {}, "igk": ""}
    try:
        win_rect = win_1c.rectangle()
        add_btn_bottom = None

        for el in win_1c.descendants():
            txt = strip_1c_tags(get_el_text_all(el))
            if not txt:
                continue
            r = el.rectangle()
            if r.width() < 15 or r.height() < 10:
                continue
            low = txt.lower().strip()
            if low == "добавить" and r.top > win_rect.top + 150:
                add_btn_bottom = r.bottom
            if not result["igk"] and win_rect.top + 70 < r.top < win_rect.top + 380:
                m_igk = re.search(r"\b(\d{20,25})\b", txt)
                if m_igk:
                    result["igk"] = m_igk.group(1)

        if result["igk"]:
            log_cb(f"Подтянули ИГК из 1С: {result['igk']}")

        if add_btn_bottom is None:
            log_cb("Таблица «Товары и услуги» не найдена — пропускаем снятие площади.")
            return result

        log_cb("Читаем колонку «Площадь» напрямую из таблицы документа 1С...")
        table_top_y = add_btn_bottom + 20

        tbl_x = win_rect.left + int(win_rect.width() * 0.25)
        tbl_y = add_btn_bottom + 54
        mouse.click(coords=(tbl_x, tbl_y))
        time.sleep(0.25)

        stale_steps = 0
        for step in range(25):
            by_idx, by_ps = read_visible_areas_from_uia(win_1c, table_top_y)
            before_cnt = max(len(result["areas_by_idx"]), len(result["areas_by_ps"]))
            result["areas_by_idx"].update(by_idx)
            result["areas_by_ps"].update(by_ps)
            after_cnt = max(len(result["areas_by_idx"]), len(result["areas_by_ps"]))

            if step == 0 and after_cnt == 0:
                break
            if step > 0:
                if after_cnt == before_cnt:
                    stale_steps += 1
                    if stale_steps >= 2:
                        break
                else:
                    stale_steps = 0

            press_vk(win32con.VK_NEXT)
            time.sleep(0.5)

        cnt = max(len(result["areas_by_idx"]), len(result["areas_by_ps"]))
        if cnt:
            log_cb(f"Подтянули «Площадь» из 1С ({cnt} поз.).")
        else:
            log_cb("Колонка «Площадь» не найдена в UIA — оставим пустой.")
    except Exception as e:
        log_cb(f"Не удалось снять «Площадь» из 1С: {e}")
    return result


def focus_list_search_box_and_filter(win_1c, search_query: str, log_cb):
    win_rect = win_1c.rectangle()
    toolbar_top = toolbar_bottom = None
    try:
        for el in win_1c.descendants():
            if (el.window_text() or "").strip().lower() == "создать":
                r = el.rectangle()
                if r.width() > 10 and r.top > win_rect.top + 50:
                    toolbar_top, toolbar_bottom = r.top, r.bottom
                    break
    except Exception:
        pass

    search_edit = None
    try:
        candidates = []
        for el in win_1c.descendants(control_type="Edit"):
            r = el.rectangle()
            if r.width() < 40 or r.height() < 12 or r.top < win_rect.top + 60:
                continue
            name = (el.window_text() or "").lower()
            is_right = r.left > (win_rect.left + win_rect.width() * 0.40)
            near_toolbar = (toolbar_top is None) or (abs(r.top - toolbar_top) < 65)
            if "поиск" in name and near_toolbar:
                candidates.insert(0, el)
            elif is_right and near_toolbar:
                candidates.append(el)
        if candidates:
            search_edit = candidates[0]
            if toolbar_bottom is None:
                toolbar_bottom = search_edit.rectangle().bottom
    except Exception:
        pass

    if search_edit is not None:
        log_cb(f"Вводим «{search_query}» в поле поиска справа...")
        search_edit.click_input()
        time.sleep(0.3)
        clear_focused_input()
        type_unicode_text(search_query)
        time.sleep(0.35)
        press_vk(win32con.VK_RETURN)
        time.sleep(2.5)
        return toolbar_bottom, False

    log_cb(f"Вводим «{search_query}» через Ctrl+F...")
    press_ctrl_key(0x46)
    time.sleep(0.9)
    clear_focused_input()
    type_unicode_text(search_query)
    time.sleep(0.35)
    press_vk(win32con.VK_RETURN)
    time.sleep(2.5)
    return toolbar_bottom, True


def open_filtered_invoice_row(win_1c, invoice_number: str, toolbar_bottom, used_ctrl_f: bool, log_cb) -> bool:
    if has_exact_invoice_doc_open(win_1c, invoice_number):
        return True

    num_str = str(invoice_number).strip().lstrip("0") or "0"
    win_rect = win_1c.rectangle()
    pattern = re.compile(rf"(?:^|[-0]){re.escape(num_str)}\b")
    try:
        for el in win_1c.descendants():
            txt = strip_1c_tags(get_el_text_all(el))
            if not txt:
                continue
            r = el.rectangle()
            if r.top < win_rect.top + 120 or r.width() < 20 or r.height() < 10:
                continue
            if r.left > win_rect.left + win_rect.width() * 0.55:
                continue
            if pattern.search(txt):
                log_cb(f"Найдена строка «{txt}» — открываем...")
                el.double_click_input()
                if wait_for_invoice_doc_open(win_1c, invoice_number, timeout=5.0):
                    return True
    except Exception:
        pass

    if used_ctrl_f:
        log_cb("Открываем найденную строку (Enter)...")
        press_vk(win32con.VK_RETURN)
        if wait_for_invoice_doc_open(win_1c, invoice_number, timeout=4.0):
            return True

    log_cb("Переходим в таблицу списка (↓ → Enter)...")
    press_vk(win32con.VK_DOWN)
    time.sleep(0.4)
    press_vk(win32con.VK_RETURN)
    if wait_for_invoice_doc_open(win_1c, invoice_number, timeout=4.0):
        return True

    try:
        for ct in ("Table", "DataGrid"):
            for tbl in win_1c.descendants(control_type=ct):
                r = tbl.rectangle()
                if r.width() > 300 and r.height() > 120 and r.top > win_rect.top + 80:
                    abs_x = r.left + min(180, r.width() // 4)
                    for offset_y in (42, 58, 30):
                        mouse.double_click(coords=(abs_x, r.top + offset_y))
                        if wait_for_invoice_doc_open(win_1c, invoice_number, timeout=3.5):
                            return True
    except Exception:
        pass

    base_y = toolbar_bottom if toolbar_bottom else (win_rect.top + int(win_rect.height() * 0.14))
    abs_x = win_rect.left + int(win_rect.width() * 0.22)
    for dy in (72, 95, 118):
        mouse.double_click(coords=(abs_x, base_y + dy))
        if wait_for_invoice_doc_open(win_1c, invoice_number, timeout=3.5):
            return True
    return False


def find_document_print_button(win_1c):
    win_rect = win_1c.rectangle()
    doc_toolbar_y = None
    try:
        for el in win_1c.descendants():
            if (el.window_text() or "").strip().lower() == "провести и закрыть":
                r = el.rectangle()
                if r.width() > 20 and r.height() > 10:
                    doc_toolbar_y = r.top
                    break
    except Exception:
        pass

    best_btn, best_dist = None, 999999
    try:
        for el in win_1c.descendants():
            txt = (el.window_text() or "").strip().lower()
            if txt == "печать" or txt.startswith("печать "):
                r = el.rectangle()
                if r.width() > 20 and r.height() > 10 and r.top > win_rect.top + 50:
                    dist = abs(r.top - doc_toolbar_y) if doc_toolbar_y is not None else r.top
                    if dist < best_dist:
                        best_dist, best_btn = dist, el
    except Exception:
        pass
    return best_btn


def click_document_print_77(win_1c, log_cb):
    print_btn = find_document_print_button(win_1c)
    if print_btn is None:
        raise RuntimeError("Не найдена кнопка «Печать» в открытом счёте.")

    btn_rect = print_btn.rectangle()
    btn_h = max(24, btn_rect.height())

    log_cb("Нажимаем «Печать» → «Счёт в формате 7.7»...")
    print_btn.click_input()
    time.sleep(0.8)

    if click_1c_popup_item(win_1c, "Счёт в формате 7.7", timeout=2.5):
        for _ in range(12):
            time.sleep(0.5)
            if has_open_print_form(win_1c):
                time.sleep(0.7)
                return

    if not has_open_print_form(win_1c):
        log_cb("Выбираем 4-й пункт меню («Счёт в формате 7.7»)...")
        mouse.click(coords=(btn_rect.left + 65, btn_rect.bottom + int(btn_h * 3.85)))
        for _ in range(10):
            time.sleep(0.5)
            if has_open_print_form(win_1c):
                time.sleep(0.7)
                return

    if not has_open_print_form(win_1c):
        log_cb("Повторно открываем «Печать» и выбираем стрелками...")
        print_btn.click_input()
        time.sleep(0.7)
        for _ in range(4):
            press_vk(win32con.VK_DOWN)
            time.sleep(0.15)
        press_vk(win32con.VK_RETURN)
        for _ in range(12):
            time.sleep(0.5)
            if has_open_print_form(win_1c):
                time.sleep(0.7)
                return

    raise RuntimeError(
        "Не удалось открыть печатную форму «Счёт в формате 7.7».\n"
        "Открой её в 1С вручную и включи кнопку «Печатная форма уже открыта»."
    )


def grab_text_from_1c_print_form(cfg: dict, invoice_number: str, use_open_form: bool, log_cb, need_extras: bool = True):
    log_cb("Ищем окно 1С:Предприятие...")
    win_1c = find_1c_window()
    just_launched = False
    extras = {"areas_by_idx": {}, "areas_by_ps": {}, "igk": ""}

    if win_1c is None:
        if use_open_form:
            raise RuntimeError("Окно 1С:Предприятие не найдено на этом компьютере.")
        log_cb("Запускаем 1С и входим в базу...")
        exe_1c = resolve_1c_exe(cfg.get("1c_exe", ""))
        subprocess.Popen(f'"{exe_1c}" {cfg["1c_base_args"]}', shell=True)
        just_launched = True
        for _ in range(45):
            time.sleep(2.0)
            win_1c = find_1c_window()
            if win_1c:
                break

    if win_1c is None:
        raise RuntimeError("Не удалось найти или запустить окно 1С:Предприятие.")

    if just_launched:
        log_cb("Ждём полную загрузку интерфейса 1С (6 сек)...")
        time.sleep(6.0)

    try:
        if win_1c.is_minimized():
            win_1c.restore()
        win_1c.maximize()
    except Exception:
        pass
    win_1c.set_focus()
    time.sleep(0.7)

    if not use_open_form:
        if not has_exact_invoice_doc_open(win_1c, invoice_number):
            if switch_to_open_invoice_tab(win_1c, invoice_number) and wait_for_invoice_doc_open(win_1c, invoice_number, timeout=2.5):
                log_cb("Переключились на уже открытую вкладку счёта в 1С.")
            else:
                log_cb("Переходим в «Счета покупателям»...")
                if not click_1c_element_by_name(win_1c, "Счета покупателям", timeout=2.5, exact_only=True):
                    if click_1c_element_by_name(win_1c, "Продажи", timeout=8.0, exact_only=True):
                        time.sleep(0.9)
                        click_1c_element_by_name(win_1c, "Счета покупателям", timeout=6.0)
                time.sleep(1.5)

                full_search = format_1c_invoice_search(invoice_number)
                toolbar_bottom, used_ctrl_f = focus_list_search_box_and_filter(win_1c, full_search, log_cb)
                opened = open_filtered_invoice_row(win_1c, invoice_number, toolbar_bottom, used_ctrl_f, log_cb)

                if not opened and full_search != str(invoice_number).strip():
                    log_cb(f"Пробуем найти счёт по короткому номеру «{invoice_number}»...")
                    toolbar_bottom, used_ctrl_f = focus_list_search_box_and_filter(win_1c, str(invoice_number).strip(), log_cb)
                    opened = open_filtered_invoice_row(win_1c, invoice_number, toolbar_bottom, used_ctrl_f, log_cb)

                if not opened:
                    raise RuntimeError(f"В списке «Счета покупателям» не удалось открыть счёт {full_search}.")
                time.sleep(1.0)

        if need_extras:
            extras = grab_doc_extras_from_open_invoice(win_1c, log_cb)
        click_document_print_77(win_1c, log_cb)

    log_cb("Копируем таблицу из печатной формы (Ctrl+A → Ctrl+C)...")
    rect = win_1c.rectangle()
    raw_text = ""
    for fx, fy in ((0.45, 0.55), (0.35, 0.62)):
        clear_clipboard()
        time.sleep(0.2)
        try:
            mouse.click(coords=(int(rect.left + rect.width() * fx), int(rect.top + rect.height() * fy)))
            time.sleep(0.4)
        except Exception:
            pass
        press_ctrl_key(0x41)
        time.sleep(0.5)
        press_ctrl_key(0x43)
        time.sleep(0.9)
        raw_text = get_clipboard_text()
        if raw_text.strip():
            break

    if not raw_text.strip():
        raise RuntimeError(
            "Буфер обмена остался пустым после копирования из 1С.\n\n"
            "Быстрый обход: открой «Счёт в формате 7.7» в 1С, нажми Ctrl+A и Ctrl+C, "
            "а затем нажми кнопку «📋 Вставить из буфера»."
        )

    num_clean = str(invoice_number).strip().lstrip("0") or "0"
    m_inv = re.search(r"Сч[её]т\s*(?:на\s+оплату\s*)?№\s*0*(\d+)", raw_text, flags=re.IGNORECASE)
    if m_inv and m_inv.group(1) != num_clean:
        raise RuntimeError(
            f"1С открыла не тот счёт: в печатной форме № {m_inv.group(1)}, а нужен № {num_clean}."
        )

    if need_extras and use_open_form and not extras["areas_by_idx"]:
        if switch_to_open_invoice_tab(win_1c, invoice_number):
            extras = grab_doc_extras_from_open_invoice(win_1c, log_cb)
        else:
            log_cb("Вкладка документа «Счет покупателю» не открыта — площадь не снята.")

    return raw_text, extras


def parse_invoice_clipboard_text(raw_text: str) -> dict:
    invoice_date = datetime.now().strftime("%d.%m.%Y")
    items = []
    totals = {"no_nds": 0.0, "nds": 0.0, "with_nds": 0.0}
    vat_rate = "22"
    igk_from_text = ""

    date_re = re.compile(r"от\s+(\d{1,2})\s+([а-яА-Я]+)\s+(\d{4})", re.IGNORECASE)
    months = {
        "января": "01", "февраля": "02", "марта": "03", "апреля": "04",
        "мая": "05", "июня": "06", "июля": "07", "августа": "08",
        "сентября": "09", "октября": "10", "ноября": "11", "декабря": "12",
    }

    in_table = False
    for line in raw_text.splitlines():
        cells = [c.strip() for c in line.split("\t") if c.strip() != ""]
        if not cells:
            continue
        joined = " ".join(cells)

        m = date_re.search(joined)
        if m:
            invoice_date = f"{m.group(1).zfill(2)}.{months.get(m.group(2).lower(), '01')}.{m.group(3)}"

        if not igk_from_text and ("игк" in joined.lower() or "основание" in joined.lower()):
            m_igk = re.search(r"\b(\d{20,25})\b", joined)
            if m_igk:
                igk_from_text = m_igk.group(1)

        if ("Товар" in joined or "Наименование" in joined) and "Цена" in joined:
            in_table = True
            continue

        if in_table:
            if joined.startswith("Итого") or "Итого" in cells[0]:
                in_table = False
                totals["no_nds"] = parse_number(cells[-1])
                continue
            if cells[0].isdigit() and len(cells) >= 6:
                board_name, ps_num = split_board_and_ps(cells[1])
                if looks_like_number(cells[2]) and not looks_like_number(cells[3]):
                    qty_val, unit_val = parse_number(cells[2]), cells[3]
                else:
                    unit_val, qty_val = cells[2], parse_number(cells[3])
                items.append({
                    "raw_name": cells[1], "name": board_name, "ps_num": ps_num,
                    "unit": unit_val, "qty": qty_val, "price": parse_number(cells[4]),
                    "sum": parse_number(cells[5]), "term": cells[6] if len(cells) >= 7 else "",
                })

        if "НДС" in joined and totals["nds"] == 0.0 and "без НДС" not in joined.lower():
            m_vat = re.search(r"НДС\s*\(?(\d{1,2})\s*%", joined, flags=re.IGNORECASE)
            if m_vat:
                vat_rate = m_vat.group(1)
            totals["nds"] = parse_number(cells[-1])
        elif "Всего к оплате" in joined:
            totals["with_nds"] = parse_number(cells[-1])

    if totals["no_nds"] == 0.0 and items:
        totals["no_nds"] = round(sum(i["sum"] for i in items), 2)
    if totals["nds"] == 0.0 and totals["no_nds"] > 0:
        totals["nds"] = round(totals["no_nds"] * (int(vat_rate) / 100.0), 2)
    if totals["with_nds"] == 0.0 and totals["no_nds"] > 0:
        totals["with_nds"] = round(totals["no_nds"] + totals["nds"], 2)

    return {
        "date": invoice_date,
        "year": invoice_date.split(".")[-1] if "." in invoice_date else str(datetime.now().year),
        "vat_rate": vat_rate,
        "igk": igk_from_text,
        "items": items,
        "totals": totals,
    }


# =============================================================================
# ПОИСК БЛАНКА И НИЖНЕЙ СТРОКИ В «РАСЧЕТЫ»
# =============================================================================
def extract_board_tokens(board_name: str) -> list:
    stop_words = {"печ.платы", "печатные", "платы", "плата", "печатная", "ps", "пп", "шт"}
    return [
        t.strip().lower() for t in re.split(r"[\s()\[\],;]+", board_name)
        if len(t.strip()) >= 3 and t.strip().lower() not in stop_words
    ]


def is_ignored_calc_filename(fname: str) -> bool:
    low = fname.lower()
    return low.startswith("~$") or any(b in low for b in ("счет", "счёт", "расчет", "расчёт", "прайс"))


def is_old_calc_filename(fname: str) -> bool:
    low = fname.lower()
    return "(стар" in low or "стар)" in low or "_old" in low or "(old" in low


def find_invoice_calc_folder(calc_folder: str, invoice_num: str) -> str:
    if not calc_folder or not os.path.isdir(calc_folder) or not invoice_num:
        return ""
    num_clean = str(invoice_num).strip().lstrip("0") or "0"
    pat = re.compile(rf"(?:^|[^0-9])0*{re.escape(num_clean)}(?:[^0-9]|$)")
    search_roots = [calc_folder]
    try:
        for entry in os.listdir(calc_folder):
            sub = os.path.join(calc_folder, entry)
            if os.path.isdir(sub):
                if pat.search(entry):
                    return sub
                search_roots.append(sub)
    except Exception:
        pass
    for root_dir in search_roots[1:]:
        try:
            for entry in os.listdir(root_dir):
                sub = os.path.join(root_dir, entry)
                if os.path.isdir(sub) and pat.search(entry):
                    return sub
        except Exception:
            pass
    return ""


def extract_6_tech_cells_from_rows(rows: list) -> list:
    for r in range(len(rows) - 1, -1, -1):
        row = rows[r]
        joined = " ".join(str(v or "").lower() for v in row)
        if "маска" in joined and ("сло" in joined or "покр" in joined or "марк" in joined):
            if r + 1 < len(rows):
                start_col = next((c for c, val in enumerate(row) if "сло" in str(val or "").lower()), 0)
                data_row = rows[r + 1]
                out = []
                for c in range(start_col, start_col + 6):
                    v = data_row[c] if c < len(data_row) else ""
                    if isinstance(v, float) and v.is_integer():
                        v = int(v)
                    out.append("" if v is None else v)
                return out
    for r in range(len(rows) - 1, -1, -1):
        non_empty = [v for v in rows[r] if v is not None and str(v).strip() != ""]
        if len(non_empty) >= 3:
            cleaned = [int(v) if isinstance(v, float) and v.is_integer() else v for v in non_empty]
            return (cleaned + [""] * 6)[:6]
    return [""] * 6


def read_tech_cells_from_excel(filepath: str) -> list:
    rows = []
    if filepath.lower().endswith(".xls"):
        wb = xlrd.open_workbook(filepath)
        sh = wb.sheet_by_index(0)
        for r in range(sh.nrows):
            rows.append([sh.cell_value(r, c) for c in range(sh.ncols)])
    else:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        ws = wb.active
        for r in range(1, ws.max_row + 1):
            rows.append([ws.cell(r, c).value for c in range(1, ws.max_column + 1)])
    return extract_6_tech_cells_from_rows(rows)


def pick_best_blank_in_folder(folder: str, tokens: list, item_idx: int = 0) -> str:
    if not folder or not os.path.isdir(folder):
        return ""
    files = [
        f for f in os.listdir(folder)
        if f.lower().endswith((".xls", ".xlsx")) and not is_ignored_calc_filename(f)
    ]
    candidates = []
    for fname in files:
        hits = sum(1 for tok in tokens if tok in fname.lower())
        if hits > 0:
            full_path = os.path.join(folder, fname)
            try:
                mtime = os.path.getmtime(full_path)
            except Exception:
                mtime = 0.0
            not_old = 0 if is_old_calc_filename(fname) else 1
            candidates.append((hits, not_old, mtime, full_path))
    if candidates:
        candidates.sort(key=lambda x: (x[0], x[1], x[2]), reverse=True)
        return candidates[0][3]
    if item_idx > 0:
        for ext in (".xls", ".xlsx"):
            for fname in files:
                if fname.lower() == f"{item_idx}{ext}":
                    return os.path.join(folder, fname)
    return ""


def find_calc_bottom_row(calc_folder: str, board_name: str, raw_name: str = "", invoice_num: str = "", item_idx: int = 0) -> list:
    if not calc_folder or not os.path.isdir(calc_folder):
        return [""] * 6
    tokens = extract_board_tokens(board_name + " " + raw_name)
    target_file = ""
    inv_folder = find_invoice_calc_folder(calc_folder, invoice_num)
    if inv_folder:
        target_file = pick_best_blank_in_folder(inv_folder, tokens, item_idx=item_idx)
    if not target_file and tokens:
        target_file = pick_best_blank_in_folder(calc_folder, tokens, item_idx=0)
    if not target_file:
        return [""] * 6
    try:
        return read_tech_cells_from_excel(target_file)
    except Exception:
        return [""] * 6


# =============================================================================
# СБОРКА EXCEL-ФАЙЛА СПЕЦИФИКАЦИИ
# =============================================================================
def build_specification(cfg: dict, client_name: str, calc_folder_name: str, invoice_num: str,
                        new_spec_num: int, use_open_form: bool, from_clipboard_only: bool, log_cb) -> str:
    spec_folder = os.path.join(cfg["specs_root"], client_name)
    calc_folder = (
        os.path.join(cfg["calc_root"], calc_folder_name)
        if calc_folder_name and calc_folder_name != "(не выбрана)" else ""
    )

    log_cb("Ищем последнюю спецификацию и делаем копию...")
    _, last_file = find_latest_spec(spec_folder)
    ext = os.path.splitext(last_file)[1]
    new_file = os.path.join(spec_folder, f"сп.{new_spec_num} сч.{invoice_num}{ext}")
    shutil.copy2(last_file, new_file)

    extras = {"areas_by_idx": {}, "areas_by_ps": {}, "igk": ""}
    if from_clipboard_only:
        log_cb("Читаем таблицу из буфера обмена...")
        raw_text = get_clipboard_text()
        if not raw_text.strip():
            raise RuntimeError("Буфер обмена пуст. Скопируй «Счёт в формате 7.7» в 1С (Ctrl+A, Ctrl+C).")
    else:
        raw_text, extras = grab_text_from_1c_print_form(cfg, invoice_num, use_open_form, log_cb, need_extras=True)

    log_cb("Разбираем строки счёта...")
    inv = parse_invoice_clipboard_text(raw_text)
    items = inv["items"]
    if not items:
        raise RuntimeError("Не удалось распознать товары в скопированном тексте 1С.")

    areas_by_idx = extras.get("areas_by_idx", {})
    areas_by_ps = extras.get("areas_by_ps", {})
    final_igk = extras.get("igk") or inv.get("igk", "")
    inv_year = inv["year"]
    vat_rate = inv["vat_rate"]

    inv_calc_dir = find_invoice_calc_folder(calc_folder, invoice_num)
    if inv_calc_dir:
        log_cb(f"Найдена папка счёта в РАСЧЕТЫ: {os.path.basename(inv_calc_dir)}")

    log_cb(f"Найдено позиций: {len(items)}. Заполняем Excel (дата счёта: {inv['date']})...")
    pythoncom.CoInitialize()
    try:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = True
        wb = com_retry(lambda: excel.Workbooks.Open(new_file))
        ws = wb.Sheets(1)

        for r in range(1, 4):
            for c in range(1, 17):
                val = ws.Cells(r, c).Value
                if isinstance(val, str) and "приложение" in val.lower():
                    ws.Cells(r, c).Value = re.sub(r"(Приложение\s*№\s*)\d+", rf"\g<1>{new_spec_num}", val, flags=re.IGNORECASE)

        spec_title_updated = False
        for r in range(2, 7):
            for c in range(1, 5):
                val = ws.Cells(r, c).Value
                if isinstance(val, str) and "спецификация" in val.lower():
                    ws.Cells(r, c).Value = f"Спецификация № {new_spec_num} от {inv['date']} г."
                    spec_title_updated = True
                    break
            if spec_title_updated:
                break
        if not spec_title_updated:
            ws.Range("A4").Value = f"Спецификация № {new_spec_num} от {inv['date']} г."

        header_row = 8
        for r in range(5, 13):
            if "наименование" in str(ws.Cells(r, 2).Value or "").lower():
                header_row = r
                break
        start_row = header_row + 1

        d_hdr = str(ws.Cells(header_row, 4).Value or "").lower()
        e_hdr = str(ws.Cells(header_row, 5).Value or "").lower()
        unit_col, term_col = (4, 5) if ("ед" in d_hdr and "срок" in e_hdr) else (5, 4)

        total_row = start_row
        while total_row < 150:
            if "итого" in " ".join(str(ws.Cells(total_row, c).Value or "") for c in range(1, 8)).lower():
                break
            total_row += 1

        existing_rows, needed_rows = total_row - start_row, len(items)
        if needed_rows > existing_rows:
            add_cnt = needed_rows - existing_rows
            com_retry(lambda: ws.Rows(f"{start_row + 1}:{start_row + add_cnt}").Insert())
        elif needed_rows < existing_rows:
            del_cnt = existing_rows - needed_rows
            com_retry(lambda: ws.Rows(f"{start_row + needed_rows}:{start_row + needed_rows + del_cnt - 1}").Delete())

        last_data_row = start_row + needed_rows - 1
        if needed_rows > 1:
            def _paste_row_formats():
                ws.Rows(start_row).Copy()
                ws.Rows(f"{start_row + 1}:{last_data_row}").PasteSpecial(Paste=-4122)
            try:
                com_retry(_paste_row_formats)
            except Exception:
                pass
            try:
                excel.CutCopyMode = False
            except Exception:
                pass

        for idx, item in enumerate(items, start=1):
            r = start_row + idx - 1
            ws.Cells(r, 1).Value = idx
            ws.Cells(r, 2).Value = item["name"]
            ws.Cells(r, 3).Value = item["ps_num"]
            ws.Cells(r, term_col).Value = item["term"]
            ws.Cells(r, unit_col).Value = item["unit"]
            ws.Cells(r, 6).Value = item["qty"]
            ws.Cells(r, 7).Value = item["price"]
            ws.Cells(r, 8).Value = format_rub_text(item["sum"], False)

            area_val = areas_by_ps.get(item["ps_num"], areas_by_idx.get(idx, ""))
            ws.Cells(r, 9).Value = area_val

            tech = find_calc_bottom_row(calc_folder, item["name"], item["raw_name"], invoice_num=invoice_num, item_idx=idx)
            for offset, val in enumerate(tech):
                ws.Cells(r, 10 + offset).Value = val

        tbl_range = ws.Range(ws.Cells(start_row, 1), ws.Cells(last_data_row, 15))
        try:
            tbl_range.WrapText = True
        except Exception:
            pass
        for border_id in (7, 8, 9, 10, 11, 12):
            try:
                b = tbl_range.Borders(border_id)
                b.LineStyle = 1
                b.Weight = 2
            except Exception:
                pass

        for r in range(start_row, last_data_row + 1):
            try:
                ws.Rows(r).AutoFit()
                ws.Rows(r).RowHeight = max(float(ws.Rows(r).RowHeight) + 6, 20)
            except Exception:
                pass

        new_total_row = start_row + needed_rows
        for r in range(new_total_row, new_total_row + 22):
            ag_low = " ".join(str(ws.Cells(r, c).Value or "") for c in range(1, 8)).lower()
            ab_low = " ".join(str(ws.Cells(r, c).Value or "") for c in range(1, 3)).lower()

            if "итого с ндс" in ag_low:
                ws.Cells(r, 8).Value = format_rub_text(inv["totals"]["with_nds"], True)
            elif "итого без ндс" in ag_low or ("итого" in ag_low and "ндс" not in ag_low):
                ws.Cells(r, 8).Value = format_rub_text(inv["totals"]["no_nds"], True)
            elif "в том числе ндс" in ab_low:
                for c in (1, 2):
                    v = ws.Cells(r, c).Value
                    if isinstance(v, str) and "ндс" in v.lower():
                        ws.Cells(r, c).Value = re.sub(r"\(\d{1,2}%\)", f"({vat_rate}%)", v)
                ws.Cells(r, 3).Value = amount_in_words(inv["totals"]["nds"])
            elif "сумма" in ab_low:
                ws.Cells(r, 3).Value = amount_in_words(inv["totals"]["with_nds"])
            elif "ндс" in ag_low and "итого" not in ag_low:
                for c in range(1, 8):
                    v = ws.Cells(r, c).Value
                    if isinstance(v, str) and "ндс" in v.lower():
                        ws.Cells(r, c).Value = re.sub(r"\(\d{1,2}%\)", f"({vat_rate}%)", v)
                ws.Cells(r, 8).Value = format_rub_text(inv["totals"]["nds"], True)

            for c in range(1, 16):
                v = ws.Cells(r, c).Value
                if not isinstance(v, str):
                    continue
                if final_igk and ("игк" in v.lower() or "гк №" in v.lower()):
                    ws.Cells(r, c).Value = f"ИГК {final_igk}"
                elif re.search(r"20\d{2}\s*г\.?", v) and "договор" not in v.lower():
                    ws.Cells(r, c).Value = re.sub(r"20\d{2}(\s*г\.?)", rf"{inv_year}\1", v)

        com_retry(lambda: wb.Save())
        try:
            wb.Activate()
            ws.Activate()
        except Exception:
            pass
        bring_excel_to_front(excel, new_file)
    finally:
        pythoncom.CoUninitialize()

    append_history_entry(client_name, new_spec_num, invoice_num, new_file, kind="spec")
    return new_file


# =============================================================================
# СБОРКА ЭТИКЕТОК (ОБЫЧНЫЕ WORD + ЭТИКЕТКИ МАРС EXCEL ПСИ)
# =============================================================================
def detect_registry_columns(ws) -> dict:
    cols = {"inv": 4, "file": 5, "ps": 6, "qty": 8, "party": 9, "date": 10}
    try:
        for r in range(1, 10):
            for c in range(1, 13):
                v = str(ws.Cells(r, c).Value or "").strip().lower()
                if not v:
                    continue
                if "сч" in v and "№" in v:
                    cols["inv"] = c
                elif "файл" in v or "наимен" in v:
                    cols["file"] = c
                elif "кол-во" in v or "кол." in v or "колич" in v:
                    cols["qty"] = c
                elif "пар" in v or "п/п" in v:
                    cols["party"] = c
    except Exception:
        pass
    cols["ps"] = cols["file"] + 1
    cols["date"] = cols["party"] + 1
    return cols


def resolve_actual_registry_cols_com(ws, cols: dict, last_non_empty: int) -> dict:
    """Подстраивает колонки № счёта, кол-ва и № партии по фактическим данным последних строк (если шапка смещена)."""
    resolved = dict(cols)
    file_col = resolved["file"]
    ps_col = resolved["ps"]

    def count_col_nums(c_idx: int, lookback: int = 40):
        cnt, max_v = 0, 0
        for r in range(last_non_empty, max(1, last_non_empty - lookback), -1):
            v = ws.Cells(r, c_idx).Value
            num = 0
            if isinstance(v, (int, float)) and v > 0 and float(v).is_integer():
                num = int(v)
            elif isinstance(v, str) and v.strip().isdigit():
                num = int(v.strip())
            if num > 0:
                cnt += 1
                max_v = max(max_v, num)
        return cnt, max_v

    # 1. Колонка № партии (правее ps_col)
    party_col = resolved["party"]
    cur_p_cnt, cur_p_max = count_col_nums(party_col, 18)
    best_p_col = party_col
    best_p_max = cur_p_max if cur_p_cnt >= 2 else 0
    for c in range(max(resolved["qty"] + 1, party_col), party_col + 4):
        if c == party_col:
            continue
        cnt, max_v = count_col_nums(c, 18)
        if cnt >= 2 and (cur_p_cnt < 2 or max_v > best_p_max):
            best_p_col = c
            best_p_max = max_v
    resolved["party"] = best_p_col
    resolved["date"] = best_p_col + 1

    # 2. Колонка № счёта (левее file_col)
    if file_col > 1:
        best_inv_col, best_inv_cnt = resolved["inv"], 0
        for c in range(1, file_col):
            cnt, _ = count_col_nums(c, 60)
            if cnt > best_inv_cnt or (cnt == best_inv_cnt and cnt > 0 and c > best_inv_col):
                best_inv_cnt = cnt
                best_inv_col = c
        if best_inv_cnt > 0:
            resolved["inv"] = best_inv_col

    # 3. Колонка кол-ва (между ps_col и party_col)
    if resolved["party"] - ps_col > 1:
        best_qty_col, best_qty_cnt = resolved["qty"], 0
        for c in range(ps_col + 1, resolved["party"]):
            cnt, _ = count_col_nums(c, 30)
            if cnt > best_qty_cnt:
                best_qty_cnt = cnt
                best_qty_col = c
        if best_qty_cnt > 0:
            resolved["qty"] = best_qty_col

    return resolved


def peek_last_party_number(issued_excel_path: str) -> int:
    if not issued_excel_path or not os.path.isfile(issued_excel_path):
        return 0

    def extract_from_rows(rows: list) -> int:
        if not rows:
            return 0
        party_col = 8
        qty_col = 7
        for r_idx in range(min(10, len(rows))):
            row = rows[r_idx]
            for c_idx in range(min(12, len(row))):
                v = str(row[c_idx] or "").lower()
                if "кол-во" in v or "кол." in v or "колич" in v:
                    qty_col = c_idx
                elif "пар" in v or "п/п" in v:
                    party_col = c_idx

        last_non_empty = len(rows) - 1
        while last_non_empty > 0:
            if any(x is not None and str(x).strip() != "" for x in rows[last_non_empty][:12]):
                break
            last_non_empty -= 1

        def scan_col_0(c_idx: int):
            cnt, max_v, last_v = 0, 0, 0
            for r in range(last_non_empty, max(0, last_non_empty - 18), -1):
                if c_idx < len(rows[r]):
                    v = rows[r][c_idx]
                    num = 0
                    if isinstance(v, (int, float)) and v > 0 and float(v).is_integer():
                        num = int(v)
                    elif isinstance(v, str) and v.strip().isdigit():
                        num = int(v.strip())
                    if num > 0:
                        cnt += 1
                        if last_v == 0:
                            last_v = num
                        max_v = max(max_v, num)
            return cnt, max_v, last_v

        cur_cnt, cur_max, cur_last = scan_col_0(party_col)
        best_last = cur_last if cur_cnt >= 1 else 0
        best_max = cur_max if cur_cnt >= 2 else 0
        for c in range(max(qty_col + 1, party_col), party_col + 4):
            if c == party_col:
                continue
            cnt, max_v, last_v = scan_col_0(c)
            if cnt >= 2 and (cur_cnt < 2 or max_v > best_max):
                best_max = max_v
                best_last = last_v
        return best_last

    try:
        rows = []
        if issued_excel_path.lower().endswith(".xls"):
            wb = xlrd.open_workbook(issued_excel_path)
            sh = wb.sheet_by_index(0)
            for r in range(sh.nrows):
                rows.append([sh.cell_value(r, c) for c in range(min(13, sh.ncols))])
        else:
            wb = openpyxl.load_workbook(issued_excel_path, data_only=True, read_only=True)
            ws = wb.active
            for row in ws.iter_rows(values_only=True):
                rows.append(list(row[:13]))
            wb.close()
        return extract_from_rows(rows)
    except Exception:
        pass
    return 0


def find_latest_label_template(form_folder: str) -> str:
    if not form_folder or not os.path.isdir(form_folder):
        return ""
    docs = []
    for fname in os.listdir(form_folder):
        if fname.startswith("~$"):
            continue
        if fname.lower().endswith((".doc", ".docx")):
            fp = os.path.join(form_folder, fname)
            if os.path.isfile(fp):
                docs.append((os.path.getmtime(fp), fp))
    if not docs:
        return ""
    docs.sort(key=lambda x: x[0], reverse=True)
    return docs[0][1]


def find_latest_mars_template(form_folder: str) -> str:
    if not form_folder or not os.path.isdir(form_folder):
        return ""
    files = []
    for fname in os.listdir(form_folder):
        if fname.startswith("~$"):
            continue
        if fname.lower().endswith((".xlsx", ".xls")):
            fp = os.path.join(form_folder, fname)
            if os.path.isfile(fp):
                files.append((os.path.getmtime(fp), fp))
    if not files:
        return ""
    files.sort(key=lambda x: x[0], reverse=True)
    return files[0][1]


def update_word_label_paragraph(para, designation: str, file_name: str, ps_num: str,
                                party_num: int, qty_str: str, date_str: str):
    rng = para.Range
    raw = rng.Text or ""
    trailing = ""
    while raw and raw[-1] in ("\r", "\x07", "\n"):
        trailing = raw[-1] + trailing
        raw = raw[:-1]
    stripped = raw.strip()
    low = stripped.lower()
    if not stripped:
        return

    new_text = None
    if low.startswith("обозначение изделия"):
        new_text = f"Обозначение изделия: {designation}" if designation else "Обозначение изделия:"
    elif low.startswith("имя файла"):
        new_text = f"Имя файла: {file_name}"
    elif "заводской" in low and "заказа" in low:
        new_text = f"Заводской № заказа: {ps_num}"
    elif "партии" in low:
        t = re.sub(r"(№\s*партии\s*:\s*)\S*", rf"\g<1>{party_num}", raw, flags=re.IGNORECASE)
        if "кол-во" in low or "кол." in low:
            t = re.sub(r"(Кол-во\s*:\s*)\S*", rf"\g<1>{qty_str}", t, flags=re.IGNORECASE)
        new_text = t
    elif low.startswith("кол-во"):
        new_text = f"Кол-во: {qty_str} шт."
    elif low.startswith("дата изготовления"):
        m_prefix = re.match(r"^(Дата\s+изготовления\s*:\s*)", raw, flags=re.IGNORECASE)
        prefix = m_prefix.group(1) if m_prefix else "Дата изготовления:\t"
        new_text = f"{prefix}{date_str}"

    if new_text is not None and new_text != raw:
        end_pos = rng.End - len(trailing)
        if end_pos >= rng.Start:
            edit_rng = rng.Document.Range(rng.Start, end_pos)
            edit_rng.Text = new_text


def write_registry_block(excel, issued_path: str, invoice_num: str, prepared: list, today_str: str, log_cb):
    log_cb(f"Обновляем реестр «{os.path.basename(issued_path)}»...")
    excel.Visible = True
    wb = com_retry(lambda: excel.Workbooks.Open(issued_path))
    ws = wb.Sheets(1)

    cols = detect_registry_columns(ws)
    used_last = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    last_non_empty = 1
    for r in range(used_last, 0, -1):
        row_vals = [ws.Cells(r, c).Value for c in range(1, 12)]
        if any(v is not None and str(v).strip() != "" for v in row_vals):
            last_non_empty = r
            break

    cols = resolve_actual_registry_cols_com(ws, cols, last_non_empty)

    last_party = 0
    for r in range(last_non_empty, max(1, last_non_empty - 80), -1):
        v = ws.Cells(r, cols["party"]).Value
        if isinstance(v, (int, float)) and v > 0:
            last_party = int(v)
            break
        if isinstance(v, str) and v.strip().isdigit():
            last_party = int(v.strip())
            break

    start_r = last_non_empty + 2
    first_party = last_party + 1
    last_party_assigned = first_party
    for idx, p in enumerate(prepared):
        r = start_r + idx
        p["party_num"] = last_party + idx + 1
        last_party_assigned = p["party_num"]
        if idx == 0:
            ws.Cells(r, cols["inv"]).Value = int(invoice_num) if invoice_num.isdigit() else invoice_num
            ws.Cells(r, cols["date"]).Value = today_str
        ws.Cells(r, cols["file"]).Value = p["clean_full"]
        ws.Cells(r, cols["ps"]).Value = int(p["ps_num"]) if p["ps_num"].isdigit() else p["ps_num"]
        ws.Cells(r, cols["qty"]).Value = p["qty"]
        ws.Cells(r, cols["party"]).Value = p["party_num"]

    end_r = start_r + len(prepared) - 1
    blk = ws.Range(ws.Cells(start_r, cols["inv"]), ws.Cells(end_r, cols["party"]))
    try:
        def _paste_reg_fmt():
            ws.Range(ws.Cells(last_non_empty, cols["inv"]), ws.Cells(last_non_empty, cols["party"])).Copy()
            blk.PasteSpecial(Paste=-4122)
        com_retry(_paste_reg_fmt)
        excel.CutCopyMode = False
    except Exception:
        pass

    for num_col in (cols["inv"], cols["ps"], cols["qty"], cols["party"]):
        try:
            ws.Range(ws.Cells(start_r, num_col), ws.Cells(end_r, num_col)).NumberFormat = "0"
        except Exception:
            pass

    try:
        blk.Font.Bold = True
        blk.HorizontalAlignment = -4108
        blk.VerticalAlignment = -4108
    except Exception:
        pass

    for border_id in (11, 12):
        try:
            b = blk.Borders(border_id)
            b.LineStyle = 1
            b.Weight = 2
        except Exception:
            pass
    for border_id in (7, 8, 9, 10):
        try:
            b = blk.Borders(border_id)
            b.LineStyle = 1
            b.Weight = 3
        except Exception:
            pass

    com_retry(lambda: wb.Save())
    try:
        wb.Activate()
        ws.Activate()
        ws.Cells(start_r, cols["file"]).Select()
    except Exception:
        pass
    bring_excel_to_front(excel, issued_path)
    log_cb(f"В реестр добавлено {len(prepared)} поз. (партии № {first_party}–{last_party_assigned}).")
    return first_party, last_party_assigned


def build_labels(cfg: dict, client_name: str, issued_file_name: str, form_folder_name: str,
                 invoice_num: str, use_open_form: bool, from_clipboard_only: bool, log_cb,
                 mfg_month: int = None, mfg_year: int = None) -> dict:
    issued_path = (
        os.path.join(cfg["label_issued_root"], issued_file_name)
        if issued_file_name and issued_file_name != "(не выбрана)" else ""
    )
    form_folder = (
        os.path.join(cfg["label_forms_root"], form_folder_name)
        if form_folder_name and form_folder_name != "(не выбрана)" else ""
    )

    if not issued_path and not form_folder:
        raise RuntimeError("Выберите хотя бы файл реестра («Выданные этикетки») или папку шаблонов («Форма этикеток»).")

    if from_clipboard_only:
        log_cb("Читаем счёт из буфера обмена...")
        raw_text = get_clipboard_text()
        if not raw_text.strip():
            raise RuntimeError("Буфер обмена пуст. Скопируй «Счёт в формате 7.7» в 1С (Ctrl+A, Ctrl+C).")
    else:
        raw_text, _ = grab_text_from_1c_print_form(cfg, invoice_num, use_open_form, log_cb, need_extras=False)

    log_cb("Разбираем позиции счёта...")
    inv = parse_invoice_clipboard_text(raw_text)
    items = inv["items"]
    if not items:
        raise RuntimeError("Не удалось распознать товары в скопированном тексте 1С.")

    now = datetime.now()
    sel_month = mfg_month if (mfg_month and 1 <= mfg_month <= 12) else now.month
    sel_year = mfg_year if mfg_year else now.year
    month_year_str = f"{MONTHS_RU_NOM[sel_month]} {sel_year}г."
    today_str = now.strftime("%d.%m.%Y")

    prepared = []
    for item in items:
        clean_full, file_name, designation = split_label_file_and_designation(item["name"])
        qty_num = int(item["qty"]) if float(item["qty"]).is_integer() else item["qty"]
        prepared.append({
            "clean_full": clean_full,
            "file_name": file_name,
            "designation": designation,
            "ps_num": item["ps_num"],
            "qty": qty_num,
            "qty_str": str(qty_num),
            "party_num": 0,
        })

    created_docs = []
    first_party = 1
    last_party_assigned = len(prepared)

    pythoncom.CoInitialize()
    try:
        if issued_path and os.path.isfile(issued_path):
            excel = win32com.client.Dispatch("Excel.Application")
            first_party, last_party_assigned = write_registry_block(
                excel, issued_path, invoice_num, prepared, today_str, log_cb
            )
        else:
            for idx, p in enumerate(prepared, start=1):
                p["party_num"] = idx

        if form_folder and os.path.isdir(form_folder):
            tpl_path = find_latest_label_template(form_folder)
            if not tpl_path:
                log_cb(f"В папке «{form_folder_name}» нет шаблона .doc/.docx — Word-этикетки пропущены.")
            else:
                ext = os.path.splitext(tpl_path)[1]
                log_cb(f"Создаём Word-этикетки ({len(prepared)} шт., дата: {month_year_str}) по шаблону «{os.path.basename(tpl_path)}»...")
                word = win32com.client.Dispatch("Word.Application")
                keep_open = len(prepared) <= 3
                word.Visible = keep_open
                for p in prepared:
                    base_name = p["ps_num"] if p["ps_num"] else f"сч_{invoice_num}_п{p['party_num']}"
                    out_path = make_unique_path(form_folder, base_name, ext, party_num=p["party_num"])
                    shutil.copyfile(tpl_path, out_path)

                    doc = word.Documents.Open(out_path)
                    try:
                        for para in doc.Paragraphs:
                            update_word_label_paragraph(
                                para, p["designation"], p["file_name"], p["ps_num"],
                                p["party_num"], p["qty_str"], month_year_str,
                            )
                        for tbl in doc.Tables:
                            for row in tbl.Rows:
                                for cell in row.Cells:
                                    for para in cell.Range.Paragraphs:
                                        update_word_label_paragraph(
                                            para, p["designation"], p["file_name"], p["ps_num"],
                                            p["party_num"], p["qty_str"], month_year_str,
                                        )
                        doc.Save()
                    finally:
                        if not keep_open:
                            doc.Close(False)
                    created_docs.append(out_path)

                if not keep_open:
                    try:
                        os.startfile(form_folder)
                    except Exception:
                        pass
                log_cb(f"Готово! Создано этикеток: {len(created_docs)} шт.")
    finally:
        pythoncom.CoUninitialize()

    hist_target = issued_path if issued_path else (created_docs[0] if created_docs else form_folder)
    party_label = f"{first_party}–{last_party_assigned}" if len(prepared) > 1 else str(first_party)
    append_history_entry(client_name, party_label, invoice_num, hist_target, kind="label", files=created_docs)
    return {"issued_path": issued_path, "created_docs": created_docs, "form_folder": form_folder, "count": len(prepared)}


def build_mars_labels(cfg: dict, client_name: str, issued_file_name: str, form_folder_name: str,
                      invoice_num: str, use_open_form: bool, from_clipboard_only: bool, log_cb,
                      mfg_month: int = None, mfg_year: int = None) -> dict:
    issued_path = (
        os.path.join(cfg["label_issued_root"], issued_file_name)
        if issued_file_name and issued_file_name != "(не выбрана)" else ""
    )
    form_folder = (
        os.path.join(cfg["label_forms_root"], form_folder_name)
        if form_folder_name and form_folder_name != "(не выбрана)" else ""
    )

    if not issued_path and not form_folder:
        raise RuntimeError("Выберите хотя бы файл реестра («Выданные этикетки») или папку шаблонов Марс («Форма этикеток»).")

    if from_clipboard_only:
        log_cb("Читаем счёт из буфера обмена...")
        raw_text = get_clipboard_text()
        if not raw_text.strip():
            raise RuntimeError("Буфер обмена пуст. Скопируй «Счёт в формате 7.7» в 1С (Ctrl+A, Ctrl+C).")
    else:
        raw_text, _ = grab_text_from_1c_print_form(cfg, invoice_num, use_open_form, log_cb, need_extras=False)

    log_cb("Разбираем позиции счёта...")
    inv = parse_invoice_clipboard_text(raw_text)
    items = inv["items"]
    if not items:
        raise RuntimeError("Не удалось распознать товары в скопированном тексте 1С.")

    now = datetime.now()
    sel_month = mfg_month if (mfg_month and 1 <= mfg_month <= 12) else now.month
    sel_year = mfg_year if mfg_year else now.year
    today_str = now.strftime("%d.%m.%Y")
    mfg_date = datetime(sel_year, sel_month, 15, 12, 0)

    prepared = []
    for item in items:
        clean_full, file_name, designation = split_label_file_and_designation(item["name"])
        qty_num = int(item["qty"]) if float(item["qty"]).is_integer() else item["qty"]
        prepared.append({
            "clean_full": clean_full,
            "file_name": file_name,
            "designation": designation or file_name,
            "ps_num": item["ps_num"],
            "qty": qty_num,
            "party_num": 0,
        })

    created_files = []
    first_party = 1
    last_party_assigned = len(prepared)

    pythoncom.CoInitialize()
    try:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = True

        if issued_path and os.path.isfile(issued_path):
            first_party, last_party_assigned = write_registry_block(
                excel, issued_path, invoice_num, prepared, today_str, log_cb
            )
        else:
            for idx, p in enumerate(prepared, start=1):
                p["party_num"] = idx

        if form_folder and os.path.isdir(form_folder):
            tpl_path = find_latest_mars_template(form_folder)
            if not tpl_path:
                log_cb(f"В папке «{form_folder_name}» нет шаблона .xlsx/.xls — этикетки Марс пропущены.")
            else:
                ext = os.path.splitext(tpl_path)[1]
                log_cb(f"Создаём этикетки Марс ({len(prepared)} шт., дата: {MONTHS_RU_NOM[sel_month]} {sel_year}) по шаблону «{os.path.basename(tpl_path)}»...")
                keep_open = len(prepared) <= 3
                for p in prepared:
                    base_ps = p["ps_num"] if p["ps_num"] else f"сч_{invoice_num}"
                    out_path = make_unique_path(form_folder, f"{base_ps} -{p['party_num']}", ext)
                    shutil.copyfile(tpl_path, out_path)

                    wb = com_retry(lambda: excel.Workbooks.Open(out_path))
                    try:
                        ws = wb.Sheets(1)
                        ws.Range("P3").Value = str(invoice_num)
                        ws.Range("P4").Value = inv["date"]
                        ws.Range("P5").Value = p["designation"]
                        ws.Range("P6").Value = str(p["party_num"])
                        ws.Range("P7").Value = str(p["qty"])
                        ws.Range("P8").Value = today_str
                        ws.Range("P9").Value = p["file_name"]
                        ws.Range("P10").Value = str(p["ps_num"])
                        ws.Range("P11").Value = ""
                        ws.Range("P12").Value = mfg_date
                        ws.Range("P13").Value = ""
                        ws.Range("P14").Value = round(random.uniform(35.0, 65.0), 1)
                        com_retry(lambda: wb.Save())
                    finally:
                        if not keep_open:
                            wb.Close(False)
                    created_files.append(out_path)

                if keep_open and created_files:
                    bring_excel_to_front(excel, created_files[-1])
                elif not keep_open:
                    try:
                        os.startfile(form_folder)
                    except Exception:
                        pass
                log_cb(f"Готово! Создано этикеток Марс: {len(created_files)} шт.")
    finally:
        pythoncom.CoUninitialize()

    hist_target = issued_path if issued_path else (created_files[0] if created_files else form_folder)
    party_label = f"{first_party}–{last_party_assigned}" if len(prepared) > 1 else str(first_party)
    append_history_entry(client_name or "МАРС", party_label, invoice_num, hist_target, kind="label_mars", files=created_files)
    return {"issued_path": issued_path, "created_files": created_files, "form_folder": form_folder, "count": len(prepared)}


# =============================================================================
# ОКНО ПЕЧАТИ ЭТИКЕТОК (ВСЕ СРАЗУ ИЛИ ПО ОДНОЙ)
# =============================================================================
class LabelPrintDialog(ctk.CTkToplevel):
    def __init__(self, parent, files: list, mode: str, title_text: str):
        super().__init__(parent)
        self.parent = parent
        self.t = parent.t
        self.files = list(files)
        self.mode = mode  # "word" или "excel"
        self.is_printing = False
        self.row_status_labels = {}
        self.row_print_btns = {}

        self.title(title_text)
        w, h = 620, 520
        px = parent.winfo_x() + max(40, (parent.winfo_width() - w) // 2)
        py = parent.winfo_y() + max(30, (parent.winfo_height() - h) // 2)
        self.geometry(f"{w}x{h}+{px}+{py}")
        self.minsize(520, 400)
        self.configure(fg_color=self.t["bg_app"])
        self.transient(parent)
        self.grab_set()

        printers, default_printer = get_installed_printers()

        top_card = ctk.CTkFrame(self, fg_color=self.t["bg_card"], border_color=self.t["border"], border_width=1, corner_radius=12)
        top_card.pack(fill="x", padx=14, pady=(14, 10))

        hdr = ctk.CTkLabel(
            top_card, text=f"🖨️  {title_text} ({len(self.files)} шт.)",
            text_color=self.t["title_accent2"], font=ctk.CTkFont(size=13, weight="bold"),
        )
        hdr.pack(anchor="w", padx=14, pady=(10, 8))

        pgrid = ctk.CTkFrame(top_card, fg_color="transparent")
        pgrid.pack(fill="x", padx=14, pady=(0, 12))
        pgrid.grid_columnconfigure(0, weight=1)
        pgrid.grid_columnconfigure(1, weight=0)

        ctk.CTkLabel(pgrid, text="Принтер:", text_color=self.t["text_muted"], font=ctk.CTkFont(size=11)).grid(row=0, column=0, sticky="w", pady=(0, 2))
        ctk.CTkLabel(pgrid, text="Копий:", text_color=self.t["text_muted"], font=ctk.CTkFont(size=11)).grid(row=0, column=1, sticky="w", padx=(10, 0), pady=(0, 2))

        self.printer_var = ctk.StringVar(value=default_printer)
        self.printer_menu = ctk.CTkOptionMenu(
            pgrid, values=printers, variable=self.printer_var, height=34, corner_radius=8,
            fg_color=self.t["bg_input"], button_color=self.t["accent"], button_hover_color=self.t["accent_hover"],
            text_color=self.t["text_main"], dropdown_fg_color=self.t["bg_card"],
            dropdown_hover_color=self.t["hover"], dropdown_text_color=self.t["text_main"],
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        self.printer_menu.grid(row=1, column=0, sticky="ew")

        self.copies_var = ctk.StringVar(value="1")
        self.copies_menu = ctk.CTkOptionMenu(
            pgrid, values=["1", "2", "3", "4", "5"], variable=self.copies_var, width=78, height=34, corner_radius=8,
            fg_color=self.t["bg_input"], button_color=self.t["accent"], button_hover_color=self.t["accent_hover"],
            text_color=self.t["text_main"], dropdown_fg_color=self.t["bg_card"],
            dropdown_hover_color=self.t["hover"], dropdown_text_color=self.t["text_main"],
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        self.copies_menu.grid(row=1, column=1, padx=(10, 0))

        self.print_all_btn = ctk.CTkButton(
            self, text=f"🖨️   РАСПЕЧАТАТЬ ВСЕ СРАЗУ ({len(self.files)} ШТ.)", height=44, corner_radius=10,
            fg_color=self.t["accent"], hover_color=self.t["accent_hover"], text_color=self.t["accent_text"],
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            command=lambda: self._start_print(self.files),
        )
        self.print_all_btn.pack(fill="x", padx=14, pady=(0, 8))

        self.status_lbl = ctk.CTkLabel(
            self, text="Можно распечатать все сразу или по одной кнопкой 🖨️ справа от файла.",
            text_color=self.t["text_muted"], font=ctk.CTkFont(size=12),
        )
        self.status_lbl.pack(anchor="w", padx=16, pady=(0, 6))

        list_scroll = ctk.CTkScrollableFrame(self, fg_color=self.t["bg_card"], border_color=self.t["border"], border_width=1, corner_radius=12)
        list_scroll.pack(fill="both", expand=True, padx=14, pady=(0, 14))

        for idx, fp in enumerate(self.files, start=1):
            row = ctk.CTkFrame(list_scroll, fg_color=self.t["bg_input"], border_color=self.t["border"], border_width=1, corner_radius=8)
            row.pack(fill="x", padx=6, pady=3)

            st_lbl = ctk.CTkLabel(row, text="⬜", width=26, font=ctk.CTkFont(size=13))
            st_lbl.pack(side="left", padx=(8, 4), pady=6)
            self.row_status_labels[fp] = st_lbl

            name_lbl = ctk.CTkLabel(
                row, text=f"{idx}.  {os.path.basename(fp)}", anchor="w",
                text_color=self.t["text_main"], font=ctk.CTkFont(size=12, weight="bold"),
            )
            name_lbl.pack(side="left", fill="x", expand=True, padx=4, pady=6)

            open_btn = ctk.CTkButton(
                row, text="📂", width=36, height=28, corner_radius=6, border_width=1,
                fg_color=self.t["bg_card"], hover_color=self.t["hover"],
                border_color=self.t["border"], text_color=self.t["text_main"],
                font=ctk.CTkFont(size=12), command=lambda p=fp: self._open_file(p),
            )
            open_btn.pack(side="right", padx=(4, 8), pady=5)

            pbtn = ctk.CTkButton(
                row, text="🖨️", width=44, height=28, corner_radius=6,
                fg_color=self.t["sel_bg"], hover_color=self.t["accent_hover"],
                border_width=1, border_color=self.t["accent"], text_color=self.t["sel_text"],
                font=ctk.CTkFont(size=12, weight="bold"), command=lambda p=fp: self._start_print([p]),
            )
            pbtn.pack(side="right", padx=(4, 0), pady=5)
            self.row_print_btns[fp] = pbtn

    def _open_file(self, fp: str):
        if fp and os.path.isfile(fp):
            os.startfile(fp)
        else:
            messagebox.showwarning("Файл не найден", f"Файл не найден:\n{fp}", parent=self)

    def _set_controls_state(self, state: str):
        self.print_all_btn.configure(state=state)
        for btn in self.row_print_btns.values():
            btn.configure(state=state)

    def _start_print(self, target_files: list):
        if self.is_printing:
            return
        self.is_printing = True
        printer = self.printer_var.get()
        copies = int(self.copies_var.get())
        self._set_controls_state("disabled")
        self.status_lbl.configure(text="Подготовка к печати...", text_color=self.t["title_accent1"])

        def on_progress(idx, total, fp, phase):
            fname = os.path.basename(fp)
            if phase == "printing":
                self.after(0, lambda: self.status_lbl.configure(
                    text=f"Печатаем ({idx}/{total}): {fname}...", text_color=self.t["title_accent1"]
                ))
                if fp in self.row_status_labels:
                    self.after(0, lambda p=fp: self.row_status_labels[p].configure(text="⏳"))
            else:
                if fp in self.row_status_labels:
                    self.after(0, lambda p=fp: self.row_status_labels[p].configure(text="✅"))

        def worker():
            try:
                print_label_files(target_files, printer, copies, self.mode, progress_cb=on_progress)
                self.after(0, lambda: self.status_lbl.configure(
                    text=f"✅ Отправлено на печать: {len(target_files)} шт. (копий: {copies})",
                    text_color=self.t["accent"],
                ))
            except Exception as e:
                self.after(0, lambda err=str(e): self.status_lbl.configure(text=f"Ошибка печати: {err}", text_color="#ef4444"))
                self.after(0, lambda err=str(e): messagebox.showerror("Ошибка печати", err, parent=self))
            finally:
                self.is_printing = False
                self.after(0, lambda: self._set_controls_state("normal"))

        threading.Thread(target=worker, daemon=True).start()


# =============================================================================
# ПРИЛОЖЕНИЕ (СПЕЦИФИКАЦИЯ + ЭТИКЕТКИ + МАРС + ПЕЧАТЬ ИЗ ИСТОРИИ)
# =============================================================================
class SpecBuilderApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.user_settings = load_user_settings()
        self.current_theme_name = self.user_settings.get("theme", "Тёмная ночь")
        if self.current_theme_name not in THEMES:
            self.current_theme_name = "Тёмная ночь"
        self.folder_mapping = self.user_settings.get("folder_mapping", dict(CFG["folder_mapping"]))
        self.label_issued_mapping = self.user_settings.get("label_issued_mapping", {})
        self.label_forms_mapping = self.user_settings.get("label_forms_mapping", {})
        self.t = THEMES[self.current_theme_name]

        ctk.set_appearance_mode(self.t["mode"])
        ctk.set_default_color_theme("green")

        self.title(f'{CFG["company_name"]} — Сборка спецификаций и этикеток')
        win_w, win_h = 1200, 675
        pos_x = max(20, (self.winfo_screenwidth() - win_w) // 2)
        pos_y = max(20, (self.winfo_screenheight() - win_h) // 2 - 20)
        self.geometry(f"{win_w}x{win_h}+{pos_x}+{pos_y}")
        self.minsize(1040, 620)

        now = datetime.now()
        self.mfg_month_var = ctk.StringVar(value=MONTHS_RU_NOM[now.month])
        self.mfg_year_var = ctk.StringVar(value=str(now.year))
        self.year_options = [str(now.year - 1), str(now.year), str(now.year + 1)]

        self.all_clients, self.all_calc_folders = [], []
        self.all_label_issued, self.all_label_forms = [], []
        self.selected_client = None
        self.selected_label_client = None
        self.selected_calc_folder = "(не выбрана)"
        self.selected_label_issued = "(не выбрана)"
        self.selected_label_form = "(не выбрана)"
        self.selected_mars_issued = "(не выбрана)"
        self.selected_mars_form = "(не выбрана)"
        self.last_label_docs = []
        self.last_mars_files = []
        self.calc_picker_open = False
        self.use_open_form = False
        self.lbl_use_open_form = False
        self.mars_use_open_form = False
        self.active_tab = "spec"
        self.client_buttons, self.calc_buttons = {}, {}

        self._load_folders()
        self._init_mars_defaults()
        self._build_layout()
        self._apply_theme(self.current_theme_name, save=False)
        self._render_client_list("")
        self._set_calc_picker_visible(False)
        self._update_open_form_btn_style()
        self._update_lbl_open_form_btn_style()
        self._update_mars_open_form_btn_style()
        self._update_mars_party_preview()
        self._switch_tab("spec")

    def _get_selected_mfg_month_year(self):
        now = datetime.now()
        m_name = self.mfg_month_var.get().strip().lower()
        m_num = MONTHS_RU_NOM.index(m_name) if m_name in MONTHS_RU_NOM[1:] else now.month
        try:
            y_num = int(self.mfg_year_var.get().strip())
        except Exception:
            y_num = now.year
        return m_num, y_num

    def _load_folders(self):
        try:
            self.all_clients = sorted(
                d for d in os.listdir(CFG["specs_root"])
                if os.path.isdir(os.path.join(CFG["specs_root"], d))
            )
        except Exception as e:
            messagebox.showerror("Нет доступа к папке Спецификаций", f"{CFG['specs_root']}\n\n{e}")
            self.all_clients = []
        try:
            self.all_calc_folders = sorted(
                d for d in os.listdir(CFG["calc_root"])
                if os.path.isdir(os.path.join(CFG["calc_root"], d))
            )
        except Exception:
            self.all_calc_folders = []
        try:
            self.all_label_issued = sorted(
                f for f in os.listdir(CFG["label_issued_root"])
                if not f.startswith("~$") and f.lower().endswith((".xls", ".xlsx"))
            )
        except Exception:
            self.all_label_issued = []
        try:
            self.all_label_forms = sorted(
                d for d in os.listdir(CFG["label_forms_root"])
                if os.path.isdir(os.path.join(CFG["label_forms_root"], d))
            )
        except Exception:
            self.all_label_forms = []

    def _init_mars_defaults(self):
        saved_issued = self.user_settings.get("mars_issued_file", "")
        if saved_issued and saved_issued in self.all_label_issued:
            self.selected_mars_issued = saved_issued
        else:
            self.selected_mars_issued = guess_best_entry("МАРС", self.all_label_issued, {})

        default_mars_folder = CFG.get("mars_default_form_folder", "МАРС новый вариант")
        saved_form = self.user_settings.get("mars_form_folder", "")
        if saved_form and saved_form in self.all_label_forms and "стары" not in saved_form.lower():
            self.selected_mars_form = saved_form
        elif default_mars_folder in self.all_label_forms:
            self.selected_mars_form = default_mars_folder
        else:
            self.selected_mars_form = guess_best_entry(default_mars_folder, self.all_label_forms, {})

    def _build_layout(self):
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_columnconfigure(2, weight=0)
        self.grid_rowconfigure(1, weight=1)

        # === ШАПКА ===
        self.header = ctk.CTkFrame(self, height=60, corner_radius=0, border_width=1)
        self.header.grid(row=0, column=0, columnspan=3, sticky="ew")
        self.header.grid_columnconfigure(1, weight=1)

        brand_frame = ctk.CTkFrame(self.header, fg_color="transparent")
        brand_frame.grid(row=0, column=0, padx=16, pady=8, sticky="w")
        self.logo_badge = ctk.CTkLabel(
            brand_frame, text="ПП", width=40, height=40, corner_radius=12,
            font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
        )
        self.logo_badge.pack(side="left", padx=(0, 12))

        title_box = ctk.CTkFrame(brand_frame, fg_color="transparent")
        title_box.pack(side="left")
        self.company_lbl = ctk.CTkLabel(
            title_box, text=CFG["company_name"], font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold")
        )
        self.company_lbl.pack(anchor="w")
        self.subtitle_lbl = ctk.CTkLabel(
            title_box, text="Автоматическая сборка спецификаций и этикеток (1С + Расчёты)", font=ctk.CTkFont(family="Segoe UI", size=11)
        )
        self.subtitle_lbl.pack(anchor="w")

        right_header = ctk.CTkFrame(self.header, fg_color="transparent")
        right_header.grid(row=0, column=2, padx=16, pady=8, sticky="e")

        self.theme_menu = ctk.CTkOptionMenu(
            right_header, values=list(THEMES.keys()), command=self._on_theme_change,
            width=170, height=34, corner_radius=10, font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
        )
        self.theme_menu.set(self.current_theme_name)
        self.theme_menu.pack(side="left", padx=(0, 10))

        self.user_badge = ctk.CTkFrame(right_header, corner_radius=12, border_width=1)
        self.user_badge.pack(side="left")
        self.user_dot = ctk.CTkLabel(self.user_badge, text="●", font=ctk.CTkFont(size=12))
        self.user_dot.pack(side="left", padx=(12, 6), pady=6)
        self.user_lbl = ctk.CTkLabel(
            self.user_badge, text=CFG["employee_name"], font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold")
        )
        self.user_lbl.pack(side="left", padx=(0, 14), pady=6)

        # === ЛЕВОЕ МЕНЮ ===
        self.left_nav = ctk.CTkFrame(self, width=216, corner_radius=0, border_width=1)
        self.left_nav.grid(row=1, column=0, sticky="ns")
        self.left_nav.grid_propagate(False)

        self.nav_sections_card = ctk.CTkFrame(self.left_nav, corner_radius=12, border_width=1)
        self.nav_sections_card.pack(fill="x", padx=10, pady=(12, 8))

        self.nav_title = ctk.CTkLabel(self.nav_sections_card, text="РАЗДЕЛЫ", font=ctk.CTkFont(size=10, weight="bold"))
        self.nav_title.pack(anchor="w", padx=12, pady=(8, 4))

        self.nav_active_btn = ctk.CTkButton(
            self.nav_sections_card, text="📄  Спецификация", anchor="w", height=36, corner_radius=10,
            font=ctk.CTkFont(size=13, weight="bold"), command=lambda: self._switch_tab("spec"),
        )
        self.nav_active_btn.pack(fill="x", padx=8, pady=3)

        self.nav_labels_btn = ctk.CTkButton(
            self.nav_sections_card, text="🏷️  Этикетки", anchor="w", height=36, corner_radius=10,
            font=ctk.CTkFont(size=13), command=lambda: self._switch_tab("labels"),
        )
        self.nav_labels_btn.pack(fill="x", padx=8, pady=3)

        self.nav_mars_btn = ctk.CTkButton(
            self.nav_sections_card, text="🚀  Этикетки Марс", anchor="w", height=36, corner_radius=10,
            font=ctk.CTkFont(size=13), command=lambda: self._switch_tab("labels_mars"),
        )
        self.nav_mars_btn.pack(fill="x", padx=8, pady=3)

        self.nav_history_btn = ctk.CTkButton(
            self.nav_sections_card, text="🕒  История по дням", anchor="w", height=36, corner_radius=10,
            font=ctk.CTkFont(size=13), command=lambda: self._switch_tab("history"),
        )
        self.nav_history_btn.pack(fill="x", padx=8, pady=(3, 8))

        self.nav_folders_card = ctk.CTkFrame(self.left_nav, corner_radius=12, border_width=1)
        self.nav_folders_card.pack(fill="x", padx=10, pady=(0, 8))

        self.nav_folders_title = ctk.CTkLabel(self.nav_folders_card, text="БЫСТРЫЕ ПАПКИ", font=ctk.CTkFont(size=10, weight="bold"))
        self.nav_folders_title.pack(anchor="w", padx=12, pady=(8, 4))

        self.nav_spec_btn = ctk.CTkButton(
            self.nav_folders_card, text="📁  Папка Спец.", anchor="w", height=30, corner_radius=8, border_width=1,
            font=ctk.CTkFont(size=12), command=self._open_selected_spec_folder,
        )
        self.nav_spec_btn.pack(fill="x", padx=8, pady=2)

        self.nav_calc_btn = ctk.CTkButton(
            self.nav_folders_card, text="📊  Папка Расчёты", anchor="w", height=30, corner_radius=8, border_width=1,
            font=ctk.CTkFont(size=12), command=self._open_selected_calc_folder,
        )
        self.nav_calc_btn.pack(fill="x", padx=8, pady=2)

        self.nav_label_issued_btn = ctk.CTkButton(
            self.nav_folders_card, text="📂  Выданные этикетки", anchor="w", height=30, corner_radius=8, border_width=1,
            font=ctk.CTkFont(size=12), command=self._open_label_issued_root,
        )
        self.nav_label_issued_btn.pack(fill="x", padx=8, pady=2)

        self.nav_label_forms_btn = ctk.CTkButton(
            self.nav_folders_card, text="🗂️  Форма этикеток", anchor="w", height=30, corner_radius=8, border_width=1,
            font=ctk.CTkFont(size=12), command=self._open_selected_label_form_folder,
        )
        self.nav_label_forms_btn.pack(fill="x", padx=8, pady=(2, 8))

        self.nav_reload_btn = ctk.CTkButton(
            self.left_nav, text="🔄  Обновить списки", height=34, corner_radius=10, border_width=1,
            font=ctk.CTkFont(size=12, weight="bold"), command=self._reload_all_folders,
        )
        self.nav_reload_btn.pack(fill="x", padx=10, pady=(2, 6))

        self.status_card = ctk.CTkFrame(self.left_nav, corner_radius=10, border_width=1)
        self.status_card.pack(side="bottom", fill="x", padx=10, pady=10)
        self.status_badge = ctk.CTkLabel(
            self.status_card, text="● Готов к работе", font=ctk.CTkFont(size=11, weight="bold"),
            wraplength=176, justify="left",
        )
        self.status_badge.pack(anchor="w", padx=10, pady=8)

        # === ЦЕНТРАЛЬНАЯ КОЛОНКА 1: «СПЕЦИФИКАЦИЯ» ===
        self.center_container = ctk.CTkFrame(self, fg_color="transparent")
        self.center_container.grid_columnconfigure(0, weight=1)
        self.center_container.grid_rowconfigure(0, weight=1)
        self.center_container.grid_rowconfigure(1, weight=0)

        self.center = ctk.CTkScrollableFrame(self.center_container, corner_radius=0)
        self.center.grid(row=0, column=0, sticky="nsew")

        self.card1 = ctk.CTkFrame(self.center, corner_radius=12, border_width=1)
        self.card1.pack(fill="x", pady=(0, 10))
        self.c1_title = ctk.CTkLabel(self.card1, text="1. ФИРМА, ШАБЛОН И ПАПКА В «РАСЧЕТЫ»", font=ctk.CTkFont(size=12, weight="bold"))
        self.c1_title.pack(anchor="w", padx=14, pady=(10, 4))

        firm_row = ctk.CTkFrame(self.card1, fg_color="transparent")
        firm_row.pack(fill="x", padx=14, pady=(0, 8))
        self.selected_firm_lbl = ctk.CTkLabel(firm_row, text="Выберите фирму в списке справа →", font=ctk.CTkFont(size=16, weight="bold"))
        self.selected_firm_lbl.pack(side="left")
        self.last_file_lbl = ctk.CTkLabel(firm_row, text="Последний файл: —", font=ctk.CTkFont(size=12))
        self.last_file_lbl.pack(side="right")

        self.calc_bar = ctk.CTkFrame(self.card1, corner_radius=10, border_width=1)
        self.calc_bar.pack(fill="x", padx=14, pady=(0, 12))
        self.calc_bar_left = ctk.CTkFrame(self.calc_bar, fg_color="transparent")
        self.calc_bar_left.pack(side="left", fill="x", expand=True, padx=12, pady=6)
        self.calc_title_lbl = ctk.CTkLabel(self.calc_bar_left, text="Папка в «РАСЧЕТЫ»:", font=ctk.CTkFont(size=11))
        self.calc_title_lbl.pack(anchor="w")
        self.calc_selected_lbl = ctk.CTkLabel(self.calc_bar_left, text="(не выбрана)", font=ctk.CTkFont(size=13, weight="bold"))
        self.calc_selected_lbl.pack(anchor="w")

        self.calc_toggle_btn = ctk.CTkButton(
            self.calc_bar, text="🔍 Изменить папку", width=150, height=32, corner_radius=8,
            border_width=1, font=ctk.CTkFont(size=12, weight="bold"), command=self._toggle_calc_picker,
        )
        self.calc_toggle_btn.pack(side="right", padx=10, pady=6)

        self.calc_picker_frame = ctk.CTkFrame(self.card1, fg_color="transparent")
        self.calc_search_var = ctk.StringVar()
        self.calc_search_var.trace_add("write", lambda *_: self._render_calc_list(self.calc_search_var.get()))
        self.calc_search_entry = ctk.CTkEntry(
            self.calc_picker_frame, textvariable=self.calc_search_var,
            placeholder_text="🔍 Введите название папки в «РАСЧЕТЫ» (по-русски или латиницей)...", height=32,
        )
        self.calc_search_entry.pack(fill="x", padx=14, pady=(0, 6))
        self.calc_scroll = ctk.CTkScrollableFrame(self.calc_picker_frame, height=105, corner_radius=8, border_width=1)
        self.calc_scroll.pack(fill="x", padx=14, pady=(0, 12))

        self.card2 = ctk.CTkFrame(self.center, corner_radius=12, border_width=1)
        self.card2.pack(fill="x", pady=(0, 10))
        self.c2_title = ctk.CTkLabel(self.card2, text="2. ПАРАМЕТРЫ СПЕЦИФИКАЦИИ И СЧЁТА 1С", font=ctk.CTkFont(size=12, weight="bold"))
        self.c2_title.pack(anchor="w", padx=14, pady=(10, 8))

        grid2 = ctk.CTkFrame(self.card2, fg_color="transparent")
        grid2.pack(fill="x", padx=14, pady=(0, 10))
        grid2.grid_columnconfigure(0, weight=1)
        grid2.grid_columnconfigure(1, weight=1)

        self.lbl_spec_num = ctk.CTkLabel(grid2, text="Новый № спецификации:", font=ctk.CTkFont(size=12))
        self.lbl_spec_num.grid(row=0, column=0, sticky="w", padx=(0, 8), pady=(0, 4))
        self.spec_num_var = ctk.StringVar()
        self.spec_entry = ctk.CTkEntry(grid2, textvariable=self.spec_num_var, height=36, font=ctk.CTkFont(size=14, weight="bold"))
        self.spec_entry.grid(row=1, column=0, sticky="ew", padx=(0, 8))

        self.lbl_inv_num = ctk.CTkLabel(grid2, text="Номер счёта в 1С (дата и названия — из счёта):", font=ctk.CTkFont(size=12))
        self.lbl_inv_num.grid(row=0, column=1, sticky="w", padx=(8, 0), pady=(0, 4))
        self.inv_var = ctk.StringVar()
        self.inv_entry = ctk.CTkEntry(grid2, textvariable=self.inv_var, placeholder_text="320", height=36, font=ctk.CTkFont(size=14, weight="bold"))
        self.inv_entry.grid(row=1, column=1, sticky="ew", padx=(8, 0))

        self.open_form_btn = ctk.CTkButton(
            self.card2, height=44, corner_radius=10, border_width=2,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            command=self._toggle_open_form_mode,
        )
        self.open_form_btn.pack(fill="x", padx=14, pady=(0, 12))

        self.card3 = ctk.CTkFrame(self.center, corner_radius=12, border_width=1)
        self.card3.pack(fill="both", expand=True, pady=(0, 4))

        log_hdr = ctk.CTkFrame(self.card3, fg_color="transparent")
        log_hdr.pack(fill="x", padx=14, pady=(10, 4))
        self.c3_title = ctk.CTkLabel(log_hdr, text="3. ХОД ВЫПОЛНЕНИЯ", font=ctk.CTkFont(size=12, weight="bold"))
        self.c3_title.pack(side="left")

        self.copy_log_btn = ctk.CTkButton(
            log_hdr, text="📋 Копировать лог", width=135, height=26, corner_radius=6,
            border_width=1, font=ctk.CTkFont(size=11, weight="bold"), command=self._copy_log_to_clipboard,
        )
        self.copy_log_btn.pack(side="right")

        self.log_box = ctk.CTkTextbox(self.card3, height=95, border_width=1, font=ctk.CTkFont(family="Consolas", size=12))
        self.log_box.pack(fill="both", expand=True, padx=14, pady=(0, 12))
        self.log_box.bind("<Control-c>", lambda e: self._copy_log_selection_or_all())
        self.log_box.bind("<Key>", lambda e: "break" if not (e.state & 0x4 and e.keysym.lower() in ("c", "a")) else None)
        self._append_log("Готово. Выберите фирму справа — папка в «РАСЧЕТЫ» подберётся автоматически.")

        btn_row = ctk.CTkFrame(self.center_container, fg_color="transparent")
        btn_row.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        btn_row.grid_columnconfigure(0, weight=3)
        btn_row.grid_columnconfigure(1, weight=1)

        self.build_btn = ctk.CTkButton(
            btn_row, text="СОБРАТЬ СПЕЦИФИКАЦИЮ И ОТКРЫТЬ EXCEL", height=46, corner_radius=10,
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            command=lambda: self._on_start_build(from_clipboard_only=False),
        )
        self.build_btn.grid(row=0, column=0, sticky="ew", padx=(0, 8))

        self.clip_btn = ctk.CTkButton(
            btn_row, text="📋 Вставить из буфера", height=46, corner_radius=10, border_width=1,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=lambda: self._on_start_build(from_clipboard_only=True),
        )
        self.clip_btn.grid(row=0, column=1, sticky="ew")

        # === ЦЕНТРАЛЬНАЯ КОЛОНКА 2: «ЭТИКЕТКИ» (WORD) ===
        self.labels_container = ctk.CTkFrame(self, fg_color="transparent")
        self.labels_container.grid_columnconfigure(0, weight=1)
        self.labels_container.grid_rowconfigure(0, weight=1)
        self.labels_container.grid_rowconfigure(1, weight=0)

        self.labels_scroll = ctk.CTkScrollableFrame(self.labels_container, corner_radius=0)
        self.labels_scroll.grid(row=0, column=0, sticky="nsew")

        self.lcard1 = ctk.CTkFrame(self.labels_scroll, corner_radius=12, border_width=1)
        self.lcard1.pack(fill="x", pady=(0, 10))
        self.lc1_title = ctk.CTkLabel(self.lcard1, text="1. ФИРМА, РЕЕСТР «ВЫДАННЫЕ ЭТИКЕТКИ» И ШАБЛОНЫ", font=ctk.CTkFont(size=12, weight="bold"))
        self.lc1_title.pack(anchor="w", padx=14, pady=(10, 4))

        lfirm_row = ctk.CTkFrame(self.lcard1, fg_color="transparent")
        lfirm_row.pack(fill="x", padx=14, pady=(0, 8))
        self.lbl_firm_title = ctk.CTkLabel(lfirm_row, text="Выберите фирму в списке справа →", font=ctk.CTkFont(size=16, weight="bold"))
        self.lbl_firm_title.pack(side="left")
        self.lbl_last_party_lbl = ctk.CTkLabel(lfirm_row, text="Последняя партия: —", font=ctk.CTkFont(size=12))
        self.lbl_last_party_lbl.pack(side="right")

        lpick_grid = ctk.CTkFrame(self.lcard1, fg_color="transparent")
        lpick_grid.pack(fill="x", padx=14, pady=(0, 12))
        lpick_grid.grid_columnconfigure(0, weight=1)
        lpick_grid.grid_columnconfigure(1, weight=0)

        self.lbl_issued_caption = ctk.CTkLabel(lpick_grid, text="Файл реестра (Выданные этикетки):", font=ctk.CTkFont(size=11))
        self.lbl_issued_caption.grid(row=0, column=0, sticky="w", pady=(0, 2))

        self.lbl_issued_var = ctk.StringVar(value="(не выбрана)")
        self.lbl_issued_menu = ctk.CTkComboBox(
            lpick_grid, values=["(не выбрана)"] + self.all_label_issued, variable=self.lbl_issued_var,
            height=34, font=ctk.CTkFont(size=12, weight="bold"), command=self._on_label_issued_change,
        )
        self.lbl_issued_menu.grid(row=1, column=0, sticky="ew", padx=(0, 8), pady=(0, 8))

        self.lbl_open_issued_btn = ctk.CTkButton(
            lpick_grid, text="📂 Открыть", width=105, height=34, corner_radius=8, border_width=1,
            font=ctk.CTkFont(size=12), command=self._open_selected_label_issued,
        )
        self.lbl_open_issued_btn.grid(row=1, column=1, pady=(0, 8))

        self.lbl_form_caption = ctk.CTkLabel(lpick_grid, text="Папка шаблонов Word (Форма этикеток):", font=ctk.CTkFont(size=11))
        self.lbl_form_caption.grid(row=2, column=0, sticky="w", pady=(0, 2))

        self.lbl_form_var = ctk.StringVar(value="(не выбрана)")
        self.lbl_form_menu = ctk.CTkComboBox(
            lpick_grid, values=["(не выбрана)"] + self.all_label_forms, variable=self.lbl_form_var,
            height=34, font=ctk.CTkFont(size=12, weight="bold"), command=self._on_label_form_change,
        )
        self.lbl_form_menu.grid(row=3, column=0, sticky="ew", padx=(0, 8))

        self.lbl_open_form_btn = ctk.CTkButton(
            lpick_grid, text="📁 Папка", width=105, height=34, corner_radius=8, border_width=1,
            font=ctk.CTkFont(size=12), command=self._open_selected_label_form_folder,
        )
        self.lbl_open_form_btn.grid(row=3, column=1)

        self.lcard2 = ctk.CTkFrame(self.labels_scroll, corner_radius=12, border_width=1)
        self.lcard2.pack(fill="x", pady=(0, 10))
        self.lc2_title = ctk.CTkLabel(self.lcard2, text="2. СЧЁТ В 1С И ДАТА ИЗГОТОВЛЕНИЯ ЭТИКЕТОК", font=ctk.CTkFont(size=12, weight="bold"))
        self.lc2_title.pack(anchor="w", padx=14, pady=(10, 6))

        linv_grid = ctk.CTkFrame(self.lcard2, fg_color="transparent")
        linv_grid.pack(fill="x", padx=14, pady=(0, 10))
        linv_grid.grid_columnconfigure(0, weight=2)
        linv_grid.grid_columnconfigure(1, weight=0)
        linv_grid.grid_columnconfigure(2, weight=0)

        self.lbl_inv_caption = ctk.CTkLabel(linv_grid, text="Номер счёта в 1С:", font=ctk.CTkFont(size=12))
        self.lbl_inv_caption.grid(row=0, column=0, sticky="w", padx=(0, 10), pady=(0, 4))

        self.lbl_mfg_caption = ctk.CTkLabel(linv_grid, text="Месяц и год изготовления:", font=ctk.CTkFont(size=12))
        self.lbl_mfg_caption.grid(row=0, column=1, columnspan=2, sticky="w", pady=(0, 4))

        self.lbl_inv_var = ctk.StringVar()
        self.lbl_inv_entry = ctk.CTkEntry(
            linv_grid, textvariable=self.lbl_inv_var, placeholder_text="например, 711", height=36,
            font=ctk.CTkFont(size=14, weight="bold"),
        )
        self.lbl_inv_entry.grid(row=1, column=0, sticky="ew", padx=(0, 10))

        self.lbl_month_menu = ctk.CTkOptionMenu(
            linv_grid, values=MONTHS_RU_NOM[1:], variable=self.mfg_month_var,
            width=135, height=36, corner_radius=8, font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.lbl_month_menu.grid(row=1, column=1, padx=(0, 6))

        self.lbl_year_menu = ctk.CTkOptionMenu(
            linv_grid, values=self.year_options, variable=self.mfg_year_var,
            width=88, height=36, corner_radius=8, font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.lbl_year_menu.grid(row=1, column=2)

        self.lbl_open_form_toggle = ctk.CTkButton(
            self.lcard2, height=44, corner_radius=10, border_width=2,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            command=self._toggle_lbl_open_form_mode,
        )
        self.lbl_open_form_toggle.pack(fill="x", padx=14, pady=(0, 12))

        self.lcard3 = ctk.CTkFrame(self.labels_scroll, corner_radius=12, border_width=1)
        self.lcard3.pack(fill="both", expand=True, pady=(0, 4))

        llog_hdr = ctk.CTkFrame(self.lcard3, fg_color="transparent")
        llog_hdr.pack(fill="x", padx=14, pady=(10, 4))
        self.lc3_title = ctk.CTkLabel(llog_hdr, text="3. ХОД ВЫПОЛНЕНИЯ (ЭТИКЕТКИ)", font=ctk.CTkFont(size=12, weight="bold"))
        self.lc3_title.pack(side="left")

        self.lbl_log_box = ctk.CTkTextbox(self.lcard3, height=90, border_width=1, font=ctk.CTkFont(family="Consolas", size=12))
        self.lbl_log_box.pack(fill="both", expand=True, padx=14, pady=(0, 12))
        self._append_label_log("Выберите фирму справа и введите № счёта 1С.")

        lbtn_row = ctk.CTkFrame(self.labels_container, fg_color="transparent")
        lbtn_row.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        lbtn_row.grid_columnconfigure(0, weight=3)
        lbtn_row.grid_columnconfigure(1, weight=1)
        lbtn_row.grid_columnconfigure(2, weight=1)

        self.lbl_build_btn = ctk.CTkButton(
            lbtn_row, text="СОБРАТЬ ЭТИКЕТКИ И ЗАПИСАТЬ В РЕЕСТР", height=46, corner_radius=10,
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            command=lambda: self._on_start_labels_build(from_clipboard_only=False),
        )
        self.lbl_build_btn.grid(row=0, column=0, sticky="ew", padx=(0, 8))

        self.lbl_print_btn = ctk.CTkButton(
            lbtn_row, text="🖨️ Печать", height=46, corner_radius=10, border_width=2,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            command=self._open_labels_print_dialog,
        )
        self.lbl_print_btn.grid(row=0, column=1, sticky="ew", padx=(0, 8))

        self.lbl_clip_btn = ctk.CTkButton(
            lbtn_row, text="📋 Из буфера", height=46, corner_radius=10, border_width=1,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=lambda: self._on_start_labels_build(from_clipboard_only=True),
        )
        self.lbl_clip_btn.grid(row=0, column=2, sticky="ew")

        # === ЦЕНТРАЛЬНАЯ КОЛОНКА 3: «ЭТИКЕТКИ МАРС» (EXCEL ПСИ + ЭТИКЕТКА) ===
        self.mars_container = ctk.CTkFrame(self, fg_color="transparent")
        self.mars_container.grid_columnconfigure(0, weight=1)
        self.mars_container.grid_rowconfigure(0, weight=1)
        self.mars_container.grid_rowconfigure(1, weight=0)

        self.mars_scroll = ctk.CTkScrollableFrame(self.mars_container, corner_radius=0)
        self.mars_scroll.grid(row=0, column=0, sticky="nsew")

        self.mcard1 = ctk.CTkFrame(self.mars_scroll, corner_radius=12, border_width=1)
        self.mcard1.pack(fill="x", pady=(0, 10))
        self.mc1_title = ctk.CTkLabel(self.mcard1, text="1. ЭТИКЕТКИ МАРС — РЕЕСТР И ШАБЛОН EXCEL (ПСИ + ЭТИКЕТКА)", font=ctk.CTkFont(size=12, weight="bold"))
        self.mc1_title.pack(anchor="w", padx=14, pady=(10, 4))

        mfirm_row = ctk.CTkFrame(self.mcard1, fg_color="transparent")
        mfirm_row.pack(fill="x", padx=14, pady=(0, 8))
        self.mars_firm_title = ctk.CTkLabel(mfirm_row, text="МОКБ «МАРС»", font=ctk.CTkFont(size=16, weight="bold"))
        self.mars_firm_title.pack(side="left")
        self.mars_last_party_lbl = ctk.CTkLabel(mfirm_row, text="Последняя партия: —", font=ctk.CTkFont(size=12))
        self.mars_last_party_lbl.pack(side="right")

        mpick_grid = ctk.CTkFrame(self.mcard1, fg_color="transparent")
        mpick_grid.pack(fill="x", padx=14, pady=(0, 12))
        mpick_grid.grid_columnconfigure(0, weight=1)
        mpick_grid.grid_columnconfigure(1, weight=0)

        self.mars_issued_caption = ctk.CTkLabel(mpick_grid, text="Файл реестра Марс (Выданные этикетки):", font=ctk.CTkFont(size=11))
        self.mars_issued_caption.grid(row=0, column=0, sticky="w", pady=(0, 2))

        self.mars_issued_var = ctk.StringVar(value=self.selected_mars_issued)
        self.mars_issued_menu = ctk.CTkComboBox(
            mpick_grid, values=["(не выбрана)"] + self.all_label_issued, variable=self.mars_issued_var,
            height=34, font=ctk.CTkFont(size=12, weight="bold"), command=self._on_mars_issued_change,
        )
        self.mars_issued_menu.grid(row=1, column=0, sticky="ew", padx=(0, 8), pady=(0, 8))

        self.mars_open_issued_btn = ctk.CTkButton(
            mpick_grid, text="📂 Открыть", width=105, height=34, corner_radius=8, border_width=1,
            font=ctk.CTkFont(size=12), command=self._open_selected_mars_issued,
        )
        self.mars_open_issued_btn.grid(row=1, column=1, pady=(0, 8))

        self.mars_form_caption = ctk.CTkLabel(mpick_grid, text="Папка шаблонов Excel Марс (Форма этикеток):", font=ctk.CTkFont(size=11))
        self.mars_form_caption.grid(row=2, column=0, sticky="w", pady=(0, 2))

        self.mars_form_var = ctk.StringVar(value=self.selected_mars_form)
        self.mars_form_menu = ctk.CTkComboBox(
            mpick_grid, values=["(не выбрана)"] + self.all_label_forms, variable=self.mars_form_var,
            height=34, font=ctk.CTkFont(size=12, weight="bold"), command=self._on_mars_form_change,
        )
        self.mars_form_menu.grid(row=3, column=0, sticky="ew", padx=(0, 8))

        self.mars_open_form_btn = ctk.CTkButton(
            mpick_grid, text="📁 Папка", width=105, height=34, corner_radius=8, border_width=1,
            font=ctk.CTkFont(size=12), command=self._open_selected_mars_form_folder,
        )
        self.mars_open_form_btn.grid(row=3, column=1)

        self.mcard2 = ctk.CTkFrame(self.mars_scroll, corner_radius=12, border_width=1)
        self.mcard2.pack(fill="x", pady=(0, 10))
        self.mc2_title = ctk.CTkLabel(self.mcard2, text="2. СЧЁТ В 1С И ДАТА ИЗГОТОВЛЕНИЯ (МАРС)", font=ctk.CTkFont(size=12, weight="bold"))
        self.mc2_title.pack(anchor="w", padx=14, pady=(10, 6))

        minv_grid = ctk.CTkFrame(self.mcard2, fg_color="transparent")
        minv_grid.pack(fill="x", padx=14, pady=(0, 10))
        minv_grid.grid_columnconfigure(0, weight=2)
        minv_grid.grid_columnconfigure(1, weight=0)
        minv_grid.grid_columnconfigure(2, weight=0)

        self.mars_inv_caption = ctk.CTkLabel(minv_grid, text="Номер счёта в 1С:", font=ctk.CTkFont(size=12))
        self.mars_inv_caption.grid(row=0, column=0, sticky="w", padx=(0, 10), pady=(0, 4))

        self.mars_mfg_caption = ctk.CTkLabel(minv_grid, text="Месяц и год изготовления (P12):", font=ctk.CTkFont(size=12))
        self.mars_mfg_caption.grid(row=0, column=1, columnspan=2, sticky="w", pady=(0, 4))

        self.mars_inv_var = ctk.StringVar()
        self.mars_inv_entry = ctk.CTkEntry(
            minv_grid, textvariable=self.mars_inv_var, placeholder_text="например, 612", height=36,
            font=ctk.CTkFont(size=14, weight="bold"),
        )
        self.mars_inv_entry.grid(row=1, column=0, sticky="ew", padx=(0, 10))

        self.mars_month_menu = ctk.CTkOptionMenu(
            minv_grid, values=MONTHS_RU_NOM[1:], variable=self.mfg_month_var,
            width=135, height=36, corner_radius=8, font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.mars_month_menu.grid(row=1, column=1, padx=(0, 6))

        self.mars_year_menu = ctk.CTkOptionMenu(
            minv_grid, values=self.year_options, variable=self.mfg_year_var,
            width=88, height=36, corner_radius=8, font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.mars_year_menu.grid(row=1, column=2)

        self.mars_open_form_toggle = ctk.CTkButton(
            self.mcard2, height=44, corner_radius=10, border_width=2,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            command=self._toggle_mars_open_form_mode,
        )
        self.mars_open_form_toggle.pack(fill="x", padx=14, pady=(0, 12))

        self.mcard3 = ctk.CTkFrame(self.mars_scroll, corner_radius=12, border_width=1)
        self.mcard3.pack(fill="both", expand=True, pady=(0, 4))

        mlog_hdr = ctk.CTkFrame(self.mcard3, fg_color="transparent")
        mlog_hdr.pack(fill="x", padx=14, pady=(10, 4))
        self.mc3_title = ctk.CTkLabel(mlog_hdr, text="3. ХОД ВЫПОЛНЕНИЯ (ЭТИКЕТКИ МАРС)", font=ctk.CTkFont(size=12, weight="bold"))
        self.mc3_title.pack(side="left")

        self.mars_log_box = ctk.CTkTextbox(self.mcard3, height=90, border_width=1, font=ctk.CTkFont(family="Consolas", size=12))
        self.mars_log_box.pack(fill="both", expand=True, padx=14, pady=(0, 12))
        self._append_mars_log("Готово. Введите № счёта 1С для МОКБ «МАРС» и нажмите кнопку ниже.")

        mbtn_row = ctk.CTkFrame(self.mars_container, fg_color="transparent")
        mbtn_row.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        mbtn_row.grid_columnconfigure(0, weight=3)
        mbtn_row.grid_columnconfigure(1, weight=1)
        mbtn_row.grid_columnconfigure(2, weight=1)

        self.mars_build_btn = ctk.CTkButton(
            mbtn_row, text="СОБРАТЬ ЭТИКЕТКИ МАРС И ЗАПИСАТЬ В РЕЕСТР", height=46, corner_radius=10,
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            command=lambda: self._on_start_mars_build(from_clipboard_only=False),
        )
        self.mars_build_btn.grid(row=0, column=0, sticky="ew", padx=(0, 8))

        self.mars_print_btn = ctk.CTkButton(
            mbtn_row, text="🖨️ Печать", height=46, corner_radius=10, border_width=2,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            command=self._open_mars_print_dialog,
        )
        self.mars_print_btn.grid(row=0, column=1, sticky="ew", padx=(0, 8))

        self.mars_clip_btn = ctk.CTkButton(
            mbtn_row, text="📋 Из буфера", height=46, corner_radius=10, border_width=1,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=lambda: self._on_start_mars_build(from_clipboard_only=True),
        )
        self.mars_clip_btn.grid(row=0, column=2, sticky="ew")

        # === ЦЕНТРАЛЬНАЯ КОЛОНКА 4: «ИСТОРИЯ ПО ДНЯМ» ===
        self.history_container = ctk.CTkFrame(self, fg_color="transparent")
        self.history_container.grid_columnconfigure(0, weight=1)
        self.history_container.grid_rowconfigure(1, weight=1)

        self.hist_top_card = ctk.CTkFrame(self.history_container, corner_radius=12, border_width=1)
        self.hist_top_card.grid(row=0, column=0, sticky="ew", pady=(0, 10))

        hist_row1 = ctk.CTkFrame(self.hist_top_card, fg_color="transparent")
        hist_row1.pack(fill="x", padx=14, pady=(10, 6))

        self.hist_title_lbl = ctk.CTkLabel(
            hist_row1, text="ИСТОРИЯ СБОРКИ ПО ДНЯМ", font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.hist_title_lbl.pack(side="left")

        self.hist_clear_btn = ctk.CTkButton(
            hist_row1, text="🗑️ Очистить", width=105, height=30, corner_radius=8,
            fg_color="#7f1d1d", hover_color="#991b1b", text_color="#fef2f2",
            font=ctk.CTkFont(size=12, weight="bold"), command=self._clear_history,
        )
        self.hist_clear_btn.pack(side="right", padx=(8, 0))

        self.hist_day_var = ctk.StringVar(value="Все дни")
        self.hist_day_menu = ctk.CTkOptionMenu(
            hist_row1, values=["Все дни"], variable=self.hist_day_var,
            command=lambda _: self._render_history(), width=145, height=30, corner_radius=8,
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        self.hist_day_menu.pack(side="right")

        self.hist_count_lbl = ctk.CTkLabel(hist_row1, text="", font=ctk.CTkFont(size=12))
        self.hist_count_lbl.pack(side="right", padx=(0, 10))

        hist_row2 = ctk.CTkFrame(self.hist_top_card, fg_color="transparent")
        hist_row2.pack(fill="x", padx=14, pady=(0, 10))

        self.hist_kind_var = ctk.StringVar(value="📄 Спецификации")
        self.hist_kind_seg = ctk.CTkSegmentedButton(
            hist_row2,
            values=["📄 Спецификации", "🏷️ Этикетки", "🚀 Этикетки Марс", "Все"],
            variable=self.hist_kind_var,
            command=self._on_history_kind_change,
            height=34,
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        self.hist_kind_seg.pack(fill="x")

        self.hist_scroll = ctk.CTkScrollableFrame(self.history_container, corner_radius=12, border_width=1)
        self.hist_scroll.grid(row=1, column=0, sticky="nsew")

        # === ПРАВАЯ ПАНЕЛЬ (ДИНАМИЧЕСКИЙ СПРАВОЧНИК ФИРМ) ===
        self.right_panel = ctk.CTkFrame(self, width=306, corner_radius=0, border_width=1)
        self.right_panel.grid(row=1, column=2, sticky="ns")
        self.right_panel.grid_propagate(False)

        self.firms_top_card = ctk.CTkFrame(self.right_panel, corner_radius=12, border_width=1)
        self.firms_top_card.pack(fill="x", padx=10, pady=(12, 8))

        firms_hdr_row = ctk.CTkFrame(self.firms_top_card, fg_color="transparent")
        firms_hdr_row.pack(fill="x", padx=12, pady=(10, 6))

        self.firms_header_lbl = ctk.CTkLabel(
            firms_hdr_row, text="🏢  Справочник фирм", font=ctk.CTkFont(size=13, weight="bold")
        )
        self.firms_header_lbl.pack(side="left")

        self.firms_count_badge = ctk.CTkLabel(
            firms_hdr_row, text=str(len(self.all_clients)), width=38, height=22, corner_radius=10,
            font=ctk.CTkFont(size=11, weight="bold"),
        )
        self.firms_count_badge.pack(side="right")

        search_row = ctk.CTkFrame(self.firms_top_card, fg_color="transparent")
        search_row.pack(fill="x", padx=10, pady=(0, 10))
        search_row.grid_columnconfigure(0, weight=1)

        self.search_var = ctk.StringVar()
        self.search_var.trace_add("write", lambda *_: self._render_client_list(self.search_var.get()))
        self.search_entry = ctk.CTkEntry(
            search_row, textvariable=self.search_var, placeholder_text="🔍 Поиск фирмы...",
            height=34, corner_radius=10,
        )
        self.search_entry.grid(row=0, column=0, sticky="ew", padx=(0, 6))

        self.search_clear_btn = ctk.CTkButton(
            search_row, text="✕", width=34, height=34, corner_radius=10, border_width=1,
            font=ctk.CTkFont(size=12, weight="bold"), command=lambda: self.search_var.set(""),
        )
        self.search_clear_btn.grid(row=0, column=1)

        self.clients_scroll = ctk.CTkScrollableFrame(self.right_panel, corner_radius=12, border_width=1)
        self.clients_scroll.pack(fill="both", expand=True, padx=10, pady=(0, 10))

    # =========================================================================
    # ОКНА ПЕЧАТИ (С ВКЛАДОК И ИЗ ИСТОРИИ)
    # =========================================================================
    def _open_labels_print_dialog(self):
        files = [fp for fp in self.last_label_docs if fp and os.path.isfile(fp)]
        if not files:
            messagebox.showinfo(
                "Печать этикеток",
                "Сначала соберите этикетки — сразу после сборки здесь появится список всех созданных файлов для печати.",
            )
            return
        LabelPrintDialog(self, files, mode="word", title_text="Печать этикеток (Word)")

    def _open_mars_print_dialog(self):
        files = [fp for fp in self.last_mars_files if fp and os.path.isfile(fp)]
        if not files:
            messagebox.showinfo(
                "Печать этикеток Марс",
                "Сначала соберите этикетки Марс — после этого можно внести P11/P13, сохранить и нажать «Печать».",
            )
            return
        LabelPrintDialog(self, files, mode="excel", title_text="Печать этикеток Марс (Excel)")

    def _open_history_print_dialog(self, entry: dict):
        k = entry.get("kind", "spec")
        saved = entry.get("files") or []
        valid = [fp for fp in saved if fp and os.path.isfile(fp)]
        if not valid:
            messagebox.showinfo(
                "Печать из истории",
                "Для этой старой записи список отдельных этикеток ещё не сохранялся.\n"
                "Начиная с новых сборок все этикетки сохраняются в истории и печатаются отсюда в один клик.",
            )
            return
        mode = "excel" if k == "label_mars" else "word"
        client = entry.get("client", "")
        inv_n = entry.get("invoice_num", "")
        title = f"Печать из истории: {client} (сч.{inv_n})"
        LabelPrintDialog(self, valid, mode=mode, title_text=title)

    # =========================================================================
    # НАВИГАЦИЯ И ПЕРЕКЛЮЧЕНИЕ ВКЛАДОК
    # =========================================================================
    def _switch_tab(self, tab_name: str):
        self.active_tab = tab_name
        t = self.t
        for cont in (self.center_container, self.labels_container, self.mars_container, self.history_container):
            cont.grid_forget()

        nav_items = [
            ("spec", self.nav_active_btn, "📄  Спецификация"),
            ("labels", self.nav_labels_btn, "🏷️  Этикетки"),
            ("labels_mars", self.nav_mars_btn, "🚀  Этикетки Марс"),
            ("history", self.nav_history_btn, "🕒  История по дням"),
        ]
        neon = t.get("neon_border", t["accent"])
        for key, btn, base_text in nav_items:
            if key == tab_name:
                btn.configure(
                    text=f"▸ {base_text}",
                    fg_color=t["sel_bg"],
                    border_width=2,
                    border_color=neon,
                    text_color=neon,
                    font=ctk.CTkFont(size=13, weight="bold"),
                )
            else:
                btn.configure(
                    text=base_text,
                    fg_color="transparent",
                    border_width=0,
                    text_color=t["text_main"],
                    font=ctk.CTkFont(size=13),
                )

        if tab_name == "spec":
            self.center_container.grid(row=1, column=1, sticky="nsew", padx=12, pady=10)
        elif tab_name == "labels":
            self.labels_container.grid(row=1, column=1, sticky="nsew", padx=12, pady=10)
        elif tab_name == "labels_mars":
            self.mars_container.grid(row=1, column=1, sticky="nsew", padx=12, pady=10)
            self._update_mars_party_preview()
        else:
            self.history_container.grid(row=1, column=1, sticky="nsew", padx=12, pady=10)
            self._refresh_history_days()
            self._render_history()

        self._render_client_list(self.search_var.get())

    def _on_label_issued_change(self, choice: str):
        self.selected_label_issued = choice
        owner = self.selected_label_client or self.selected_client
        if owner and choice != "(не выбрана)":
            self.label_issued_mapping[owner] = choice
            self.user_settings["label_issued_mapping"] = self.label_issued_mapping
            save_user_settings(self.user_settings)
        self._update_label_party_preview()

    def _on_label_form_change(self, choice: str):
        self.selected_label_form = choice
        owner = self.selected_label_client or self.selected_client
        if owner and choice != "(не выбрана)":
            self.label_forms_mapping[owner] = choice
            self.user_settings["label_forms_mapping"] = self.label_forms_mapping
            save_user_settings(self.user_settings)

    def _on_mars_issued_change(self, choice: str):
        self.selected_mars_issued = choice
        if choice != "(не выбрана)":
            self.user_settings["mars_issued_file"] = choice
            save_user_settings(self.user_settings)
        self._update_mars_party_preview()

    def _on_mars_form_change(self, choice: str):
        self.selected_mars_form = choice
        if choice != "(не выбрана)":
            self.user_settings["mars_form_folder"] = choice
            save_user_settings(self.user_settings)

    def _update_label_party_preview(self):
        if self.selected_label_issued and self.selected_label_issued != "(не выбрана)":
            fp = os.path.join(CFG["label_issued_root"], self.selected_label_issued)
            last_p = peek_last_party_number(fp)
            if last_p > 0:
                self.lbl_last_party_lbl.configure(text=f"Последняя партия: № {last_p} → след. {last_p + 1}")
                return
        self.lbl_last_party_lbl.configure(text="Последняя партия: —")

    def _update_mars_party_preview(self):
        if self.selected_mars_issued and self.selected_mars_issued != "(не выбрана)":
            fp = os.path.join(CFG["label_issued_root"], self.selected_mars_issued)
            last_p = peek_last_party_number(fp)
            if last_p > 0:
                self.mars_last_party_lbl.configure(text=f"Последняя партия: № {last_p} → след. {last_p + 1}")
                return
        self.mars_last_party_lbl.configure(text="Последняя партия: —")

    def _open_label_issued_root(self):
        if os.path.isdir(CFG["label_issued_root"]):
            os.startfile(CFG["label_issued_root"])

    def _open_selected_label_issued(self):
        if self.selected_label_issued and self.selected_label_issued != "(не выбрана)":
            fp = os.path.join(CFG["label_issued_root"], self.selected_label_issued)
            if os.path.isfile(fp):
                os.startfile(fp)
                return
        if os.path.isdir(CFG["label_issued_root"]):
            os.startfile(CFG["label_issued_root"])

    def _open_selected_label_form_folder(self):
        if self.selected_label_form and self.selected_label_form != "(не выбрана)":
            fp = os.path.join(CFG["label_forms_root"], self.selected_label_form)
            if os.path.isdir(fp):
                os.startfile(fp)
                return
        if os.path.isdir(CFG["label_forms_root"]):
            os.startfile(CFG["label_forms_root"])

    def _open_selected_mars_issued(self):
        if self.selected_mars_issued and self.selected_mars_issued != "(не выбрана)":
            fp = os.path.join(CFG["label_issued_root"], self.selected_mars_issued)
            if os.path.isfile(fp):
                os.startfile(fp)
                return
        if os.path.isdir(CFG["label_issued_root"]):
            os.startfile(CFG["label_issued_root"])

    def _open_selected_mars_form_folder(self):
        if self.selected_mars_form and self.selected_mars_form != "(не выбрана)":
            fp = os.path.join(CFG["label_forms_root"], self.selected_mars_form)
            if os.path.isdir(fp):
                os.startfile(fp)
                return
        if os.path.isdir(CFG["label_forms_root"]):
            os.startfile(CFG["label_forms_root"])

    def _history_entry_matches_kind(self, entry: dict) -> bool:
        sel_kind = self.hist_kind_var.get()
        k = entry.get("kind", "spec")
        if sel_kind == "📄 Спецификации":
            return k == "spec"
        if sel_kind == "🏷️ Этикетки":
            return k == "label"
        if sel_kind == "🚀 Этикетки Марс":
            return k == "label_mars"
        return True

    def _get_filtered_history(self, ignore_day: bool = False) -> list:
        hist = load_history()
        by_kind = [h for h in hist if self._history_entry_matches_kind(h)]
        if ignore_day:
            return by_kind
        sel_day = self.hist_day_var.get()
        return by_kind if sel_day == "Все дни" else [h for h in by_kind if h.get("date") == sel_day]

    def _on_history_kind_change(self, _=None):
        self._refresh_history_days()
        self._render_history()

    def _refresh_history_days(self):
        items = self._get_filtered_history(ignore_day=True)
        days = []
        for item in items:
            d = item.get("date", "")
            if d and d not in days:
                days.append(d)
        options = ["Все дни"] + days
        self.hist_day_menu.configure(values=options)
        if self.hist_day_var.get() not in options:
            self.hist_day_var.set("Все дни")

    def _clear_history(self):
        to_delete = self._get_filtered_history(ignore_day=False)
        if not to_delete:
            messagebox.showinfo("История", "Нет записей для очистки по выбранному фильтру.")
            return

        kind_txt = self.hist_kind_var.get()
        day_txt = self.hist_day_var.get()
        ok = messagebox.askyesno(
            "Очистка истории",
            f"Удалить записи из истории?\n\n"
            f"Раздел: {kind_txt}\n"
            f"Период: {day_txt}\n"
            f"Записей к удалению: {len(to_delete)}\n\n"
            f"Сами файлы Excel и Word на диске останутся нетронутыми.",
        )
        if not ok:
            return

        all_hist = load_history()
        sel_day = self.hist_day_var.get()
        remaining = []
        for entry in all_hist:
            match_kind = self._history_entry_matches_kind(entry)
            match_day = (sel_day == "Все дни") or (entry.get("date") == sel_day)
            if not (match_kind and match_day):
                remaining.append(entry)

        save_history(remaining)
        self._refresh_history_days()
        self._render_history()

    def _render_history(self):
        for w in self.hist_scroll.winfo_children():
            w.destroy()

        t = self.t
        filtered = self._get_filtered_history(ignore_day=False)
        self.hist_count_lbl.configure(text=f"Записей: {len(filtered)}")

        if not filtered:
            ctk.CTkLabel(
                self.hist_scroll, text="Пока нет записей за выбранный период.",
                text_color=t["text_muted"], font=ctk.CTkFont(size=13),
            ).pack(pady=30)
            return

        grouped, day_order = {}, []
        for item in filtered:
            d = item.get("date", "Без даты")
            if d not in grouped:
                grouped[d] = []
                day_order.append(d)
            grouped[d].append(item)

        for day in day_order:
            items = grouped[day]
            ctk.CTkLabel(
                self.hist_scroll, text=f"📅  {day}   ({len(items)} шт.)",
                text_color=t["title_accent1"], font=ctk.CTkFont(size=13, weight="bold"),
            ).pack(anchor="w", padx=10, pady=(10, 4))

            for entry in items:
                row_card = ctk.CTkFrame(self.hist_scroll, fg_color=t["bg_input"], border_color=t["border"], border_width=1, corner_radius=8)
                row_card.pack(fill="x", padx=8, pady=3)

                left = ctk.CTkFrame(row_card, fg_color="transparent")
                left.pack(side="left", fill="x", expand=True, padx=10, pady=7)

                k = entry.get("kind", "spec")
                if k == "label_mars":
                    tag = "🚀 Этикетки Марс"
                    num_label = f"парт.{entry.get('spec_num', '')}"
                elif k == "label":
                    tag = "🏷️ Этикетки"
                    num_label = f"парт.{entry.get('spec_num', '')}"
                else:
                    tag = "📄 Спец."
                    num_label = f"сп.{entry.get('spec_num', '')}"

                top_txt = f"{entry.get('time', '')}  •  {tag}  •  {entry.get('client', '')}  —  {num_label} / сч.{entry.get('invoice_num', '')}"
                ctk.CTkLabel(left, text=top_txt, text_color=t["text_main"], font=ctk.CTkFont(size=12, weight="bold")).pack(anchor="w")

                fpath = entry.get("file", "")
                saved_files = entry.get("files") or []
                sub_txt = os.path.basename(fpath) if fpath else ""
                if k in ("label", "label_mars") and saved_files:
                    sub_txt = f"{sub_txt}  •  этикеток: {len(saved_files)} шт."
                ctk.CTkLabel(left, text=sub_txt, text_color=t["text_muted"], font=ctk.CTkFont(size=11)).pack(anchor="w")

                btns = ctk.CTkFrame(row_card, fg_color="transparent")
                btns.pack(side="right", padx=8, pady=6)

                if k in ("label", "label_mars"):
                    p_txt = f"🖨️ ({len(saved_files)})" if saved_files else "🖨️"
                    ctk.CTkButton(
                        btns, text=p_txt, width=68, height=28, corner_radius=6, border_width=1,
                        fg_color=t["toggle_off_bg"], hover_color=t["toggle_off_hover"],
                        border_color=t["toggle_off_border"], text_color=t["toggle_off_text"],
                        font=ctk.CTkFont(size=11, weight="bold"),
                        command=lambda e=entry: self._open_history_print_dialog(e),
                    ).pack(side="left", padx=(0, 5))

                ctk.CTkButton(
                    btns, text="📂 Файл", width=72, height=28, corner_radius=6,
                    fg_color=t["accent"], hover_color=t["accent_hover"], text_color=t["accent_text"],
                    font=ctk.CTkFont(size=11, weight="bold"),
                    command=lambda p=fpath: self._open_history_file(p),
                ).pack(side="left", padx=(0, 5))

                ctk.CTkButton(
                    btns, text="📁 Папка", width=72, height=28, corner_radius=6, border_width=1,
                    fg_color=t["bg_card"], hover_color=t["hover"], border_color=t["border"], text_color=t["text_main"],
                    font=ctk.CTkFont(size=11),
                    command=lambda p=fpath: self._open_history_folder(p),
                ).pack(side="left")

    def _open_history_file(self, path: str):
        if path and os.path.exists(path):
            os.startfile(path)
        else:
            messagebox.showwarning("Файл не найден", f"Файл не найден:\n{path}")

    def _open_history_folder(self, path: str):
        folder = path if (path and os.path.isdir(path)) else (os.path.dirname(path) if path else "")
        if folder and os.path.isdir(folder):
            os.startfile(folder)
        else:
            messagebox.showwarning("Папка не найдена", f"Папка не найдена:\n{folder}")

    def _copy_log_to_clipboard(self):
        text = self.log_box.get("1.0", "end").strip()
        if text:
            set_clipboard_text(text)
            self.copy_log_btn.configure(text="✅ Скопировано!")
            self.after(1500, lambda: self.copy_log_btn.configure(text="📋 Копировать лог"))

    def _copy_log_selection_or_all(self):
        try:
            sel = self.log_box.get("sel.first", "sel.last")
            if sel:
                set_clipboard_text(sel)
                return "break"
        except Exception:
            pass
        self._copy_log_to_clipboard()
        return "break"

    def _set_calc_picker_visible(self, visible: bool):
        self.calc_picker_open = visible
        if visible:
            self.calc_picker_frame.pack(fill="x")
            self.calc_toggle_btn.configure(text="▲ Свернуть список")
            self._render_calc_list(self.calc_search_var.get())
        else:
            self.calc_picker_frame.pack_forget()
            self.calc_toggle_btn.configure(text="🔍 Изменить папку")

    def _toggle_calc_picker(self):
        self._set_calc_picker_visible(not self.calc_picker_open)
        if self.calc_picker_open:
            self.calc_search_entry.focus_set()

    def _toggle_open_form_mode(self):
        self.use_open_form = not self.use_open_form
        self._update_open_form_btn_style()

    def _toggle_lbl_open_form_mode(self):
        self.lbl_use_open_form = not self.lbl_use_open_form
        self._update_lbl_open_form_btn_style()

    def _toggle_mars_open_form_mode(self):
        self.mars_use_open_form = not self.mars_use_open_form
        self._update_mars_open_form_btn_style()

    def _style_open_form_btn(self, btn, is_on: bool):
        t = self.t
        if is_on:
            btn.configure(
                text="✅   ПЕЧАТНАЯ ФОРМА «СЧЁТ В ФОРМАТЕ 7.7» УЖЕ ОТКРЫТА В 1С  —  ЗАБЕРЁМ СРАЗУ",
                fg_color=t["toggle_on_bg"], hover_color=t["toggle_on_hover"],
                border_color=t["toggle_on_border"], text_color=t["toggle_on_text"],
            )
        else:
            btn.configure(
                text="⚡   Печатная форма «Счёт в формате 7.7» уже открыта в 1С  (нажмите, чтобы забрать сразу)",
                fg_color=t["toggle_off_bg"], hover_color=t["toggle_off_hover"],
                border_color=t["toggle_off_border"], text_color=t["toggle_off_text"],
            )

    def _update_open_form_btn_style(self):
        self._style_open_form_btn(self.open_form_btn, self.use_open_form)

    def _update_lbl_open_form_btn_style(self):
        self._style_open_form_btn(self.lbl_open_form_toggle, self.lbl_use_open_form)

    def _update_mars_open_form_btn_style(self):
        self._style_open_form_btn(self.mars_open_form_toggle, self.mars_use_open_form)

    def _on_theme_change(self, theme_name: str):
        self._apply_theme(theme_name, save=True)
        self._render_client_list(self.search_var.get())
        if self.calc_picker_open:
            self._render_calc_list(self.calc_search_var.get())
        if self.active_tab == "history":
            self._render_history()

    def _apply_theme(self, theme_name: str, save: bool = True):
        self.current_theme_name = theme_name
        t = THEMES[theme_name]
        self.t = t
        ctk.set_appearance_mode(t["mode"])
        if save:
            self.user_settings["theme"] = theme_name
            self.user_settings["folder_mapping"] = self.folder_mapping
            self.user_settings["label_issued_mapping"] = self.label_issued_mapping
            self.user_settings["label_forms_mapping"] = self.label_forms_mapping
            save_user_settings(self.user_settings)

        self.configure(fg_color=t["bg_app"])
        self.header.configure(fg_color=t["bg_sidebar"], border_color=t["border"])
        self.logo_badge.configure(fg_color=t["accent"], text_color=t["accent_text"])
        self.company_lbl.configure(text_color=t["text_main"])
        self.subtitle_lbl.configure(text_color=t["text_muted"])
        self.theme_menu.configure(
            fg_color=t["badge_bg"], button_color=t["accent"], button_hover_color=t["accent_hover"],
            text_color=t["text_main"], dropdown_fg_color=t["bg_card"],
            dropdown_hover_color=t["hover"], dropdown_text_color=t["text_main"],
        )
        self.user_badge.configure(fg_color=t["badge_bg"], border_color=t["border"])
        self.user_dot.configure(text_color=t["accent"])
        self.user_lbl.configure(text_color=t["text_main"])

        # Левая панель
        self.left_nav.configure(fg_color=t["bg_sidebar"], border_color=t["border"])
        self.nav_sections_card.configure(fg_color=t["bg_card"], border_color=t["border"])
        self.nav_folders_card.configure(fg_color=t["bg_card"], border_color=t["border"])
        self.nav_title.configure(text_color=t.get("neon_border", t["accent"]))
        self.nav_folders_title.configure(text_color=t["title_accent2"])
        for btn in (self.nav_active_btn, self.nav_labels_btn, self.nav_mars_btn, self.nav_history_btn):
            btn.configure(hover_color=t["hover"])
        self._switch_tab(self.active_tab)

        for fbtn in (self.nav_spec_btn, self.nav_calc_btn, self.nav_label_issued_btn, self.nav_label_forms_btn):
            fbtn.configure(
                fg_color=t["bg_input"], hover_color=t["hover"],
                border_color=t["border"], text_color=t["text_main"],
            )
        self.nav_reload_btn.configure(
            fg_color=t["badge_bg"], hover_color=t["hover"],
            border_color=t["border"], text_color=t["text_main"],
        )
        self.status_card.configure(fg_color=t["bg_input"], border_color=t["border"])
        self.status_badge.configure(text_color=t["accent"])

        # Центр
        for sc in (self.center, self.labels_scroll, self.mars_scroll):
            sc.configure(fg_color=t["bg_app"])
        for card in (
            self.card1, self.card2, self.card3,
            self.lcard1, self.lcard2, self.lcard3,
            self.mcard1, self.mcard2, self.mcard3,
            self.hist_top_card,
        ):
            card.configure(fg_color=t["bg_card"], border_color=t["border"])

        self.hist_title_lbl.configure(text_color=t["title_accent2"])
        self.hist_count_lbl.configure(text_color=t["text_muted"])
        self.hist_day_menu.configure(
            fg_color=t["badge_bg"], button_color=t["accent"], button_hover_color=t["accent_hover"],
            text_color=t["text_main"], dropdown_fg_color=t["bg_card"],
            dropdown_hover_color=t["hover"], dropdown_text_color=t["text_main"],
        )
        self.hist_kind_seg.configure(
            fg_color=t["bg_input"],
            selected_color=t["accent"],
            selected_hover_color=t["accent_hover"],
            unselected_color=t["badge_bg"],
            unselected_hover_color=t["hover"],
            text_color=t["text_main"],
        )
        self.hist_scroll.configure(fg_color=t["bg_card"], border_color=t["border"])

        for lbl in (self.c1_title, self.lc1_title, self.mc1_title):
            lbl.configure(text_color=t["title_accent1"])
        for lbl in (self.c2_title, self.lc2_title, self.mc2_title):
            lbl.configure(text_color=t["title_accent2"])
        for lbl in (self.c3_title, self.lc3_title, self.mc3_title):
            lbl.configure(text_color=t["title_accent3"])

        self.copy_log_btn.configure(
            fg_color=t["badge_bg"], hover_color=t["hover"], border_color=t["border"], text_color=t["text_main"]
        )
        for lbl in (self.selected_firm_lbl, self.lbl_firm_title, self.mars_firm_title):
            lbl.configure(text_color=t["text_main"])
        for lbl in (
            self.last_file_lbl, self.lbl_last_party_lbl, self.mars_last_party_lbl,
            self.lbl_issued_caption, self.lbl_form_caption, self.lbl_inv_caption, self.lbl_mfg_caption,
            self.mars_issued_caption, self.mars_form_caption, self.mars_inv_caption, self.mars_mfg_caption,
            self.lbl_spec_num, self.lbl_inv_num,
        ):
            lbl.configure(text_color=t["text_muted"])

        for opt in (self.lbl_month_menu, self.lbl_year_menu, self.mars_month_menu, self.mars_year_menu):
            opt.configure(
                fg_color=t["bg_input"], button_color=t["accent"], button_hover_color=t["accent_hover"],
                text_color=t["text_main"], dropdown_fg_color=t["bg_card"],
                dropdown_hover_color=t["hover"], dropdown_text_color=t["text_main"],
            )

        for combo in (self.lbl_issued_menu, self.lbl_form_menu, self.mars_issued_menu, self.mars_form_menu):
            combo.configure(
                fg_color=t["bg_input"], border_color=t["border"], button_color=t["badge_bg"],
                button_hover_color=t["hover"], text_color=t["text_main"],
                dropdown_fg_color=t["bg_card"], dropdown_hover_color=t["hover"], dropdown_text_color=t["text_main"],
            )
        for btn in (
            self.lbl_open_issued_btn, self.lbl_open_form_btn,
            self.mars_open_issued_btn, self.mars_open_form_btn,
            self.calc_toggle_btn, self.clip_btn, self.lbl_clip_btn, self.mars_clip_btn,
        ):
            btn.configure(fg_color=t["bg_card"], hover_color=t["hover"], border_color=t["border"], text_color=t["text_main"])

        for pbtn in (self.lbl_print_btn, self.mars_print_btn):
            pbtn.configure(
                fg_color=t["toggle_off_bg"], hover_color=t["toggle_off_hover"],
                border_color=t["toggle_off_border"], text_color=t["toggle_off_text"],
            )

        self._update_calc_bar_style()
        for ent in (self.calc_search_entry, self.spec_entry, self.inv_entry, self.lbl_inv_entry, self.mars_inv_entry, self.search_entry):
            ent.configure(fg_color=t["bg_input"], border_color=t["border"], text_color=t["text_main"])
        self.calc_scroll.configure(fg_color=t["bg_input"], border_color=t["border"])
        self._update_open_form_btn_style()
        self._update_lbl_open_form_btn_style()
        self._update_mars_open_form_btn_style()
        for box in (self.log_box, self.lbl_log_box, self.mars_log_box):
            box.configure(fg_color=t["bg_input"], border_color=t["border"], text_color=t["text_main"])
        for btn in (self.build_btn, self.lbl_build_btn, self.mars_build_btn):
            btn.configure(fg_color=t["accent"], hover_color=t["accent_hover"], text_color=t["accent_text"])

        # Правая панель
        self.right_panel.configure(fg_color=t["bg_sidebar"], border_color=t["border"])
        self.firms_top_card.configure(fg_color=t["bg_card"], border_color=t["border"])
        self.firms_header_lbl.configure(text_color=t["title_accent1"])
        self.firms_count_badge.configure(fg_color=t["sel_bg"], text_color=t.get("neon_border", t["accent"]))
        self.search_clear_btn.configure(
            fg_color=t["bg_input"], hover_color=t["hover"],
            border_color=t["border"], text_color=t["text_muted"],
        )
        self.clients_scroll.configure(fg_color=t["bg_card"], border_color=t["border"])

    def _append_log(self, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_box.insert("end", f"[{ts}] {msg}\n")
        self.log_box.see("end")

    def _append_label_log(self, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        self.lbl_log_box.insert("end", f"[{ts}] {msg}\n")
        self.lbl_log_box.see("end")

    def _append_mars_log(self, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        self.mars_log_box.insert("end", f"[{ts}] {msg}\n")
        self.mars_log_box.see("end")

    def _set_status(self, msg: str, color: str = None, target: str = "spec"):
        c = color or self.t["accent"]
        self.after(0, lambda: self.status_badge.configure(text=f"● {msg}", text_color=c))
        if target == "labels":
            self.after(0, lambda: self._append_label_log(msg))
        elif target == "mars":
            self.after(0, lambda: self._append_mars_log(msg))
        else:
            self.after(0, lambda: self._append_log(msg))

    def _render_client_list(self, query: str):
        for widget in self.clients_scroll.winfo_children():
            widget.destroy()
        self.client_buttons.clear()
        t = self.t
        neon = t.get("neon_border", t["accent"])
        q = query.strip().lower()

        is_labels_mode = (self.active_tab == "labels")
        source_list = self.all_label_forms if is_labels_mode else self.all_clients
        current_sel = self.selected_label_client if is_labels_mode else self.selected_client
        self.firms_header_lbl.configure(
            text=("🏷️  Фирмы (Этикетки)" if is_labels_mode else "🏢  Справочник фирм")
        )

        filtered = [c for c in source_list if q in c.lower()]
        self.firms_count_badge.configure(text=str(len(filtered)))
        for name in filtered:
            is_sel = (name == current_sel)
            btn = ctk.CTkButton(
                self.clients_scroll,
                text=(f"●  {name}" if is_sel else name),
                anchor="w",
                height=34,
                corner_radius=10,
                fg_color=t["sel_bg"] if is_sel else t["bg_input"],
                hover_color=t["hover"],
                border_width=2 if is_sel else 1,
                border_color=neon if is_sel else t["border"],
                text_color=neon if is_sel else t["text_main"],
                font=ctk.CTkFont(size=12, weight="bold" if is_sel else "normal"),
                command=(lambda n=name: self._select_label_client(n)) if is_labels_mode else (lambda n=name: self._select_client(n)),
            )
            btn.pack(fill="x", pady=3, padx=4)
            self.client_buttons[name] = btn

    def _render_calc_list(self, query: str):
        for widget in self.calc_scroll.winfo_children():
            widget.destroy()
        self.calc_buttons.clear()
        t = self.t
        q = query.strip().lower()
        q_lat = normalize_latin(q) if q else ""
        if q:
            items = ["(не выбрана)"] + [
                f for f in self.all_calc_folders if q in f.lower() or (q_lat and q_lat in normalize_latin(f))
            ]
        else:
            items = []
            if self.selected_calc_folder and self.selected_calc_folder != "(не выбрана)":
                items.append(self.selected_calc_folder)
            items.append("(не выбрана)")
            items.extend(f for f in self.all_calc_folders if f != self.selected_calc_folder)
        for name in items[:80]:
            is_sel = name == self.selected_calc_folder
            btn = ctk.CTkButton(
                self.calc_scroll, text=name, anchor="w", height=28, corner_radius=6,
                fg_color=t["sel_bg"] if is_sel else "transparent", hover_color=t["hover"],
                text_color=t["sel_text"] if is_sel else t["text_main"],
                font=ctk.CTkFont(size=12, weight="bold" if is_sel else "normal"),
                command=lambda n=name: self._select_calc_folder(n),
            )
            btn.pack(fill="x", pady=1, padx=2)
            self.calc_buttons[name] = btn

    def _update_calc_bar_style(self):
        t = self.t
        is_ok = self.selected_calc_folder and self.selected_calc_folder != "(не выбрана)"
        self.calc_title_lbl.configure(text_color=t["text_muted"])
        self.calc_selected_lbl.configure(
            text=f"📁  {self.selected_calc_folder}" if is_ok else "(не выбрана — нажмите «Изменить папку»)",
            text_color=t["sel_text"] if is_ok else t["text_muted"],
        )
        self.calc_bar.configure(
            fg_color=t["sel_bg"] if is_ok else t["bg_input"],
            border_color=t["accent"] if is_ok else t["border"],
        )

    def _select_calc_folder(self, folder_name: str):
        self.selected_calc_folder = folder_name
        self._update_calc_bar_style()
        if self.selected_client and folder_name != "(не выбрана)":
            self.folder_mapping[self.selected_client] = folder_name
            self.user_settings["folder_mapping"] = self.folder_mapping
            save_user_settings(self.user_settings)
        self._set_calc_picker_visible(False)

    def _select_label_client(self, form_folder_name: str):
        self.selected_label_client = form_folder_name
        self.lbl_firm_title.configure(text=form_folder_name)

        t = self.t
        neon = t.get("neon_border", t["accent"])
        for name, btn in self.client_buttons.items():
            is_sel = name == form_folder_name
            btn.configure(
                text=(f"●  {name}" if is_sel else name),
                fg_color=t["sel_bg"] if is_sel else t["bg_input"],
                border_width=2 if is_sel else 1,
                border_color=neon if is_sel else t["border"],
                text_color=neon if is_sel else t["text_main"],
                font=ctk.CTkFont(size=12, weight="bold" if is_sel else "normal"),
            )

        self.selected_label_form = form_folder_name
        self.lbl_form_var.set(form_folder_name)

        g_issued = guess_best_entry(form_folder_name, self.all_label_issued, self.label_issued_mapping)
        self.selected_label_issued = g_issued
        self.lbl_issued_var.set(g_issued)
        self._update_label_party_preview()

    def _select_client(self, client_name: str):
        if self.active_tab == "history":
            self._switch_tab("spec")
        self.selected_client = client_name
        self.selected_firm_lbl.configure(text=client_name)

        t = self.t
        neon = t.get("neon_border", t["accent"])
        for name, btn in self.client_buttons.items():
            is_sel = name == client_name
            btn.configure(
                text=(f"●  {name}" if is_sel else name),
                fg_color=t["sel_bg"] if is_sel else t["bg_input"],
                border_width=2 if is_sel else 1,
                border_color=neon if is_sel else t["border"],
                text_color=neon if is_sel else t["text_main"],
                font=ctk.CTkFont(size=12, weight="bold" if is_sel else "normal"),
            )

        spec_folder = os.path.join(CFG["specs_root"], client_name)
        try:
            last_num, last_file = find_latest_spec(spec_folder)
            self.spec_num_var.set(str(last_num + 1))
            self.last_file_lbl.configure(text=f"Последний файл: {os.path.basename(last_file)}", text_color=t["text_muted"])
        except Exception as e:
            self.spec_num_var.set("1")
            self.last_file_lbl.configure(text=f"Внимание: {e}", text_color="#ef4444")

        guessed = guess_calc_folder(client_name, self.all_calc_folders, self.folder_mapping)
        self.selected_calc_folder = guessed
        self.calc_search_var.set("")
        self._update_calc_bar_style()
        self._set_calc_picker_visible(guessed == "(не выбрана)")

    def _open_selected_spec_folder(self):
        folder = os.path.join(CFG["specs_root"], self.selected_client) if self.selected_client else CFG["specs_root"]
        if os.path.isdir(folder):
            os.startfile(folder)

    def _open_selected_calc_folder(self):
        calc = self.selected_calc_folder
        folder = os.path.join(CFG["calc_root"], calc) if calc and calc != "(не выбрана)" else CFG["calc_root"]
        if os.path.isdir(folder):
            os.startfile(folder)

    def _reload_all_folders(self):
        self._load_folders()
        self._render_client_list(self.search_var.get())
        self.lbl_issued_menu.configure(values=["(не выбрана)"] + self.all_label_issued)
        self.lbl_form_menu.configure(values=["(не выбрана)"] + self.all_label_forms)
        self.mars_issued_menu.configure(values=["(не выбрана)"] + self.all_label_issued)
        self.mars_form_menu.configure(values=["(не выбрана)"] + self.all_label_forms)
        if self.calc_picker_open:
            self._render_calc_list(self.calc_search_var.get())
        self._append_log("Списки папок и реестров обновлены.")
        self._append_label_log("Списки папок и реестров обновлены.")
        self._append_mars_log("Списки папок и реестров обновлены.")

    def _on_start_build(self, from_clipboard_only: bool = False):
        if not self.selected_client:
            messagebox.showwarning("Внимание", "Сначала выберите фирму в списке справа.")
            return
        inv_num = clean_invoice_number(self.inv_var.get())
        if not inv_num:
            messagebox.showwarning("Внимание", "Введите номер счёта из 1С (например, 320).")
            return
        try:
            new_spec_num = int(self.spec_num_var.get().strip())
        except ValueError:
            messagebox.showwarning("Внимание", "Номер спецификации должен быть числом.")
            return

        calc_folder_name = self.selected_calc_folder
        use_open = self.use_open_form
        self.build_btn.configure(state="disabled", text="ВЫПОЛНЯЕТСЯ СБОРКА...")
        self.clip_btn.configure(state="disabled")
        if not from_clipboard_only:
            self.iconify()

        def worker():
            try:
                res = build_specification(
                    CFG, self.selected_client, calc_folder_name, inv_num, new_spec_num,
                    use_open, from_clipboard_only,
                    lambda m: self._set_status(m, self.t["title_accent1"], "spec"),
                )
                self._set_status(f"Готово! Открыт Excel: {os.path.basename(res)}", self.t["accent"], "spec")
                self.after(0, self._refresh_history_days)
            except Exception as e:
                self._set_status(f"Ошибка: {e}", "#ef4444", "spec")
                self.after(0, self.deiconify)
                self.after(0, lambda err=str(e): messagebox.showerror("Ошибка", err))
            finally:
                self.after(0, lambda: self.build_btn.configure(state="normal", text="СОБРАТЬ СПЕЦИФИКАЦИЮ И ОТКРЫТЬ EXCEL"))
                self.after(0, lambda: self.clip_btn.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()

    def _on_start_labels_build(self, from_clipboard_only: bool = False):
        client_for_labels = self.selected_label_client or self.selected_client
        if not client_for_labels:
            messagebox.showwarning("Внимание", "Сначала выберите фирму в списке справа.")
            return
        inv_num = clean_invoice_number(self.lbl_inv_var.get())
        if not inv_num:
            messagebox.showwarning("Внимание", "Введите номер счёта из 1С (например, 711).")
            return

        issued_file = self.lbl_issued_var.get().strip()
        form_folder = self.lbl_form_var.get().strip()
        use_open = self.lbl_use_open_form
        mfg_month, mfg_year = self._get_selected_mfg_month_year()

        self.lbl_build_btn.configure(state="disabled", text="ФОРМИРУЕМ ЭТИКЕТКИ...")
        self.lbl_clip_btn.configure(state="disabled")
        self.lbl_print_btn.configure(state="disabled")
        if not from_clipboard_only:
            self.iconify()

        def worker():
            try:
                res = build_labels(
                    CFG, client_for_labels, issued_file, form_folder, inv_num,
                    use_open, from_clipboard_only,
                    lambda m: self._set_status(m, self.t["title_accent1"], "labels"),
                    mfg_month=mfg_month, mfg_year=mfg_year,
                )
                docs = res.get("created_docs", [])
                self.last_label_docs = docs
                self._set_status(f"Готово! Этикеток: {res['count']} шт.", self.t["accent"], "labels")
                self.after(0, self._update_label_party_preview)
                self.after(0, self._refresh_history_days)
                if docs:
                    self.after(0, lambda cnt=len(docs): self.lbl_print_btn.configure(text=f"🖨️ Печать ({cnt})"))
            except Exception as e:
                self._set_status(f"Ошибка: {e}", "#ef4444", "labels")
                self.after(0, self.deiconify)
                self.after(0, lambda err=str(e): messagebox.showerror("Ошибка", err))
            finally:
                self.after(0, lambda: self.lbl_build_btn.configure(state="normal", text="СОБРАТЬ ЭТИКЕТКИ И ЗАПИСАТЬ В РЕЕСТР"))
                self.after(0, lambda: self.lbl_clip_btn.configure(state="normal"))
                self.after(0, lambda: self.lbl_print_btn.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()

    def _on_start_mars_build(self, from_clipboard_only: bool = False):
        inv_num = clean_invoice_number(self.mars_inv_var.get())
        if not inv_num:
            messagebox.showwarning("Внимание", "Введите номер счёта из 1С (например, 612).")
            return

        issued_file = self.mars_issued_var.get().strip()
        form_folder = self.mars_form_var.get().strip()
        use_open = self.mars_use_open_form
        mfg_month, mfg_year = self._get_selected_mfg_month_year()
        client_label = self.selected_client if (self.selected_client and "марс" in self.selected_client.lower()) else "МАРС"

        self.mars_build_btn.configure(state="disabled", text="ФОРМИРУЕМ ЭТИКЕТКИ МАРС...")
        self.mars_clip_btn.configure(state="disabled")
        self.mars_print_btn.configure(state="disabled")
        if not from_clipboard_only:
            self.iconify()

        def worker():
            try:
                res = build_mars_labels(
                    CFG, client_label, issued_file, form_folder, inv_num,
                    use_open, from_clipboard_only,
                    lambda m: self._set_status(m, self.t["title_accent1"], "mars"),
                    mfg_month=mfg_month, mfg_year=mfg_year,
                )
                files = res.get("created_files", [])
                self.last_mars_files = files
                self._set_status(f"Готово! Этикеток Марс: {res['count']} шт.", self.t["accent"], "mars")
                self.after(0, self._update_mars_party_preview)
                self.after(0, self._refresh_history_days)
                if files:
                    self.after(0, lambda cnt=len(files): self.mars_print_btn.configure(text=f"🖨️ Печать ({cnt})"))
            except Exception as e:
                self._set_status(f"Ошибка: {e}", "#ef4444", "mars")
                self.after(0, self.deiconify)
                self.after(0, lambda err=str(e): messagebox.showerror("Ошибка", err))
            finally:
                self.after(0, lambda: self.mars_build_btn.configure(state="normal", text="СОБРАТЬ ЭТИКЕТКИ МАРС И ЗАПИСАТЬ В РЕЕСТР"))
                self.after(0, lambda: self.mars_clip_btn.configure(state="normal"))
                self.after(0, lambda: self.mars_print_btn.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()


if __name__ == "__main__":
    app = SpecBuilderApp()
    app.mainloop()
