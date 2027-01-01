import ctypes
import ctypes.wintypes as wt
import json
import os
import re
import sys
import threading
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, font as tkfont, messagebox, ttk

# Redirect stdout/stderr under pythonw.exe to prevent third-party libraries from failing on None
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")


def is_admin() -> bool:
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def ensure_admin():
    """Always elevate to Administrator and relaunch via pythonw.exe (no console window)."""
    if is_admin():
        return
    exe = sys.executable
    if exe.lower().endswith("python.exe"):
        pw = os.path.join(os.path.dirname(exe), "pythonw.exe")
        if os.path.exists(pw):
            exe = pw
    script_path = os.path.abspath(__file__)
    work_dir = os.path.dirname(script_path)
    ret = ctypes.windll.shell32.ShellExecuteW(None, "runas", exe, f'"{script_path}"', work_dir, 1)
    if ret > 32:
        sys.exit(0)


ensure_admin()

import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageGrab
import pystray
from rapidocr import RapidOCR

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

APP_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "AidaToExcel")
CFG_FILE = os.path.join(APP_DIR, "settings.json")
LOG_FILE = os.path.join(APP_DIR, "app.log")
os.makedirs(APP_DIR, exist_ok=True)


def log(msg: str):
    line = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S.%f')[:-3]}] {msg}\n"
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(line)
    except Exception:
        pass


# Single-instance mutex
_mutex = ctypes.windll.kernel32.CreateMutexW(None, True, "Global\\AidaToExcel_Mutex_v1")
if ctypes.windll.kernel32.GetLastError() == 183:
    r = tk.Tk()
    r.withdraw()
    messagebox.showinfo("AidaToExcel", "AidaToExcel is already running in the system tray.")
    sys.exit(0)


DEFAULT_SETTINGS = {
    "excel_path": os.path.join(os.path.expanduser("~"), "Documents", "AIDA_Memory_Results.xlsx"),
    "mod_ctrl": True,
    "mod_alt": True,
    "mod_shift": False,
    "mod_win": False,
    "hotkey": "A",
    "read_atc": True,
    "atc_window_hint": "Timing Configurator",
    "fallback_timings": "",
    "show_balloons": True,
    "show_changed_col": True,
    "highlight_changed": True,
}


def load_settings() -> dict:
    s = dict(DEFAULT_SETTINGS)
    if os.path.exists(CFG_FILE):
        try:
            with open(CFG_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            for k in s:
                if k in data:
                    s[k] = data[k]
        except Exception as e:
            log(f"Settings load error: {e}")
    return s


def save_settings(s: dict):
    with open(CFG_FILE, "w", encoding="utf-8") as f:
        json.dump(s, f, ensure_ascii=False, indent=2)


# -------------------- Win32 API --------------------
user32 = ctypes.windll.user32
gdi32 = ctypes.windll.gdi32
kernel32 = ctypes.windll.kernel32


class RECT(ctypes.Structure):
    _fields_ = [("left", wt.LONG), ("top", wt.LONG), ("right", wt.LONG), ("bottom", wt.LONG)]


class BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [
        ("biSize", wt.DWORD), ("biWidth", wt.LONG), ("biHeight", wt.LONG),
        ("biPlanes", wt.WORD), ("biBitCount", wt.WORD), ("biCompression", wt.DWORD),
        ("biSizeImage", wt.DWORD), ("biXPelsPerMeter", wt.LONG), ("biYPelsPerMeter", wt.LONG),
        ("biClrUsed", wt.DWORD), ("biClrImportant", wt.DWORD),
    ]


class BITMAPINFO(ctypes.Structure):
    _fields_ = [("bmiHeader", BITMAPINFOHEADER), ("bmiColors", wt.DWORD * 3)]


def get_window_text(hwnd) -> str:
    buf = ctypes.create_unicode_buffer(512)
    user32.GetWindowTextW(hwnd, buf, 512)
    return buf.value.strip()


def get_process_name(hwnd) -> str:
    pid = wt.DWORD(0)
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    if not pid.value:
        return ""
    h_proc = kernel32.OpenProcess(0x1000, False, pid.value)
    if not h_proc:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(512)
        sz = wt.DWORD(512)
        if kernel32.QueryFullProcessImageNameW(h_proc, 0, buf, ctypes.byref(sz)):
            return os.path.splitext(os.path.basename(buf.value))[0]
    except Exception:
        pass
    finally:
        kernel32.CloseHandle(h_proc)
    return ""


def get_window_rect(hwnd):
    r = RECT()
    if not user32.GetWindowRect(hwnd, ctypes.byref(r)):
        return None
    return (r.left, r.top, r.right, r.bottom)


def list_visible_windows():
    res = []
    EnumProc = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)

    def cb(hwnd, _):
        try:
            if user32.IsWindowVisible(hwnd):
                rect = get_window_rect(hwnd)
                if rect:
                    w = rect[2] - rect[0]
                    h = rect[3] - rect[1]
                    if w >= 180 and h >= 150:
                        res.append({
                            "hwnd": hwnd,
                            "title": get_window_text(hwnd),
                            "proc": get_process_name(hwnd),
                            "w": w,
                            "h": h,
                            "iconic": bool(user32.IsIconic(hwnd)),
                        })
        except Exception:
            pass
        return True

    user32.EnumWindows(EnumProc(cb), 0)
    return res


def grab_window_image(hwnd) -> Image.Image | None:
    rect = get_window_rect(hwnd)
    if not rect:
        return None
    left, top, right, bottom = rect
    w, h = right - left, bottom - top
    if w < 20 or h < 20:
        return None

    hdc_screen = user32.GetDC(0)
    mem_dc = gdi32.CreateCompatibleDC(hdc_screen)
    bmi = BITMAPINFO()
    bmi.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
    bmi.bmiHeader.biWidth = w
    bmi.bmiHeader.biHeight = -h
    bmi.bmiHeader.biPlanes = 1
    bmi.bmiHeader.biBitCount = 32
    bmi.bmiHeader.biCompression = 0

    bits = ctypes.c_void_p()
    hbmp = gdi32.CreateDIBSection(mem_dc, ctypes.byref(bmi), 0, ctypes.byref(bits), None, 0)
    old_bmp = gdi32.SelectObject(mem_dc, hbmp)

    img = None
    try:
        for flag in (2, 0):
            ok = user32.PrintWindow(hwnd, mem_dc, flag)
            raw = ctypes.string_at(bits, w * h * 4)
            candidate = Image.frombuffer("RGB", (w, h), raw, "raw", "BGRX", 0, 1).copy()
            arr = np.asarray(candidate)
            if ok and arr.min() != arr.max():
                img = candidate
                break

        if img is None:
            img = ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True).convert("RGB")
    except Exception as e:
        log(f"grab_window_image fallback err: {e}")
        try:
            img = ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True).convert("RGB")
        except Exception:
            img = None
    finally:
        gdi32.SelectObject(mem_dc, old_bmp)
        gdi32.DeleteObject(hbmp)
        gdi32.DeleteDC(mem_dc)
        user32.ReleaseDC(0, hdc_screen)

    return img


def read_win32_child_tokens(hwnd):
    tokens = []
    win_rect = get_window_rect(hwnd)
    if not win_rect:
        return tokens
    win_x, win_y = win_rect[0], win_rect[1]

    EnumProc = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
    WM_GETTEXT = 0x000D

    def cb(child, _):
        try:
            if not user32.IsWindowVisible(child):
                return True
            rect = get_window_rect(child)
            if not rect:
                return True
            buf = ctypes.create_unicode_buffer(256)
            res = ctypes.c_size_t(0)
            ok = user32.SendMessageTimeoutW(child, WM_GETTEXT, 256, buf, 0x0002, 150, ctypes.byref(res))
            txt = buf.value.replace("&", "").strip()
            if ok and txt:
                x1 = float(rect[0] - win_x)
                y1 = float(rect[1] - win_y)
                x2 = float(rect[2] - win_x)
                y2 = float(rect[3] - win_y)
                w, h = max(1.0, x2 - x1), max(1.0, y2 - y1)
                tokens.append({
                    "text": txt,
                    "x": x1, "y": y1, "w": w, "h": h,
                    "cx": x1 + w / 2.0, "cy": y1 + h / 2.0,
                    "src": "win32",
                })
        except Exception as e:
            log(f"EnumChildWindows item err: {e}")
        return True

    try:
        user32.EnumChildWindows(hwnd, EnumProc(cb), 0)
    except Exception as e:
        log(f"EnumChildWindows err: {e}")
    return tokens


# -------------------- RapidOCR --------------------
_ocr_lock = threading.Lock()
_ocr_engine = None


def get_ocr():
    global _ocr_engine
    with _ocr_lock:
        if _ocr_engine is None:
            try:
                _ocr_engine = RapidOCR(params={"Global.log_level": "error"})
            except Exception:
                _ocr_engine = RapidOCR()
        return _ocr_engine


def ocr_image_tokens(pil_img: Image.Image, scale: float = 2.0):
    if scale != 1.0:
        nw = max(10, int(pil_img.width * scale))
        nh = max(10, int(pil_img.height * scale))
        proc_img = pil_img.resize((nw, nh), Image.Resampling.LANCZOS)
    else:
        proc_img = pil_img

    arr = np.asarray(proc_img)
    engine = get_ocr()
    res = engine(arr)

    tokens = []
    if res and getattr(res, "boxes", None) is not None and getattr(res, "txts", None) is not None:
        for box, txt in zip(res.boxes, res.txts):
            if not txt or not str(txt).strip():
                continue
            xs = [float(p[0]) / scale for p in box]
            ys = [float(p[1]) / scale for p in box]
            x1, x2 = min(xs), max(xs)
            y1, y2 = min(ys), max(ys)
            tokens.append({
                "text": str(txt).strip(),
                "x": x1, "y": y1, "w": max(1.0, x2 - x1), "h": max(1.0, y2 - y1),
                "cx": (x1 + x2) / 2.0, "cy": (y1 + y2) / 2.0,
                "src": "ocr",
            })
    return tokens


# -------------------- AIDA64 Parsing --------------------
def find_aida_window():
    wins = list_visible_windows()
    for w in wins:
        t = w["title"].lower()
        if "cache & memory benchmark" in t or "cache and memory benchmark" in t or "тест кэша и памяти" in t:
            return w
    for w in wins:
        t = w["title"].lower()
        if "aida64" in t and any(k in t for k in ("cache", "memory", "benchmark", "кэш", "памят")):
            return w
    return None


def parse_number(text: str, allow_decimal: bool):
    s = text.replace(",", ".").replace("O", "0").replace("o", "0")
    m = re.search(r"(\d+(?:\.\d+)?)", s)
    if not m:
        return None
    val = float(m.group(1))
    return val if allow_decimal else float(int(round(val)))


def read_aida_benchmark():
    win = find_aida_window()
    if not win:
        return {"ok": False, "error": "AIDA64 Cache & Memory Benchmark window not found."}
    if win["iconic"]:
        return {"ok": False, "error": "AIDA64 window is minimized. Please restore it."}

    img = grab_window_image(win["hwnd"])
    if img is None:
        return {"ok": False, "error": "Failed to capture the AIDA64 window."}

    try:
        img.save(os.path.join(os.environ.get("TEMP", "."), "AidaToExcel_aida.png"))
    except Exception:
        pass

    tokens = ocr_image_tokens(img, scale=2.0)
    log(f"AIDA RapidOCR tokens={len(tokens)}")

    if not tokens:
        return {"ok": False, "error": "OCR returned no text from the AIDA64 window."}

    h_read = next((t for t in tokens if re.match(r"^(Read|Чтение)$", t["text"], re.I)), None)
    h_write = next((t for t in tokens if re.match(r"^(Write|Запись)$", t["text"], re.I)), None)
    h_copy = next((t for t in tokens if re.match(r"^(Copy|Копир.*)$", t["text"], re.I)), None)
    h_lat = next((t for t in tokens if re.match(r"^(Latency|Задержка)$", t["text"], re.I)), None)

    v_read = v_write = v_copy = v_lat = None

    if h_read and h_write and h_copy and h_lat:
        hdr_y = (h_read["cy"] + h_write["cy"] + h_copy["cy"] + h_lat["cy"]) / 4.0
        avg_h = sum(t["h"] for t in (h_read, h_write, h_copy, h_lat)) / 4.0

        mem_lbl = next((
            t for t in tokens
            if hdr_y + avg_h * 0.5 < t["cy"] < hdr_y + avg_h * 6.0
            and re.match(r"^(Memory|Память)$", t["text"], re.I)
        ), None)

        if mem_lbl:
            mem_y = mem_lbl["cy"]
            min_x = mem_lbl["x"] + mem_lbl["w"]
        else:
            num_cands = [t for t in tokens if t["cy"] > hdr_y + avg_h * 0.5 and re.search(r"\d{3,}", t["text"])]
            num_cands.sort(key=lambda t: t["cy"])
            mem_y = num_cands[0]["cy"] if num_cands else None
            min_x = 0.0

        if mem_y is not None:
            row_toks = [t for t in tokens if abs(t["cy"] - mem_y) <= avg_h * 1.8 and t["cx"] > min_x]
            b12 = (h_read["cx"] + h_write["cx"]) / 2.0
            b23 = (h_write["cx"] + h_copy["cx"]) / 2.0
            b34 = (h_copy["cx"] + h_lat["cx"]) / 2.0

            c_read = sorted([t for t in row_toks if t["cx"] < b12], key=lambda t: t["x"])
            c_write = sorted([t for t in row_toks if b12 <= t["cx"] < b23], key=lambda t: t["x"])
            c_copy = sorted([t for t in row_toks if b23 <= t["cx"] < b34], key=lambda t: t["x"])
            c_lat = sorted([t for t in row_toks if t["cx"] >= b34], key=lambda t: t["x"])

            if c_read:
                v_read = parse_number(" ".join(t["text"] for t in c_read), False)
            if c_write:
                v_write = parse_number(" ".join(t["text"] for t in c_write), False)
            if c_copy:
                v_copy = parse_number(" ".join(t["text"] for t in c_copy), False)
            if c_lat:
                v_lat = parse_number(" ".join(t["text"] for t in c_lat), True)

    # Fallback per-box crop if headers were misaligned or missed
    if None in (v_read, v_write, v_copy, v_lat):
        bands = [(0.20, 0.39, False), (0.39, 0.58, False), (0.58, 0.77, False), (0.77, 0.97, True)]
        vals = [v_read, v_write, v_copy, v_lat]
        for idx, (x1, x2, is_dec) in enumerate(bands):
            if vals[idx] is None:
                crop = img.crop((int(img.width * x1), int(img.height * 0.13), int(img.width * x2), int(img.height * 0.21)))
                ctoks = ocr_image_tokens(crop, scale=3.0)
                if ctoks:
                    vals[idx] = parse_number(" ".join(t["text"] for t in ctoks), is_dec)
        v_read, v_write, v_copy, v_lat = vals

    missing = []
    if v_read is None or v_read < 100:
        missing.append("Read")
    if v_write is None or v_write < 100:
        missing.append("Write")
    if v_copy is None or v_copy < 100:
        missing.append("Copy")
    if v_lat is None or v_lat <= 0.5:
        missing.append("Latency")

    if missing:
        return {"ok": False, "error": f"Memory benchmark results not found ({', '.join(missing)}). Wait for the test to finish."}

    aida_primary = ""
    full_txt = " ".join(t["text"] for t in sorted(tokens, key=lambda t: (round(t["cy"] / 12), t["x"])))
    m_prim = re.search(r"(\d{1,2})\s*[-–—]\s*(\d{1,2})\s*[-–—]\s*(\d{1,2})\s*[-–—]\s*(\d{1,3})(?:\s*CR\s*(\d))?", full_txt, re.I)
    if m_prim:
        cr_part = f" CR{m_prim.group(5)}" if m_prim.group(5) else ""
        aida_primary = f"{m_prim.group(1)}-{m_prim.group(2)}-{m_prim.group(3)}-{m_prim.group(4)}{cr_part}"

    return {
        "ok": True,
        "read": int(round(v_read)),
        "write": int(round(v_write)),
        "copy": int(round(v_copy)),
        "latency": round(float(v_lat), 2),
        "primary_timings": aida_primary,
    }


# -------------------- Timings (ATC / MemTweakIt / ZenTimings) --------------------
PRIMARY_KEYS = {"tCL", "tRCD", "tRCDWR", "tRP", "tRAS", "CR"}

SECONDARY_ORDER = [
    "tCWL", "tRFC", "tRFC2", "tRFC4", "tRFCpb", "tRFCab", "tRFCsb",
    "tREFI", "tREFIx9", "tWR", "tRTP", "tFAW",
    "tRRD_S", "tRRD_L", "tWTR_S", "tWTR_L", "tCCD_S", "tCCD_L",
    "tCCD_L_WR", "tCCD_L_WR2", "tCCD_L_RTW", "tCCD_L_WTR",
    "tRC", "tCKE", "tXP", "tPPD", "tMOD", "tMRD",
    "tPRPDEN", "tRDPDEN", "tWRPDEN", "tXPDLL", "tAONPD",
    "tWRPRE", "tRDPRE", "tWRMPR", "tRPab", "tRPpb", "tXS", "tXSDLL", "tDLLK", "tZQOPER", "tZQCS",
]

TERTIARY_ORDER = [
    "tRDRD_sg", "tRDRD_dg", "tRDRD_dr", "tRDRD_dd",
    "tRDWR_sg", "tRDWR_dg", "tRDWR_dr", "tRDWR_dd",
    "tWRRD_sg", "tWRRD_dg", "tWRRD_dr", "tWRRD_dd",
    "tWRWR_sg", "tWRWR_dg", "tWRWR_dr", "tWRWR_dd",
]

RTL_IOL_ORDER = [
    "RTL_MC0_C0", "RTL_MC0_C1", "RTL_MC1_C0", "RTL_MC1_C1",
    "tRTL_A1", "tRTL_A2", "tRTL_B1", "tRTL_B2", "tRTL_A", "tRTL_B",
    "tIOL_A1", "tIOL_A2", "tIOL_B1", "tIOL_B2", "tIOL_A", "tIOL_B",
    "IOL_Offset_A", "IOL_Offset_B", "GearMode",
]

IGNORED_KEYS = {"DRAM_Freq", "BCLK", "Memory_Bus", "DRAM_FSB", "CPU_Clock", "NB_Clock"}

TIMING_ALIASES = [
    ("GearMode", r"^(Gear\s*Mode|Gear)$"),
    ("CR", r"^(CR|Command\s*Rate|Cmd\s*Rate|tCMD|CMD)$"),
    ("tCL", r"^(tCL|CL|CAS#?\s*Latency)$"),
    ("tRCD_tRP", r"^(tRCD\s*/\s*tRP|RCD\s*/\s*RP)$"),
    ("tRCDWR", r"^(tRCD\s*WR|tRCDW|RAS#?\s*to\s*CAS#?\s*Write(?:\s*Delay)?)$"),
    ("tRCD", r"^(tRCD|tRCD\s*RD|tRCDR|RCD|RAS#?\s*to\s*CAS#?(?:\s*Delay)?|tRCDRP)$"),
    ("tRP", r"^(tRP|RP|Row\s*Precharge(?:\s*Time)?|RAS#?\s*Precharge)$"),
    ("tRAS", r"^(tRAS|RAS|RAS#?\s*Active(?:\s*Time)?|Cycle\s*Time)$"),
    ("tRC", r"^tRC$"),
    ("tRFCpb", r"^(tRFCpb|Refresh\s*Cycle\s*per\s*Bank)$"),
    ("tRFCab", r"^tRFCab$"),
    ("tRFCsb", r"^tRFCsb$"),
    ("tRFC2", r"^tRFC2$"),
    ("tRFC4", r"^tRFC4$"),
    ("tRFC", r"^(tRFC|Refresh\s*Cycle(?:\s*Time)?)$"),
    ("tREFIx9", r"^tREF[I1l]x9$"),
    ("tREFI", r"^(tREF[I1l]|tREF)$"),
    ("tWR", r"^(tWR|Write\s*Recovery(?:\s*Time)?)$"),
    ("tWRPRE", r"^tWRPRE$"),
    ("tRDPRE", r"^tRDPRE$"),
    ("tWRMPR", r"^tWRMPR$"),
    ("tRTP", r"^(tRTP|Read\s*to\s*Precharge)$"),
    ("tFAW", r"^(tFAW|Four\s*Activate(?:\s*Window)?)$"),
    ("tCWL", r"^(tCWL|CWL|tWL|CAS\s*Write\s*Latency)$"),
    ("tCKE", r"^tCKE$"),
    ("tXP", r"^tXP$"),
    ("tPPD", r"^tPPD$"),
    ("tMOD", r"^tMOD$"),
    ("tMRD", r"^tMRD$"),
    ("tPRPDEN", r"^tPRPDEN$"),
    ("tRDPDEN", r"^tRDPDEN$"),
    ("tWRPDEN", r"^tWRPDEN$"),
    ("tXPDLL", r"^tXPDLL$"),
    ("tAONPD", r"^tAONPD$"),
    ("tXS", r"^tXS$"),
    ("tXSDLL", r"^tXSDLL$"),
    ("tDLLK", r"^tDLLK$"),
    ("tZQOPER", r"^tZQOPER$"),
    ("tZQCS", r"^tZQCS$"),
    ("tRPab", r"^tRPab$"),
    ("tRPpb", r"^tRPpb$"),
    ("tRRD_S", r"^(tRRD|tRRD\s*[S5]|tRRDS)$"),
    ("tRRD_L", r"^(tRRD\s*L|tRRDL)$"),
    ("tWTR_S", r"^(tWTR|tWTR\s*[S5]|tWTRS)$"),
    ("tWTR_L", r"^(tWTR\s*L|tWTRL)$"),
    ("tCCD_S", r"^(tCCD|tCCD\s*[S5]|tCCDS)$"),
    ("tCCD_L", r"^(tCCD\s*L|tCCDL)$"),
    ("tCCD_L_WR", r"^tCCD\s*L\s*WR$"),
    ("tCCD_L_WR2", r"^tCCD\s*L\s*WR2$"),
    ("tCCD_L_RTW", r"^tCCD\s*L\s*RTW$"),
    ("tCCD_L_WTR", r"^tCCD\s*L\s*WTR$"),
    ("tRDRD_sg", r"^(tRDRD\s*[s5]g|tRDRDScl)$"),
    ("tRDRD_dg", r"^(tRDRD\s*dg|tRDRDSc)$"),
    ("tRDRD_dr", r"^(tRDRD\s*dr|tRDRDSd)$"),
    ("tRDRD_dd", r"^(tRDRD\s*dd|tRDRDDd)$"),
    ("tRDWR_sg", r"^(tRDWR\s*[s5]g)$"),
    ("tRDWR_dg", r"^(tRDWR\s*dg)$"),
    ("tRDWR_dr", r"^(tRDWR\s*dr)$"),
    ("tRDWR_dd", r"^(tRDWR\s*dd)$"),
    ("tWRRD_sg", r"^(tWRRD\s*[s5]g)$"),
    ("tWRRD_dg", r"^(tWRRD\s*dg)$"),
    ("tWRRD_dr", r"^(tWRRD\s*dr)$"),
    ("tWRRD_dd", r"^(tWRRD\s*dd)$"),
    ("tWRWR_sg", r"^(tWRWR\s*[s5]g|tWRWRScl)$"),
    ("tWRWR_dg", r"^(tWRWR\s*dg|tWRWRSc)$"),
    ("tWRWR_dr", r"^(tWRWR\s*dr|tWRWRSd)$"),
    ("tWRWR_dd", r"^(tWRWR\s*dd|tWRWRDd)$"),
    ("RTL_MC0_C0", r"^RTL\s*MC0\s*C0(?:\s*A1\s*A2)?$"),
    ("RTL_MC0_C1", r"^RTL\s*MC0\s*C1(?:\s*A1\s*A2)?$"),
    ("RTL_MC1_C0", r"^RTL\s*MC1\s*C0(?:\s*B1\s*B2)?$"),
    ("RTL_MC1_C1", r"^RTL\s*MC1\s*C1(?:\s*B1\s*B2)?$"),
    ("tRTL_A1", r"^(tRT[L1l]\s*A1|RT[L1l]\s*A1|RT[L1l]\s*CH\s*A\s*D0|RT[L1l]\s*CHA\s*D0|RT[L1l]\s*A0)$"),
    ("tRTL_A2", r"^(tRT[L1l]\s*A2|RT[L1l]\s*A2|RT[L1l]\s*CH\s*A\s*D1|RT[L1l]\s*CHA\s*D1)$"),
    ("tRTL_B1", r"^(tRT[L1l]\s*B1|RT[L1l]\s*B1|RT[L1l]\s*CH\s*B\s*D0|RT[L1l]\s*CHB\s*D0|RT[L1l]\s*B0)$"),
    ("tRTL_B2", r"^(tRT[L1l]\s*B2|RT[L1l]\s*B2|RT[L1l]\s*CH\s*B\s*D1|RT[L1l]\s*CHB\s*D1)$"),
    ("tRTL_A", r"^(tRT[L1l]\s*A|RT[L1l]\s*CH\s*A|RT[L1l]\s*CHA)$"),
    ("tRTL_B", r"^(tRT[L1l]\s*B|RT[L1l]\s*CH\s*B|RT[L1l]\s*CHB)$"),
    ("tIOL_A1", r"^(t[I1l]OL\s*A1|[I1l]OL\s*A1|[I1l]OL\s*CH\s*A\s*D0|[I1l]OL\s*CHA\s*D0|[I1l]O\s*L\s*A0)$"),
    ("tIOL_A2", r"^(t[I1l]OL\s*A2|[I1l]OL\s*A2|[I1l]OL\s*CH\s*A\s*D1|[I1l]OL\s*CHA\s*D1)$"),
    ("tIOL_B1", r"^(t[I1l]OL\s*B1|[I1l]OL\s*B1|[I1l]OL\s*CH\s*B\s*D0|[I1l]OL\s*CHB\s*D0|[I1l]O\s*L\s*B0)$"),
    ("tIOL_B2", r"^(t[I1l]OL\s*B2|[I1l]OL\s*B2|[I1l]OL\s*CH\s*B\s*D1|[I1l]OL\s*CHB\s*D1)$"),
    ("tIOL_A", r"^(t[I1l]OL\s*A|[I1l]OL\s*CH\s*A|[I1l]OL\s*CHA)$"),
    ("tIOL_B", r"^(t[I1l]OL\s*B|[I1l]OL\s*CH\s*B|[I1l]OL\s*CHB)$"),
    ("IOL_Offset_A", r"^([I1l]OL\s*Offset\s*A|[I1l]OL\s*Offset\s*CHA)$"),
    ("IOL_Offset_B", r"^([I1l]OL\s*Offset\s*B|[I1l]OL\s*Offset\s*CHB)$"),
]


def resolve_timing_key(label: str):
    if not label:
        return None
    clean = re.sub(r"\s+", " ", re.sub(r"[:\(\)\[\],;_.\-/]", " ", label)).strip()
    for key, rx in TIMING_ALIASES:
        if re.match(rx, clean, re.I):
            return key
    m_in = re.search(r"\(([^)]+)\)", label)
    if m_in:
        inner = re.sub(r"\s+", " ", re.sub(r"[:\(\)\[\],;_.\-/]", " ", m_in.group(1))).strip()
        for key, rx in TIMING_ALIASES:
            if re.match(rx, inner, re.I):
                return key
    compact = re.sub(r"[:\(\)\[\],;]", "", label).strip()
    if re.match(r"^t[A-Za-z0-9_]{2,16}$", compact):
        return compact
    return None


def timing_group(key: str) -> str:
    if key in SECONDARY_ORDER:
        return "Secondary"
    if key in TERTIARY_ORDER or re.match(r"^t(RDRD|RDWR|WRRD|WRWR)", key, re.I):
        return "Tertiary"
    if key in RTL_IOL_ORDER or re.match(r"^(tRTL|tIOL|RTL|IOL|Gear)", key, re.I):
        return "RtlIol"
    return "Secondary"


def is_valid_timing_val(key: str, raw_val: str) -> bool:
    if not raw_val or key in IGNORED_KEYS:
        return False
    if key == "CR":
        return bool(re.match(r"^[123](?:[TN])?$", raw_val, re.I))
    if key == "GearMode":
        return bool(re.match(r"^[124]$", raw_val, re.I))
    if re.match(r"^(RTL|tRTL|tIOL)", key, re.I) and re.match(r"^\d{1,3}/\d{1,3}$", raw_val):
        return True
    s = re.sub(r"(MHz|[TN])$", "", raw_val, flags=re.I).strip()
    try:
        v = float(s)
    except ValueError:
        return False
    if v <= 0 or (v >= 65000 and key != "tREFI"):
        return False
    if re.match(r"^(tCL|tRCD.*|tRP|tCWL)$", key):
        return 4 <= v <= 90
    if key == "tRAS":
        return 10 <= v <= 180
    if key == "tRC":
        return 15 <= v <= 260
    if key.startswith("tRFC"):
        return 50 <= v <= 3500
    if key.startswith("tREFI"):
        return 500 <= v <= 300000
    return 1 <= v <= 1500


def merge_win32_and_ocr_tokens(w32_tokens, ocr_tokens):
    merged = list(w32_tokens)
    for ot in ocr_tokens:
        covered = False
        for wt_tok in w32_tokens:
            if (wt_tok["x"] - 3 <= ot["cx"] <= wt_tok["x"] + wt_tok["w"] + 3 and
                    wt_tok["y"] - 3 <= ot["cy"] <= wt_tok["y"] + wt_tok["h"] + 3):
                covered = True
                break
        if not covered:
            merged.append(ot)
    return merged


def pair_tokens_2d(tokens):
    result = {}
    if not tokens:
        return result

    for t in tokens:
        m = re.match(r"^\s*([A-Za-z0-9_\(\)#/\s.\-]{2,32})\s*[:=]\s*(\d+(?:[.,]\d+)?(?:/\d+)?(?:[TN])?)\s*$", t["text"])
        if m:
            k = resolve_timing_key(m.group(1))
            v = m.group(2).replace(",", ".")
            if k and k not in result and is_valid_timing_val(k, v):
                result[k] = v

    sorted_t = sorted(tokens, key=lambda t: (t["y"], t["x"]))
    for t1 in sorted_t:
        key = resolve_timing_key(t1["text"])
        lbl_end = t1

        if not key:
            neighbors = sorted(
                [
                    t for t in sorted_t
                    if t["x"] > t1["x"]
                    and abs(t["cy"] - t1["cy"]) <= max(t1["h"], t["h"]) * 0.65
                    and (t["x"] - (t1["x"] + t1["w"])) <= max(t1["h"] * 2.2, 40.0)
                ],
                key=lambda t: t["x"],
            )[:4]
            for n_cnt in (1, 2, 3, 4):
                if len(neighbors) >= n_cnt:
                    phrase = " ".join([t1["text"]] + [neighbors[idx]["text"] for idx in range(n_cnt)])
                    kn = resolve_timing_key(phrase)
                    if kn:
                        key = kn
                        lbl_end = neighbors[n_cnt - 1]
                        break

        if not key or key in result:
            continue

        right = sorted(
            [
                t for t in sorted_t
                if t["x"] >= lbl_end["x"] + lbl_end["w"] * 0.5
                and (t["x"] - (lbl_end["x"] + lbl_end["w"])) <= 95.0
                and abs(t["cy"] - lbl_end["cy"]) <= 11.0
            ],
            key=lambda t: (abs(t["cy"] - lbl_end["cy"]), t["x"]),
        )

        for rc in right:
            cand = re.sub(r"^[:=]+", "", rc["text"]).strip()
            if cand in ("", ":", "=", "--", "N/A", "Auto", "Disabled", "Enabled", "0"):
                continue
            if resolve_timing_key(cand):
                break
            if re.match(r"^(?=.*\d)[0-9Oo.,/TN]+$", cand):
                cand = cand.replace("O", "0").replace("o", "0")
            m_val = re.match(r"^(\d+(?:[.,]\d+)?(?:/\d{1,3})?(?:[TN])?)$", cand)
            if m_val:
                val = m_val.group(1).replace(",", ".")
                if is_valid_timing_val(key, val):
                    result[key] = val
                    break
    return result


def validate_atc_map(raw_map: dict):
    valid = {}
    for k, v in raw_map.items():
        if k == "tRCD_tRP" and is_valid_timing_val("tRCD", v):
            valid.setdefault("tRCD", v)
            valid.setdefault("tRP", v)
        elif is_valid_timing_val(k, v):
            valid[k] = v

    prim_cnt = sum(1 for pk in ("tCL", "tRCD", "tRCDWR", "tRP", "tRAS") if pk in valid)
    ok = (prim_cnt >= 3 or len(valid) >= 6)
    return ok, valid, f"primary={prim_cnt}, total={len(valid)}"


def find_atc_window(hint: str):
    excluded = {"explorer", "chrome", "msedge", "firefox", "opera", "brave", "notepad", "python", "pythonw", "powershell", "pwsh", "cmd", "windowsterminal", "code"}
    wins = list_visible_windows()
    hint_low = (hint or "").strip().lower()
    if hint_low:
        for w in wins:
            if w["proc"].lower() in excluded:
                continue
            if hint_low in w["title"].lower() or hint_low in w["proc"].lower():
                return w
    for w in wins:
        if re.match(r"^(AsrTC|TimingConfig|MemTweakIt|ZenTimings)", w["proc"], re.I):
            return w
    for w in wins:
        if w["proc"].lower() in excluded:
            continue
        if any(p in w["title"].lower() for p in ("timing configurator", "timingconfigurator", "memtweakit", "zentimings", "asrtc")):
            return w
    return None


def format_primary_str(cl, rcd, rcdwr, rp, ras, cr):
    if not (cl and rcd and rp and ras):
        return ""
    parts = [cl, rcd]
    if rcdwr:
        parts.append(rcdwr)
    parts.extend([rp, ras])
    base = "-".join(parts)
    if cr:
        cr_n = re.sub(r"[TN]$", "", str(cr), flags=re.I).strip()
        return f"{base} CR{cr_n}"
    return base


def collect_all_timings(settings: dict, aida_data: dict):
    raw_sub = {}
    sources = []

    aida_prim = {"tCL": "", "tRCD": "", "tRCDWR": "", "tRP": "", "tRAS": "", "CR": ""}
    m_a = re.match(r"^(\d+)-(\d+)-(\d+)-(\d+)(?:\s*CR(\d))?", aida_data.get("primary_timings", ""))
    if m_a:
        aida_prim["tCL"], aida_prim["tRCD"], aida_prim["tRP"], aida_prim["tRAS"] = m_a.group(1), m_a.group(2), m_a.group(3), m_a.group(4)
        if m_a.group(5):
            aida_prim["CR"] = m_a.group(5)

    atc_valid = False
    atc_notice = ""
    atc_prim = {"tCL": "", "tRCD": "", "tRCDWR": "", "tRP": "", "tRAS": "", "CR": ""}
    win32_cnt = ocr_cnt = 0
    atc_debug = "Timing utility disabled in settings"

    if settings.get("read_atc", True):
        win = find_atc_window(settings.get("atc_window_hint", ""))
        if not win:
            atc_debug = "Timing utility window not found"
            log(atc_debug)
        else:
            hwnd = win["hwnd"]
            atc_debug = f"[{win['proc']} | '{win['title']}']"

            w32_tokens = read_win32_child_tokens(hwnd)
            win32_cnt = len(w32_tokens)
            log(f"ATC WM_GETTEXT tokens={win32_cnt}")

            ocr_toks = []
            if not win["iconic"]:
                img = grab_window_image(hwnd)
                if img is not None:
                    try:
                        img.save(os.path.join(os.environ.get("TEMP", "."), "AidaToExcel_atc.png"))
                    except Exception:
                        pass
                    ocr_toks = ocr_image_tokens(img, scale=2.5)
                    ocr_cnt = len(ocr_toks)
                    log(f"ATC RapidOCR tokens={ocr_cnt}")

            merged_tokens = merge_win32_and_ocr_tokens(w32_tokens, ocr_toks)
            raw_map = pair_tokens_2d(merged_tokens)

            atc_valid, valid_map, reason = validate_atc_map(raw_map)
            if atc_valid:
                for k, v in valid_map.items():
                    if k in PRIMARY_KEYS:
                        atc_prim[k] = v
                    else:
                        raw_sub[k] = v
                sources.append(f"ATC({win['proc'] or win['title']})")
            else:
                log(f"ATC validation failed: {reason}")
                atc_notice = "ATC minimized" if win["iconic"] else f"ATC validation failed ({reason})"

    fb = (settings.get("fallback_timings") or "").strip()
    if fb:
        for part in re.split(r"[;,\r\n]+", fb):
            m = re.match(r"^\s*([A-Za-z0-9_]+)\s*=\s*(.+?)\s*$", part)
            if m:
                fk, fv = m.group(1), m.group(2).strip()
                if fk in PRIMARY_KEYS:
                    if not atc_prim[fk]:
                        atc_prim[fk] = fv
                elif fk not in raw_sub:
                    raw_sub[fk] = fv
        if not atc_valid:
            sources.append("Manual")

    final_primary = ""
    if atc_valid:
        final_primary = format_primary_str(
            atc_prim["tCL"] or aida_prim["tCL"],
            atc_prim["tRCD"] or aida_prim["tRCD"],
            atc_prim["tRCDWR"],
            atc_prim["tRP"] or aida_prim["tRP"],
            atc_prim["tRAS"] or aida_prim["tRAS"],
            atc_prim["CR"] or aida_prim["CR"],
        )
    if not final_primary:
        final_primary = aida_data.get("primary_timings", "")
        if final_primary and "AIDA" not in sources:
            sources.append("AIDA")

    if atc_notice:
        sources.append(atc_notice)
    if not sources:
        sources.append("None")

    ordered_sub = {}
    groups_map = {}
    for k in SECONDARY_ORDER:
        if k in raw_sub:
            ordered_sub[k] = raw_sub[k]
            groups_map[k] = "Secondary"
    for k in raw_sub:
        if k not in ordered_sub and timing_group(k) == "Secondary":
            ordered_sub[k] = raw_sub[k]
            groups_map[k] = "Secondary"

    tertiary_groups = [
        ("tRDRD (sg/dg/dr/dd)", ("tRDRD_sg", "tRDRD_dg", "tRDRD_dr", "tRDRD_dd")),
        ("tRDWR (sg/dg/dr/dd)", ("tRDWR_sg", "tRDWR_dg", "tRDWR_dr", "tRDWR_dd")),
        ("tWRRD (sg/dg/dr/dd)", ("tWRRD_sg", "tWRRD_dg", "tWRRD_dr", "tWRRD_dd")),
        ("tWRWR (sg/dg/dr/dd)", ("tWRWR_sg", "tWRWR_dg", "tWRWR_dr", "tWRWR_dd")),
    ]
    grouped_keys = set()
    for grp_col, grp_keys in tertiary_groups:
        grouped_keys.update(grp_keys)
        if any(gk in raw_sub for gk in grp_keys):
            ordered_sub[grp_col] = "/".join(str(raw_sub.get(gk, "-")) for gk in grp_keys)
            groups_map[grp_col] = "Tertiary"
    for k in raw_sub:
        if k not in grouped_keys and k not in ordered_sub and timing_group(k) == "Tertiary":
            ordered_sub[k] = raw_sub[k]
            groups_map[k] = "Tertiary"

    for k in RTL_IOL_ORDER:
        if k in raw_sub:
            ordered_sub[k] = raw_sub[k]
            groups_map[k] = "RtlIol"
    for k in raw_sub:
        if k not in grouped_keys and k not in ordered_sub:
            ordered_sub[k] = raw_sub[k]
            groups_map[k] = timing_group(k)

    return {
        "source": " + ".join(sources),
        "atc_valid": atc_valid,
        "primary_string": final_primary,
        "sub_timings": ordered_sub,
        "groups_map": groups_map,
        "diag": f"{atc_debug} | Win32={win32_cnt}, OCR={ocr_cnt}",
    }


# -------------------- Excel (openpyxl) --------------------
def values_changed(prev_val, new_val) -> bool:
    s1 = ("" if prev_val is None else str(prev_val)).strip()
    s2 = ("" if new_val is None else str(new_val)).strip()
    if s1 == "" and s2 == "":
        return False
    if s1 == "" or s2 == "":
        return True
    try:
        n1 = float(s1.replace(",", "."))
        n2 = float(s2.replace(",", "."))
        return abs(n1 - n2) > 0.0001
    except ValueError:
        return s1.lower() != s2.lower()


def header_fill_for(col_name: str, groups_map: dict):
    if col_name == "Primary Timings":
        return PatternFill("solid", fgColor="D9EAFF")
    grp = groups_map.get(col_name)
    if grp == "Secondary":
        return PatternFill("solid", fgColor="E2F4E0")
    if grp == "Tertiary":
        return PatternFill("solid", fgColor="EDE4FA")
    if grp == "RtlIol":
        return PatternFill("solid", fgColor="FFEEDB")
    return PatternFill("solid", fgColor="EEF0F4")


def autofit_columns(ws):
    try:
        f_reg = tkfont.Font(family="Calibri", size=11, weight="normal")
        f_bold = tkfont.Font(family="Calibri", size=11, weight="bold")
        zero_w = max(1, f_reg.measure("0"))
    except Exception:
        f_reg = f_bold = None
        zero_w = 7

    for c in range(1, ws.max_column + 1):
        col_letter = get_column_letter(c)
        best_w = 2.0
        for r in range(1, ws.max_row + 1):
            cell = ws.cell(row=r, column=c)
            if cell.value is None:
                continue
            s = str(cell.value)
            is_bold = bool(cell.font and cell.font.bold)
            for part in (s.splitlines() or [""]):
                if f_reg is not None:
                    px = (f_bold if is_bold else f_reg).measure(part)
                    w = (px / zero_w) + 0.85
                else:
                    w = len(part) * (1.05 if is_bold else 0.95) + 0.9
                if w > best_w:
                    best_w = w
        ws.column_dimensions[col_letter].width = round(min(max(best_w, 3.0), 120.0), 2)


def append_to_excel(path: str, aida: dict, timings: dict, settings: dict):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    if os.path.exists(path):
        wb = openpyxl.load_workbook(path)
        ws = wb.active
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Memory Benchmarks"

    show_changed_col = bool(settings.get("show_changed_col", True))
    highlight_changed = bool(settings.get("highlight_changed", True))

    row_data = {
        "Date & Time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Read (MB/s)": aida["read"],
        "Write (MB/s)": aida["write"],
        "Copy (MB/s)": aida["copy"],
        "Latency (ns)": aida["latency"],
        "Primary Timings": timings["primary_string"],
    }
    if show_changed_col:
        row_data["Changed (vs prev.)"] = ""

    for k, v in timings["sub_timings"].items():
        try:
            f = float(str(v).replace(",", "."))
            row_data[k] = int(f) if f.is_integer() else f
        except ValueError:
            row_data[k] = v

    col_index = {}
    last_col = 0
    for c in range(1, ws.max_column + 1):
        hv = ws.cell(row=1, column=c).value
        if hv is not None and str(hv).strip():
            col_index[str(hv).strip()] = c
            last_col = c

    for key in row_data:
        if key not in col_index:
            last_col += 1
            hc = ws.cell(row=1, column=last_col, value=key)
            hc.font = Font(bold=True)
            hc.fill = header_fill_for(key, timings["groups_map"])
            col_index[key] = last_col

    next_row = 2 if ws.max_row <= 1 else ws.max_row + 1
    skip_cmp = {"Date & Time", "Read (MB/s)", "Write (MB/s)", "Copy (MB/s)", "Latency (ns)", "Changed (vs prev.)"}
    changed = []
    diff_fill = PatternFill("solid", fgColor="FFF3CD")

    for key, val in row_data.items():
        c_idx = col_index[key]
        cell = ws.cell(row=next_row, column=c_idx, value=val)
        cell.font = Font(bold=False)
        if next_row > 2 and key not in skip_cmp and (show_changed_col or highlight_changed):
            prev_val = ws.cell(row=next_row - 1, column=c_idx).value
            if values_changed(prev_val, val):
                if highlight_changed:
                    cell.font = Font(bold=True)
                    cell.fill = diff_fill
                if show_changed_col:
                    short = "Primary" if key == "Primary Timings" else key
                    changed.append(f"{short}: {'' if prev_val is None else prev_val}->{val}")

    if show_changed_col and "Changed (vs prev.)" in col_index:
        diff_cell = ws.cell(row=next_row, column=col_index["Changed (vs prev.)"])
        diff_cell.value = ("Baseline" if next_row == 2 else ("; ".join(changed) if changed else "No changes"))

    autofit_columns(ws)

    try:
        wb.save(path)
        return True, ""
    except PermissionError:
        return False, "Close the open Excel file before saving a new row."
    except Exception as e:
        return False, f"Failed to save Excel file: {e}"


# -------------------- Application (Tray + Hotkey + GUI) --------------------
class BenchLoggerApp:
    def __init__(self):
        self.settings = load_settings()
        self.root = tk.Tk()
        self.root.withdraw()
        self.busy = False
        self.hotkey_tid = None
        self.hotkey_ready = threading.Event()
        self.tray = self._build_tray()
        self._start_hotkey_thread()
        threading.Thread(target=get_ocr, daemon=True).start()

    def _make_icon_image(self):
        img = Image.new("RGBA", (64, 64), (24, 58, 108, 255))
        d = ImageDraw.Draw(img)
        d.rounded_rectangle((4, 4, 60, 60), radius=12, outline=(110, 185, 255, 255), width=3)
        d.rectangle((14, 34, 24, 50), fill=(110, 220, 160, 255))
        d.rectangle((27, 22, 37, 50), fill=(120, 200, 255, 255))
        d.rectangle((40, 14, 50, 50), fill=(255, 210, 110, 255))
        return img

    def _build_tray(self):
        menu = pystray.Menu(
            pystray.MenuItem("Capture & Log Now", lambda: self.root.after(0, lambda: self.run_capture(False))),
            pystray.MenuItem("Settings...", lambda: self.root.after(0, self.open_settings)),
            pystray.MenuItem("Open Excel / Folder", lambda: self.root.after(0, self.open_excel_or_dir)),
            pystray.MenuItem("Open Log", lambda: self.root.after(0, self.open_log)),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("Exit", lambda: self.root.after(0, self.quit_app)),
        )
        return pystray.Icon("AidaToExcel", self._make_icon_image(), "AidaToExcel (Admin)", menu)

    def notify(self, msg: str, title: str = "AidaToExcel", is_err: bool = False):
        if not self.settings.get("show_balloons", True) and not is_err:
            return
        try:
            self.tray.notify(msg[:240], title)
        except Exception:
            pass

    def _hotkey_loop(self):
        class MSG(ctypes.Structure):
            _fields_ = [
                ("hwnd", wt.HWND), ("message", wt.UINT), ("wParam", wt.WPARAM),
                ("lParam", wt.LPARAM), ("time", wt.DWORD), ("pt", wt.POINT),
            ]

        msg = MSG()
        user32.PeekMessageW(ctypes.byref(msg), None, 0, 0, 0)
        self.hotkey_tid = kernel32.GetCurrentThreadId()
        self.hotkey_ready.set()

        mods = 0x4000  # MOD_NOREPEAT
        if self.settings.get("mod_alt"):
            mods |= 0x0001
        if self.settings.get("mod_ctrl"):
            mods |= 0x0002
        if self.settings.get("mod_shift"):
            mods |= 0x0004
        if self.settings.get("mod_win"):
            mods |= 0x0008

        k = str(self.settings.get("hotkey", "A")).strip().upper()
        vk = ord("A")
        if re.match(r"^[A-Z0-9]$", k):
            vk = ord(k)
        elif re.match(r"^F(\d{1,2})$", k):
            n = int(k[1:])
            if 1 <= n <= 12:
                vk = 0x70 + (n - 1)

        if not user32.RegisterHotKey(None, 1, mods, vk):
            self.root.after(0, lambda: self.notify("Hotkey is already in use. Change it in Settings.", is_err=True))

        while user32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
            if msg.message == 0x0312:
                self.root.after(0, lambda: self.run_capture(False))
        user32.UnregisterHotKey(None, 1)

    def _start_hotkey_thread(self):
        if self.hotkey_tid:
            user32.PostThreadMessageW(self.hotkey_tid, 0x0012, 0, 0)
            self.hotkey_tid = None
        self.hotkey_ready.clear()
        t = threading.Thread(target=self._hotkey_loop, daemon=True)
        t.start()
        self.hotkey_ready.wait(timeout=2.0)

    def run_capture(self, dry_run: bool = False):
        if self.busy:
            return "Capture is already running..."
        self.busy = True
        try:
            aida = read_aida_benchmark()
            if not aida["ok"]:
                if dry_run:
                    return aida["error"]
                self.notify(aida["error"], is_err=True)
                return ""

            timings = collect_all_timings(self.settings, aida)
            if dry_run:
                sec = [f"{k}={v}" for k, v in timings["sub_timings"].items() if timings["groups_map"].get(k) == "Secondary"]
                ter = [f"{k}={v}" for k, v in timings["sub_timings"].items() if timings["groups_map"].get(k) == "Tertiary"]
                rtl = [f"{k}={v}" for k, v in timings["sub_timings"].items() if timings["groups_map"].get(k) == "RtlIol"]
                return (
                    f"AIDA: R={aida['read']} W={aida['write']} C={aida['copy']} L={aida['latency']} ns\n"
                    f"Primary: {timings['primary_string']}\n"
                    f"Source: {timings['source']}\n"
                    f"Diagnostics: {timings['diag']}\n\n"
                    f"Secondary ({len(sec)}): {', '.join(sec)}\n\n"
                    f"Tertiary ({len(ter)}): {', '.join(ter)}\n\n"
                    f"RTL/IOL ({len(rtl)}): {', '.join(rtl)}"
                )

            ok, err = append_to_excel(self.settings["excel_path"], aida, timings, self.settings)
            if ok:
                msg = f"Logged: R={aida['read']} W={aida['write']} C={aida['copy']} L={aida['latency']} | {timings['primary_string']} | Fields: {len(timings['sub_timings'])}"
                log(msg)
                self.notify(msg)
            else:
                self.notify(err, is_err=True)
            return ""
        except Exception as e:
            log(f"run_capture exception: {e}")
            if dry_run:
                return f"Error: {e}"
            self.notify(f"Error: {e}", is_err=True)
            return ""
        finally:
            self.busy = False

    def open_settings(self):
        win = tk.Toplevel(self.root)
        win.title("AidaToExcel Settings")
        win.geometry("560x535")
        win.resizable(False, False)

        pad = {"padx": 12, "pady": 4}
        tk.Label(win, text="Excel File (.xlsx):").pack(anchor="w", **pad)
        f_path = tk.Frame(win)
        f_path.pack(fill="x", padx=12)
        v_path = tk.StringVar(value=self.settings["excel_path"])
        tk.Entry(f_path, textvariable=v_path).pack(side="left", fill="x", expand=True)

        def pick_file():
            p = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], initialfile=os.path.basename(v_path.get()))
            if p:
                v_path.set(p)

        tk.Button(f_path, text="...", width=4, command=pick_file).pack(side="right", padx=(6, 0))

        tk.Label(win, text="Global Hotkey:").pack(anchor="w", padx=12, pady=(10, 2))
        f_hk = tk.Frame(win)
        f_hk.pack(fill="x", padx=12)
        v_ctrl = tk.BooleanVar(value=self.settings["mod_ctrl"])
        v_alt = tk.BooleanVar(value=self.settings["mod_alt"])
        v_shift = tk.BooleanVar(value=self.settings["mod_shift"])
        v_win = tk.BooleanVar(value=self.settings["mod_win"])
        v_key = tk.StringVar(value=self.settings["hotkey"])
        tk.Checkbutton(f_hk, text="Ctrl", variable=v_ctrl).pack(side="left")
        tk.Checkbutton(f_hk, text="Alt", variable=v_alt).pack(side="left")
        tk.Checkbutton(f_hk, text="Shift", variable=v_shift).pack(side="left")
        tk.Checkbutton(f_hk, text="Win", variable=v_win).pack(side="left")
        keys = [chr(c) for c in range(65, 91)] + [f"F{i}" for i in range(1, 13)]
        ttk.Combobox(f_hk, textvariable=v_key, values=keys, state="readonly", width=6).pack(side="left", padx=10)

        v_read_atc = tk.BooleanVar(value=self.settings["read_atc"])
        tk.Checkbutton(win, text="Read all timings from utility window (ATC / MemTweakIt / ZenTimings):", variable=v_read_atc).pack(anchor="w", padx=12, pady=(10, 2))

        f_atc = tk.Frame(win)
        f_atc.pack(fill="x", padx=12)
        v_atc_hint = tk.StringVar(value=self.settings["atc_window_hint"])
        cmb_wins = ttk.Combobox(f_atc, textvariable=v_atc_hint)
        cmb_wins.pack(side="left", fill="x", expand=True)

        def refresh_win_list():
            items = []
            for w in list_visible_windows():
                label = w["title"] or w["proc"]
                if label and label not in items:
                    items.append(label)
            cmb_wins["values"] = items

        refresh_win_list()
        tk.Button(f_atc, text="Refresh List", command=refresh_win_list).pack(side="right", padx=(6, 0))

        tk.Label(win, text="Fallback / Manual Timings (e.g. tRFC=560; tREFI=32768):").pack(anchor="w", padx=12, pady=(10, 2))
        txt_fb = tk.Text(win, height=5)
        txt_fb.pack(fill="x", padx=12)
        txt_fb.insert("1.0", self.settings.get("fallback_timings", ""))

        v_show_changed = tk.BooleanVar(value=self.settings.get("show_changed_col", True))
        tk.Checkbutton(win, text="Add 'Changed (vs prev.)' summary column", variable=v_show_changed).pack(anchor="w", padx=12, pady=(8, 2))

        v_highlight = tk.BooleanVar(value=self.settings.get("highlight_changed", True))
        tk.Checkbutton(win, text="Bold & highlight changed timings vs previous run", variable=v_highlight).pack(anchor="w", padx=12, pady=2)

        v_balloons = tk.BooleanVar(value=self.settings["show_balloons"])
        tk.Checkbutton(win, text="Show notifications on successful capture", variable=v_balloons).pack(anchor="w", padx=12, pady=2)

        f_btn = tk.Frame(win)
        f_btn.pack(fill="x", padx=12, pady=12)

        def do_test():
            self.settings["read_atc"] = v_read_atc.get()
            self.settings["atc_window_hint"] = v_atc_hint.get().strip()
            self.settings["fallback_timings"] = txt_fb.get("1.0", "end").strip()
            win.config(cursor="watch")
            win.update_idletasks()
            try:
                report = self.run_capture(dry_run=True)
            finally:
                win.config(cursor="")
            messagebox.showinfo("Recognition Test Result", report, parent=win)

        def do_save():
            self.settings["excel_path"] = v_path.get().strip()
            self.settings["mod_ctrl"] = v_ctrl.get()
            self.settings["mod_alt"] = v_alt.get()
            self.settings["mod_shift"] = v_shift.get()
            self.settings["mod_win"] = v_win.get()
            self.settings["hotkey"] = v_key.get()
            self.settings["read_atc"] = v_read_atc.get()
            self.settings["atc_window_hint"] = v_atc_hint.get().strip()
            self.settings["fallback_timings"] = txt_fb.get("1.0", "end").strip()
            self.settings["show_changed_col"] = v_show_changed.get()
            self.settings["highlight_changed"] = v_highlight.get()
            self.settings["show_balloons"] = v_balloons.get()
            save_settings(self.settings)
            self._start_hotkey_thread()
            win.destroy()

        tk.Button(f_btn, text="Test Recognition", width=18, command=do_test).pack(side="left")
        tk.Button(f_btn, text="Cancel", width=10, command=win.destroy).pack(side="right", padx=(6, 0))
        tk.Button(f_btn, text="Save", width=12, command=do_save).pack(side="right")

    def open_excel_or_dir(self):
        p = self.settings["excel_path"]
        if os.path.exists(p):
            os.startfile(p)
        elif os.path.isdir(os.path.dirname(p)):
            os.startfile(os.path.dirname(p))

    def open_log(self):
        if os.path.exists(LOG_FILE):
            os.startfile(LOG_FILE)

    def quit_app(self):
        if self.hotkey_tid:
            user32.PostThreadMessageW(self.hotkey_tid, 0x0012, 0, 0)
        try:
            self.tray.stop()
        except Exception:
            pass
        self.root.quit()

    def run(self):
        self.tray.run_detached()
        self.root.after(400, lambda: self.notify("Running in system tray (Administrator)."))
        self.root.mainloop()


if __name__ == "__main__":
    BenchLoggerApp().run()