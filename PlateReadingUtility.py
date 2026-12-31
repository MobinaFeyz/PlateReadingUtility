# -*- coding: utf-8 -*-
"""
OCR Plate Review App (RTL)
"""

import os
import re
import ctypes
import json
import shutil
import subprocess
import sys
import threading
import time
from datetime import datetime
import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk, filedialog, messagebox, simpledialog
  
try:
    from PIL import Image, ImageTk
except ImportError:
    print("Pillow is required: pip install pillow")
    sys.exit(1)

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.utils import get_column_letter
except ImportError:
    print("openpyxl is required: pip install openpyxl")
    sys.exit(1)

try:
    import requests
    _HAS_REQUESTS = True
except ImportError:
    _HAS_REQUESTS = False

try:
    from bidi.algorithm import get_display
    _HAS_BIDI = True
except ImportError:
    _HAS_BIDI = False

try:
    import arabic_reshaper
    _HAS_RESHAPER = True
except ImportError:
    _HAS_RESHAPER = False

PLATE_FONT_NAME = "B Koodak"
PLATE_FONT_FALLBACK = "Tahoma"

# ---- Base plate segment widths as fractions of the rendered image width.
#      Ordered from RIGHT-most segment to LEFT.  These are only the
#      *baseline* proportions; actual widths expand to fit content and
#      shrink back when the total would overflow the strip.
PLATE_SEGMENT_WIDTHS = [0.2215, 0.28, 0.1715, 0.1930]

# -------------------------------------------------------------- Plate mode
AI_APPROVED_STATUS = "تایید هوش مصنوعی"
YOLO_PLATE_COLUMN = "YOLO"
CNN_PLATE_COLUMN = "CNN"

STATUS_OPTIONS = ["درست", "اشتباه", "تکراری", "مخدوش", "بدون پلاک",
                  AI_APPROVED_STATUS]
DEFAULT_STATUS = "درست"
NO_PLATE_STATUS = "بدون پلاک"
WRONG_STATUS = "اشتباه"
DUPLICATE_STATUS = "تکراری"
CORRUPTED_STATUS = "مخدوش"

CORRECT_SUBTYPE_HARD = "تشخیص سخت"
CORRECT_SUBTYPE_OPTIONS = [CORRECT_SUBTYPE_HARD]

STATUS_FILL_COLORS = {
    "اشتباه": "FFC7CE",
    "تکراری": "BDD7EE",
    "مخدوش": "FFEB9C",
    "بدون پلاک": "D9D9D9",
    AI_APPROVED_STATUS: "EFFFEF",
}
STATUS_FONT_COLORS = {
    "اشتباه": "9C0006",
    "تکراری": "1F4E79",
    "مخدوش": "9C6500",
    "بدون پلاک": "595959",
    AI_APPROVED_STATUS: "1B5E20",
}

WRONG_SUBTYPE_MISREAD = "کاراکتر اشتباه خوانده شده"
WRONG_SUBTYPE_UNREADABLE = "ناخوانا"
WRONG_SUBTYPE_OTHER = "غیره"
WRONG_SUBTYPE_OPTIONS = [WRONG_SUBTYPE_MISREAD, WRONG_SUBTYPE_UNREADABLE, WRONG_SUBTYPE_OTHER]

WRONG_PLATES_DATASET_DIR = r"\\192.168.0.2\Dataset-Offile3\WrongPlatesDataSet"

WRONG_CHAR_INDEX_COLUMN = "ایندکس کاراکتر اشتباه"
WRONG_CHAR_CORRECT_COLUMN = "کاراکتر درست"
WRONG_CHAR_OCR_COLUMN = "کاراکتر اشتباه خوانده‌شده"
CORRECT_SUBTYPE_COLUMN = "زیروضعیت درست"
DUPLICATE_REF_COLUMN = "تکراری با ردیف"

# -------------------------------------------------------------- AI comparison
PLATE_CLASS_TO_CHAR = {
    0: "0", 1: "1", 2: "2", 3: "3", 4: "4",
    5: "5", 6: "6", 7: "7", 8: "8", 9: "9",
    10: "ا", 11: "ب", 12: "ج", 13: "د", 14: "س",
    15: "ص", 16: "ط", 17: "ق", 18: "ل", 19: "م",
    20: "ن", 21: "و", 22: "ه", 23: "ی", 24: "ع",
    25: "ت", 26: "ژ", 27: "پ", 28: "D", 29: "S",
    30: "گ", 31: "ز", 32: "ش", 33: "ف", 34: "ک",
    35: "ث",
}

_PERSIAN_DIGITS = '۰۱۲۳۴۵۶۷۸۹'
_ARABIC_DIGITS = '٠١٢٣٤٥٦٧٨٩'


def _normalize_plate_digit(ch):
    if ch in _PERSIAN_DIGITS:
        return str(_PERSIAN_DIGITS.index(ch))
    if ch in _ARABIC_DIGITS:
        return str(_ARABIC_DIGITS.index(ch))
    return ch


def _format_count_pct(count, total):
    """Render a count together with its percentage, e.g. ``3 (15.0%)``.

    The percentage is rounded to one decimal half-away-from-zero, matching
    Excel's ``0.0%`` number format applied to the same fraction, so it
    corresponds exactly to the relative report sheet.
    """
    try:
        count_num = int(count)
    except (TypeError, ValueError):
        count_num = count
    try:
        pct = (count / total * 100.0) if total else 0.0
    except (TypeError, ZeroDivisionError):
        pct = 0.0
    # round half away from zero (Excel behaviour), not Python banker's rounding
    rounded = _round_half_away(pct, 1)
    return f"{count_num} ({rounded}%)"


def _round_half_away(value, ndigits=1):
    """Round half away from zero to ``ndigits`` decimals (Excel-style)."""
    from decimal import Decimal, ROUND_HALF_UP
    try:
        quantum = Decimal(1).scaleb(-ndigits)
        d = Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP)
    except Exception:
        return round(value, ndigits)
    # normalize -0 -> 0 and drop trailing zeros for a clean display
    if d == 0:
        d = abs(d)
    s = format(d, "f")
    return s


def _speed_is_zero(value):
    """True if a speed cell holds a numeric zero (non-empty).

    Matches Excel ``COUNTIF(range,0)`` semantics used by «سرعت صفر» in
    the generated report: numeric zero, or a string that parses as zero.
    Empty cells and non-numeric text are not counted.
    """
    if value is None or isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return value == 0
    s = str(value).strip()
    if not s or not s.isascii():
        return False  # Excel COUNTIF(range,0) wouldn't match such text
    try:
        return float(s) == 0
    except ValueError:
        return False


# -------------------------------------------------------------- Type mode
TYPE_STATUS_OPTIONS = ["درست", "نادرست"]
TYPE_DEFAULT_STATUS = "درست"
TYPE_STATUS_FILL_COLORS = {"نادرست": "E4C1F9"}
TYPE_STATUS_FONT_COLORS = {"نادرست": "5C2D91"}

# -------------------------------------------------------------- Image analysis mode
IMAGE_MAIN_APPROVE = "تایید"
IMAGE_MAIN_DISAPPROVE = "عدم تایید"
IMAGE_MAIN_OPTIONS = [IMAGE_MAIN_APPROVE, IMAGE_MAIN_DISAPPROVE]

IMAGE_SUB_GREAT = "عالی"
IMAGE_SUB_BAD = "خیلی بد"

IMAGE_STATE_APPROVE = "تایید"
IMAGE_STATE_APPROVE_GREAT = "تایید - عالی"
IMAGE_STATE_DISAPPROVE = "عدم تایید"
IMAGE_STATE_DISAPPROVE_BAD = "عدم تایید - خیلی بد"
IMAGE_STATE_UNSELECTED = "بدون انتخاب"
IMAGE_STATE_OPTIONS = [
    IMAGE_STATE_UNSELECTED,
    IMAGE_STATE_APPROVE,
    IMAGE_STATE_APPROVE_GREAT,
    IMAGE_STATE_DISAPPROVE,
    IMAGE_STATE_DISAPPROVE_BAD,
]
IMAGE_STATE_DEFAULT = ""
IMAGE_ANALYSIS_DATASET_DIRNAME = "تحلیل عکس"

MODE_PLATE = "plate"
MODE_TYPE = "type"
MODE_MISSED = "missed"
MODE_IMAGE_ANALYSIS = "image_analysis"

MODE_LABELS = {
    MODE_PLATE: "پلاک‌خوانی",
    MODE_TYPE: "تشخیص تایپ",
    MODE_MISSED: "تست میسد",
    MODE_IMAGE_ANALYSIS: "تحلیل عکس",
}

MISSED_VIDEO_FILETYPES = [
    ("Video files", "*.mp4 *.mkv *.avi *.mov *.ts *.m4v *.wmv *.mpg *.mpeg *.flv"),
    ("All files", "*.*"),
]

PLATE_CONTROLS_HEIGHT_FRAC = 0.36

COLOR_BG = "#F3F5F9"
COLOR_CARD = "#FFFFFF"
COLOR_BORDER = "#D8DEE9"
COLOR_ACCENT = "#3B63E0"
COLOR_ACCENT_DARK = "#2A48B0"
COLOR_TEXT = "#1F2A44"
COLOR_MUTED = "#6B7280"

SUMMARY_BADGE_COLORS = {
    "اشتباه": ("#FBDCDF", "#9C0006"),
    "تکراری": ("#D6E4F7", "#1F4E79"),
    "مخدوش": ("#FDF1C7", "#9C6500"),
    "بدون پلاک": ("#E7E9EC", "#595959"),
    "نادرست": ("#F1E0FA", "#5C2D91"),
    "میسد": ("#FFF3CD", "#856404"),
    "تایید": ("#DFF5E1", "#1E7B34"),
    "تایید - عالی": ("#C8E6C9", "#1B5E20"),
    "عدم تایید": ("#FDE2D2", "#833C00"),
    "عدم تایید - خیلی بد": ("#F8BBD0", "#880E4F"),
    "بدون انتخاب": ("#E7E9EC", "#595959"),
    AI_APPROVED_STATUS: ("#C8E6C9", "#1B5E20"),
}

HYPERLINK_RE = re.compile(r'HYPERLINK\(\s*"([^"]+)"', re.IGNORECASE)
PLATE_PATTERN = re.compile(r'^\s*(\d+)\s+(\d+)([^\d]+)(\d+)\s*$')

NO_PLATE_PATTERNS = [
    r'^\s*NoPlate\s*$',
    r'^\s*00\s+000الف00\s*$',
]

API_DEFAULT_URL = "http://192.168.0.2:9090/predict"
API_BATCH_SIZE = 20
API_TIMEOUT_SEC = 120

MISSED_COUNT_COLUMN = "تعداد میسد"

# -------------------------------------------------------------- Day / night
DAY_NIGHT_DAY = "روز"
DAY_NIGHT_NIGHT = "شب"
DAY_NIGHT_OPTIONS = [DAY_NIGHT_DAY, DAY_NIGHT_NIGHT]

# ------------------------------------------------- Final system-status report
# Every project folder must contain this workbook; it is created if missing
# and updated after each تولید گزارش, keyed on KarabinID.
FINAL_STATUS_FILE_NAME = "گزارش نهایی وضعیت سامانه‌ها.xlsx"

# Final-status workbook is stored ONLY in the project folder:
#   \\192.168.0.102\karabin-export-and-calibration\Export and Test Data\<Project name>
FINAL_STATUS_BASE_PATH = (
    r"\\192.168.0.102\karabin-export-and-calibration\Export and Test Data"
)
FINAL_STATUS_KARABIN_COLUMN = "KarabinID"
FINAL_STATUS_SYSTEM_COLUMN = "نام سامانه"
FINAL_STATUS_ERROR_COLUMN = "خطا"
FINAL_STATUS_CORRUPTED_COLUMN = "مخدوش"
FINAL_STATUS_CORRECT_COLUMN = "درست"
FINAL_STATUS_TYPE_WRONG_COLUMN = "تایپ اشتباه"
FINAL_STATUS_ZERO_SPEED_COLUMN = "سرعت صفر"
FINAL_STATUS_DAY_NIGHT_COLUMN = "روز/شب"
FINAL_STATUS_MISSED_COLUMN = "تست میسد"
FINAL_STATUS_NIGHT_EVAL_COLUMN = "ارزیابی تصاویر شب"
FINAL_STATUS_CHECKER_COLUMN = "بررسی کننده"
FINAL_STATUS_REVIEWER_COLUMN = "توضیحات بررسی‌کننده"

FINAL_STATUS_HEADERS = [
    FINAL_STATUS_KARABIN_COLUMN,
    FINAL_STATUS_SYSTEM_COLUMN,
    FINAL_STATUS_ERROR_COLUMN,
    FINAL_STATUS_CORRUPTED_COLUMN,
    FINAL_STATUS_CORRECT_COLUMN,
    FINAL_STATUS_TYPE_WRONG_COLUMN,
    FINAL_STATUS_ZERO_SPEED_COLUMN,
    FINAL_STATUS_DAY_NIGHT_COLUMN,
    FINAL_STATUS_MISSED_COLUMN,
    FINAL_STATUS_NIGHT_EVAL_COLUMN,
    FINAL_STATUS_CHECKER_COLUMN,
    FINAL_STATUS_REVIEWER_COLUMN,
]

# Filled manually by the user; never overwritten automatically.
FINAL_STATUS_MANUAL_COLUMNS = [
    FINAL_STATUS_NIGHT_EVAL_COLUMN,
    FINAL_STATUS_REVIEWER_COLUMN,
]

SPEED_COLUMN_NAME = "سرعت"
TYPE_WRONG_STATUS = "نادرست"

CHAR_SELECTED_BG = "#FFD54F"
CHAR_SELECTED_FG = "#5C2D91"
CHAR_CORRECTED_BG = "#C8E6C9"
CHAR_CORRECTED_FG = "#1B5E20"


def is_no_plate_placeholder(text):
    if not text:
        return True
    text_str = str(text).strip()
    for pattern in NO_PLATE_PATTERNS:
        if re.match(pattern, text_str, re.IGNORECASE):
            return True
    return False


_ASCII_TO_PERSIAN_DIGITS = str.maketrans("0123456789", _PERSIAN_DIGITS)

def _to_persian_digits(text):
    return str(text).translate(_ASCII_TO_PERSIAN_DIGITS)

def split_plate_segments(text):
    if not text:
        return [""]
    normalized = str(text).strip()
    if is_no_plate_placeholder(normalized):
        return [""]
    match = PLATE_PATTERN.match(normalized)
    if match:
        first, mid, letter_part, last = match.groups()
        if _HAS_RESHAPER:
            try:
                letter_part = arabic_reshaper.reshape(letter_part)
            except Exception:
                pass
        return [_to_persian_digits(first), _to_persian_digits(mid),
                letter_part, _to_persian_digits(last)]
    display_text = _to_persian_digits(normalized)
    if _HAS_RESHAPER:
        try:
            display_text = arabic_reshaper.reshape(display_text)
        except Exception:
            pass
    if _HAS_BIDI:
        try:
            display_text = get_display(display_text)
        except Exception:
            pass
    return [display_text]


def extract_hyperlink_path(cell_value):
    if cell_value is None:
        return None
    text = str(cell_value)
    match = HYPERLINK_RE.search(text)
    if match:
        return match.group(1)
    if not text.startswith("="):
        return text
    return None


def cell_has_highlight(cell):
    fill = cell.fill
    if fill is None:
        return False
    if fill.fill_type in (None, "none"):
        return False
    fg = fill.fgColor
    if fg is None:
        return False
    rgb = getattr(fg, "rgb", None)
    if not rgb or not isinstance(rgb, str):
        return False
    if rgb in ("00000000", "FFFFFFFF"):
        return False
    return True


def row_has_highlight(ws, row_idx, max_col):
    for col in range(1, max_col + 1):
        if cell_has_highlight(ws.cell(row=row_idx, column=col)):
            return True
    return False


def compose_image_state(main, sub=None):
    if main == IMAGE_MAIN_APPROVE:
        if sub == IMAGE_SUB_GREAT:
            return IMAGE_STATE_APPROVE_GREAT
        return IMAGE_STATE_APPROVE
    if main == IMAGE_MAIN_DISAPPROVE:
        if sub == IMAGE_SUB_BAD:
            return IMAGE_STATE_DISAPPROVE_BAD
        return IMAGE_STATE_DISAPPROVE
    return ""


def split_image_state(state):
    if state == IMAGE_STATE_APPROVE:
        return IMAGE_MAIN_APPROVE, None
    if state == IMAGE_STATE_APPROVE_GREAT:
        return IMAGE_MAIN_APPROVE, IMAGE_SUB_GREAT
    if state == IMAGE_STATE_DISAPPROVE:
        return IMAGE_MAIN_DISAPPROVE, None
    if state == IMAGE_STATE_DISAPPROVE_BAD:
        return IMAGE_MAIN_DISAPPROVE, IMAGE_SUB_BAD
    return "", None


def grant_everyone_full_control(path, is_dir=None):
    """Grant Everyone Full Control on a created file/folder (Windows).

    Uses the well-known SID ``*S-1-1-0`` so it works on any Windows UI
    language.  The file/folder is modified in place and existing ACL entries
    are preserved (``icacls /grant`` merges the new ACE).
    """
    if os.name != "nt" or not path:
        return False
    try:
        target = os.path.normpath(path)
        if not os.path.exists(target):
            return False
        if is_dir is None:
            is_dir = os.path.isdir(target)
        grant = "*S-1-1-0:(OI)(CI)F" if is_dir else "*S-1-1-0:F"
        kwargs = {
            "stdout": subprocess.DEVNULL,
            "stderr": subprocess.DEVNULL,
            "timeout": 30,
        }
        if hasattr(subprocess, "STARTUPINFO"):
            si = subprocess.STARTUPINFO()
            si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            kwargs["startupinfo"] = si
        if hasattr(subprocess, "CREATE_NO_WINDOW"):
            kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
        res = subprocess.run(
            ["icacls", target, "/grant", grant, "/Q"],
            **kwargs,
        )
        return res.returncode == 0
    except Exception:
        return False


class RecordData:
    __slots__ = (
        "row_idx", "row_num", "plate", "image_path",
        "color_image_path", "gray_image_path", "vehicle_type",
        "status", "type_status", "description",
        "missed_count", "time", "current_row",
        "wrong_subtype",
        "wrong_char_correct", "wrong_char_ocr",
        "wrong_char_index",
        "wrong_char_corrections",
        "noplate_verdict", "image_status", "image_sub_status",
        "base_index",
        "correct_subtype",
        "duplicate_ref",
        "reviewed",
        "yolo_chars", "cnn_chars", "api_boxes", "ai_verdict",
    )

    def __init__(self, row_idx, row_num, plate, image_path,
                 color_image_path=None, gray_image_path=None,
                 vehicle_type=None, time=None):
        self.row_idx = row_idx
        self.row_num = row_num
        self.plate = plate
        self.image_path = image_path
        self.color_image_path = color_image_path
        self.gray_image_path = gray_image_path
        self.vehicle_type = vehicle_type
        self.time = time
        self.description = ""
        self.status = NO_PLATE_STATUS if is_no_plate_placeholder(plate) else DEFAULT_STATUS
        self.type_status = TYPE_DEFAULT_STATUS
        self.missed_count = 0
        self.current_row = row_idx

        self.wrong_subtype = None
        self.wrong_char_index = None
        self.wrong_char_correct = ""
        self.wrong_char_ocr = ""
        self.wrong_char_corrections = []

        self.noplate_verdict = DEFAULT_STATUS

        self.image_status = ""
        self.image_sub_status = None

        self.base_index = None
        self.correct_subtype = None
        self.duplicate_ref = ""
        self.reviewed = False

        self.yolo_chars = []
        self.cnn_chars = []
        self.api_boxes = []
        self.ai_verdict = None


class OcrReviewApp:
    def __init__(self, root):
        self.root = root
        self.root.title("بازبینی OCR پلاک")

        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        self.ui_scale = max(0.75, min(1.75, screen_h / 900.0))

        win_w = int(screen_w * 0.82)
        win_h = int(screen_h * 0.88)
        pos_x = max(0, (screen_w - win_w) // 2)
        pos_y = max(0, (screen_h - win_h) // 2)
        self.root.geometry(f"{win_w}x{win_h}+{pos_x}+{pos_y}")
        self.root.minsize(int(screen_w * 0.35), int(screen_h * 0.45))
        self.win_h = win_h
        try:
            self.root.state("zoomed")
        except tk.TclError:
            pass

        self.excel_path = None
        self.base_dir = None
        self.source_wb = None
        self.source_ws = None

        self.report_path = None
        self.report_wb = None
        self.report_ws = None

        self.current_user = None
        self.system_name = ""
        self.karabin_id = ""
        self.project_name = ""
        self.project_dir = ""
        self.server_access = False
        self.missed_excel_path = ""
        self.day_night = DAY_NIGHT_DAY
        self.activity_log = []

        self.mode_touched = {
            MODE_PLATE: False,
            MODE_TYPE: False,
            MODE_MISSED: False,
            MODE_IMAGE_ANALYSIS: False,
        }

        self.mode_span = {
            MODE_PLATE:          {"start": None, "end": None},
            MODE_TYPE:           {"start": None, "end": None},
            MODE_MISSED:         {"start": None, "end": None},
            MODE_IMAGE_ANALYSIS: {"start": None, "end": None},
        }

        self.header_map = {}
        self.report_header_map = {}
        self.records = []
        self.current_index = 0

        self.photo_image = None
        self.type_photo_image = None
        self.missed_photo_image = None
        self.image_analysis_photo_image = None
        self.color_thumb_photo = None
        self.gray_thumb_photo = None
        self.current_color_path = None
        self.current_gray_path = None

        self.plate_font_family = PLATE_FONT_FALLBACK
        self.plate_font_size = self._sf(50)
        self.summary_value_labels = {}

        self.thumb_size = (self._sp(90), self._sp(60))

        self._plate_resize_job = None
        self._type_resize_job = None
        self._missed_resize_job = None
        self._image_analysis_resize_job = None
        self._root_resize_job = None

        self.plate_img_frame = None
        self.plate_visual_frame = None
        self.type_img_frame = None
        self.missed_img_frame = None
        self.image_analysis_img_frame = None
        self.plate_controls_frame = None
        self.type_controls_frame = None
        self.missed_controls_frame = None
        self.image_analysis_controls_frame = None
        self.missed_check_var = None
        self.missed_count_var = None
        self.missed_count_spin = None
        self.missed_time_label = None
        self.missed_image_label = None
        self.missed_video_btn = None
        self.missed_progress_frame = None
        self.missed_progress_label = None
        self.missed_progress_bar = None
        self._missed_merge_running = False
        self._last_missed_video_dir = None

        self._last_plate_frame_size = None
        self._last_type_frame_size = None
        self._last_missed_frame_size = None
        self._last_image_analysis_frame_size = None

        # Rendered plate-image pixel size.
        self._last_plate_img_w = 0
        self._last_plate_img_h = 0

        # Cache key for `_update_plate_text` to prevent layout thrashing
        # (and thus trembling) during rapid resize events.
        self._plate_text_cache_key = None

        self.mode_var = tk.StringVar(value=MODE_PLATE)

        self.wrong_char_labels = []
        self.wrong_char_select_frame = None
        self.wrong_char_labels_row = None
        self.wrong_char_input_row = None
        self.wrong_correct_entry = None

        self.correct_detail_frame = None
        self.correct_subtype_var = None

        self.duplicate_detail_frame = None
        self.duplicate_ref_var = None
        self.duplicate_ref_entry = None

        self._api_settings = {
            "url": API_DEFAULT_URL,
        }
        self._api_running = False
        self._api_base_records = []

        self._build_menu()
        self._build_ui()
        self._load_file()

    def _mode_is_active(self, mode):
        span = self.mode_span.get(mode, {"start": None, "end": None})
        return (self.mode_touched.get(mode, False)
                or span["start"] is not None
                or span["end"] is not None)

    def _generate_state_pdfs(self):
        def resolve_for(rec, prefer_color=True):
            if prefer_color:
                p = self._resolve_image_path(rec.color_image_path)
                if p:
                    return p
            return (self._resolve_image_path(rec.image_path)
                    or self._resolve_image_path(rec.color_image_path))

        groups = {}

        def add(label, rec, path):
            if path and os.path.isfile(path):
                groups.setdefault(label, []).append((rec, path))

        if self._mode_is_active(MODE_PLATE):
            for rec in self._records_in_span_for_mode(MODE_PLATE):
                if rec.status == CORRUPTED_STATUS:
                    add("مخدوش", rec, resolve_for(rec))
                elif (rec.status == NO_PLATE_STATUS
                      and rec.noplate_verdict == WRONG_STATUS):
                    add("بدون پلاک اشتباه", rec, resolve_for(rec))

        if self._mode_is_active(MODE_IMAGE_ANALYSIS):
            for rec in self._records_in_span_for_mode(MODE_IMAGE_ANALYSIS):
                if rec.image_status:
                    add(f"تحلیل عکس - {rec.image_status}",
                        rec, resolve_for(rec, prefer_color=True))

        if not groups:
            return None, [], []

        pdf_dir = os.path.join(self.base_dir, "PDF_بررسی")
        pdf_dir_created = not os.path.isdir(pdf_dir)
        try:
            os.makedirs(pdf_dir, exist_ok=True)
            if pdf_dir_created:
                grant_everyone_full_control(pdf_dir, is_dir=True)
        except Exception as e:
            return None, [], [f"ساخت پوشه ناموفق بود: {e}"]

        results = []
        errors = []

        for label, entries in groups.items():
            pages = []
            for rec, path in entries:
                try:
                    img = Image.open(path)
                    if img.mode != "RGB":
                        img = img.convert("RGB")
                    img.load()
                except Exception as e:
                    errors.append(f"{label} / ردیف {rec.row_num}: {e}")
                    continue
                pages.append(img)

            if not pages:
                continue

            fname = self._sanitize_path_component(label) + ".pdf"
            out_path = os.path.join(pdf_dir, fname)
            try:
                pages[0].save(
                    out_path, "PDF",
                    save_all=True, append_images=pages[1:],
                    resolution=150.0,
                )
                grant_everyone_full_control(out_path)
            except Exception as e:
                errors.append(f"{label}: ذخیره PDF ناموفق بود ({e})")
                continue

            results.append((label, len(pages), fname))

        return pdf_dir, results, errors

    # ---------------------------------------------------------- Scaling
    def _sp(self, base_px):
        return max(1, int(round(base_px * self.ui_scale)))

    def _sf(self, base_pt):
        return max(6, int(round(base_pt * self.ui_scale)))

    def _compute_plate_font_size(self, container_h):
        min_size = self._sf(16)
        size = int(container_h * 0.30)
        return max(min_size, size)

    def _on_root_resize(self, event):
        if event.widget is not self.root:
            return
        if self._root_resize_job:
            self.root.after_cancel(self._root_resize_job)
        self._root_resize_job = self.root.after(120, self._update_all_controls_heights)

    def _update_all_controls_heights(self):
        pass

    # ---------------------------------------------------------- Menu
    def _build_menu(self):
        menubar = tk.Menu(self.root)
        mode_menu = tk.Menu(menubar, tearoff=0)
        mode_menu.add_radiobutton(
            label="پلاک‌خوانی", variable=self.mode_var, value=MODE_PLATE,
            command=self._on_mode_change
        )
        mode_menu.add_radiobutton(
            label="تشخیص تایپ", variable=self.mode_var, value=MODE_TYPE,
            command=self._on_mode_change
        )
        mode_menu.add_radiobutton(
            label="تست میسد", variable=self.mode_var, value=MODE_MISSED,
            command=self._on_mode_change
        )
        mode_menu.add_radiobutton(
            label="تحلیل عکس", variable=self.mode_var, value=MODE_IMAGE_ANALYSIS,
            command=self._on_mode_change
        )
        menubar.add_cascade(label="حالت", menu=mode_menu)

        tools_menu = tk.Menu(menubar, tearoff=0)
        tools_menu.add_command(label="فیلتر با API...",
                               command=self._open_api_filter_dialog)
        tools_menu.add_command(label="حذف فیلتر API",
                               command=self._clear_api_filter)
        tools_menu.add_command(label="انتخاب فایل تست میسد...",
                               command=self._choose_missed_file)
        menubar.add_cascade(label="ابزار", menu=tools_menu)

        self.root.config(menu=menubar)

    # ---------------------------------------------------------- UI setup
    def _build_ui(self):
        self.root.configure(background=COLOR_BG)

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure("TFrame", background=COLOR_BG)
        style.configure("TLabel", background=COLOR_BG, foreground=COLOR_TEXT,
                        font=("Estedad", self._sf(10)))
        style.configure("TLabelframe", background=COLOR_BG, bordercolor=COLOR_BORDER)
        style.configure("TLabelframe.Label", background=COLOR_BG,
                        foreground=COLOR_ACCENT_DARK,
                        font=("Estedad", self._sf(10)))
        style.configure("TRadiobutton", background=COLOR_BG, foreground=COLOR_TEXT,
                        font=("Estedad", self._sf(10)))
        style.map("TRadiobutton", background=[("active", COLOR_BG)])
        style.configure("TCheckbutton", background=COLOR_BG, foreground=COLOR_TEXT,
                        font=("Estedad", self._sf(11)))
        style.map("TCheckbutton", background=[("active", COLOR_BG)])

        style.configure("TButton", font=("Estedad", self._sf(10)),
                        padding=(self._sp(10), self._sp(6)))
        style.configure("Accent.TButton",
                        font=("Estedad", self._sf(10)),
                        padding=(self._sp(12), self._sp(7)),
                        background=COLOR_ACCENT, foreground="white")
        style.map("Accent.TButton",
                  background=[("active", COLOR_ACCENT_DARK), ("pressed", COLOR_ACCENT_DARK)],
                  foreground=[("disabled", "#cccccc")])
        style.configure(
            "Missed.Horizontal.TProgressbar",
            troughcolor="#E3E7EF", background=COLOR_ACCENT,
            lightcolor=COLOR_ACCENT, darkcolor=COLOR_ACCENT,
            bordercolor=COLOR_BORDER, thickness=self._sp(16),
        )

        top_bar = tk.Frame(self.root, background=COLOR_ACCENT)
        top_bar.pack(side=tk.TOP, fill=tk.X)

        title_label = tk.Label(
            top_bar, text="🚘  بازبینی OCR پلاک",
            font=("Estedad", self._sf(13)),
            background=COLOR_ACCENT, foreground="white",
            padx=self._sp(14), pady=self._sp(8)
        )
        title_label.pack(side=tk.RIGHT)

        btn_bar = ttk.Frame(top_bar)
        btn_bar.pack(side=tk.LEFT, padx=self._sp(10), pady=self._sp(6))

        self.report_btn = ttk.Button(
            btn_bar, text="تولید گزارش", command=self._generate_report,
            style="Accent.TButton"
        )
        self.report_btn.pack(side=tk.LEFT, padx=self._sp(4))

        self.open_btn = ttk.Button(btn_bar, text="باز کردن فایل اکسل...",
                                   command=self._load_file)
        self.open_btn.pack(side=tk.LEFT, padx=self._sp(4))

        status_bar = tk.Frame(self.root, background=COLOR_BG)
        status_bar.pack(side=tk.TOP, fill=tk.X)
        self.progress_label = tk.Label(
            status_bar, text="", font=("Estedad", self._sf(10)),
            background=COLOR_BG, foreground=COLOR_MUTED,
            padx=self._sp(12), pady=self._sp(3)
        )
        self.progress_label.pack(side=tk.RIGHT)

        span_bar = tk.Frame(self.root, background=COLOR_BG)
        span_bar.pack(side=tk.TOP, fill=tk.X,
                      padx=self._sp(14), pady=(self._sp(2), 0))

        ttk.Button(
            span_bar, text="علامت شروع",
            command=self._mark_span_start, style="Accent.TButton"
        ).pack(side=tk.RIGHT, padx=self._sp(4))
        ttk.Button(
            span_bar, text="علامت پایان",
            command=self._mark_span_end, style="Accent.TButton"
        ).pack(side=tk.RIGHT, padx=self._sp(4))
        ttk.Button(
            span_bar, text="پاک کردن بازه",
            command=self._clear_span
        ).pack(side=tk.RIGHT, padx=self._sp(4))

        self.span_label = tk.Label(
            span_bar, text="", font=("Estedad", self._sf(10)),
            background=COLOR_BG, foreground=COLOR_ACCENT_DARK
        )
        self.span_label.pack(side=tk.RIGHT, padx=self._sp(12))

        self.summary_frame = tk.Frame(self.root, background=COLOR_BG)
        self.summary_frame.pack(side=tk.TOP, fill=tk.X,
                                padx=self._sp(14), pady=(self._sp(2), self._sp(4)))

        links_frame = tk.Frame(self.root, background=COLOR_BG)
        links_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, self._sp(3)))

        color_link_wrap = tk.Frame(links_frame, background=COLOR_BG)
        color_link_wrap.pack(side=tk.RIGHT, padx=self._sp(20))
        tk.Label(color_link_wrap, text="تصویر رنگی", font=("Estedad", self._sf(9)),
                 background=COLOR_BG, foreground=COLOR_MUTED).pack(side=tk.TOP)
        self.color_thumb_label = tk.Label(
            color_link_wrap, background=COLOR_CARD, relief="solid",
            borderwidth=1, highlightbackground=COLOR_BORDER
        )
        self.color_thumb_label.pack(side=tk.TOP, pady=(self._sp(3), 0))
        self.color_thumb_label.bind("<Button-1>",
                                    lambda e: self._open_file(self.current_color_path))

        gray_link_wrap = tk.Frame(links_frame, background=COLOR_BG)
        gray_link_wrap.pack(side=tk.RIGHT, padx=self._sp(20))
        tk.Label(gray_link_wrap, text="تصویر خاکستری", font=("Estedad", self._sf(9)),
                 background=COLOR_BG, foreground=COLOR_MUTED).pack(side=tk.TOP)
        self.gray_thumb_label = tk.Label(
            gray_link_wrap, background=COLOR_CARD, relief="solid",
            borderwidth=1, highlightbackground=COLOR_BORDER
        )
        self.gray_thumb_label.pack(side=tk.TOP, pady=(self._sp(3), 0))
        self.gray_thumb_label.bind("<Button-1>",
                                   lambda e: self._open_file(self.current_gray_path))

        available_fonts = set(tkfont.families())
        self.plate_font_family = PLATE_FONT_NAME if PLATE_FONT_NAME in available_fonts else PLATE_FONT_FALLBACK

        self.bottom_bar = tk.Frame(self.root, background=COLOR_BG)
        self.bottom_bar.pack(side=tk.BOTTOM, fill=tk.X)

        self.content_container = tk.Frame(self.root, background=COLOR_BG)
        self.content_container.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self._build_plate_mode_widgets()
        self._build_type_mode_widgets()
        self._build_missed_mode_widgets()
        self._build_image_analysis_mode_widgets()

        self.plate_mode_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        # ------------------------------------------------ Description box
        desc_frame = ttk.LabelFrame(self.bottom_bar, text="توضیحات",
                                    padding=self._sp(6))
        desc_frame.pack(side=tk.TOP, fill=tk.X, padx=self._sp(20),
                        pady=(self._sp(2), self._sp(4)))

        self.desc_text = tk.Text(
            desc_frame, height=2, wrap=tk.WORD,
            font=("Estedad", self._sf(12)),
            background=COLOR_CARD, foreground=COLOR_TEXT,
            relief="solid", borderwidth=1,
            highlightthickness=1, highlightbackground=COLOR_BORDER,
            highlightcolor=COLOR_ACCENT, insertbackground=COLOR_TEXT,
            padx=self._sp(8), pady=self._sp(6),
            undo=True, maxundo=-1, autoseparators=True,
        )
        self.desc_text.pack(fill=tk.X)
        self.desc_text.tag_configure("rtl", justify=tk.RIGHT)

        def _apply_rtl(_event=None):
            try:
                content = self.desc_text.get("1.0", "end-1c")
                if not content.startswith(self.RTL_MARK):
                    # Keeps an RTL paragraph direction even after the user
                    # selects everything and types over it.
                    self.desc_text.insert("1.0", self.RTL_MARK)
                self.desc_text.tag_add("rtl", "1.0", tk.END)
            except tk.TclError:
                pass
            return None

        def _on_modified(_event=None):
            try:
                self.desc_text.edit_modified(False)
            except tk.TclError:
                pass
            _apply_rtl()
            return None

        self.desc_text.bind("<KeyRelease>", _apply_rtl)
        self.desc_text.bind("<ButtonRelease-1>", _apply_rtl)
        self.desc_text.bind("<<Modified>>", _on_modified)

        def _copy(event=None):
            try:
                sel = self.desc_text.get(tk.SEL_FIRST, tk.SEL_LAST)
            except tk.TclError:
                return "break"
            try:
                self.desc_text.clipboard_clear()
                self.desc_text.clipboard_append(sel)
            except tk.TclError:
                pass
            return "break"

        def _paste(event=None):
            try:
                text = self.desc_text.clipboard_get()
            except tk.TclError:
                return "break"
            try:
                try:
                    self.desc_text.delete(tk.SEL_FIRST, tk.SEL_LAST)
                except tk.TclError:
                    pass
                self.desc_text.insert(tk.INSERT, text)
            except tk.TclError:
                pass
            _apply_rtl()
            return "break"

        def _cut(event=None):
            try:
                sel = self.desc_text.get(tk.SEL_FIRST, tk.SEL_LAST)
            except tk.TclError:
                return "break"
            try:
                self.desc_text.clipboard_clear()
                self.desc_text.clipboard_append(sel)
                self.desc_text.delete(tk.SEL_FIRST, tk.SEL_LAST)
            except tk.TclError:
                pass
            _apply_rtl()
            return "break"

        def _select_all(event=None):
            self.desc_text.tag_add(tk.SEL, "1.0", tk.END)
            self.desc_text.mark_set(tk.INSERT, "1.0")
            self.desc_text.see(tk.INSERT)
            return "break"

        self.desc_text.bind("<Control-c>", _copy)
        self.desc_text.bind("<Control-C>", _copy)
        self.desc_text.bind("<Control-v>", _paste)
        self.desc_text.bind("<Control-V>", _paste)
        self.desc_text.bind("<Control-x>", _cut)
        self.desc_text.bind("<Control-X>", _cut)
        self.desc_text.bind("<Control-a>", _select_all)
        self.desc_text.bind("<Control-A>", _select_all)

        # ------------------------------------------------ Navigation
        nav_frame = tk.Frame(self.bottom_bar, background=COLOR_BG, pady=self._sp(4))
        nav_frame.pack(side=tk.TOP, fill=tk.X)

        search_frame = tk.Frame(nav_frame, background=COLOR_BG)
        search_frame.pack(side=tk.RIGHT, padx=self._sp(10))

        tk.Label(search_frame, text="جستجوی پلاک:",
                 font=("Estedad", self._sf(10)),
                 background=COLOR_BG).pack(side=tk.RIGHT, padx=(self._sp(4), 0))
        self.search_entry = tk.Entry(search_frame, width=14,
                                     font=("Estedad", self._sf(10)),
                                     justify='right')
        self.search_entry.pack(side=tk.RIGHT, padx=self._sp(5))
        self.search_entry.bind("<Return>", lambda e: self._search_plate())
        ttk.Button(search_frame, text="جستجو",
                   command=self._search_plate,
                   style="Accent.TButton").pack(side=tk.RIGHT)

        go_frame = tk.Frame(nav_frame, background=COLOR_BG)
        go_frame.pack(side=tk.RIGHT, padx=self._sp(10))

        tk.Label(go_frame, text="رفتن به:", font=("Estedad", self._sf(10)),
                 background=COLOR_BG).pack(side=tk.RIGHT)
        self.go_entry = tk.Entry(go_frame, width=6,
                                 font=("Estedad", self._sf(10)),
                                 justify='center')
        self.go_entry.pack(side=tk.RIGHT, padx=self._sp(5))
        self.go_entry.bind("<Return>", lambda e: self._go_to_record())
        ttk.Button(go_frame, text="برو", command=self._go_to_record,
                   style="Accent.TButton").pack(side=tk.RIGHT)

        self.next_btn = ttk.Button(nav_frame, text="بعدی ▶",
                                   command=self._go_next, style="Accent.TButton")
        self.next_btn.pack(side=tk.RIGHT, padx=self._sp(15))

        self.back_btn = ttk.Button(nav_frame, text="◀ قبلی", command=self._go_back)
        self.back_btn.pack(side=tk.RIGHT, padx=self._sp(15))

        self.root.bind_all("<Left>", self._on_left_arrow)
        self.root.bind_all("<Right>", self._on_right_arrow)
        self.root.bind_all("<Up>", self._on_up_arrow)
        self.root.bind_all("<Down>", self._on_down_arrow)
        self.root.bind_all("<Key-1>", lambda e: self._on_status_key(1))
        self.root.bind_all("<Key-2>", lambda e: self._on_status_key(2))
        self.root.bind_all("<Key-3>", lambda e: self._on_status_key(3))
        self.root.bind_all("<Key-4>", lambda e: self._on_status_key(4))
        self.root.bind_all("<Key-5>", lambda e: self._on_status_key(5))

        self.root.bind("<Configure>", self._on_root_resize)

        self._build_summary_labels()

    # ---------------------------------------------------------- Plate mode
    def _build_plate_mode_widgets(self):
        self.plate_mode_frame = tk.Frame(self.content_container, background=COLOR_BG)

        self.plate_mode_frame.grid_rowconfigure(0, weight=1)
        self.plate_mode_frame.grid_rowconfigure(1, weight=0)
        self.plate_mode_frame.grid_columnconfigure(0, weight=1)

        self.plate_visual_frame = tk.Frame(self.plate_mode_frame, background=COLOR_BG)
        self.plate_visual_frame.grid(row=0, column=0, sticky="nsew")

        img_frame = tk.Frame(
            self.plate_visual_frame, background=COLOR_CARD,
            highlightbackground=COLOR_BORDER, highlightthickness=1
        )
        img_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True,
                       padx=self._sp(4), pady=(self._sp(8), self._sp(4)))
        self.image_label = tk.Label(img_frame, anchor="center",
                                    background=COLOR_CARD)
        self.image_label.pack(fill=tk.BOTH, expand=True)

        self.plate_img_frame = img_frame
        img_frame.bind("<Configure>", self._on_plate_img_frame_resize)

        # ---- Plate segment strip ----------------------------------------
        # Fixed-height wrapper so the strip NEVER resizes the image frame
        # (which would create a feedback loop → trembling).
        # The actual segment strip (plate_frame) is *placed* inside the
        # wrapper with explicit pixel dimensions, so it never influences
        # parent layout.
        self.plate_strip_wrap = tk.Frame(
            self.plate_visual_frame, background=COLOR_BG,
            height=self._sp(160)
        )
        self.plate_strip_wrap.pack(side=tk.BOTTOM, fill=tk.X,
                                   pady=(0, self._sp(4)))
        # Lock its height to the configured value.
        self.plate_strip_wrap.pack_propagate(False)
        self.plate_strip_wrap.grid_propagate(False)

        self.plate_frame = tk.Frame(self.plate_strip_wrap, background=COLOR_BG)
        # NOTE: plate_frame is placed, not packed — so changes to its
        # size do NOT propagate to the strip wrapper, and the strip
        # wrapper does NOT resize the image frame.  No feedback, no
        # trembling.
        self.plate_box_labels = []

        self.plate_controls_frame = tk.Frame(self.plate_visual_frame,
                                             background=COLOR_BG)
        self.plate_controls_frame.place(
            relx=0.0, rely=1.0, anchor="sw",
            x=self._sp(6), y=-self._sp(4),
        )

        status_frame = ttk.LabelFrame(self.plate_controls_frame,
                                      text="وضعیت پلاک", padding=self._sp(10))

        self.status_var = tk.StringVar(value=DEFAULT_STATUS)
        status_radio_row = tk.Frame(status_frame, background=COLOR_BG)
        status_radio_row.pack(side=tk.TOP, fill=tk.X)
        for opt in STATUS_OPTIONS:
            rb = ttk.Radiobutton(
                status_radio_row, text=opt, value=opt, variable=self.status_var,
                command=self._on_plate_status_change, takefocus=0
            )
            rb.pack(side=tk.TOP, anchor=tk.E, padx=self._sp(6), pady=self._sp(2))

        # ---- "درست" detail ----------------------------------------------
        self.correct_detail_frame = tk.Frame(status_frame, background=COLOR_BG)
        self.correct_subtype_var = tk.StringVar(value="")
        correct_box = ttk.LabelFrame(
            self.correct_detail_frame, padding=self._sp(6),
        )
        correct_box.pack(side=tk.TOP, fill=tk.X, pady=(self._sp(4), 0))
        for opt in CORRECT_SUBTYPE_OPTIONS:
            rb = ttk.Radiobutton(
                correct_box, text=opt, value=opt,
                variable=self.correct_subtype_var,
                command=self._on_correct_subtype_change,
            )
            rb.pack(side=tk.TOP, anchor=tk.E, padx=self._sp(6), pady=self._sp(2))

        # ---- "اشتباه" detail --------------------------------------------
        self.wrong_detail_frame = tk.Frame(status_frame, background=COLOR_BG)
        self.wrong_subtype_var = tk.StringVar(value=WRONG_SUBTYPE_UNREADABLE)
        wrong_box = ttk.LabelFrame(
            self.wrong_detail_frame, padding=self._sp(6),
        )
        wrong_box.pack(side=tk.TOP, fill=tk.X, pady=(self._sp(4), 0))
        for opt in WRONG_SUBTYPE_OPTIONS:
            rb = ttk.Radiobutton(
                wrong_box, text=opt, value=opt,
                variable=self.wrong_subtype_var,
                command=self._on_wrong_subtype_change,
            )
            rb.pack(side=tk.TOP, anchor=tk.E, padx=self._sp(6), pady=self._sp(2))

        self.wrong_char_select_frame = tk.Frame(self.wrong_detail_frame,
                                                background=COLOR_BG)
        self.wrong_char_labels_row = tk.Frame(self.wrong_char_select_frame,
                                              background=COLOR_BG)
        self.wrong_char_labels_row.pack(side=tk.TOP, fill=tk.X,
                                        pady=(self._sp(4), 0))
        self.wrong_char_input_row = tk.Frame(self.wrong_char_select_frame,
                                             background=COLOR_BG)
        tk.Label(self.wrong_char_input_row, text="کاراکتر درست:",
                 font=("Estedad", self._sf(9)),
                 background=COLOR_BG, foreground=COLOR_TEXT).pack(
            side=tk.RIGHT, padx=(self._sp(4), 0))
        self.wrong_correct_entry = tk.Entry(self.wrong_char_input_row, width=6,
                                            font=("Estedad", self._sf(10)),
                                            justify='center')
        self.wrong_correct_entry.pack(side=tk.RIGHT, padx=self._sp(4))
        self.wrong_correct_entry.bind("<KeyRelease>",
                                      lambda e: self._save_corrected_char())

        # ---- "تکراری" detail --------------------------------------------
        self.duplicate_detail_frame = tk.Frame(status_frame, background=COLOR_BG)
        dup_box = ttk.LabelFrame(
            self.duplicate_detail_frame, padding=self._sp(6),
        )
        dup_box.pack(side=tk.TOP, fill=tk.X, pady=(self._sp(4), 0))
        dup_row = tk.Frame(dup_box, background=COLOR_BG)
        dup_row.pack(side=tk.TOP, fill=tk.X)
        tk.Label(dup_row, text="تکراری با ردیف:",
                 font=("Estedad", self._sf(10)),
                 background=COLOR_BG, foreground=COLOR_TEXT).pack(
            side=tk.RIGHT, padx=(self._sp(4), self._sp(6)))
        self.duplicate_ref_var = tk.StringVar(value="")
        self.duplicate_ref_entry = tk.Entry(
            dup_row, width=10, textvariable=self.duplicate_ref_var,
            font=("Estedad", self._sf(11)), justify='center')
        self.duplicate_ref_entry.pack(side=tk.RIGHT, padx=self._sp(4))
        self.duplicate_ref_entry.bind("<KeyRelease>",
                                      lambda e: self._on_duplicate_ref_change())

        # ---- "بدون پلاک" detail -----------------------------------------
        self.noplate_detail_frame = tk.Frame(status_frame, background=COLOR_BG)
        self.noplate_verdict_var = tk.StringVar(value=DEFAULT_STATUS)
        noplate_box = ttk.LabelFrame(
            self.noplate_detail_frame, padding=self._sp(6),
        )
        noplate_box.pack(side=tk.TOP, fill=tk.X, pady=(self._sp(4), 0))
        for opt in (DEFAULT_STATUS, WRONG_STATUS):
            rb = ttk.Radiobutton(
                noplate_box, text=opt, value=opt,
                variable=self.noplate_verdict_var,
                command=self._on_noplate_verdict_change,
            )
            rb.pack(side=tk.TOP, anchor=tk.E, padx=self._sp(6), pady=self._sp(2))

        status_frame.pack(side=tk.TOP, anchor=tk.E,
                          padx=self._sp(6), pady=(self._sp(4), self._sp(8)))

    # ---------------------------------------------------------- Type mode
    def _build_type_mode_widgets(self):
        self.type_mode_frame = tk.Frame(self.content_container, background=COLOR_BG)

        self.type_controls_frame = tk.Frame(self.type_mode_frame, background=COLOR_BG)
        self.type_controls_frame.pack(side=tk.BOTTOM, fill=tk.X)

        status_frame = ttk.LabelFrame(self.type_controls_frame,
                                      text="تشخیص نوع خودرو", padding=self._sp(10))
        self.type_status_var = tk.StringVar(value=TYPE_DEFAULT_STATUS)
        for opt in TYPE_STATUS_OPTIONS:
            rb = ttk.Radiobutton(
                status_frame, text=opt, value=opt,
                variable=self.type_status_var,
                command=self._on_type_status_change, takefocus=0
            )
            rb.pack(side=tk.RIGHT, padx=self._sp(15))
        status_frame.pack(side=tk.BOTTOM, pady=(self._sp(4), self._sp(8)))

        self.vehicle_type_label = tk.Label(
            self.type_controls_frame, text="",
            font=("Estedad", self._sf(20)), anchor="center",
            background=COLOR_BG, foreground=COLOR_ACCENT_DARK
        )
        self.vehicle_type_label.pack(side=tk.BOTTOM, expand=True, fill=tk.X)

        img_frame = tk.Frame(
            self.type_mode_frame, background=COLOR_CARD,
            highlightbackground=COLOR_BORDER, highlightthickness=1
        )
        img_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True,
                       padx=self._sp(4), pady=(self._sp(8), self._sp(4)))
        self.type_image_label = tk.Label(img_frame, anchor="center",
                                         background=COLOR_CARD)
        self.type_image_label.pack(fill=tk.BOTH, expand=True)

        self.type_img_frame = img_frame
        img_frame.bind("<Configure>", self._on_type_img_frame_resize)

    # ---------------------------------------------------------- Missed mode
    def _build_missed_mode_widgets(self):
        self.missed_mode_frame = tk.Frame(self.content_container, background=COLOR_BG)

        self.missed_controls_frame = tk.Frame(self.missed_mode_frame, background=COLOR_BG)
        self.missed_controls_frame.pack(side=tk.BOTTOM, fill=tk.X)

        controls_row = tk.Frame(self.missed_controls_frame, background=COLOR_BG)
        controls_row.pack(side=tk.BOTTOM, pady=(self._sp(4), self._sp(8)))

        self.missed_check_var = tk.BooleanVar(value=False)
        missed_check = ttk.Checkbutton(
            controls_row, text="تردد بعد میسد شد",
            variable=self.missed_check_var,
            command=self._on_missed_check_change
        )
        missed_check.pack(side=tk.RIGHT, padx=self._sp(8))

        tk.Label(controls_row, text="تعداد:",
                 font=("Estedad", self._sf(10)),
                 background=COLOR_BG, foreground=COLOR_TEXT).pack(
            side=tk.RIGHT, padx=(self._sp(12), self._sp(4)))

        self.missed_count_var = tk.IntVar(value=1)
        self.missed_count_spin = ttk.Spinbox(
            controls_row, from_=1, to=999,
            textvariable=self.missed_count_var,
            width=5, justify="center",
            command=self._on_missed_count_change,
            state="disabled",
        )
        self.missed_count_spin.pack(side=tk.RIGHT, padx=self._sp(4))
        self.missed_count_spin.bind("<KeyRelease>",
                                    lambda e: self._on_missed_count_change())

        self.missed_video_btn = ttk.Button(
            controls_row, text="باز کردن ویدیو...",
            command=self._handle_missed_video,
            style="Accent.TButton",
        )
        self.missed_video_btn.pack(side=tk.RIGHT, padx=(self._sp(12), self._sp(4)))

        self.missed_progress_frame = tk.Frame(
            self.missed_controls_frame, background=COLOR_BG)
        self.missed_progress_label = tk.Label(
            self.missed_progress_frame, text="",
            font=("Estedad", self._sf(10)),
            background=COLOR_BG, foreground=COLOR_ACCENT_DARK,
            anchor="e",
        )
        self.missed_progress_label.pack(side=tk.TOP, fill=tk.X)
        self.missed_progress_bar = ttk.Progressbar(
            self.missed_progress_frame,
            style="Missed.Horizontal.TProgressbar",
            mode="determinate", maximum=100, value=0,
        )
        self.missed_progress_bar.pack(side=tk.TOP, fill=tk.X)

        self.missed_time_label = tk.Label(
            self.missed_controls_frame, text="",
            font=("Estedad", self._sf(20)),
            anchor="center", background=COLOR_BG, foreground=COLOR_ACCENT_DARK
        )
        self.missed_time_label.pack(side=tk.BOTTOM, expand=True, fill=tk.X)

        img_frame = tk.Frame(
            self.missed_mode_frame, background=COLOR_CARD,
            highlightbackground=COLOR_BORDER, highlightthickness=1
        )
        img_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True,
                       padx=self._sp(4), pady=(self._sp(8), self._sp(4)))
        self.missed_image_label = tk.Label(img_frame, anchor="center",
                                           background=COLOR_CARD)
        self.missed_image_label.pack(fill=tk.BOTH, expand=True)

        self.missed_img_frame = img_frame
        img_frame.bind("<Configure>", self._on_missed_img_frame_resize)

    # ---------------------------------------------------------- Image analysis mode
    def _build_image_analysis_mode_widgets(self):
        self.image_analysis_mode_frame = tk.Frame(self.content_container,
                                                  background=COLOR_BG)

        self.image_analysis_controls_frame = tk.Frame(self.image_analysis_mode_frame,
                                                      background=COLOR_BG)
        self.image_analysis_controls_frame.pack(side=tk.BOTTOM, fill=tk.X)

        status_frame = ttk.LabelFrame(self.image_analysis_controls_frame,
                                      text="کیفیت تصویر", padding=self._sp(10))

        self.image_main_var = tk.StringVar(value="")
        self.image_sub_var = tk.StringVar(value="")

        main_row = tk.Frame(status_frame, background=COLOR_BG)
        main_row.pack(side=tk.TOP, fill=tk.X)
        for opt in IMAGE_MAIN_OPTIONS:
            rb = ttk.Radiobutton(
                main_row, text=opt, value=opt, variable=self.image_main_var,
                command=self._on_image_main_change, takefocus=0
            )
            rb.pack(side=tk.RIGHT, padx=self._sp(20))

        sub_row = tk.Frame(status_frame, background=COLOR_BG)
        sub_row.pack(side=tk.TOP, fill=tk.X, pady=(self._sp(2), 0))

        self.image_sub_container = tk.Frame(sub_row, background=COLOR_BG)
        self.image_sub_container.pack(side=tk.RIGHT, padx=self._sp(40))

        self._rebuild_image_sub_radios()

        status_frame.pack(side=tk.BOTTOM, pady=(self._sp(4), self._sp(8)))

        img_frame = tk.Frame(
            self.image_analysis_mode_frame, background=COLOR_CARD,
            highlightbackground=COLOR_BORDER, highlightthickness=1
        )
        img_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True,
                       padx=self._sp(4), pady=(self._sp(8), self._sp(4)))
        self.image_analysis_image_label = tk.Label(img_frame, anchor="center",
                                                   background=COLOR_CARD)
        self.image_analysis_image_label.pack(fill=tk.BOTH, expand=True)

        self.image_analysis_img_frame = img_frame
        img_frame.bind("<Configure>", self._on_image_analysis_img_frame_resize)

    def _rebuild_image_sub_radios(self):
        for child in self.image_sub_container.winfo_children():
            child.destroy()

        main = self.image_main_var.get()
        if main == IMAGE_MAIN_APPROVE:
            opts = [(IMAGE_SUB_GREAT, IMAGE_SUB_GREAT)]
        elif main == IMAGE_MAIN_DISAPPROVE:
            opts = [(IMAGE_SUB_BAD, IMAGE_SUB_BAD)]
        else:
            opts = []

        if not opts:
            self.image_sub_var.set("")
            return

        valid_values = {v for _, v in opts}
        if self.image_sub_var.get() not in valid_values:
            self.image_sub_var.set("")

        for label, value in opts:
            rb = ttk.Radiobutton(
                self.image_sub_container, text=label, value=value,
                variable=self.image_sub_var,
                command=self._on_image_sub_change, takefocus=0
            )
            rb.pack(side=tk.RIGHT, padx=self._sp(10))

    # ---------------------------------------------------------- Span helpers
    def _current_span(self):
        return self.mode_span[self.mode_var.get()]

    def _mark_span_start(self):
        if not self.records:
            return
        mode = self.mode_var.get()
        rec = self.records[self.current_index]
        if rec.base_index is None:
            return
        self.mode_span[mode]["start"] = rec.base_index
        self.mode_touched[mode] = True
        self._update_span_label()
        self._refresh_summary()

    def _mark_span_end(self):
        if not self.records:
            return
        mode = self.mode_var.get()
        rec = self.records[self.current_index]
        if rec.base_index is None:
            return
        self.mode_span[mode]["end"] = rec.base_index
        self.mode_touched[mode] = True
        self._update_span_label()
        self._refresh_summary()

    def _clear_span(self):
        self.mode_span[self.mode_var.get()] = {"start": None, "end": None}
        self._update_span_label()
        self._refresh_summary()

    def _update_span_label(self):
        if not hasattr(self, "span_label"):
            return
        base = self._api_base_records
        total = len(base)
        if total == 0:
            self.span_label.config(text="")
            return

        span = self.mode_span.get(self.mode_var.get(),
                                  {"start": None, "end": None})
        start = span["start"]
        end = span["end"]

        if self.records:
            cur_rec = self.records[self.current_index]
            cur_base = cur_rec.base_index if cur_rec.base_index is not None else 0
        else:
            cur_base = 0

        def _tag(idx):
            tags = []
            if start is not None and idx == start:
                tags.append("شروع")
            if end is not None and idx == end:
                tags.append("پایان")
            return (" [" + "/".join(tags) + "]") if tags else ""

        # ---- Compute unreviewed count within the current span ----
        span_records = self._records_in_span_for_mode(self.mode_var.get())
        unreviewed = sum(1 for r in span_records if not r.reviewed)

        tail = (f"  |  رکورد جاری: {cur_base + 1}{_tag(cur_base)}"
                f"  |  بررسی نشده: {unreviewed}")

        if start is None and end is None:
            self.span_label.config(
                text=f"بازه: کل رکوردها ({total})" + tail
            )
        else:
            s = start if start is not None else 0
            e = end if end is not None else total - 1
            if s > e:
                s, e = e, s
            self.span_label.config(
                text=f"بازه: از {s + 1} تا {e + 1} ({e - s + 1} رکورد)" + tail
            )

    def _records_in_span_for_mode(self, mode):
        base = self._api_base_records
        if not base:
            return []
        span = self.mode_span.get(mode, {"start": None, "end": None})
        start = span["start"]
        end = span["end"]
        s = start if start is not None else 0
        e = end if end is not None else len(base) - 1
        if s > e:
            s, e = e, s
        s = max(0, min(s, len(base) - 1))
        e = max(0, min(e, len(base) - 1))
        return base[s:e + 1]

    def _records_in_span(self):
        return self._records_in_span_for_mode(self.mode_var.get())

    # ---------------------------------------------------------- Mode switching
    def _on_mode_change(self):
        self._last_plate_frame_size = None
        self._last_type_frame_size = None
        self._last_missed_frame_size = None
        self._last_image_analysis_frame_size = None
        self._plate_text_cache_key = None

        all_frames = (
            self.plate_mode_frame, self.type_mode_frame,
            self.missed_mode_frame, self.image_analysis_mode_frame,
        )

        mode = self.mode_var.get()
        if mode == MODE_PLATE:
            for f in all_frames:
                if f is not self.plate_mode_frame:
                    f.pack_forget()
            self.plate_mode_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        elif mode == MODE_TYPE:
            if "تصویر رنگی" not in self.header_map or "نوع خودرو" not in self.header_map:
                messagebox.showwarning(
                    "توجه",
                    "برای حالت «تشخیص تایپ» ستون‌های «تصویر رنگی» و «نوع خودرو» لازم است."
                )
            for f in all_frames:
                if f is not self.type_mode_frame:
                    f.pack_forget()
            self.type_mode_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        elif mode == MODE_IMAGE_ANALYSIS:
            if "تصویر رنگی" not in self.header_map:
                messagebox.showwarning(
                    "توجه",
                    "برای حالت «تحلیل عکس» ستون «تصویر رنگی» لازم است."
                )
            for f in all_frames:
                if f is not self.image_analysis_mode_frame:
                    f.pack_forget()
            self.image_analysis_mode_frame.pack(side=tk.TOP, fill=tk.BOTH,
                                                expand=True)
        else:
            if "تصویر رنگی" not in self.header_map or "زمان" not in self.header_map:
                messagebox.showwarning(
                    "توجه",
                    "برای حالت «تست میسد» ستون‌های «تصویر رنگی» و «زمان» لازم است."
                )
            for f in all_frames:
                if f is not self.missed_mode_frame:
                    f.pack_forget()
            self.missed_mode_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self._build_summary_labels()
        self._update_span_label()
        if self.records:
            self._show_current()
        if mode == MODE_MISSED:
            self.root.after(
                200,
                lambda: (self._handle_missed_video()
                         if self.mode_var.get() == MODE_MISSED else None),
            )

    # ---------------------------------------------------------- API filter
    def _open_api_filter_dialog(self):
        if not self.records:
            messagebox.showwarning("توجه", "ابتدا یک فایل اکسل باز کنید.")
            return
        if self._api_running:
            messagebox.showinfo("توجه", "عملیات فیلتر API در حال اجراست.")
            return
        if not _HAS_REQUESTS:
            messagebox.showerror(
                "خطا",
                "کتابخانه requests نصب نیست.\nبرای نصب: pip install requests"
            )
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("فیلتر با API")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)
        dlg.configure(background=COLOR_BG)

        s = self._api_settings
        url_var = tk.StringVar(value=s["url"])

        body = tk.Frame(dlg, background=COLOR_BG,
                        padx=self._sp(16), pady=self._sp(14))
        body.pack(fill=tk.BOTH, expand=True)

        row3 = tk.Frame(body, background=COLOR_BG)
        row3.pack(fill=tk.X, pady=self._sp(4))
        tk.Label(row3, text="آدرس سرویس:",
                 font=("Estedad", self._sf(10)),
                 background=COLOR_BG, foreground=COLOR_TEXT).pack(
            side=tk.RIGHT, padx=(0, self._sp(8)))
        tk.Entry(row3, textvariable=url_var, width=40,
                 justify="left", font=("Estedad", self._sf(10))).pack(
            side=tk.RIGHT)

        tk.Label(
            body,
            text=("تصاویر پلاک به سرویس ارسال می‌شوند. سپس نتیجه OCR هر سه "
                  "منبع (فایل اکسل، YOLO و CNN) کاراکتر به کاراکتر مقایسه می‌شود:\n"
                  "• اگر هر سه کاملاً یکسان بودند ← «تایید هوش مصنوعی» (سبز)\n"
                  "• در صورت هرگونه اختلاف بین سه منبع ← «اشتباه» (قرمز)\n"
                  "برای بازبینی فقط رکوردهای اشتباه نمایش داده می‌شوند."),
            font=("Estedad", self._sf(9)),
            background=COLOR_BG, foreground=COLOR_MUTED,
            wraplength=self._sp(420), justify="right",
        ).pack(fill=tk.X, pady=(self._sp(8), self._sp(10)))

        btns = tk.Frame(body, background=COLOR_BG)
        btns.pack(fill=tk.X)

        result = {"ok": False}

        def on_ok():
            u = url_var.get().strip()
            if not u:
                messagebox.showerror("خطا", "آدرس سرویس نمی‌تواند خالی باشد.",
                                     parent=dlg)
                return
            self._api_settings["url"] = u
            result["ok"] = True
            dlg.destroy()

        def on_cancel():
            dlg.destroy()

        ttk.Button(btns, text="شروع", command=on_ok,
                   style="Accent.TButton").pack(side=tk.RIGHT, padx=self._sp(4))
        ttk.Button(btns, text="انصراف", command=on_cancel).pack(
            side=tk.RIGHT, padx=self._sp(4))

        self.root.wait_window(dlg)

        if not result["ok"]:
            return
        self._start_api_filter()

    def _start_api_filter(self):
        if self._api_running:
            return
        if not _HAS_REQUESTS:
            messagebox.showerror(
                "خطا", "کتابخانه requests نصب نیست.\npip install requests")
            return

        base_records = list(self._api_base_records) or list(self.records)
        if not base_records:
            messagebox.showinfo("فیلتر API", "رکوردی برای بررسی وجود ندارد.")
            return

        self._api_running = True
        self.report_btn.config(state=tk.DISABLED)
        self.open_btn.config(state=tk.DISABLED)
        self.progress_label.config(
            text=f"در حال ارسال به سرویس OCR... 0/{len(base_records)}")

        url = self._api_settings["url"]

        th = threading.Thread(
            target=self._api_worker,
            args=(base_records, url),
            daemon=True,
        )
        th.start()

    @staticmethod
    def _plate_char_variants(plate):
        if not plate:
            return []
        normalized = str(plate).strip()
        if is_no_plate_placeholder(normalized):
            return []

        def _norm(seq):
            return [_normalize_plate_digit(c)
                    for c in seq if not c.isspace()]

        m = re.match(r'^\s*(\d+)\s+(\d+)(\D+)(\d+)\s*$', normalized)
        if m:
            region, mid, letter, last = m.groups()
            region_c = _norm(region)
            mid_c    = _norm(mid)
            letter_c = _norm(letter)
            last_c   = _norm(last)

            source_order = region_c + mid_c + letter_c + last_c
            visual_order = last_c + letter_c + mid_c + region_c

            variants = [
                source_order,
                visual_order,
                list(reversed(source_order)),
                list(reversed(visual_order)),
            ]
            seen = set()
            out = []
            for v in variants:
                key = tuple(v)
                if key not in seen:
                    seen.add(key)
                    out.append(v)
            return out

        chars = _norm(normalized)
        return [chars, list(reversed(chars))]

    def _compare_ocr_sources(self, rec):
        if not rec.yolo_chars and not rec.cnn_chars and not rec.api_boxes:
            return None
        yolo = list(rec.yolo_chars or [])
        cnn = list(rec.cnn_chars or [])
        if not yolo or not cnn:
            return "wrong"
        source_variants = self._plate_char_variants(rec.plate)
        if not source_variants:
            return "wrong"
        for variant in source_variants:
            if len(variant) != len(yolo) or len(variant) != len(cnn):
                continue
            if all(variant[i] == yolo[i] == cnn[i]
                   for i in range(len(variant))):
                return "approved"
        return "wrong"

    def _apply_ai_verdicts(self, records):
        for rec in records:
            verdict = self._compare_ocr_sources(rec)
            rec.ai_verdict = verdict
            if verdict == "approved":
                rec.status = AI_APPROVED_STATUS
                rec.wrong_subtype = None
                rec.wrong_char_corrections = []
                rec.wrong_char_index = None
            elif verdict == "wrong":
                rec.status = WRONG_STATUS
                if not rec.wrong_subtype:
                    rec.wrong_subtype = WRONG_SUBTYPE_UNREADABLE

    def _api_worker(self, base_records, url):
        params = {"cnn": "true"}
        valid = []
        for rec in base_records:
            p = self._resolve_image_path(rec.image_path)
            if p:
                valid.append((rec, p))
        total = len(valid)
        errors = []
        for start in range(0, total, API_BATCH_SIZE):
            chunk = valid[start:start + API_BATCH_SIZE]
            files_to_send = []
            opened = []
            try:
                for _rec, path in chunk:
                    fh = open(path, "rb")
                    opened.append(fh)
                    files_to_send.append(
                        ("files",
                         (os.path.basename(path), fh, "image/jpeg"))
                    )
                try:
                    response = requests.post(
                        url, files=files_to_send,
                        params=params, timeout=API_TIMEOUT_SEC,
                    )
                except Exception as e:
                    errors.append(f"chunk {start}-{start + len(chunk)}: {e}")
                    continue
                if response.status_code != 200:
                    errors.append(
                        f"chunk {start}-{start + len(chunk)}: "
                        f"HTTP {response.status_code}")
                    continue
                try:
                    data = response.json()
                except Exception as e:
                    errors.append(
                        f"chunk {start}-{start + len(chunk)}: "
                        f"bad JSON ({e})")
                    continue
                results = data.get("results", []) or []
                pending = {}
                for rec, path in chunk:
                    pending.setdefault(
                        os.path.basename(path), []).append(rec)
                for item in results:
                    fname = item.get("filename", "") or ""
                    rec = None
                    if pending.get(fname):
                        rec = pending[fname].pop(0)
                    else:
                        for name, lst in pending.items():
                            if lst:
                                rec = lst.pop(0)
                                break
                    if rec is None:
                        continue
                    boxes = item.get("boxes") or []
                    try:
                        boxes_sorted = sorted(
                            boxes,
                            key=lambda b: int(b.get("slot", 0))
                        )
                    except (TypeError, ValueError):
                        boxes_sorted = list(boxes)
                    rec.api_boxes = boxes_sorted
                    rec.yolo_chars = [
                        PLATE_CLASS_TO_CHAR.get(b.get("yolo_cls"), "?")
                        for b in boxes_sorted
                    ]
                    rec.cnn_chars = [
                        PLATE_CLASS_TO_CHAR.get(b.get("cnn_cls"), "?")
                        for b in boxes_sorted
                    ]
            finally:
                for fh in opened:
                    try:
                        fh.close()
                    except Exception:
                        pass
            processed = min(start + API_BATCH_SIZE, total)
            self.root.after(0, self._on_api_progress, processed, total)
        self.root.after(0, self._on_api_done, base_records, errors)

    def _on_api_progress(self, processed, total):
        try:
            self.progress_label.config(
                text=f"در حال ارسال به سرویس OCR... {processed}/{total}")
        except tk.TclError:
            pass

    def _on_api_done(self, base_records, errors):
        self._api_running = False
        try:
            self.report_btn.config(state=tk.NORMAL)
            self.open_btn.config(state=tk.NORMAL)
        except tk.TclError:
            return

        self._apply_ai_verdicts(base_records)

        kept = [rec for rec in base_records
                if rec.ai_verdict != "approved"]

        total = len(base_records)
        kept_count = len(kept)
        approved = sum(1 for r in base_records
                       if r.ai_verdict == "approved")
        flagged = sum(1 for r in base_records
                      if r.ai_verdict == "wrong")
        uncertain = total - approved - flagged

        self.records = kept
        self.current_index = 0

        if not self.records:
            self.progress_label.config(
                text=(f"فیلتر API: هیچ رکوردی نیاز به بازبینی ندارد "
                      f"(از {total} رکورد)."))
            self._build_summary_labels()
            for lbl_name in ("image_label", "type_image_label",
                             "missed_image_label",
                             "image_analysis_image_label"):
                w = getattr(self, lbl_name, None)
                if w is not None:
                    try:
                        w.config(image="", text="",
                                 foreground=COLOR_MUTED)
                        w.image = None
                    except tk.TclError:
                        pass
        else:
            self._build_summary_labels()
            self._show_current()
            self.progress_label.config(
                text=(f"فیلتر API: {kept_count} از {total} رکورد "
                      f"نیاز به بازبینی"))

        self._update_span_label()

        msg = (f"فیلتر API اعمال شد.\n"
               f"کل رکوردها: {total}\n"
               f"تایید هوش مصنوعی (سبز): {approved}\n"
               f"اشتباه / دارای اختلاف (قرمز): {flagged}\n"
               f"بدون نتیجه از API: {uncertain}\n"
               f"نمایش داده‌شده برای بازبینی: {kept_count}")
        if errors:
            msg += "\n\nخطاها:\n" + "\n".join(errors[:10])
            if len(errors) > 10:
                msg += f"\n... و {len(errors) - 10} خطای دیگر"
        messagebox.showinfo("فیلتر API", msg)

    def _clear_api_filter(self):
        if not self._api_base_records:
            messagebox.showinfo("فیلتر API", "فیلتری اعمال نشده است.")
            return
        for rec in self._api_base_records:
            rec.ai_verdict = None
            rec.yolo_chars = []
            rec.cnn_chars = []
            rec.api_boxes = []
        self.records = list(self._api_base_records)
        self.current_index = 0
        if self.records:
            self._build_summary_labels()
            self._show_current()
        self.progress_label.config(
            text=f"فیلتر API حذف شد. کل رکوردها: {len(self.records)}")
        self._update_span_label()

    # ---------------------------------------------------------- Keyboard shortcuts
    def _focused_on_text(self):
        focused = self.root.focus_get()
        return isinstance(focused, (tk.Text, ttk.Entry, tk.Entry,
                                    ttk.Spinbox))

    def _on_left_arrow(self, event):
        if self._focused_on_text():
            return
        self._go_back()

    def _on_right_arrow(self, event):
        if self._focused_on_text():
            return
        self._go_next()

    def _on_up_arrow(self, event):
        if self._focused_on_text():
            return
        if self.mode_var.get() != MODE_MISSED:
            self._change_status(-1)

    def _on_down_arrow(self, event):
        if self._focused_on_text():
            return
        if self.mode_var.get() != MODE_MISSED:
            self._change_status(1)

    def _on_status_key(self, key_num):
        if self._focused_on_text():
            return
        if self.mode_var.get() == MODE_PLATE:
            mapping = {1: "درست", 2: "اشتباه", 3: "تکراری", 4: "مخدوش", 5: "بدون پلاک"}
            if key_num in mapping:
                self._set_plate_status(mapping[key_num])
        elif self.mode_var.get() == MODE_TYPE:
            mapping = {1: "درست", 2: "نادرست"}
            if key_num in mapping:
                self._set_type_status(mapping[key_num])

    def _change_status(self, direction):
        if not self.records:
            return
        if self.mode_var.get() == MODE_PLATE:
            options = STATUS_OPTIONS
            current = self.status_var.get()
            try:
                idx = options.index(current)
            except ValueError:
                idx = 0
            new_status = options[(idx + direction) % len(options)]
            self._set_plate_status(new_status)
        elif self.mode_var.get() == MODE_TYPE:
            options = TYPE_STATUS_OPTIONS
            current = self.type_status_var.get()
            try:
                idx = options.index(current)
            except ValueError:
                idx = 0
            new_status = options[(idx + direction) % len(options)]
            self._set_type_status(new_status)

    # ---------------------------------------------------------- Load file
    def _ask_user_name(self):
        while True:
            name = simpledialog.askstring(
                "نام کاربر", "لطفا نام خود را وارد کنید", parent=self.root
            )
            if name is None:
                name = "نامشخص"
            name = name.strip()
            if name:
                self.current_user = name
                return
            messagebox.showwarning("نام کاربر", "لطفا نام کاربر را وارد کنید.")

    def _load_activity_log(self):
        self.activity_log = []
        if self.report_wb is None or "گزارش فعالیت" not in self.report_wb.sheetnames:
            return
        ws = self.report_wb["گزارش فعالیت"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not row[0] or row[1] is None:
                continue
            user = str(row[0]).strip()
            timestamp = row[1]
            action = (str(row[2]).strip()
                      if len(row) > 2 and row[2] is not None else "")
            if isinstance(timestamp, datetime):
                dt = timestamp
            else:
                try:
                    dt = datetime.fromisoformat(str(timestamp))
                except Exception:
                    continue
            self.activity_log.append({"user": user, "time": dt,
                                      "action": action})

    def _add_activity_log(self, action):
        self.activity_log.append({
            "user": self.current_user or "نامشخص",
            "time": datetime.now(),
            "action": action,
        })

    def _write_activity_log_sheet(self):
        sheet_name = "گزارش فعالیت"
        if sheet_name in self.report_wb.sheetnames:
            ws = self.report_wb[sheet_name]
        else:
            ws = self.report_wb.create_sheet(sheet_name)
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
        headers = ["کاربر", "زمان", "عملیات"]
        for col, value in enumerate(headers, start=1):
            ws.cell(row=1, column=col, value=value).font = Font(bold=True)
        for row_idx, entry in enumerate(self.activity_log, start=2):
            ws.cell(row=row_idx, column=1, value=entry["user"])
            ws.cell(row=row_idx, column=2, value=entry["time"])
            ws.cell(row=row_idx, column=2).number_format = "yyyy-mm-dd hh:mm:ss"
            ws.cell(row=row_idx, column=3, value=entry.get("action", ""))
        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["B"].width = 22
        ws.column_dimensions["C"].width = 30
        ws.sheet_view.rightToLeft = True

    def _ask_server_access(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("دسترسی به سرور")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)
        dlg.configure(background=COLOR_BG)
        body = tk.Frame(dlg, background=COLOR_BG, padx=self._sp(16), pady=self._sp(14))
        body.pack(fill=tk.BOTH, expand=True)
        tk.Label(body, text="دسترسی به سرور 102؟",
                font=("Estedad", self._sf(10)),
                background=COLOR_BG, foreground=COLOR_TEXT).pack(pady=(0, self._sp(8)))
        var = tk.StringVar(value="دارم")
        for opt in ("دارم", "ندارم"):
            ttk.Radiobutton(body, text=opt, value=opt, variable=var).pack(
                anchor=tk.E, pady=self._sp(2))
        result = {"value": None}

        def on_ok():
            result["value"] = var.get()
            dlg.destroy()

        ttk.Button(body, text="تأیید", command=on_ok,
                   style="Accent.TButton").pack(pady=(self._sp(8), 0))
        self.root.wait_window(dlg)
        return result["value"] == "دارم"

    def _select_project_folder(self):
        base_path = r"\\192.168.0.102\karabin-export-and-calibration\Export and Test Data"
        try:
            folders = sorted(
                d for d in os.listdir(base_path)
                if os.path.isdir(os.path.join(base_path, d))
            )
        except Exception as e:
            messagebox.showerror("خطا", f"دسترسی به سرور ممکن نشد:\\n{e}")
            return None
        if not folders:
            messagebox.showwarning("توجه", "پوشه‌ای در سرور یافت نشد.")
            return None

        dlg = tk.Toplevel(self.root)
        dlg.title("انتخاب پروژه")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.geometry(f"{self._sp(420)}x{self._sp(420)}")
        dlg.configure(background=COLOR_BG)
        body = tk.Frame(dlg, background=COLOR_BG, padx=self._sp(12), pady=self._sp(12))
        body.pack(fill=tk.BOTH, expand=True)
        tk.Label(body, text="پروژه را انتخاب کنید.",
                font=("Estedad", self._sf(11)),
                background=COLOR_BG, foreground=COLOR_TEXT).pack(anchor=tk.E, pady=(0, self._sp(6)))
        lb = tk.Listbox(body, font=("Estedad", self._sf(10)), justify="right")
        lb.pack(fill=tk.BOTH, expand=True)
        for f in folders:
            lb.insert(tk.END, f)
        result = {"value": None}

        def on_ok():
            sel = lb.curselection()
            if not sel:
                messagebox.showwarning("توجه", "یک پروژه انتخاب کنید.", parent=dlg)
                return
            result["value"] = folders[sel[0]]
            dlg.destroy()

        ttk.Button(body, text="تأیید", command=on_ok,
                   style="Accent.TButton").pack(pady=(self._sp(8), 0))
        self.root.wait_window(dlg)
        if result["value"] is None:
            return None
        return os.path.join(base_path, result["value"])

    def _open_load_wizard(self):
        base_net = r"\\192.168.0.102\karabin-export-and-calibration\Export and Test Data"
        try:
            net_folders = sorted(
                d for d in os.listdir(base_net)
                if os.path.isdir(os.path.join(base_net, d))
            )
        except Exception:
            net_folders = []

        dlg = tk.Toplevel(self.root)
        dlg.title("بارگذاری فایل")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.geometry(f"{self._sp(520)}x{self._sp(680)}")
        dlg.configure(background=COLOR_BG)
        dlg.update_idletasks()
        sw = dlg.winfo_screenwidth()
        sh = dlg.winfo_screenheight()
        x = (sw - self._sp(520)) // 2
        y = (sh - self._sp(680)) // 2
        dlg.geometry(f"{self._sp(520)}x{self._sp(680)}+{x}+{y}")

        body = tk.Frame(dlg, background=COLOR_BG, padx=self._sp(14), pady=self._sp(12))
        body.pack(fill=tk.BOTH, expand=True)

        # 1. username
        tk.Label(body, text="نام خود را وارد کنید", font=("Estedad", self._sf(10)),
                 background=COLOR_BG).pack(anchor=tk.E, pady=(0, self._sp(2)))
        username_var = tk.StringVar(value=self.current_user or "")
        username_entry = tk.Entry(body, textvariable=username_var,
                                 font=("Estedad", self._sf(10)), justify="right")
        username_entry.pack(fill=tk.X, pady=(0, self._sp(8)))

        # 2. server access
        tk.Label(body, text="دسترسی به سرور 102؟", font=("Estedad", self._sf(10)),
                 background=COLOR_BG).pack(anchor=tk.E, pady=(0, self._sp(2)))
        access_var = tk.StringVar(value="ندارم")
        acc_frame = tk.Frame(body, background=COLOR_BG)
        acc_frame.pack(anchor=tk.E, pady=(0, self._sp(8)))
        for opt in ("دارم", "ندارم"):
            ttk.Radiobutton(acc_frame, text=opt, value=opt, variable=access_var).pack(side=tk.RIGHT, padx=self._sp(6))

        # # 3. system name
        # tk.Label(body, text="نام سامانه:", font=("Estedad", self._sf(10)),
        #          background=COLOR_BG).pack(anchor=tk.E, pady=(0, self._sp(2)))
        # system_var = tk.StringVar(value=self.system_name or "")
        # system_entry = tk.Entry(body, textvariable=system_var,
        #                        font=("Estedad", self._sf(10)), justify="right")
        # system_entry.pack(fill=tk.X, pady=(0, self._sp(8)))

        # 3. project selection
        tk.Label(body, text="پروژه را انتخاب کنید:", font=("Estedad", self._sf(10)),
                 background=COLOR_BG).pack(anchor=tk.E, pady=(0, self._sp(2)))
        project_lb = tk.Listbox(body, font=("Estedad", self._sf(10)), height=8, justify="right")
        project_lb.pack(fill=tk.BOTH, expand=True)
        for f in net_folders:
            project_lb.insert(tk.END, f)




        # 4. system name + KarabinID (side by side)
        sys_row = tk.Frame(body, background=COLOR_BG)
        sys_row.pack(fill=tk.X, pady=(0, self._sp(8)))

        tk.Label(sys_row, text="نام سامانه", font=("Estedad", self._sf(10)),
                 background=COLOR_BG).pack(side=tk.RIGHT, padx=(0, self._sp(4)))
        system_var = tk.StringVar(value=self.system_name or "")
        system_entry = tk.Entry(sys_row, textvariable=system_var, width=18,
                                font=("Estedad", self._sf(10)), justify="right")
        system_entry.pack(side=tk.RIGHT, padx=(0, self._sp(14)))

        tk.Label(sys_row, text="KarabinID", font=("Estedad", self._sf(10)),
                 background=COLOR_BG).pack(side=tk.RIGHT, padx=(0, self._sp(4)))
        karabin_var = tk.StringVar(value=getattr(self, "karabin_id", "") or "")
        karabin_entry = tk.Entry(sys_row, textvariable=karabin_var, width=14,
                                 font=("Estedad", self._sf(10)), justify="center")
        karabin_entry.pack(side=tk.RIGHT)

        # 4.5 day/night (روز/شب)
        day_night_row = tk.Frame(body, background=COLOR_BG)
        day_night_row.pack(fill=tk.X, pady=(0, self._sp(8)))
        tk.Label(day_night_row, text="روز/شب", font=("Estedad", self._sf(10)),
                 background=COLOR_BG).pack(side=tk.RIGHT, padx=(0, self._sp(4)))
        day_night_var = tk.StringVar(
            value=(getattr(self, "day_night", DAY_NIGHT_DAY)
                   or DAY_NIGHT_DAY))
        dn_frame = tk.Frame(day_night_row, background=COLOR_BG)
        dn_frame.pack(side=tk.RIGHT, padx=(0, self._sp(14)))
        for opt in DAY_NIGHT_OPTIONS:
            ttk.Radiobutton(dn_frame, text=opt, value=opt,
                            variable=day_night_var).pack(
                side=tk.RIGHT, padx=self._sp(6))

        # 5. file selection
        file_var = tk.StringVar(value="")
        file_frame = tk.Frame(body, background=COLOR_BG)
        file_frame.pack(fill=tk.X, pady=(self._sp(8), 0))
        tk.Label(file_frame, text="فایل ترددها", font=("Estedad", self._sf(10)),
                 background=COLOR_BG).pack(side=tk.RIGHT, padx=(0, self._sp(6)))
        file_entry = tk.Entry(file_frame, textvariable=file_var,
                             font=("Estedad", self._sf(9)), justify="right", state="readonly")
        file_entry.pack(side=tk.RIGHT, fill=tk.X, expand=True, padx=(0, self._sp(6)))

        def choose_file(title):
            sel = project_lb.curselection()
            base_dir = None
            if access_var.get() == "دارم":
                if not sel:
                    messagebox.showwarning("توجه", "ابتدا یک پروژه انتخاب کنید.", parent=dlg)
                    return ""
                proj_name = net_folders[sel[0]]
                base_dir = os.path.join(base_net, proj_name)
            if base_dir:
                p = filedialog.askopenfilename(title=title,
                                              initialdir=base_dir,
                                              filetypes=[("Excel files", "*.xlsx *.xlsm")],
                                              parent=dlg)
            else:
                p = filedialog.askopenfilename(title=title,
                                              filetypes=[("Excel files", "*.xlsx *.xlsm")],
                                              parent=dlg)
            if not p:
                return ""
            if base_dir:
                full = os.path.abspath(p)
                if not full.startswith(os.path.abspath(base_dir)):
                    messagebox.showerror("خطا", "فایل باید از مسیر پروژه انتخاب شده باشد.", parent=dlg)
                    return ""
            return p

        def pick_file():
            p = choose_file("باز کردن فایل ترددها")
            if p:
                file_var.set(p)

        ttk.Button(file_frame, text="انتخاب", command=pick_file).pack(side=tk.LEFT)

        # 5.5 separate missed-test file (optional)
        missed_var = tk.StringVar(value="")
        missed_frame = tk.Frame(body, background=COLOR_BG)
        missed_frame.pack(fill=tk.X, pady=(self._sp(4), 0))
        tk.Label(missed_frame, text="فایل تست میسد (اختیاری)",
                 font=("Estedad", self._sf(10)),
                 background=COLOR_BG).pack(side=tk.RIGHT, padx=(0, self._sp(6)))
        missed_entry = tk.Entry(missed_frame, textvariable=missed_var,
                                font=("Estedad", self._sf(9)), justify="right",
                                state="readonly")
        missed_entry.pack(side=tk.RIGHT, fill=tk.X, expand=True,
                          padx=(0, self._sp(6)))

        def pick_missed_file():
            p = choose_file("انتخاب فایل تست میسد")
            if p:
                missed_var.set(p)

        ttk.Button(missed_frame, text="انتخاب",
                   command=pick_missed_file).pack(side=tk.LEFT)

        result = {"ok": False}

        def on_ok():
            username = username_var.get().strip()
            if not username:
                messagebox.showwarning("توجه", "نام کاربر را وارد کنید.", parent=dlg)
                return
            system_name = system_var.get().strip()
            karabin_id = karabin_var.get().strip()
            if access_var.get() == "دارم":
                sel = project_lb.curselection()
                if not sel:
                    messagebox.showwarning("توجه", "یک پروژه انتخاب کنید.", parent=dlg)
                    return
                project_name = net_folders[sel[0]]
                project_dir = os.path.join(base_net, project_name)
            else:
                project_name = ""
                project_dir = ""
            path = file_var.get().strip()
            if not path:
                messagebox.showwarning("توجه", "فایل اکسل را انتخاب کنید.", parent=dlg)
                return
            if project_dir:
                full = os.path.abspath(path)
                if not full.startswith(os.path.abspath(project_dir)):
                    messagebox.showerror("خطا", "فایل باید از مسیر پروژه انتخاب شده باشد.", parent=dlg)
                    return
                missed_path = missed_var.get().strip()
                if missed_path:
                    full_missed = os.path.abspath(missed_path)
                    if not full_missed.startswith(os.path.abspath(project_dir)):
                        messagebox.showerror("خطا", "فایل تست میسد باید از مسیر پروژه انتخاب شده باشد.", parent=dlg)
                        return
            result.update(ok=True, username=username, system_name=system_name,
                          karabin_id=karabin_id,
                          day_night=(day_night_var.get() or DAY_NIGHT_DAY),
                          server_access=(access_var.get() == "دارم"),
                          project_name=project_name, project_dir=project_dir,
                          path=path,
                          missed_path=missed_var.get().strip())
            dlg.destroy()

        btns = tk.Frame(body, background=COLOR_BG)
        btns.pack(fill=tk.X, pady=(self._sp(8), 0))
        ttk.Button(btns, text="تأیید", command=on_ok, style="Accent.TButton").pack(side=tk.RIGHT, padx=self._sp(4))
        ttk.Button(btns, text="انصراف", command=dlg.destroy).pack(side=tk.RIGHT, padx=self._sp(4))

        self.root.wait_window(dlg)
        if not result["ok"]:
            return None
        return result

    def _load_file(self):
        result = self._open_load_wizard()
        if not result:
            return
        path = result["path"]
        self.current_user = result["username"] or self.current_user
        self.system_name = result.get("system_name", "")
        self.karabin_id = result.get("karabin_id", "")
        self.project_name = result.get("project_name", "")
        self.project_dir = result.get("project_dir", "")
        self.server_access = bool(result.get("server_access"))
        self.missed_excel_path = result.get("missed_path", "") or ""
        self.day_night = result.get("day_night", self.day_night) or self.day_night
        if not path:
            return

        base, ext = os.path.splitext(path)
        self.report_path = f"{base}_گزارش{ext}"
        self.excel_path = path
        self.base_dir = os.path.dirname(os.path.abspath(path))

        # Every project folder on server 102 must contain the final
        # system-status workbook. Do this whenever the project folder can be
        # determined, even if the user chose «ندارم» but opened the file from
        # the project folder through a mapped drive.
        if self._final_status_dir():
            try:
                self._ensure_final_status_workbook()
            except Exception as e:
                messagebox.showwarning(
                    "توجه",
                    f"ساخت فایل «{FINAL_STATUS_FILE_NAME}» ناموفق بود:\n{e}"
                )

        try:
            keep_vba = ext.lower() == ".xlsm"
            self.source_wb = openpyxl.load_workbook(path, data_only=False,
                                                    keep_vba=keep_vba)
            self.source_ws = self._pick_data_sheet(self.source_wb)
        except Exception as e:
            messagebox.showerror("خطا", f"باز کردن فایل اکسل ناموفق بود:\n{e}")
            self.source_wb = None
            self.source_ws = None
            return

        self.report_wb = None
        self.report_ws = None
        if os.path.exists(self.report_path):
            try:
                keep_vba = ext.lower() == ".xlsm"
                self.report_wb = openpyxl.load_workbook(self.report_path,
                                                        data_only=False,
                                                        keep_vba=keep_vba)
                self.report_ws = self._pick_data_sheet(
                    self.report_wb,
                    preferred_name=(self.source_ws.title
                                    if self.source_ws is not None else None),
                )
            except Exception as e:
                messagebox.showwarning(
                    "توجه",
                    f"فایل گزارش قبلی پیدا شد، اما باز کردن آن ناموفق بود.\n{e}"
                )
                self.report_wb = None
                self.report_ws = None

        if not self._map_headers():
            return

        self.report_header_map = {}
        if self.report_ws is not None:
            for col_idx, cell in enumerate(self.report_ws[1], start=1):
                if cell.value:
                    self.report_header_map[str(cell.value).strip()] = col_idx
            self._load_activity_log()
        else:
            self.activity_log = []

        self.mode_touched = {
            MODE_PLATE: False,
            MODE_TYPE: False,
            MODE_MISSED: False,
            MODE_IMAGE_ANALYSIS: False,
        }
        self.mode_span = {
            MODE_PLATE:          {"start": None, "end": None},
            MODE_TYPE:           {"start": None, "end": None},
            MODE_MISSED:         {"start": None, "end": None},
            MODE_IMAGE_ANALYSIS: {"start": None, "end": None},
        }

        self._build_records()

        if not self.records:
            messagebox.showwarning("توجه", "هیچ رکوردی در فایل پیدا نشد.")
            return

        self.current_index = 0
        self._build_summary_labels()
        self._show_current()
        self._update_span_label()

    def _choose_missed_file(self):
        """Pick a separate Excel file for the «تست میسد» column."""
        initial = None
        if getattr(self, "server_access", False) and getattr(self, "project_dir", ""):
            initial = self.project_dir
        elif getattr(self, "base_dir", None):
            initial = self.base_dir
        kwargs = {
            "title": "انتخاب فایل تست میسد",
            "filetypes": [("Excel files", "*.xlsx *.xlsm")],
            "parent": self.root,
        }
        if initial and os.path.isdir(initial):
            kwargs["initialdir"] = initial
        p = filedialog.askopenfilename(**kwargs)
        if not p:
            return
        self.missed_excel_path = p
        messagebox.showinfo(
            "فایل تست میسد",
            f"فایل تست میسد انتخاب شد:\n{p}"
        )

    # ---------------------------------------------------------- Missed videos
    def _video_initial_dir(self):
        for candidate in (
            self._last_missed_video_dir,
            getattr(self, "base_dir", None),
            getattr(self, "project_dir", None),
        ):
            if candidate and os.path.isdir(candidate):
                return candidate
        return None

    def _ask_video_path(self, title, initial_dir=None):
        kwargs = {
            "title": title,
            "filetypes": MISSED_VIDEO_FILETYPES,
            "parent": self.root,
        }
        initial = initial_dir or self._video_initial_dir()
        if initial and os.path.isdir(initial):
            kwargs["initialdir"] = initial
        path = filedialog.askopenfilename(**kwargs)
        return os.path.normpath(path) if path else ""

    def _ask_missed_has_slave(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("اسلیو دوربین")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)
        dlg.configure(background=COLOR_BG)

        body = tk.Frame(dlg, background=COLOR_BG,
                        padx=self._sp(18), pady=self._sp(14))
        body.pack(fill=tk.BOTH, expand=True)
        tk.Label(
            body, text="دوربین دارای اسلیو است؟",
            font=("Estedad", self._sf(11)),
            background=COLOR_BG, foreground=COLOR_TEXT,
        ).pack(pady=(0, self._sp(10)))

        var = tk.StringVar(value="بله")
        row = tk.Frame(body, background=COLOR_BG)
        row.pack(pady=(0, self._sp(10)))
        for opt in ("بله", "خیر"):
            ttk.Radiobutton(
                row, text=opt, value=opt, variable=var,
            ).pack(side=tk.RIGHT, padx=self._sp(10))

        result = {"value": None}

        def on_ok(_event=None):
            result["value"] = (var.get() == "بله")
            dlg.destroy()

        def on_cancel(_event=None):
            dlg.destroy()

        btns = tk.Frame(body, background=COLOR_BG)
        btns.pack(fill=tk.X)
        ttk.Button(
            btns, text="تأیید", command=on_ok, style="Accent.TButton",
        ).pack(side=tk.RIGHT, padx=self._sp(4))
        ttk.Button(btns, text="انصراف", command=on_cancel).pack(
            side=tk.RIGHT, padx=self._sp(4))
        dlg.bind("<Return>", on_ok)
        dlg.bind("<Escape>", on_cancel)

        self.root.wait_window(dlg)
        return result["value"]

    def _handle_missed_video(self):
        if self._missed_merge_running:
            messagebox.showinfo(
                "ادغام ویدیو",
                "عملیات ادغام ویدیو در حال انجام است. لطفاً صبر کنید.",
            )
            return

        has_slave = self._ask_missed_has_slave()
        if has_slave is None:
            return

        if not has_slave:
            path = self._ask_video_path("انتخاب ویدیو")
            if not path:
                return
            self._last_missed_video_dir = os.path.dirname(path)
            self._open_file(path)
            return

        path_a = self._ask_video_path("انتخاب ویدیوی اسلیو")
        if not path_a:
            return
        path_b = self._ask_video_path(
            "انتخاب ویدیوی مستر",
            initial_dir=os.path.dirname(path_a) or self._video_initial_dir(),
        )
        if not path_b:
            return
        self._last_missed_video_dir = (
            os.path.dirname(path_b) or os.path.dirname(path_a)
        )
        if os.path.normcase(os.path.abspath(path_a)) == os.path.normcase(
                os.path.abspath(path_b)):
            messagebox.showerror(
                "خطا", "دو ویدیوی انتخاب‌شده نباید یکسان باشند.",
            )
            return
        self._start_missed_merge(path_a, path_b)

    @staticmethod
    def _find_merge_backend_dir():
        bases = []
        if getattr(sys, "_MEIPASS", None):
            bases.append(sys._MEIPASS)
        bases.append(os.path.dirname(os.path.abspath(__file__)))
        if getattr(sys, "frozen", False):
            bases.append(os.path.dirname(os.path.abspath(sys.executable)))
        for base in bases:
            candidate = os.path.join(base, "Merge_missed_videos")
            if os.path.isdir(candidate):
                return candidate
        return None

    def _load_merge_backend(self):
        backend_dir = self._find_merge_backend_dir()
        if backend_dir and backend_dir not in sys.path:
            sys.path.insert(0, backend_dir)
        try:
            import sync_and_merge as merge_backend
        except ImportError as e:
            msg = str(e)
            if "cv2" in msg or "numpy" in msg or "opencv" in msg.lower():
                raise RuntimeError(
                    "کتابخانه‌های OpenCV و NumPy برای ادغام ویدیو لازم هستند.\n"
                    "نصب: pip install opencv-python numpy"
                ) from e
            raise RuntimeError(
                f"ابزار ادغام ویدیو بارگذاری نشد:\n{msg}"
            ) from e
        return merge_backend

    def _set_missed_merge_busy(self, busy):
        self._missed_merge_running = bool(busy)
        try:
            if self.missed_video_btn is not None:
                self.missed_video_btn.config(
                    state=(tk.DISABLED if busy else tk.NORMAL))
            self.root.config(cursor=("watch" if busy else ""))
        except tk.TclError:
            pass

    def _show_missed_progress(self):
        if self.missed_progress_frame is None:
            return
        try:
            self.missed_progress_label.config(
                text="در حال ادغام ویدیوها... 0%")
            self.missed_progress_bar.config(value=0, maximum=100)
            self.missed_progress_frame.pack(
                side=tk.BOTTOM, fill=tk.X,
                padx=self._sp(30), pady=(0, self._sp(4)),
                before=self.missed_time_label,
            )
        except tk.TclError:
            pass

    def _update_missed_progress(self, percent):
        try:
            pct = max(0.0, min(100.0, float(percent)))
            self.missed_progress_bar.config(value=pct)
            self.missed_progress_label.config(
                text=f"در حال ادغام ویدیوها... {int(round(pct))}%")
        except (tk.TclError, TypeError, ValueError):
            pass

    def _hide_missed_progress(self):
        if self.missed_progress_frame is None:
            return
        try:
            self.missed_progress_frame.pack_forget()
            self.missed_progress_bar.config(value=0)
            self.missed_progress_label.config(text="")
        except tk.TclError:
            pass

    def _start_missed_merge(self, path_a, path_b):
        try:
            merge_backend = self._load_merge_backend()
        except Exception as e:
            messagebox.showerror("خطا", str(e))
            return

        self._set_missed_merge_busy(True)
        self._show_missed_progress()
        self.progress_label.config(
            text=f"در حال ادغام ویدیوها... ({os.path.basename(path_a)})")

        last_progress = {"pct": -1.0}

        def on_progress(fraction):
            try:
                pct = max(0.0, min(100.0, float(fraction) * 100.0))
            except (TypeError, ValueError):
                return
            if pct < 100.0 and pct - last_progress["pct"] < 0.5:
                return
            last_progress["pct"] = pct
            try:
                self.root.after(0, self._update_missed_progress, pct)
            except tk.TclError:
                pass

        def worker():
            try:
                stats = merge_backend.merge_videos_auto(
                    path_a, path_b, mode="stitch",
                    progress_callback=on_progress)
            except Exception as exc:
                err_msg = str(exc) or exc.__class__.__name__
                if "No confident spatial overlap" in err_msg:
                    err_msg = (
                        "هیچ هم‌پوشانی مکانی بین دو ویدیو پیدا نشد؛ "
                        "نسخه استیچ‌شده قابل ساخت نیست.\n" + err_msg
                    )
                try:
                    self.root.after(
                        0, lambda msg=err_msg: self._on_missed_merge_error(msg))
                except tk.TclError:
                    pass
                return
            try:
                self.root.after(
                    0, lambda s=stats: self._on_missed_merge_done(s))
            except tk.TclError:
                pass

        threading.Thread(target=worker, daemon=True).start()

    def _on_missed_merge_done(self, stats):
        self._hide_missed_progress()
        self._set_missed_merge_busy(False)
        out_path = (stats or {}).get("output_path", "")
        if not out_path or not os.path.isfile(out_path):
            self._on_missed_merge_error("فایل خروجی ادغام ساخته نشد.")
            return
        try:
            self.progress_label.config(
                text=f"ادغام ویدیو انجام شد: {os.path.basename(out_path)}")
        except tk.TclError:
            pass
        self._add_activity_log(
            f"ادغام ویدیو میسد: {os.path.basename(out_path)}")
        self._open_file(out_path)

    def _on_missed_merge_error(self, message):
        self._hide_missed_progress()
        self._set_missed_merge_busy(False)
        try:
            self.progress_label.config(text="ادغام ویدیو ناموفق بود")
        except tk.TclError:
            pass
        messagebox.showerror(
            "خطا", f"ادغام ویدیوها ناموفق بود:\n{message}")

    def _pick_data_sheet(self, wb, preferred_name=None):
        """Return the sheet that holds the pass rows.

        Excel stores whichever sheet was active when the file was last saved,
        so ``wb.active`` may point at a summary sheet.  Always resolve the
        actual data sheet instead of trusting ``wb.active``.
        """
        if wb is None:
            return None

        required = ("ردیف", "پلاک", "تصویر پلاک")

        def is_data_sheet(ws):
            try:
                headers = {str(cell.value).strip()
                           for cell in ws[1] if cell.value is not None}
            except Exception:
                return False
            return all(name in headers for name in required)

        if preferred_name and preferred_name in wb.sheetnames:
            ws = wb[preferred_name]
            if is_data_sheet(ws):
                return ws

        active_ws = wb.active
        if active_ws is not None and is_data_sheet(active_ws):
            return active_ws

        for ws in wb.worksheets:
            if is_data_sheet(ws):
                return ws

        if preferred_name and preferred_name in wb.sheetnames:
            return wb[preferred_name]
        return wb.active

    def _map_headers(self):
        header_row = 1
        headers = {}
        for col_idx, cell in enumerate(self.source_ws[header_row], start=1):
            if cell.value:
                headers[str(cell.value).strip()] = col_idx
        required = ["ردیف", "پلاک", "تصویر پلاک"]
        missing = [h for h in required if h not in headers]
        if missing:
            messagebox.showerror(
                "خطا",
                "ستون‌های زیر در فایل اکسل پیدا نشد:\n" + "، ".join(missing)
            )
            return False
        self.header_map = headers
        return True

    def _build_records(self):
        self.records = []

        col_row = self.header_map["ردیف"]
        col_plate = self.header_map["پلاک"]
        col_img = self.header_map["تصویر پلاک"]
        col_color = self.header_map.get("تصویر رنگی")
        col_gray = self.header_map.get("تصویر خاکستری")
        col_vtype = self.header_map.get("نوع خودرو")
        col_time = self.header_map.get("زمان")

        max_row = self.source_ws.max_row
        max_col = self.source_ws.max_column

        all_records = []

        report_status_col = self.report_header_map.get("وضعیت")
        report_type_status_col = self.report_header_map.get("تشخیص تایپ")
        report_desc_col = self.report_header_map.get("توضیحات")
        report_missed_col = self.report_header_map.get("وضعیت میسد")
        report_missed_count_col = self.report_header_map.get(MISSED_COUNT_COLUMN)
        report_wrong_subtype_col = self.report_header_map.get("زیروضعیت خطا")
        report_wrong_correct_col = self.report_header_map.get(WRONG_CHAR_CORRECT_COLUMN)
        report_wrong_ocr_col = self.report_header_map.get(WRONG_CHAR_OCR_COLUMN)
        report_wrong_idx_col = self.report_header_map.get(WRONG_CHAR_INDEX_COLUMN)
        report_noplate_verdict_col = self.report_header_map.get("وضعیت بدون‌پلاک")
        report_image_status_col = self.report_header_map.get("وضعیت عکس")
        report_correct_subtype_col = self.report_header_map.get(CORRECT_SUBTYPE_COLUMN)
        report_duplicate_ref_col = self.report_header_map.get(DUPLICATE_REF_COLUMN)

        ridif_to_report_row = {}
        if self.report_ws is not None:
            report_row_col = self.report_header_map.get("ردیف")
            report_missed_flag_col = self.report_header_map.get("وضعیت میسد")
            if report_row_col:
                for rr in range(2, self.report_ws.max_row + 1):
                    rv = self.report_ws.cell(row=rr, column=report_row_col).value
                    if rv is None:
                        continue
                    is_missed_row = False
                    if report_missed_flag_col:
                        mv = self.report_ws.cell(
                            row=rr, column=report_missed_flag_col).value
                        if str(mv).strip().lower() == "true":
                            is_missed_row = True
                    if is_missed_row:
                        continue
                    if rv not in ridif_to_report_row:
                        ridif_to_report_row[rv] = rr

        for r in range(2, max_row + 1):
            row_num_val = self.source_ws.cell(row=r, column=col_row).value
            plate_val = self.source_ws.cell(row=r, column=col_plate).value
            img_cell = self.source_ws.cell(row=r, column=col_img)

            if row_num_val is None and plate_val is None and img_cell.value is None:
                continue

            img_path = extract_hyperlink_path(img_cell.value)
            color_path = (extract_hyperlink_path(
                self.source_ws.cell(row=r, column=col_color).value
            ) if col_color else None)
            gray_path = (extract_hyperlink_path(
                self.source_ws.cell(row=r, column=col_gray).value
            ) if col_gray else None)
            vtype_val = (self.source_ws.cell(row=r, column=col_vtype).value
                         if col_vtype else None)
            time_val = (self.source_ws.cell(row=r, column=col_time).value
                        if col_time else None)

            plate = plate_val if plate_val is not None else ""

            rec = RecordData(
                row_idx=r, row_num=row_num_val, plate=plate,
                image_path=img_path, color_image_path=color_path,
                gray_image_path=gray_path, vehicle_type=vtype_val,
                time=time_val,
            )

            if self.report_ws is not None:
                report_row = ridif_to_report_row.get(row_num_val, r)

                if report_status_col:
                    prev = self.report_ws.cell(
                        row=report_row, column=report_status_col).value
                    if prev in STATUS_OPTIONS:
                        rec.status = prev
                if report_type_status_col:
                    prev = self.report_ws.cell(
                        row=report_row, column=report_type_status_col).value
                    if prev in TYPE_STATUS_OPTIONS:
                        rec.type_status = prev
                if report_desc_col:
                    prev = self.report_ws.cell(
                        row=report_row, column=report_desc_col).value
                    if prev is not None:
                        rec.description = str(prev)

                if report_missed_count_col:
                    prev = self.report_ws.cell(
                        row=report_row, column=report_missed_count_col).value
                    if prev is not None and str(prev).strip() != "":
                        try:
                            rec.missed_count = int(float(str(prev)))
                        except (TypeError, ValueError):
                            rec.missed_count = 0
                elif report_missed_col:
                    prev = self.report_ws.cell(
                        row=report_row, column=report_missed_col).value
                    if str(prev).strip().lower() == "false":
                        rec.missed_count = 1

                if report_wrong_subtype_col:
                    prev = self.report_ws.cell(
                        row=report_row, column=report_wrong_subtype_col).value
                    if prev in WRONG_SUBTYPE_OPTIONS:
                        rec.wrong_subtype = prev
                if report_wrong_correct_col:
                    prev = self.report_ws.cell(
                        row=report_row, column=report_wrong_correct_col).value
                    if prev is not None:
                        rec.wrong_char_correct = str(prev)
                if report_wrong_ocr_col:
                    prev = self.report_ws.cell(
                        row=report_row, column=report_wrong_ocr_col).value
                    if prev is not None:
                        rec.wrong_char_ocr = str(prev)
                if report_noplate_verdict_col:
                    prev = self.report_ws.cell(
                        row=report_row,
                        column=report_noplate_verdict_col).value
                    if prev in (DEFAULT_STATUS, WRONG_STATUS):
                        rec.noplate_verdict = prev
                if report_image_status_col:
                    prev = self.report_ws.cell(
                        row=report_row, column=report_image_status_col).value
                    if prev in IMAGE_STATE_OPTIONS:
                        if prev == IMAGE_STATE_UNSELECTED:
                            rec.image_status = ""
                            rec.image_sub_status = None
                        else:
                            rec.image_status = prev
                            main, sub = split_image_state(prev)
                            rec.image_sub_status = sub
                if report_correct_subtype_col:
                    prev = self.report_ws.cell(
                        row=report_row,
                        column=report_correct_subtype_col).value
                    if prev in CORRECT_SUBTYPE_OPTIONS:
                        rec.correct_subtype = prev
                if report_duplicate_ref_col:
                    prev = self.report_ws.cell(
                        row=report_row,
                        column=report_duplicate_ref_col).value
                    if prev is not None:
                        rec.duplicate_ref = str(prev)

                if report_wrong_correct_col:
                    prev_correct = self.report_ws.cell(
                        row=report_row, column=report_wrong_correct_col).value
                    prev_idx = (self.report_ws.cell(
                        row=report_row, column=report_wrong_idx_col).value
                        if report_wrong_idx_col else None)
                    if prev_correct is not None and prev_idx is not None:
                        try:
                            idx_list = [int(s.strip())
                                        for s in str(prev_idx).split(",")
                                        if s.strip() != ""]
                            correct_list = [s.strip()
                                            for s in str(prev_correct).split(",")]
                            if len(idx_list) == len(correct_list):
                                rec.wrong_char_corrections = [
                                    {"index": i, "correct": c}
                                    for i, c in zip(idx_list, correct_list)
                                ]
                        except (ValueError, AttributeError):
                            rec.wrong_char_corrections = []

            all_records.append(rec)

        highlighted = [
            rec for rec in all_records
            if row_has_highlight(self.source_ws, rec.row_idx, max_col)
        ]
        self.records = highlighted if highlighted else all_records
        self._api_base_records = list(self.records)
        for i, rec in enumerate(self._api_base_records):
            rec.base_index = i

    # ---------------------------------------------------------- Image helpers
    def _resolve_image_path(self, rel_path):
        if not rel_path:
            return None
        rel_path_norm = rel_path.replace("\\", os.sep).replace("/", os.sep)
        full_path = os.path.normpath(os.path.join(self.base_dir, rel_path_norm))
        if os.path.isfile(full_path):
            return full_path
        return None

    def _open_file(self, path):
        if not path:
            messagebox.showwarning("توجه", "فایل مورد نظر یافت نشد.")
            return
        norm_path = os.path.normpath(os.path.abspath(path))
        if not os.path.isfile(norm_path):
            messagebox.showwarning("توجه", "فایل مورد نظر یافت نشد.")
            return
        try:
            if sys.platform.startswith("win"):
                try:
                    os.startfile(norm_path)  # noqa
                except OSError:
                    # Some Windows setups fail ShellExecute for .mp4/.mkv
                    # (missing or broken file association); show the standard
                    # "Open with" chooser so the user can pick a player.
                    subprocess.Popen([
                        "rundll32.exe", "shell32.dll,OpenAs_RunDLL", norm_path,
                    ])
            elif sys.platform == "darwin":
                subprocess.Popen(["open", norm_path])
            else:
                subprocess.Popen(["xdg-open", norm_path])
        except Exception as e:
            messagebox.showerror(
                "خطا",
                f"باز کردن فایل ناموفق بود:\n{norm_path}\n{e}",
            )

    def _render_image_into(self, label_widget, rel_path, frame_widget):
        frame_widget.update_idletasks()
        box_w = frame_widget.winfo_width()
        box_h = frame_widget.winfo_height()
        if box_w < 50 or box_h < 50:
            box_w = max(box_w, self._sp(640))
            box_h = max(box_h, self._sp(380))

        full_path = self._resolve_image_path(rel_path)
        if not full_path:
            label_widget.config(image="", text="⚠ تصویر یافت نشد",
                                compound="center",
                                font=("Estedad", self._sf(14)),
                                foreground=COLOR_MUTED)
            label_widget.image = None
            return None, 0, 0
        try:
            img = Image.open(full_path)
        except Exception:
            label_widget.config(image="", text="⚠ خطا در بازکردن تصویر",
                                compound="center",
                                font=("Estedad", self._sf(14)),
                                foreground=COLOR_MUTED)
            label_widget.image = None
            return None, 0, 0

        margin = self._sp(16)
        avail_w = max(box_w - margin, 100)
        avail_h = max(box_h - margin, 80)

        img_ratio = img.width / img.height
        box_ratio = avail_w / avail_h
        if img_ratio > box_ratio:
            new_w = avail_w
            new_h = int(avail_w / img_ratio)
        else:
            new_h = avail_h
            new_w = int(avail_h * img_ratio)
        new_w = max(new_w, 1)
        new_h = max(new_h, 1)

        img = img.resize((new_w, new_h), Image.LANCZOS)
        photo = ImageTk.PhotoImage(img)
        label_widget.config(image=photo, text="")
        label_widget.image = photo
        return photo, new_w, new_h

    def _set_thumbnail(self, label_widget, full_path):
        if not full_path:
            label_widget.config(image="", text="—", compound="center",
                                cursor="arrow", width=12, height=4)
            label_widget.image = None
            return
        try:
            img = Image.open(full_path)
            img.thumbnail(self.thumb_size)
            photo = ImageTk.PhotoImage(img)
            label_widget.config(image=photo, text="", cursor="hand2",
                                width=photo.width(), height=photo.height())
            label_widget.image = photo
        except Exception:
            label_widget.config(image="", text="✕", compound="center",
                                cursor="arrow")
            label_widget.image = None

    def _update_link_thumbnails(self, rec):
        self.current_color_path = self._resolve_image_path(rec.color_image_path)
        self.current_gray_path = self._resolve_image_path(rec.gray_image_path)
        self._set_thumbnail(self.color_thumb_label, self.current_color_path)
        self._set_thumbnail(self.gray_thumb_label, self.current_gray_path)

    # ---------------------------------------------------------- Display
    def _show_current(self):
        if not self.records:
            return

        rec = self.records[self.current_index]
        total = len(self.records)
        self.progress_label.config(
            text=f"رکورد {self.current_index + 1} از {total}   "
                 f"(ردیف اکسل: {rec.row_num})"
        )

        mode = self.mode_var.get()
        if mode == MODE_PLATE:
            self.status_var.set(rec.status)
            subtype = rec.wrong_subtype or WRONG_SUBTYPE_UNREADABLE
            self.wrong_subtype_var.set(subtype)
            self.noplate_verdict_var.set(rec.noplate_verdict or DEFAULT_STATUS)
            self.correct_subtype_var.set(rec.correct_subtype or "")
            self.duplicate_ref_var.set(rec.duplicate_ref or "")
            if (rec.status == WRONG_STATUS
                    and subtype == WRONG_SUBTYPE_MISREAD):
                self._rebuild_wrong_char_labels(rec)
            else:
                self._clear_wrong_char_labels()
            self._refresh_status_detail_frames()

            photo, w, h = self._render_image_into(
                self.image_label, rec.image_path, self.plate_img_frame
            )
            self.photo_image = photo
            self._last_plate_img_w = w
            self.image_label.update_idletasks()
            self._last_plate_img_h = self.image_label.winfo_height()
            visual_h = self.plate_visual_frame.winfo_height()
            if visual_h > 50:
                self.plate_font_size = self._compute_plate_font_size(visual_h)
            self._plate_text_cache_key = None  # force re-layout on record change
            self._update_plate_text(rec)
        elif mode == MODE_TYPE:
            self.type_status_var.set(rec.type_status)
            photo, w, h = self._render_image_into(
                self.type_image_label, rec.color_image_path, self.type_img_frame
            )
            self.type_photo_image = photo
            self.vehicle_type_label.config(
                text=str(rec.vehicle_type) if rec.vehicle_type else "—"
            )
        elif mode == MODE_IMAGE_ANALYSIS:
            if rec.image_status:
                main, sub = split_image_state(rec.image_status)
            else:
                main, sub = "", None
            self.image_main_var.set(main)
            self._rebuild_image_sub_radios()
            self.image_sub_var.set(sub or "")
            photo, w, h = self._render_image_into(
                self.image_analysis_image_label, rec.color_image_path,
                self.image_analysis_img_frame
            )
            self.image_analysis_photo_image = photo
        else:
            has_missed = rec.missed_count > 0
            self.missed_check_var.set(has_missed)
            self.missed_count_var.set(rec.missed_count if has_missed else 1)
            try:
                if has_missed:
                    self.missed_count_spin.config(state="normal")
                else:
                    self.missed_count_spin.config(state="disabled")
            except tk.TclError:
                pass

            if rec.time:
                time_str = str(rec.time).strip()
                if ' ' in time_str:
                    parts = time_str.split()
                    time_part = parts[-1] if len(parts) > 1 else time_str
                else:
                    time_part = time_str
                self.missed_time_label.config(text=time_part)
            else:
                self.missed_time_label.config(text="—")
            photo, w, h = self._render_image_into(
                self.missed_image_label, rec.color_image_path,
                self.missed_img_frame
            )
            self.missed_photo_image = photo

        self._load_description(rec)
        self._update_link_thumbnails(rec)
        self._refresh_summary()
        self._update_span_label()

        self.back_btn.config(state=(tk.NORMAL if self.current_index > 0
                                    else tk.DISABLED))
        self.next_btn.config(state=(tk.NORMAL
                                    if self.current_index < total - 1
                                    else tk.DISABLED))
        if hasattr(self, 'go_entry'):
            self.go_entry.delete(0, tk.END)
            self.go_entry.insert(0, str(self.current_index + 1))

    # ------------------------- Segment colors by status -----------------
    def _segment_colors_for_status(self, rec):
        status = rec.status if rec else DEFAULT_STATUS
        if status == WRONG_STATUS:
            return "#FFC7CE", "#9C0006"
        if status == DUPLICATE_STATUS:
            return "#BDD7EE", "#1F4E79"
        if status == CORRUPTED_STATUS:
            return "#FFEB9C", "#9C6500"
        if status == NO_PLATE_STATUS:
            return "#D9D9D9", "#595959"
        if status == AI_APPROVED_STATUS:
            return "#C8E6C9", "#1B5E20"
        return COLOR_CARD, COLOR_TEXT

    def _recolor_plate_segments(self):
        if not self.records or self.mode_var.get() != MODE_PLATE:
            return
        rec = self.records[self.current_index]
        bg, fg = self._segment_colors_for_status(rec)
        for lbl in self.plate_box_labels:
            try:
                lbl.configure(background=bg, foreground=fg)
            except tk.TclError:
                pass

    def _measure_font_size(self, text, max_w):
        """Return the largest font size <= plate_font_size that fits *text*
        inside *max_w* pixels (including a small horizontal padding)."""
        padding = self._sp(14)
        min_size = self._sf(8)
        base_size = self.plate_font_size
        if base_size <= min_size:
            return min_size
        size = base_size
        while size > min_size:
            try:
                f = tkfont.Font(family=self.plate_font_family,
                                size=size, weight="bold")
            except tk.TclError:
                return size
            if f.measure(text) + padding <= max_w:
                return size
            size -= 1
        return min_size

    def _update_plate_text(self, rec, force=False):
        """
        Draw the plate as four segments laid out from RIGHT to LEFT.

        Stability notes
        ---------------
        * ``plate_frame`` is a *placed* child of ``plate_strip_wrap`` —
          it never influences the parent's size, so the image frame
          above it never re-flows.  This breaks the feedback loop that
          caused the "trembling".
        * ``plate_strip_wrap`` has ``pack_propagate(False)`` so its
          fixed height is never changed by its children.
        * A layout cache short-circuits redundant redraws when nothing
          relevant has changed (image size, segments, status).
        """
        segments = split_plate_segments(rec.plate)
        img_w = self._last_plate_img_w or 0
        img_h = self.image_label.winfo_height()

        if img_w < self._sp(40) or img_h < self._sp(20):
            # Not enough info yet — abort without clobbering existing
            # segments (avoids flicker during the initial render).
            return

        seg_bg, seg_fg = self._segment_colors_for_status(rec)

        # Cache key: only redraw when something actually changed.
        # Note: img_w/img_h are rounded to 4-pixel buckets so tiny
        # sub-pixel differences during resize don't cause re-layout.
        cache_key = (
            tuple(segments),
            img_w // 4,
            img_h // 4,
            seg_bg, seg_fg,
            self.plate_font_size,
        )
        if not force and cache_key == self._plate_text_cache_key:
            return
        self._plate_text_cache_key = cache_key

        # The strip is placed inside the wrapper, centered horizontally,
        # exactly the pixel size of the rendered image.
        try:
            self.plate_frame.place(
                in_=self.plate_strip_wrap,
                relx=0.5, rely=0.5, anchor="center",
                width=img_w, height=img_h,
            )
        except tk.TclError:
            return

        # Destroy previous segment labels.
        for lbl in self.plate_box_labels:
            try:
                lbl.destroy()
            except tk.TclError:
                pass
        self.plate_box_labels = []

        regular_pady = self._sp(2)

        if not segments or (len(segments) == 1 and not segments[0]):
            # ---- [بدون پلاک] ----
            no_plate_font_size = max(
                self._sf(10),
                min(self._sf(40), int(img_h * 0.30))
            )
            lbl = tk.Label(
                self.plate_frame, text="[بدون پلاک]",
                font=(self.plate_font_family, no_plate_font_size, "bold"),
                relief="solid", borderwidth=2,
                background="#EDEFF2", foreground=COLOR_MUTED,
                padx=self._sp(10), pady=regular_pady,
            )
            lbl.place(relx=0.5, rely=0.5, anchor="center")
            self.plate_box_labels.append(lbl)
            return

        if len(segments) == 1:
            # ---- Fallback single string; shrink font if needed ----
            size = self._measure_font_size(segments[0], img_w - self._sp(10))
            lbl = tk.Label(
                self.plate_frame, text=segments[0],
                font=(self.plate_font_family, size, "bold"),
                relief="solid", borderwidth=2,
                background=seg_bg, foreground=seg_fg,
                pady=regular_pady,
            )
            lbl.place(x=0, y=0, width=img_w, height=img_h)
            self.plate_box_labels.append(lbl)
            return

        # ---- Structured segments (right-to-left) --------------------
        n = len(segments)

        # 1) Baseline widths from the configured fractions.
        base_widths = []
        for i in range(n):
            if i < len(PLATE_SEGMENT_WIDTHS):
                base_widths.append(PLATE_SEGMENT_WIDTHS[i] * img_w)
            else:
                base_widths.append(0.10 * img_w)

        # 2) Minimum widths that would fit the content at base font.
        try:
            base_font = tkfont.Font(family=self.plate_font_family,
                                    size=self.plate_font_size,
                                    weight="bold")
        except tk.TclError:
            base_font = None
        pad = self._sp(14)

        min_widths = []
        for seg in segments:
            if base_font is not None:
                min_widths.append(base_font.measure(seg) + pad)
            else:
                min_widths.append(len(seg) * self.plate_font_size + pad)

        # 3) Try to expand each segment to fit its content, as long as
        #    the total fits within the image width.
        required = [max(b, m) for b, m in zip(base_widths, min_widths)]
        if sum(required) <= img_w:
            final_widths = required
        else:
            # 4) Not enough room — use baseline widths and shrink the
            #    font per-segment until the content fits.
            final_widths = list(base_widths)

        # Layout from the RIGHT edge to the LEFT.  Any leftover space
        # accumulates at the left as padding.
        x_right = img_w
        for i, seg in enumerate(segments):
            w = final_widths[i]
            if x_right - w < 0:
                w = x_right
            x_left = x_right - w
            if w <= 0:
                continue

            # Per-segment font size: shrink until content fits.
            size = self._measure_font_size(seg, w)
            lbl = tk.Label(
                self.plate_frame, text=seg,
                font=(self.plate_font_family, size, "bold"),
                relief="solid", borderwidth=2,
                background=seg_bg, foreground=seg_fg,
                pady=regular_pady,
            )
            lbl.place(x=int(x_left), y=0,
                      width=int(w), height=img_h)
            self.plate_box_labels.append(lbl)
            x_right = x_left

    # ------------------------------------------------------ Persian text box
    # Tk text widgets have no paragraph base-direction option.  Windows
    # shapes and orders RTL text correctly, but a line that *starts* with
    # digits or punctuation is laid out left-to-right as a whole (the
    # leading number jumps to the far side) and reads as if it were
    # reversed.  A leading RIGHT-TO-LEFT MARK forces an RTL paragraph; the
    # mark is invisible and is stripped again before the text is stored.
    RTL_MARK = "\u200f"

    def _load_description(self, rec):
        self.desc_text.delete("1.0", tk.END)
        text = str(rec.description or "")
        self.desc_text.insert("1.0", self.RTL_MARK + text)
        self.desc_text.tag_add("rtl", "1.0", tk.END)

    def _save_current_description(self):
        if not self.records:
            return
        text = self.desc_text.get("1.0", tk.END)
        if text.endswith("\n"):
            text = text[:-1]
        if text.startswith(self.RTL_MARK):
            text = text[len(self.RTL_MARK):]
        self.records[self.current_index].description = text

    def _plate_display_indices(self, plate):
        plate = str(plate or "")
        if not plate:
            return []

        parts = plate.split()
        if len(parts) == 2:
            region, main = parts
            region_start = plate.find(region)
            if region_start < 0:
                region_start = 0
            main_start = plate.find(main, region_start + len(region))
            if main_start < 0:
                main_start = region_start + len(region)

            m = re.match(r'^(\d+)(\D+)(\d+)$', main)
            if m:
                fd_len = len(m.group(1))
                letter_len = len(m.group(2))
                ld_len = len(m.group(3))
                fd_start = main_start
                letter_start = fd_start + fd_len
                ld_start = letter_start + letter_len

                idx = []
                idx.extend(range(ld_start, ld_start + ld_len))
                idx.extend(range(letter_start, letter_start + letter_len))
                idx.extend(range(fd_start, fd_start + fd_len))
                idx.extend(range(region_start, region_start + len(region)))
                return idx
            else:
                idx = []
                idx.extend(range(region_start, region_start + len(region)))
                idx.extend(range(main_start, main_start + len(main)))
                return idx
        else:
            return [i for i, ch in enumerate(plate) if not ch.isspace()]

    # ---------------------------------------------------------- Wrong-char UI
    def _clear_wrong_char_labels(self):
        for lbl in self.wrong_char_labels:
            try:
                lbl.destroy()
            except tk.TclError:
                pass
        self.wrong_char_labels = []
        if self.wrong_char_input_row is not None:
            try:
                if self.wrong_char_input_row.winfo_ismapped():
                    self.wrong_char_input_row.pack_forget()
            except tk.TclError:
                pass

    def _rebuild_wrong_char_labels(self, rec):
        if self.wrong_char_labels_row is None:
            return
        for lbl in self.wrong_char_labels:
            lbl.destroy()
        self.wrong_char_labels = []

        plate = str(rec.plate or "")
        indices = self._plate_display_indices(plate)
        if not indices:
            return

        for raw_idx in indices:
            if raw_idx < 0 or raw_idx >= len(plate):
                continue
            ch = plate[raw_idx]
            lbl = tk.Label(
                self.wrong_char_labels_row, text=ch,
                font=("Estedad", self._sf(14), "bold"),
                relief="solid", borderwidth=1,
                background=COLOR_CARD, foreground=COLOR_TEXT,
                padx=self._sp(6), pady=self._sp(2), cursor="hand2"
            )
            lbl.pack(side=tk.LEFT, padx=self._sp(1))
            lbl.bind("<Button-1>",
                     lambda e, i=raw_idx: self._on_wrong_char_clicked(i))
            lbl._plate_char_index = raw_idx
            self.wrong_char_labels.append(lbl)

        self._highlight_wrong_char()

        if self.wrong_correct_entry is not None:
            existing = ""
            if rec.wrong_char_index is not None:
                for c in rec.wrong_char_corrections:
                    if c.get("index") == rec.wrong_char_index:
                        existing = c.get("correct", "")
                        break
            self.wrong_correct_entry.delete(0, tk.END)
            if existing:
                self.wrong_correct_entry.insert(0, existing)

    def _highlight_wrong_char(self):
        if not self.records:
            return
        rec = self.records[self.current_index]
        corrected_set = {
            c.get("index") for c in rec.wrong_char_corrections
            if isinstance(c.get("index"), int)
        }
        selected = rec.wrong_char_index

        for lbl in self.wrong_char_labels:
            lbl_idx = getattr(lbl, "_plate_char_index", None)
            if selected is not None and lbl_idx == selected:
                lbl.config(background=CHAR_SELECTED_BG,
                           foreground=CHAR_SELECTED_FG,
                           relief="solid", borderwidth=2)
            elif lbl_idx in corrected_set:
                lbl.config(background=CHAR_CORRECTED_BG,
                           foreground=CHAR_CORRECTED_FG,
                           relief="solid", borderwidth=2)
            else:
                lbl.config(background=COLOR_CARD, foreground=COLOR_TEXT,
                           relief="solid", borderwidth=1)

    def _on_wrong_char_clicked(self, idx):
        if not self.records:
            return
        rec = self.records[self.current_index]
        rec.wrong_char_index = idx
        self._highlight_wrong_char()
        if not self.wrong_char_input_row.winfo_ismapped():
            self.wrong_char_input_row.pack(side=tk.TOP, fill=tk.X,
                                           pady=(self._sp(4), 0))
        if self.wrong_correct_entry is not None:
            existing = ""
            for c in rec.wrong_char_corrections:
                if c.get("index") == idx:
                    existing = c.get("correct", "")
                    break
            self.wrong_correct_entry.delete(0, tk.END)
            if existing:
                self.wrong_correct_entry.insert(0, existing)
            self.wrong_correct_entry.focus_set()

    def _save_corrected_char(self):
        if not self.records:
            return
        rec = self.records[self.current_index]
        if self.status_var.get() != WRONG_STATUS:
            return
        if self.wrong_subtype_var.get() != WRONG_SUBTYPE_MISREAD:
            return
        if self.wrong_correct_entry is None:
            return
        if rec.wrong_char_index is None:
            return

        text = self.wrong_correct_entry.get().strip()

        rec.wrong_char_corrections = [
            c for c in rec.wrong_char_corrections
            if c.get("index") != rec.wrong_char_index
        ]
        if text:
            rec.wrong_char_corrections.append({
                "index": rec.wrong_char_index,
                "correct": text,
            })
        self.mode_touched[MODE_PLATE] = True
        rec.reviewed = True
        self._highlight_wrong_char()
        self._update_span_label()

    # ---------------------------------------------------------- Sub-status display
    def _refresh_status_detail_frames(self):
        if not hasattr(self, "wrong_detail_frame"):
            return

        status = self.status_var.get()

        if status == DEFAULT_STATUS:
            if not self.correct_detail_frame.winfo_ismapped():
                self.correct_detail_frame.pack(side=tk.TOP, fill=tk.X)
        else:
            if self.correct_detail_frame.winfo_ismapped():
                self.correct_detail_frame.pack_forget()

        if status == WRONG_STATUS:
            if not self.wrong_detail_frame.winfo_ismapped():
                self.wrong_detail_frame.pack(side=tk.TOP, fill=tk.X)

            if self.wrong_subtype_var.get() == WRONG_SUBTYPE_MISREAD:
                if not self.wrong_char_select_frame.winfo_ismapped():
                    self.wrong_char_select_frame.pack(side=tk.TOP, fill=tk.X,
                                                      pady=(self._sp(4), 0))
                if self.records:
                    self._rebuild_wrong_char_labels(
                        self.records[self.current_index])
                if (self.records and
                        self.records[self.current_index].wrong_char_index
                        is not None):
                    if not self.wrong_char_input_row.winfo_ismapped():
                        self.wrong_char_input_row.pack(
                            side=tk.TOP, fill=tk.X, pady=(self._sp(4), 0))
                else:
                    if self.wrong_char_input_row.winfo_ismapped():
                        self.wrong_char_input_row.pack_forget()
            else:
                if self.wrong_char_select_frame.winfo_ismapped():
                    self.wrong_char_select_frame.pack_forget()
                if self.wrong_char_input_row.winfo_ismapped():
                    self.wrong_char_input_row.pack_forget()
                self._clear_wrong_char_labels()
        else:
            if self.wrong_detail_frame.winfo_ismapped():
                self.wrong_detail_frame.pack_forget()
            if self.wrong_char_select_frame.winfo_ismapped():
                self.wrong_char_select_frame.pack_forget()
            if self.wrong_char_input_row.winfo_ismapped():
                self.wrong_char_input_row.pack_forget()
            self._clear_wrong_char_labels()

        if status == DUPLICATE_STATUS:
            if not self.duplicate_detail_frame.winfo_ismapped():
                self.duplicate_detail_frame.pack(side=tk.TOP, fill=tk.X)
        else:
            if self.duplicate_detail_frame.winfo_ismapped():
                self.duplicate_detail_frame.pack_forget()

        if status == NO_PLATE_STATUS:
            if not self.noplate_detail_frame.winfo_ismapped():
                self.noplate_detail_frame.pack(side=tk.TOP, fill=tk.X)
        else:
            if self.noplate_detail_frame.winfo_ismapped():
                self.noplate_detail_frame.pack_forget()

    def _on_correct_subtype_change(self):
        if self.records:
            rec = self.records[self.current_index]
            val = self.correct_subtype_var.get() or ""
            rec.correct_subtype = val if val else None
            rec.reviewed = True
            self.mode_touched[MODE_PLATE] = True
        self._recolor_plate_segments()
        self._refresh_summary()
        self._update_span_label()

    def _on_wrong_subtype_change(self):
        if self.records:
            rec = self.records[self.current_index]
            rec.wrong_subtype = self.wrong_subtype_var.get()
            rec.reviewed = True
            if rec.wrong_subtype != WRONG_SUBTYPE_MISREAD:
                rec.wrong_char_correct = ""
                rec.wrong_char_ocr = ""
                rec.wrong_char_index = None
                rec.wrong_char_corrections = []
                if self.wrong_correct_entry is not None:
                    self.wrong_correct_entry.delete(0, tk.END)
            self.mode_touched[MODE_PLATE] = True
        self._recolor_plate_segments()
        self._refresh_status_detail_frames()
        self._update_span_label()

    def _on_duplicate_ref_change(self):
        if not self.records:
            return
        rec = self.records[self.current_index]
        rec.duplicate_ref = (self.duplicate_ref_var.get() or "").strip()
        rec.reviewed = True
        self.mode_touched[MODE_PLATE] = True
        self._update_span_label()

    def _on_noplate_verdict_change(self):
        if self.records:
            rec = self.records[self.current_index]
            rec.noplate_verdict = self.noplate_verdict_var.get()
            rec.reviewed = True
            self.mode_touched[MODE_PLATE] = True
            self._refresh_summary()
            self._update_span_label()

    # ---------------------------------------------------------- Responsive redraw
    def _on_plate_img_frame_resize(self, event):
        if self._plate_resize_job:
            self.root.after_cancel(self._plate_resize_job)
        self._plate_resize_job = self.root.after(120, self._redraw_plate_image)

    def _on_type_img_frame_resize(self, event):
        if self._type_resize_job:
            self.root.after_cancel(self._type_resize_job)
        self._type_resize_job = self.root.after(80, self._redraw_type_image)

    def _on_missed_img_frame_resize(self, event):
        if self._missed_resize_job:
            self.root.after_cancel(self._missed_resize_job)
        self._missed_resize_job = self.root.after(80, self._redraw_missed_image)

    def _on_image_analysis_img_frame_resize(self, event):
        if self._image_analysis_resize_job:
            self.root.after_cancel(self._image_analysis_resize_job)
        self._image_analysis_resize_job = self.root.after(
            80, self._redraw_image_analysis_image)

    def _redraw_plate_image(self):
        if not self.records or self.mode_var.get() != MODE_PLATE:
            return
        frame = self.plate_img_frame
        frame.update_idletasks()
        size_key = (frame.winfo_width(), frame.winfo_height())
        if size_key == self._last_plate_frame_size:
            return
        self._last_plate_frame_size = size_key
        rec = self.records[self.current_index]
        photo, w, h = self._render_image_into(self.image_label,
                                              rec.image_path, frame)
        self.photo_image = photo
        self._last_plate_img_w = w
        self.image_label.update_idletasks()
        self._last_plate_img_h = self.image_label.winfo_height()
        visual_h = self.plate_visual_frame.winfo_height()
        if visual_h > 50:
            self.plate_font_size = self._compute_plate_font_size(visual_h)
        self._update_plate_text(rec)

    def _redraw_type_image(self):
        if not self.records or self.mode_var.get() != MODE_TYPE:
            return
        frame = self.type_img_frame
        frame.update_idletasks()
        size_key = (frame.winfo_width(), frame.winfo_height())
        if size_key == self._last_type_frame_size:
            return
        self._last_type_frame_size = size_key
        rec = self.records[self.current_index]
        photo, w, h = self._render_image_into(self.type_image_label,
                                              rec.color_image_path, frame)
        self.type_photo_image = photo

    def _redraw_missed_image(self):
        if not self.records or self.mode_var.get() != MODE_MISSED:
            return
        frame = self.missed_img_frame
        frame.update_idletasks()
        size_key = (frame.winfo_width(), frame.winfo_height())
        if size_key == self._last_missed_frame_size:
            return
        self._last_missed_frame_size = size_key
        rec = self.records[self.current_index]
        photo, w, h = self._render_image_into(self.missed_image_label,
                                              rec.color_image_path, frame)
        self.missed_photo_image = photo

    def _redraw_image_analysis_image(self):
        if not self.records or self.mode_var.get() != MODE_IMAGE_ANALYSIS:
            return
        frame = self.image_analysis_img_frame
        frame.update_idletasks()
        size_key = (frame.winfo_width(), frame.winfo_height())
        if size_key == self._last_image_analysis_frame_size:
            return
        self._last_image_analysis_frame_size = size_key
        rec = self.records[self.current_index]
        photo, w, h = self._render_image_into(self.image_analysis_image_label,
                                              rec.color_image_path, frame)
        self.image_analysis_photo_image = photo

    # ---------------------------------------------------------- Status handling
    def _on_plate_status_change(self):
        if not self.records:
            self._refresh_status_detail_frames()
            return

        rec = self.records[self.current_index]
        rec.status = self.status_var.get()
        rec.reviewed = True
        self.mode_touched[MODE_PLATE] = True

        if rec.status == WRONG_STATUS:
            if not rec.wrong_subtype:
                rec.wrong_subtype = WRONG_SUBTYPE_UNREADABLE
            self.wrong_subtype_var.set(rec.wrong_subtype)
        else:
            rec.wrong_subtype = None
            rec.wrong_char_correct = ""
            rec.wrong_char_ocr = ""
            rec.wrong_char_index = None
            rec.wrong_char_corrections = []

        if rec.status == NO_PLATE_STATUS:
            if not rec.noplate_verdict:
                rec.noplate_verdict = DEFAULT_STATUS
            self.noplate_verdict_var.set(rec.noplate_verdict)

        if rec.status == DUPLICATE_STATUS:
            self.duplicate_ref_var.set(rec.duplicate_ref or "")

        if rec.status == DEFAULT_STATUS:
            self.correct_subtype_var.set(rec.correct_subtype or "")
        else:
            rec.correct_subtype = None
            self.correct_subtype_var.set("")

        self._recolor_plate_segments()
        self._refresh_status_detail_frames()
        self._refresh_summary()
        self._update_span_label()

    def _on_type_status_change(self):
        if self.records:
            rec = self.records[self.current_index]
            rec.type_status = self.type_status_var.get()
            rec.reviewed = True
            self.mode_touched[MODE_TYPE] = True
            self._refresh_summary()
            self._update_span_label()

    def _on_image_main_change(self):
        self._rebuild_image_sub_radios()
        self._commit_image_state()

    def _on_image_sub_change(self):
        self._commit_image_state()

    def _commit_image_state(self):
        if not self.records:
            return
        main = self.image_main_var.get()
        sub = self.image_sub_var.get() or None
        state = compose_image_state(main, sub)
        rec = self.records[self.current_index]
        rec.image_status = state
        rec.image_sub_status = sub
        rec.reviewed = True
        self.mode_touched[MODE_IMAGE_ANALYSIS] = True
        self._refresh_summary()
        self._update_span_label()

    def _on_missed_check_change(self):
        if not self.records:
            return
        rec = self.records[self.current_index]
        if self.missed_check_var.get():
            try:
                count = int(self.missed_count_var.get())
            except (tk.TclError, ValueError):
                count = 1
            if count < 1:
                count = 1
            self.missed_count_var.set(count)
            try:
                self.missed_count_spin.config(state="normal")
            except tk.TclError:
                pass
            rec.missed_count = count
        else:
            rec.missed_count = 0
            try:
                self.missed_count_spin.config(state="disabled")
            except tk.TclError:
                pass
        rec.reviewed = True
        self.mode_touched[MODE_MISSED] = True
        self._refresh_summary()
        self._update_span_label()

    def _on_missed_count_change(self):
        if not self.records:
            return
        rec = self.records[self.current_index]
        if not self.missed_check_var.get():
            return
        try:
            count = int(self.missed_count_var.get())
        except (tk.TclError, ValueError):
            return
        if count < 1:
            count = 1
        rec.missed_count = count
        rec.reviewed = True
        self.mode_touched[MODE_MISSED] = True
        self._refresh_summary()
        self._update_span_label()

    def _set_plate_status(self, value):
        self.status_var.set(value)
        self._on_plate_status_change()

    def _set_type_status(self, value):
        self.type_status_var.set(value)
        self._on_type_status_change()

    # ---------------------------------------------------------- Live summary
    def _build_summary_labels(self):
        for child in self.summary_frame.winfo_children():
            child.destroy()
        self.summary_value_labels = {}

        mode = self.mode_var.get()
        if mode == MODE_PLATE:
            options = STATUS_OPTIONS
        elif mode == MODE_TYPE:
            options = TYPE_STATUS_OPTIONS
        elif mode == MODE_IMAGE_ANALYSIS:
            options = IMAGE_STATE_OPTIONS
        else:
            options = []

        tk.Label(self.summary_frame, text="خلاصه",
                 font=("Estedad", self._sf(10)),
                 background=COLOR_BG, foreground=COLOR_TEXT).pack(
            side=tk.RIGHT, padx=(self._sp(10), 0))

        for opt in options:
            badge_bg, badge_fg = SUMMARY_BADGE_COLORS.get(
                opt, ("#E7E9EC", COLOR_TEXT))
            wrap = tk.Frame(self.summary_frame, background=badge_bg,
                            highlightbackground=badge_bg, highlightthickness=1)
            wrap.pack(side=tk.RIGHT, padx=self._sp(6))

            lbl = tk.Label(wrap, text=opt,
                           font=("Estedad", self._sf(9)),
                           background=badge_bg, foreground=badge_fg)
            lbl.pack(side=tk.RIGHT, padx=(self._sp(2), self._sp(10)),
                     pady=self._sp(4))

            val_lbl = tk.Label(wrap, text="0 (0%)",
                               font=("Estedad", self._sf(10)),
                               background=badge_bg, foreground=badge_fg)
            val_lbl.pack(side=tk.RIGHT, padx=(self._sp(10), self._sp(2)),
                         pady=self._sp(4))
            self.summary_value_labels[opt] = val_lbl

        if mode == MODE_MISSED:
            badge_bg, badge_fg = SUMMARY_BADGE_COLORS.get(
                "میسد", ("#E7E9EC", COLOR_TEXT))
            wrap = tk.Frame(self.summary_frame, background=badge_bg,
                            highlightbackground=badge_bg, highlightthickness=1)
            wrap.pack(side=tk.RIGHT, padx=self._sp(6))
            lbl = tk.Label(wrap, text="کل میسدها:",
                           font=("Estedad", self._sf(9)),
                           background=badge_bg, foreground=badge_fg)
            lbl.pack(side=tk.RIGHT, padx=(self._sp(2), self._sp(10)),
                     pady=self._sp(4))
            self.missed_count_label = tk.Label(
                wrap, text="0 (0%)",
                font=("Estedad", self._sf(10)),
                background=badge_bg, foreground=badge_fg
            )
            self.missed_count_label.pack(side=tk.RIGHT,
                                         padx=(self._sp(10), self._sp(2)),
                                         pady=self._sp(4))
        else:
            self.missed_count_label = None

        self._refresh_summary()

    def _refresh_summary(self):
        mode = self.mode_var.get()
        span_records = self._records_in_span()
        total = len(span_records)

        if mode == MODE_MISSED and self.missed_count_label is not None:
            missed = sum(rec.missed_count for rec in span_records)
            transmissions = total + missed
            pct = (missed / transmissions * 100.0) if transmissions else 0.0
            self.missed_count_label.config(text=f"{missed} ({pct:.0f}%)")

        if not self.summary_value_labels:
            return

        if mode == MODE_PLATE:
            attr = "status"
        elif mode == MODE_TYPE:
            attr = "type_status"
        elif mode == MODE_IMAGE_ANALYSIS:
            attr = "image_status"
        else:
            return

        counts = {}
        for rec in span_records:
            val = getattr(rec, attr)
            if mode == MODE_IMAGE_ANALYSIS:
                display_val = val if val else IMAGE_STATE_UNSELECTED
            else:
                display_val = val
            counts[display_val] = counts.get(display_val, 0) + 1

        for opt, lbl in self.summary_value_labels.items():
            c = counts.get(opt, 0)
            pct = (c / total * 100.0) if total else 0.0
            lbl.config(text=f"{c} ({pct:.0f}%)")

    # ---------------------------------------------------------- Navigation
    def _go_next(self):
        if not self.records:
            return
        if self.current_index < len(self.records) - 1:
            self._save_current_description()
            self.current_index += 1
            self._show_current()

    def _go_back(self):
        if not self.records:
            return
        if self.current_index > 0:
            self._save_current_description()
            self.current_index -= 1
            self._show_current()

    def _go_to_record(self):
        if not self.records:
            return
        try:
            idx = int(self.go_entry.get()) - 1
        except ValueError:
            messagebox.showwarning("خطا", "لطفاً یک عدد معتبر وارد کنید.")
            return
        if idx < 0 or idx >= len(self.records):
            messagebox.showwarning(
                "خطا",
                f"شماره رکورد باید بین 1 و {len(self.records)} باشد."
            )
            return
        self._save_current_description()
        self.current_index = idx
        self._show_current()

    @staticmethod
    def _normalize_search_text(text):
        """Normalize Persian/Arabic text so search works regardless of
        digit/letter variants used by the user."""
        text = str(text or "")
        digit_map = str.maketrans(
            _PERSIAN_DIGITS + _ARABIC_DIGITS,
            "0123456789" * 2,
        )
        text = text.translate(digit_map)
        text = (text.replace("ك", "ک").replace("ي", "ی")
                .replace("ى", "ی").replace("ة", "ه"))
        text = text.replace(" ", "").replace("\u200c", "").replace("\u200f", "")
        return text.lower()

    def _search_plate(self):
        if not self.records:
            return
        query = self.search_entry.get().strip()
        if not query:
            messagebox.showinfo("جستجو",
                                "لطفاً بخشی از شماره پلاک را وارد کنید.")
            return

        query_norm = self._normalize_search_text(query)

        n = len(self.records)
        for offset in range(n):
            idx = (self.current_index + offset) % n
            plate = (self.records[idx].plate or "")
            plate_norm = self._normalize_search_text(plate)
            if query_norm in plate_norm:
                self._save_current_description()
                self.current_index = idx
                self._show_current()
                return

        messagebox.showinfo("جستجو", f"پلاکی شامل «{query}» یافت نشد.")

    # ---------------------------------------------------------- Statistics
    def _compute_plate_stats(self):
        total = 0
        correct = 0
        wrong = 0
        duplicate = 0
        wrong_unreadable = 0
        wrong_misread = 0
        wrong_other = 0
        noplate_correct = 0
        noplate_wrong = 0
        corrupted = 0
        ai_approved = 0

        for rec in self._records_in_span_for_mode(MODE_PLATE):
            if rec.status == CORRUPTED_STATUS:
                corrupted += 1
                continue
            total += 1
            if rec.status == AI_APPROVED_STATUS:
                correct += 1
                ai_approved += 1
            elif rec.status == DEFAULT_STATUS:
                correct += 1
            elif rec.status == NO_PLATE_STATUS:
                if rec.noplate_verdict == WRONG_STATUS:
                    wrong += 1
                    noplate_wrong += 1
                else:
                    correct += 1
                    noplate_correct += 1
            elif rec.status == DUPLICATE_STATUS:
                duplicate += 1
            elif rec.status == WRONG_STATUS:
                wrong += 1
                if rec.wrong_subtype == WRONG_SUBTYPE_MISREAD:
                    wrong_misread += 1
                elif rec.wrong_subtype == WRONG_SUBTYPE_OTHER:
                    wrong_other += 1
                else:
                    wrong_unreadable += 1

        return {
            "total": total, "correct": correct, "wrong": wrong,
            "duplicate": duplicate,
            "wrong_unreadable": wrong_unreadable,
            "wrong_misread": wrong_misread,
            "wrong_other": wrong_other,
            "noplate_correct": noplate_correct,
            "noplate_wrong": noplate_wrong,
            "corrupted": corrupted,
            "ai_approved": ai_approved,
        }

    def _compute_type_status_counts(self):
        counts = {status: 0 for status in TYPE_STATUS_OPTIONS}
        for rec in self._records_in_span_for_mode(MODE_TYPE):
            counts[rec.type_status] = counts.get(rec.type_status, 0) + 1
        return counts

    def _compute_image_status_counts(self):
        counts = {status: 0 for status in IMAGE_STATE_OPTIONS}
        for rec in self._records_in_span_for_mode(MODE_IMAGE_ANALYSIS):
            val = rec.image_status if rec.image_status else IMAGE_STATE_UNSELECTED
            counts[val] = counts.get(val, 0) + 1
        return counts

    def _compute_missed_stats(self):
        span_records = self._records_in_span_for_mode(MODE_MISSED)
        span_size = len(span_records)
        missed_sum = sum(rec.missed_count for rec in span_records)
        total_transmissions = span_size + missed_sum
        pct = (missed_sum / total_transmissions) if total_transmissions else 0
        return {
            "span_size": span_size,
            "missed_sum": missed_sum,
            "total_transmissions": total_transmissions,
            "pct": pct,
        }

    def _compute_missed_stats_from_file(self, path):
        """Compute missed-test stats from a separate Excel workbook.

        Reads the missed-test columns (تعداد میسد / وضعیت میسد) from its
        data sheet; falls back to the numeric values of the «خلاصه تست میسد»
        summary sheet if the workbook has no raw data columns.
        """
        if not path or not os.path.isfile(path):
            raise ValueError("فایل تست میسد یافت نشد.")
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        try:
            candidates = []
            for ws in wb.worksheets:
                try:
                    first = next(ws.iter_rows(min_row=1, max_row=1,
                                              values_only=True), ())
                except Exception:
                    continue
                headers = {}
                for ci, val in enumerate(first, start=1):
                    if val is not None and str(val).strip():
                        headers[str(val).strip()] = ci
                if (MISSED_COUNT_COLUMN in headers
                        or "وضعیت میسد" in headers):
                    has_rows = ("پلاک" in headers or "ردیف" in headers)
                    candidates.append((has_rows, ws, headers))
            data_sheet = None
            header_map = {}
            for has_rows, ws, headers in candidates:
                if has_rows:
                    data_sheet, header_map = ws, headers
                    break
            if data_sheet is None and candidates:
                data_sheet, header_map = candidates[0][1], candidates[0][2]

            if data_sheet is not None:
                row_num_col = header_map.get("ردیف")
                plate_col = header_map.get("پلاک")
                img_col = header_map.get("تصویر پلاک")
                missed_count_col = header_map.get(MISSED_COUNT_COLUMN)
                missed_flag_col = header_map.get("وضعیت میسد")
                identified = 0
                missed_sum = 0
                placeholder_true = 0
                for row in data_sheet.iter_rows(min_row=2, values_only=True):
                    if not row:
                        continue

                    def _cell(col):
                        if not col or col - 1 >= len(row):
                            return None
                        return row[col - 1]

                    rv, pv, iv = (_cell(row_num_col), _cell(plate_col),
                                  _cell(img_col))
                    if (rv is None and pv is None and iv is None):
                        continue
                    flag = (_cell(missed_flag_col)
                            if missed_flag_col else None)
                    if str(flag).strip().lower() == "true":
                        placeholder_true += 1
                        continue
                    identified += 1
                    cv = _cell(missed_count_col) if missed_count_col else None
                    if cv is not None and str(cv).strip() != "":
                        try:
                            missed_sum += max(0, int(float(str(cv))))
                        except (TypeError, ValueError):
                            pass
                if missed_sum == 0 and placeholder_true:
                    missed_sum = placeholder_true
                total = identified + missed_sum
                return {
                    "span_size": identified,
                    "missed_sum": missed_sum,
                    "total_transmissions": total,
                    "pct": (missed_sum / total) if total else 0,
                }

            # Fallback: read cached numeric values from summary sheet.
            summary_name = "خلاصه تست میسد"
            if summary_name in wb.sheetnames:
                ws = wb[summary_name]
                missed_val = ws.cell(row=4, column=2).value
                total_val = ws.cell(row=5, column=2).value
                try:
                    missed_sum = int(round(float(missed_val)))
                    total = int(round(float(total_val)))
                except (TypeError, ValueError):
                    raise ValueError(
                        "اطلاعات تست میسد در فایل انتخاب‌شده یافت نشد.")
                if total < 0:
                    total = missed_sum
                total = max(total, missed_sum)
                return {
                    "span_size": max(0, total - missed_sum),
                    "missed_sum": missed_sum,
                    "total_transmissions": total,
                    "pct": (missed_sum / total) if total else 0,
                }
            raise ValueError("اطلاعات تست میسد در فایل انتخاب‌شده یافت نشد.")
        finally:
            try:
                wb.close()
            except Exception:
                pass

    def _compute_ai_verdict_counts(self):
        counts = {"approved": 0, "wrong": 0, "none": 0}
        for rec in self._records_in_span_for_mode(MODE_PLATE):
            if rec.ai_verdict == "approved":
                counts["approved"] += 1
            elif rec.ai_verdict == "wrong":
                counts["wrong"] += 1
            else:
                counts["none"] += 1
        return counts

    # ---------------------------------------------------------- Wrong-plate dataset
    @staticmethod
    def _sanitize_path_component(value):
        value = str(value) if value is not None else ""
        value = re.sub(r'[\\/:*?"<>|]', "_", value).strip()
        return value or "unknown"

    def _apply_corrections_to_plate(self, plate, corrections):
        chars = list(plate)
        ordered = sorted(
            [c for c in corrections
             if isinstance(c.get("index"), int) and c.get("correct")],
            key=lambda c: c["index"],
            reverse=True,
        )
        applied = False
        for c in ordered:
            idx = c["index"]
            if 0 <= idx < len(chars):
                chars[idx] = c["correct"]
                applied = True
        return "".join(chars), applied

    def _save_wrong_plate_dataset(self, rec):
        plate = str(rec.plate or "")
        corrections = list(rec.wrong_char_corrections or [])
        if not plate or not corrections:
            return False, "EMPTY"
        corrected_plate, applied = self._apply_corrections_to_plate(
            plate, corrections)
        if not applied:
            return False, "EMPTY"
        base_name = os.path.splitext(
            os.path.basename(self.excel_path or "unknown"))[0]
        row_label = rec.row_num if rec.row_num is not None else rec.row_idx
        folder_name = self._sanitize_path_component(
            f"{base_name}_row{row_label}")
        dest_dir = os.path.join(WRONG_PLATES_DATASET_DIR, folder_name)
        dest_dir_created = not os.path.isdir(dest_dir)
        try:
            os.makedirs(dest_dir, exist_ok=True)
            if dest_dir_created:
                grant_everyone_full_control(dest_dir, is_dir=True)
        except Exception as e:
            return False, str(e)
        file_map = {
            "plate": rec.image_path,
            "color": rec.color_image_path,
            "gray": rec.gray_image_path,
        }
        for label, rel_path in file_map.items():
            full_path = self._resolve_image_path(rel_path)
            if full_path:
                try:
                    ext = os.path.splitext(full_path)[1] or ".jpg"
                    dest_path = os.path.join(dest_dir, f"{label}{ext}")
                    shutil.copy2(full_path, dest_path)
                    grant_everyone_full_control(dest_path)
                except Exception:
                    pass
        data = {"OCR": plate, "correct": corrected_plate}
        data_path = os.path.join(dest_dir, "data.json")
        try:
            with open(data_path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            grant_everyone_full_control(data_path)
        except Exception as e:
            return False, str(e)
        return True, None

    # ---------------------------------------------------------- Image-analysis dataset
    def _save_image_analysis_dataset(self, rec):
        status = rec.image_status
        if not status:
            return False, "NO_STATUS"
        if status not in IMAGE_STATE_OPTIONS:
            return False, "NO_STATUS"
        full_path = self._resolve_image_path(rec.color_image_path)
        if not full_path:
            return False, "NO_IMAGE"
        dataset_root = os.path.join(self.base_dir,
                                    IMAGE_ANALYSIS_DATASET_DIRNAME)
        dest_dir = os.path.join(dataset_root, status)
        dest_dir_created = not os.path.isdir(dest_dir)
        try:
            os.makedirs(dest_dir, exist_ok=True)
            if dest_dir_created:
                grant_everyone_full_control(dest_dir, is_dir=True)
        except Exception as e:
            return False, str(e)
        row_label = rec.row_num if rec.row_num is not None else rec.row_idx
        ext = os.path.splitext(full_path)[1] or ".jpg"
        dest_name = self._sanitize_path_component(f"row{row_label}") + ext
        dest_path = os.path.join(dest_dir, dest_name)
        try:
            shutil.copy2(full_path, dest_path)
            grant_everyone_full_control(dest_path)
        except Exception as e:
            return False, str(e)
        return True, None

    # ------------------------------------ Final system-status workbook
    @staticmethod
    def _resolve_mapped_drive(path):
        """Resolve a Windows mapped drive (e.g. Z:\\...) to its UNC path.

        Falls back to the absolute input path when the path is not mapped.
        """
        if not path:
            return path
        try:
            abs_path = os.path.abspath(path)
        except Exception:
            return path
        if os.name != "nt":
            return abs_path
        try:
            drive, tail = os.path.splitdrive(abs_path)
            if (not drive or drive.startswith("\\\\") or len(drive) != 2
                    or not tail):
                return abs_path
            buf_len = ctypes.c_ulong(1024)
            buf = ctypes.create_unicode_buffer(buf_len.value)
            res = ctypes.windll.mpr.WNetGetConnectionW(
                ctypes.c_wchar_p(drive), buf, ctypes.byref(buf_len))
            if res == 0 and buf.value:
                remote = buf.value.rstrip("\\/")
                return os.path.join(remote, tail.lstrip("\\/"))
        except Exception:
            pass
        return abs_path

    @classmethod
    def _infer_project_dir_from_path(cls, path):
        """Infer the server project folder from an opened source Excel path.

        Handles UNC paths and mapped network drives. Returns None unless the
        path clearly belongs to a project folder (either below the configured
        server base, inside an «Export and Test Data» folder, or next to an
        existing final-status workbook). Local files are never used.
        """
        if not path:
            return None
        try:
            abs_path = os.path.abspath(path)
        except Exception:
            return None

        resolved = cls._resolve_mapped_drive(abs_path)
        resolved_norm = os.path.normcase(os.path.normpath(resolved))
        base_norm = os.path.normcase(os.path.normpath(FINAL_STATUS_BASE_PATH))
        in_base = (resolved_norm == base_norm
                   or resolved_norm.startswith(base_norm + os.sep))
        is_remote = (resolved.startswith("\\\\")
                     or abs_path.startswith("\\\\"))
        if os.name == "nt" and not is_remote:
            try:
                drive = os.path.splitdrive(abs_path)[0]
                if drive and len(drive) == 2:
                    DRIVE_REMOTE = 4
                    is_remote = (
                        ctypes.windll.kernel32.GetDriveTypeW(drive + "\\")
                        == DRIVE_REMOTE
                    )
            except Exception:
                pass
        if not in_base and not is_remote:
            return None

        # 1) If a final-status workbook already exists in an ancestor folder
        #    (source Excel may be inside a sub-folder of the project), use it.
        if os.path.isfile(abs_path):
            cur = os.path.dirname(abs_path)
        elif os.path.isdir(abs_path):
            cur = abs_path
        else:
            cur = os.path.dirname(abs_path)
        while cur:
            cur_norm = os.path.normcase(os.path.normpath(cur))
            if cur_norm != base_norm:
                try:
                    if os.path.isfile(os.path.join(cur,
                                                   FINAL_STATUS_FILE_NAME)):
                        return cur
                except OSError:
                    pass
            parent = os.path.dirname(cur)
            if parent == cur:
                break
            cur = parent

        # 2) Configured base: \\102\...\Export and Test Data\<Project>\...
        if in_base:
            try:
                rel = os.path.relpath(resolved, FINAL_STATUS_BASE_PATH)
                parts = [p for p in rel.split(os.sep) if p]
                if len(parts) >= 2:
                    return os.path.join(FINAL_STATUS_BASE_PATH, parts[0])
            except ValueError:
                pass

        # 3) Mapped drive / alternate UNC alias containing the same folder
        #    name sequence «Export and Test Data\<Project>».
        marker = "export and test data"
        cur = resolved if os.path.isfile(resolved) else os.path.dirname(resolved)
        marker_dir = None
        while cur:
            if os.path.basename(cur).strip().casefold() == marker:
                marker_dir = cur
                break
            parent = os.path.dirname(cur)
            if parent == cur:
                break
            cur = parent
        if marker_dir:
            try:
                rel = os.path.relpath(resolved, marker_dir)
                parts = [p for p in rel.split(os.sep) if p]
                if len(parts) >= 2:
                    return os.path.join(marker_dir, parts[0])
            except ValueError:
                pass
        return None

    def _final_status_dir(self):
        """Project folder that holds the final-status workbook.

        Stored ONLY in the project folder:
            \\\\192.168.0.102\\karabin-export-and-calibration\\Export and Test Data\\<Project name>
        Never next to an arbitrary local source file. Exactly one file per project.
        """
        proj_dir = (self.project_dir or "").strip() if isinstance(
            self.project_dir, str) else (self.project_dir or "")
        name = (self.project_name or "").strip() if isinstance(
            self.project_name, str) else (self.project_name or "")
        if proj_dir:
            return os.path.abspath(proj_dir)
        if name:
            return os.path.join(FINAL_STATUS_BASE_PATH, name)
        # The wizard answer «ندارم» only means the user did not select the
        # project from the UNC list. If the opened source file still lives in
        # a project folder on the server (e.g. through a mapped drive), infer
        # it from the file path so the final-status workbook is still updated.
        return self._infer_project_dir_from_path(
            getattr(self, "excel_path", None) or getattr(self, "base_dir", None)
        )

    def _final_status_path(self):
        d = self._final_status_dir()
        if not d:
            return None
        return os.path.join(d, FINAL_STATUS_FILE_NAME)

    @staticmethod
    def _save_final_status_workbook(wb, path):
        """Save the final-status workbook, retrying transient share locks."""
        attempts = 3
        for attempt in range(attempts):
            try:
                wb.save(path)
                grant_everyone_full_control(path)
                return
            except FileNotFoundError:
                raise
            except OSError:
                if attempt >= attempts - 1:
                    raise
                time.sleep(0.5 * (attempt + 1))

    def _describe_final_status_error(self, exc, path=None):
        if isinstance(exc, PermissionError):
            target = path or self._final_status_path() or ""
            return (
                "دسترسی نوشتن روی فایل وجود ندارد یا فایل در حال حاضر باز است "
                "(مثلاً در Excel روی همین یا سیستم دیگر):\n"
                f"{target}\n{exc}"
            )
        if isinstance(exc, FileNotFoundError):
            target = path or self._final_status_path() or ""
            return f"مسیر پوشه پروژه روی شبکه پیدا نشد:\n{target}\n{exc}"
        return str(exc)

    @staticmethod
    def _norm_key(value):
        """Normalize a KarabinID-like cell for matching."""
        if value is None:
            return ""
        if isinstance(value, bool):
            return str(value)
        if isinstance(value, (int, float)):
            try:
                if value == int(value):
                    return str(int(value))
            except (ValueError, OverflowError):
                pass
            return str(value).strip()
        s = str(value).strip()
        trans = str.maketrans(_PERSIAN_DIGITS + _ARABIC_DIGITS,
                              "0123456789" * 2)
        s2 = s.translate(trans)
        try:
            f = float(s2)
            if f == int(f):
                return str(int(f))
        except (ValueError, OverflowError):
            pass
        return s

    @staticmethod
    def _ensure_final_status_headers(ws):
        """Ensure row 1 holds all required headers; return how many were added."""
        existing = {}
        for col in range(1, ws.max_column + 1):
            v = ws.cell(row=1, column=col).value
            if v is not None and str(v).strip():
                existing[str(v).strip()] = col
        next_col = (max(existing.values()) + 1) if existing else 1
        added = 0
        for header in FINAL_STATUS_HEADERS:
            if header in existing:
                continue
            ws.cell(row=1, column=next_col, value=header)
            existing[header] = next_col
            next_col += 1
            added += 1
        return added

    @staticmethod
    def _style_final_status_sheet(ws):
        ws.sheet_view.rightToLeft = True
        max_col = max(ws.max_column, len(FINAL_STATUS_HEADERS))
        for col in range(1, max_col + 1):
            cell = ws.cell(row=1, column=col)
            existing = cell.font
            cell.font = Font(
                name=existing.name or "Calibri",
                size=existing.size or 11,
                bold=True,
                italic=existing.italic,
                color=existing.color,
            )
        widths = {
            FINAL_STATUS_KARABIN_COLUMN: 14,
            FINAL_STATUS_SYSTEM_COLUMN: 22,
            FINAL_STATUS_ERROR_COLUMN: 10,
            FINAL_STATUS_CORRUPTED_COLUMN: 10,
            FINAL_STATUS_CORRECT_COLUMN: 10,
            FINAL_STATUS_TYPE_WRONG_COLUMN: 12,
            FINAL_STATUS_ZERO_SPEED_COLUMN: 12,
            FINAL_STATUS_DAY_NIGHT_COLUMN: 10,
            FINAL_STATUS_MISSED_COLUMN: 12,
            FINAL_STATUS_NIGHT_EVAL_COLUMN: 20,
            FINAL_STATUS_CHECKER_COLUMN: 20,
            FINAL_STATUS_REVIEWER_COLUMN: 28,
        }
        for col_idx, header in enumerate(FINAL_STATUS_HEADERS, start=1):
            letter = get_column_letter(col_idx)
            if ws.column_dimensions[letter].width is None:
                ws.column_dimensions[letter].width = widths.get(header, 14)
        try:
            ws.freeze_panes = "A2"
        except Exception:
            pass

    def _create_final_status_workbook(self, path):
        """Create a new final-status workbook with the required headers."""
        os.makedirs(os.path.dirname(path), exist_ok=True)
        wb = openpyxl.Workbook()
        ws = wb.active
        self._ensure_final_status_headers(ws)
        self._style_final_status_sheet(ws)
        self._save_final_status_workbook(wb, path)

    def _ensure_final_status_workbook(self):
        """Ensure the project folder has the final-status workbook.

        Creates it with the required headers if missing; adds any missing
        headers to an existing file. Never overwrites data.
        Returns the workbook path or None.
        """
        path = self._final_status_path()
        if not path:
            return None
        if not os.path.exists(path):
            self._create_final_status_workbook(path)
            return path
        # Make sure the owner grants Everyone Full Control on an existing
        # workbook as well (older files were created read-only for Everyone).
        grant_everyone_full_control(path)
        # Existing file: make sure required headers are present.
        try:
            wb = openpyxl.load_workbook(path)
        except Exception:
            return path  # exists but unreadable; don't clobber it
        try:
            ws = wb.worksheets[0] if wb.worksheets else wb.create_sheet()
            if self._ensure_final_status_headers(ws) > 0:
                self._style_final_status_sheet(ws)
                self._save_final_status_workbook(wb, path)
        finally:
            try:
                wb.close()
            except Exception:
                pass
        return path

    def _compute_zero_speed_count(self):
        """Count plate-span records with a non-empty speed == 0,
        excluding بدون‌پلاک and مخدوش rows (matches «سرعت صفر» semantics;
        مخدوش doesn't count, incl. not in percentages)."""
        if self.source_ws is None:
            return 0
        speed_col = self.header_map.get(SPEED_COLUMN_NAME)
        if not speed_col:
            return 0
        count = 0
        for rec in self._records_in_span_for_mode(MODE_PLATE):
            if rec.status == NO_PLATE_STATUS:
                continue
            if rec.status == CORRUPTED_STATUS:
                continue
            v = self.source_ws.cell(row=rec.row_idx,
                                    column=speed_col).value
            if _speed_is_zero(v):
                count += 1
        return count

    def _update_final_status_workbook(self):
        """Update the project's final-status workbook after تولید گزارش.

        Rows are keyed on (KarabinID, روز/شب): a KarabinID may have two
        records — one روز and one شب. Only automatic columns are written;
        manual columns (ارزیابی تصاویر شب / توضیحات بررسی‌کننده) are preserved.
        Returns the workbook path. Raises on failure.
        """
        path = self._final_status_path()
        if not path:
            raise ValueError("پوشه پروژه مشخص نیست.")
        self._ensure_final_status_workbook()

        wb = openpyxl.load_workbook(path)
        try:
            ws = wb.worksheets[0] if wb.worksheets else wb.create_sheet()
            self._ensure_final_status_headers(ws)

            headers = {}
            for col in range(1, ws.max_column + 1):
                v = ws.cell(row=1, column=col).value
                if v is not None and str(v).strip():
                    headers[str(v).strip()] = col

            karabin_col = headers.get(FINAL_STATUS_KARABIN_COLUMN, 1)
            day_night_col = headers.get(FINAL_STATUS_DAY_NIGHT_COLUMN)
            karabin = self._norm_key(self.karabin_id)
            day_night = self._norm_key(self.day_night or DAY_NIGHT_DAY)

            target_row = None
            if karabin:
                for r in range(2, ws.max_row + 1):
                    cell_val = ws.cell(row=r, column=karabin_col).value
                    if cell_val is None or str(cell_val).strip() == "":
                        continue
                    if self._norm_key(cell_val) != karabin:
                        continue
                    # same KarabinID but different روز/شب -> separate record
                    if day_night_col:
                        dn_val = ws.cell(row=r, column=day_night_col).value
                        if self._norm_key(dn_val) != day_night:
                            continue
                    target_row = r
                    break

            if target_row is None:
                # first completely free row (skip trailing empty rows)
                last_used = 1
                for r in range(1, ws.max_row + 1):
                    row_has_data = any(
                        (ws.cell(row=r, column=c).value is not None
                         and str(ws.cell(row=r, column=c).value).strip() != "")
                        for c in range(1, ws.max_column + 1)
                    )
                    if row_has_data:
                        last_used = r
                target_row = last_used + 1

            plate_stats = self._compute_plate_stats()
            type_counts = self._compute_type_status_counts()
            if getattr(self, "missed_excel_path", ""):
                missed_stats = self._compute_missed_stats_from_file(
                    self.missed_excel_path)
            else:
                missed_stats = self._compute_missed_stats()
            zero_speed = self._compute_zero_speed_count()

            # Percentage denominators (match the generated report summary).
            # مخدوش doesn't count: it is excluded from totals, numerators
            # and percentages; the مخدوش column itself is a plain count.
            plate_total = plate_stats["total"]
            type_total = sum(type_counts.values())
            missed_total = missed_stats["total_transmissions"]
            type_wrong = type_counts.get(TYPE_WRONG_STATUS, 0)

            def put(header, value):
                col = headers.get(header)
                if col is None:
                    return
                if header in FINAL_STATUS_MANUAL_COLUMNS:
                    return  # manual fields are left untouched
                ws.cell(row=target_row, column=col, value=value)

            put(FINAL_STATUS_KARABIN_COLUMN, self.karabin_id or "")
            put(FINAL_STATUS_SYSTEM_COLUMN, self.system_name or "")
            put(FINAL_STATUS_ERROR_COLUMN,
                _format_count_pct(plate_stats["wrong"], plate_total))
            put(FINAL_STATUS_CORRUPTED_COLUMN, plate_stats["corrupted"])
            put(FINAL_STATUS_CORRECT_COLUMN,
                _format_count_pct(plate_stats["correct"], plate_total))
            put(FINAL_STATUS_TYPE_WRONG_COLUMN,
                _format_count_pct(type_wrong, type_total))
            put(FINAL_STATUS_ZERO_SPEED_COLUMN,
                _format_count_pct(zero_speed, plate_total))
            put(FINAL_STATUS_DAY_NIGHT_COLUMN,
                self.day_night or DAY_NIGHT_DAY)
            put(FINAL_STATUS_MISSED_COLUMN,
                _format_count_pct(missed_stats["missed_sum"], missed_total))
            checker = (self.current_user or "").strip()
            if not checker:
                for entry in reversed(getattr(self, "activity_log", [])):
                    u = str(entry.get("user", "")).strip()
                    if u and u != "نامشخص":
                        checker = u
                        break
            put(FINAL_STATUS_CHECKER_COLUMN, checker)

            self._style_final_status_sheet(ws)
            self._save_final_status_workbook(wb, path)
            return path
        finally:
            try:
                wb.close()
            except Exception:
                pass

    # ---------------------------------------------------------- Report helpers
    def _sheet_range(self, col_letter, r1, r2):
        title = self.report_ws.title.replace("'", "''")
        return f"'{title}'!${col_letter}${r1}:${col_letter}${r2}"

    def _get_span_rows(self, mode):
        span_records = self._records_in_span_for_mode(mode)
        rows = []
        for rec in span_records:
            current_row = getattr(rec, "current_row", None)
            if current_row is None:
                continue
            rows.append(current_row)
            # Include the placeholder rows that represent missed passes.
            missed = getattr(rec, "missed_count", 0) or 0
            try:
                missed = int(missed)
            except (TypeError, ValueError):
                missed = 0
            if missed > 0:
                rows.append(current_row + missed)
        if not rows:
            return None
        return min(rows), max(rows)

    @staticmethod
    def _chars_to_plate_string(chars):
        if not chars:
            return ""
        return "".join(chars)

    # ---------------------------------------------------------- Report
    def _generate_report(self):
        if not self.records:
            messagebox.showwarning("توجه", "ابتدا یک فایل اکسل باز کنید.")
            return

        self._save_current_description()
        self._add_activity_log("به‌روزرسانی گزارش")

        # Always update the per-project final system-status workbook when
        # «تولید گزارش» is clicked (even if no new Excel file was opened,
        # and even if the report itself fails to save later).
        final_status_path = None
        final_status_error = None
        final_status_dir = self._final_status_dir()
        final_status_attempted = bool(final_status_dir)
        if final_status_dir:
            try:
                final_status_path = self._update_final_status_workbook()
            except Exception as e:
                final_status_error = self._describe_final_status_error(
                    e, os.path.join(final_status_dir, FINAL_STATUS_FILE_NAME))
        else:
            final_status_error = (
                "پوشه پروژه روی سرور مشخص نشد. در پنجره «بارگذاری فایل» "
                "گزینه دسترسی به سرور 102 را «دارم» و پروژه را انتخاب کنید، "
                "یا فایل ترددها را از پوشه پروژه سرور (حتی با درایو شبکه‌ای) "
                "باز کنید."
            )

        if self.report_wb is None or self.report_ws is None:
            try:
                shutil.copy2(self.excel_path, self.report_path)
                grant_everyone_full_control(self.report_path)
                keep_vba = (os.path.splitext(self.excel_path)[1].lower()
                            == ".xlsm")
                self.report_wb = openpyxl.load_workbook(
                    self.report_path, data_only=False, keep_vba=keep_vba)
                self.report_ws = self._pick_data_sheet(
                    self.report_wb,
                    preferred_name=(self.source_ws.title
                                    if self.source_ws is not None else None),
                )
                self.report_header_map = {}
                for col_idx, cell in enumerate(self.report_ws[1], start=1):
                    if cell.value:
                        self.report_header_map[str(cell.value).strip()] = col_idx
            except Exception as e:
                messagebox.showerror(
                    "خطا", f"ساخت فایل گزارش ناموفق بود:\n{e}")
                return

        # The workbook may have been saved with a summary sheet active.
        # Resolve the data sheet again so results are never written into a
        # summary/auxiliary sheet.
        self.report_ws = self._pick_data_sheet(
            self.report_wb,
            preferred_name=(self.source_ws.title
                            if self.source_ws is not None else None),
        )
        self.report_header_map = {}
        for col_idx, cell in enumerate(self.report_ws[1], start=1):
            if cell.value:
                self.report_header_map[str(cell.value).strip()] = col_idx

        def ensure_col(name):
            if name in self.report_header_map:
                return self.report_header_map[name]
            col = self.report_ws.max_column + 1
            self.report_ws.cell(row=1, column=col, value=name)
            self.report_header_map[name] = col
            return col

        status_col = ensure_col("وضعیت")
        type_status_col = ensure_col("تشخیص تایپ")
        desc_col = ensure_col("توضیحات")
        missed_col = ensure_col("وضعیت میسد")
        missed_count_col = ensure_col(MISSED_COUNT_COLUMN)
        wrong_subtype_col = ensure_col("زیروضعیت خطا")
        wrong_correct_col = ensure_col(WRONG_CHAR_CORRECT_COLUMN)
        wrong_ocr_col = ensure_col(WRONG_CHAR_OCR_COLUMN)
        wrong_idx_col = ensure_col(WRONG_CHAR_INDEX_COLUMN)
        noplate_verdict_col = ensure_col("وضعیت بدون‌پلاک")
        image_status_col = ensure_col("وضعیت عکس")
        correct_subtype_col = ensure_col(CORRECT_SUBTYPE_COLUMN)
        duplicate_ref_col = ensure_col(DUPLICATE_REF_COLUMN)
        yolo_plate_col = ensure_col(YOLO_PLATE_COLUMN)
        cnn_plate_col = ensure_col(CNN_PLATE_COLUMN)

        row_num_col = self.report_header_map.get("ردیف")
        time_col = self.report_header_map.get("زمان")

        all_rows_recs = (self._api_base_records
                         if self._api_base_records
                         else list(self.records))

        if missed_col:
            rows_to_delete = []
            for rr in range(2, self.report_ws.max_row + 1):
                v = self.report_ws.cell(row=rr, column=missed_col).value
                if str(v).strip().lower() == "true":
                    rows_to_delete.append(rr)
            for rr in reversed(rows_to_delete):
                self.report_ws.delete_rows(rr, 1)

        missed_map = {}
        for rec in all_rows_recs:
            if rec.missed_count > 0:
                missed_map[rec.row_idx] = rec.missed_count

        for src_row_idx in sorted(missed_map.keys(), reverse=True):
            count = missed_map[src_row_idx]
            green_fill = PatternFill(start_color="C6EFCE",
                                     end_color="C6EFCE", fill_type="solid")
            insert_at = src_row_idx + 1
            self.report_ws.insert_rows(insert_at, amount=count)
            for offset in range(count):
                blank_row = insert_at + offset
                if row_num_col:
                    src_cell = self.report_ws.cell(row=src_row_idx,
                                                   column=row_num_col)
                    self.report_ws.cell(row=blank_row, column=row_num_col,
                                        value=src_cell.value)
                if time_col:
                    src_cell = self.report_ws.cell(row=src_row_idx,
                                                   column=time_col)
                    self.report_ws.cell(row=blank_row, column=time_col,
                                        value=src_cell.value)
                self.report_ws.cell(row=blank_row, column=missed_col,
                                    value="true")
                for c in range(1, self.report_ws.max_column + 1):
                    self.report_ws.cell(row=blank_row, column=c).fill = green_fill

        for rec in all_rows_recs:
            shift = 0
            for src_idx, cnt in missed_map.items():
                if src_idx < rec.row_idx:
                    shift += cnt
            rec.current_row = rec.row_idx + shift

        ridif_to_report_row = {}
        if row_num_col:
            for rr in range(2, self.report_ws.max_row + 1):
                rv = self.report_ws.cell(row=rr, column=row_num_col).value
                if rv is None:
                    continue
                mv = self.report_ws.cell(row=rr, column=missed_col).value
                if str(mv).strip().lower() == "true":
                    continue
                if rv not in ridif_to_report_row:
                    ridif_to_report_row[rv] = rr

        for rec in all_rows_recs:
            row_num = ridif_to_report_row.get(rec.row_num, rec.current_row)
            if row_num is None:
                continue
            rec.current_row = row_num
            plate_str = str(rec.plate or "")

            valid_corrections = sorted(
                [c for c in rec.wrong_char_corrections
                 if isinstance(c.get("index"), int) and c.get("correct")],
                key=lambda c: c["index"],
            )
            correct_list = [c["correct"] for c in valid_corrections]
            ocr_list = [
                (plate_str[c["index"]]
                 if 0 <= c["index"] < len(plate_str) else "")
                for c in valid_corrections
            ]
            idx_list = [str(c["index"]) for c in valid_corrections]

            correct_joined = ",".join(correct_list)
            ocr_joined = ",".join(ocr_list)
            idx_joined = ",".join(idx_list)

            self.report_ws.cell(row=row_num, column=status_col,
                                value=rec.status)
            self.report_ws.cell(row=row_num, column=type_status_col,
                                value=rec.type_status)
            self.report_ws.cell(row=row_num, column=desc_col,
                                value=rec.description)
            self.report_ws.cell(row=row_num, column=wrong_subtype_col,
                                value=rec.wrong_subtype or "")
            self.report_ws.cell(row=row_num, column=wrong_correct_col,
                                value=correct_joined)
            self.report_ws.cell(row=row_num, column=wrong_ocr_col,
                                value=ocr_joined)
            self.report_ws.cell(row=row_num, column=wrong_idx_col,
                                value=idx_joined)
            self.report_ws.cell(
                row=row_num, column=noplate_verdict_col,
                value=(rec.noplate_verdict
                       if rec.status == NO_PLATE_STATUS else "")
            )
            self.report_ws.cell(
                row=row_num, column=correct_subtype_col,
                value=(rec.correct_subtype
                       if rec.status == DEFAULT_STATUS else "")
            )
            self.report_ws.cell(
                row=row_num, column=duplicate_ref_col,
                value=(rec.duplicate_ref
                       if rec.status == DUPLICATE_STATUS else "")
            )

            img_val = (rec.image_status if rec.image_status
                       else IMAGE_STATE_UNSELECTED)
            self.report_ws.cell(row=row_num, column=image_status_col,
                                value=img_val)

            if rec.missed_count > 0:
                self.report_ws.cell(row=row_num, column=missed_col,
                                    value="false")
                self.report_ws.cell(row=row_num, column=missed_count_col,
                                    value=rec.missed_count)
            else:
                self.report_ws.cell(row=row_num, column=missed_count_col,
                                    value=0)

        for rec in all_rows_recs:
            row_num = rec.current_row
            if row_num is None:
                continue
            self.report_ws.cell(
                row=row_num, column=yolo_plate_col,
                value=self._chars_to_plate_string(rec.yolo_chars),
            )
            self.report_ws.cell(
                row=row_num, column=cnn_plate_col,
                value=self._chars_to_plate_string(rec.cnn_chars),
            )

        header_row = 1
        for c in range(1, self.report_ws.max_column + 1):
            cell = self.report_ws.cell(row=header_row, column=c)
            existing = cell.font
            cell.fill = PatternFill(start_color="FF000000",
                                    end_color="FF000000", fill_type="solid")
            cell.font = Font(
                name=existing.name or "Calibri",
                size=existing.size or 11,
                bold=True,
                italic=existing.italic,
                color="FFFFFFFF",
            )
        self.report_ws.freeze_panes = "A2"

        max_data_row = self.report_ws.max_row

        try:
            self.report_ws.data_validations.dataValidation.clear()
        except Exception:
            pass

        dv_status = DataValidation(
            type="list",
            formula1='"درست,اشتباه,مخدوش,تکراری,بدون پلاک,تایید هوش مصنوعی"',
            allow_blank=True,
        )
        self.report_ws.add_data_validation(dv_status)
        dv_status.add(f"{get_column_letter(status_col)}2:"
                      f"{get_column_letter(status_col)}{max_data_row}")

        dv_noplate = DataValidation(
            type="list",
            formula1='"درست,اشتباه"',
            allow_blank=True,
        )
        self.report_ws.add_data_validation(dv_noplate)
        dv_noplate.add(f"{get_column_letter(noplate_verdict_col)}2:"
                       f"{get_column_letter(noplate_verdict_col)}{max_data_row}")

        dv_type = DataValidation(
            type="list",
            formula1='"درست,نادرست"',
            allow_blank=True,
        )
        self.report_ws.add_data_validation(dv_type)
        dv_type.add(f"{get_column_letter(type_status_col)}2:"
                    f"{get_column_letter(type_status_col)}{max_data_row}")

        try:
            self.report_ws.conditional_formatting._cf_rules.clear()
        except Exception:
            pass

        status_L = get_column_letter(status_col)
        type_L = get_column_letter(type_status_col)
        cf_range = f"A2:{get_column_letter(self.report_ws.max_column)}{max_data_row}"

        cf_rules_list = []
        p = 2
        for status, fill_color in STATUS_FILL_COLORS.items():
            font_color = STATUS_FONT_COLORS.get(status)
            cf_rules_list.append((
                p, f'${status_L}2="{status}"', fill_color, font_color,
            ))
            p += 1
        for status, fill_color in TYPE_STATUS_FILL_COLORS.items():
            font_color = TYPE_STATUS_FONT_COLORS.get(status)
            cf_rules_list.append((
                p, f'${type_L}2="{status}"', fill_color, font_color,
            ))
            p += 1

        for priority, formula, fill_color, font_color in cf_rules_list:
            rule = FormulaRule(
                formula=[formula],
                fill=PatternFill(start_color=fill_color, end_color=fill_color,
                                 fill_type="solid"),
                font=Font(color=font_color),
                stopIfTrue=True,
            )
            rule.priority = priority
            self.report_ws.conditional_formatting.add(cf_range, rule)

        self._write_span_sheet()
        self._write_plate_summary_sheet()
        self._write_type_summary_sheet()
        self._write_image_summary_sheet()
        self._write_missed_summary_sheet()
        self._write_activity_log_sheet()

        out_path = self.report_path
        try:
            self.report_wb.save(out_path)
            grant_everyone_full_control(out_path)
        except PermissionError:
            messagebox.showerror(
                "خطا",
                "ذخیره فایل ناموفق بود. لطفاً مطمئن شوید فایل گزارش در "
                "جای دیگری باز نیست."
            )
            return
        except Exception as e:
            messagebox.showerror("خطا", f"ذخیره فایل ناموفق بود:\n{e}")
            return

        try:
            self._open_file(out_path)
        except Exception:
            pass

        pdf_dir, pdf_results, pdf_errors = self._generate_state_pdfs()

        dataset_saved = 0
        dataset_skipped = 0
        dataset_errors = []
        if self.mode_touched[MODE_PLATE]:
            for rec in self.records:
                if (rec.status == WRONG_STATUS and
                        rec.wrong_subtype == WRONG_SUBTYPE_MISREAD):
                    ok, err = self._save_wrong_plate_dataset(rec)
                    if ok:
                        dataset_saved += 1
                    elif err == "EMPTY":
                        dataset_skipped += 1
                    else:
                        dataset_errors.append(f"ردیف {rec.row_num}: {err}")

        image_saved = 0
        image_skipped = 0
        image_errors = []
        if self.mode_touched[MODE_IMAGE_ANALYSIS]:
            for rec in self.records:
                ok, err = self._save_image_analysis_dataset(rec)
                if ok:
                    image_saved += 1
                elif err in ("NO_IMAGE", "NO_STATUS"):
                    image_skipped += 1
                else:
                    image_errors.append(f"ردیف {rec.row_num}: {err}")

        plate_stats = self._compute_plate_stats()
        type_counts = self._compute_type_status_counts()
        image_counts = self._compute_image_status_counts()
        missed_stats = self._compute_missed_stats()
        ai_counts = self._compute_ai_verdict_counts()
        span_records = self._records_in_span_for_mode(self.mode_var.get())
        total = len(span_records)

        pt = plate_stats["total"]
        correct_pct = (plate_stats["correct"] / pt * 100) if pt else 0
        wrong_pct = (plate_stats["wrong"] / pt * 100) if pt else 0
        dup_pct = (plate_stats["duplicate"] / pt * 100) if pt else 0

        summary_lines = []
        if self.mode_touched[MODE_PLATE]:
            summary_lines.append("پلاک‌خوانی (مخدوش خارج از محاسبات):")
            summary_lines.append(
                f"  {plate_stats['correct']}/{pt} درست --> {correct_pct:.1f}% "
                f"(شامل {plate_stats['noplate_correct']} بدون‌پلاکِ درست، "
                f"{plate_stats['ai_approved']} تایید هوش مصنوعی)"
            )
            summary_lines.append(
                f"  {plate_stats['wrong']}/{pt} اشتباه --> {wrong_pct:.1f}% "
                f"(شامل {plate_stats['noplate_wrong']} بدون‌پلاکِ اشتباه)"
            )
            summary_lines.append(
                f"      ناخوانا: {plate_stats['wrong_unreadable']}   |   "
                f"کاراکتر اشتباه خوانده‌شده: {plate_stats['wrong_misread']}   |   "
                f"غیره: {plate_stats['wrong_other']}"
            )
            summary_lines.append(
                f"  {plate_stats['duplicate']}/{pt} تکراری --> {dup_pct:.1f}%"
            )
            summary_lines.append(
                f"  {plate_stats['corrupted']} مخدوش (کنار گذاشته‌شده)"
            )
            summary_lines.append("مقایسه سه منبع (اکسل، YOLO، CNN):")
            summary_lines.append(
                f"  تایید هوش مصنوعی: {ai_counts['approved']}   |   "
                f"دارای اختلاف (اشتباه): {ai_counts['wrong']}   |   "
                f"بدون نتیجه API: {ai_counts['none']}"
            )

        if self.mode_touched[MODE_TYPE]:
            summary_lines.append("تشخیص تایپ:")
            for status in TYPE_STATUS_OPTIONS:
                c = type_counts.get(status, 0)
                pct = (c / total * 100) if total else 0
                summary_lines.append(f"  {c}/{total} {status} --> {pct:.1f}%")

        if self.mode_touched[MODE_IMAGE_ANALYSIS]:
            summary_lines.append("تحلیل عکس:")
            for status in IMAGE_STATE_OPTIONS:
                c = image_counts.get(status, 0)
                pct = (c / total * 100) if total else 0
                summary_lines.append(f"  {c}/{total} {status} --> {pct:.1f}%")

        if self.mode_touched[MODE_MISSED]:
            summary_lines.append("ترددهای میسد:")
            summary_lines.append(
                f"  بازه: {missed_stats['span_size']} تردد شناسایی‌شده"
            )
            summary_lines.append(f"  میسد: {missed_stats['missed_sum']}")
            summary_lines.append(
                f"  کل ترددهای بازه: {missed_stats['total_transmissions']}"
            )
            summary_lines.append(
                f"  درصد میسد: {missed_stats['pct'] * 100:.1f}%"
            )

        result_msg = f"گزارش به‌روزرسانی شد:\n{out_path}\n"
        if summary_lines:
            result_msg += "\n" + "\n".join(summary_lines)
        else:
            result_msg += "\n(هیچ حالتی توسط کاربر تغییر داده نشد.)"

        if dataset_saved or dataset_skipped or dataset_errors:
            result_msg += "\n\nدیتاست پلاک‌های اشتباه‌خوانی‌شده:"
            result_msg += f"\n  ذخیره‌شده: {dataset_saved}"
            if dataset_skipped:
                result_msg += (f"\n  رد شده (کاراکتر/ایندکس ناقص): "
                               f"{dataset_skipped}")
            if dataset_errors:
                result_msg += ("\n  خطاها:\n    "
                               + "\n    ".join(dataset_errors))

        if image_saved or image_skipped or image_errors:
            image_dataset_path = os.path.join(self.base_dir,
                                              IMAGE_ANALYSIS_DATASET_DIRNAME)
            result_msg += "\n\nدیتاست تحلیل عکس:"
            result_msg += (f"\n  ذخیره‌شده در {image_dataset_path}: "
                           f"{image_saved}")
            if image_skipped:
                result_msg += (f"\n  رد شده (بدون وضعیت یا بدون تصویر): "
                               f"{image_skipped}")
            if image_errors:
                result_msg += ("\n  خطاها:\n    "
                               + "\n    ".join(image_errors))

        if pdf_results:
            result_msg += "\n\nفایل‌های PDF بررسی:"
            if pdf_dir:
                result_msg += f"\n  پوشه: {pdf_dir}"
            for label, count, fname in pdf_results:
                result_msg += f"\n  {label}: {count} تصویر  →  {fname}"
        if pdf_errors:
            result_msg += "\n  خطاها:\n    " + "\n    ".join(pdf_errors)

        if final_status_path:
            result_msg += (
                f"\n\nفایل «{FINAL_STATUS_FILE_NAME}» به‌روزرسانی شد:"
                f"\n  {final_status_path}"
            )
        elif final_status_error is not None:
            result_msg += (
                f"\n\nبه‌روزرسانی «{FINAL_STATUS_FILE_NAME}» ناموفق بود:"
                f"\n  {final_status_error}"
            )

        messagebox.showinfo("پایان", result_msg)
        if final_status_attempted and final_status_error is not None:
            messagebox.showwarning(
                "به‌روزرسانی فایل نهایی ناموفق بود",
                f"فایل «{FINAL_STATUS_FILE_NAME}» به‌روزرسانی نشد:\n"
                f"{final_status_error}"
            )

    # ---------------------------------------------------------- Summary sheets
    def _remove_sheet_if_exists(self, name):
        if name in self.report_wb.sheetnames:
            del self.report_wb[name]

    def _write_span_sheet(self):
        sheet_name = "بازه‌ها"
        self._remove_sheet_if_exists(sheet_name)
        ws = self.report_wb.create_sheet(sheet_name)

        ws.cell(row=1, column=1, value="حالت").font = Font(bold=True)
        ws.cell(row=1, column=2, value="رکورد شروع").font = Font(bold=True)
        ws.cell(row=1, column=3, value="رکورد پایان").font = Font(bold=True)
        ws.cell(row=1, column=4, value="تعداد رکورد بازه").font = Font(bold=True)
        ws.cell(row=1, column=5, value="ردیف اکسل شروع").font = Font(bold=True)
        ws.cell(row=1, column=6, value="ردیف اکسل پایان").font = Font(bold=True)

        base = self._api_base_records
        row = 2
        any_span = False
        for mode_key, span in self.mode_span.items():
            if span["start"] is None and span["end"] is None:
                continue
            any_span = True
            s = (span["start"] if span["start"] is not None else 0)
            e = (span["end"] if span["end"] is not None else len(base) - 1)
            if s > e:
                s, e = e, s
            if base:
                s = max(0, min(s, len(base) - 1))
                e = max(0, min(e, len(base) - 1))
            else:
                s = e = 0

            start_rec = base[s] if base else None
            end_rec = base[e] if base else None

            ws.cell(row=row, column=1, value=MODE_LABELS.get(mode_key, mode_key))
            ws.cell(row=row, column=2, value=s + 1)
            ws.cell(row=row, column=3, value=e + 1)
            ws.cell(row=row, column=4, value=e - s + 1)
            if start_rec is not None:
                ws.cell(row=row, column=5,
                        value=(start_rec.row_num
                               if start_rec.row_num is not None
                               else start_rec.row_idx))
            if end_rec is not None:
                ws.cell(row=row, column=6,
                        value=(end_rec.row_num
                               if end_rec.row_num is not None
                               else end_rec.row_idx))
            row += 1

        if not any_span:
            ws.cell(row=2, column=1,
                    value="هیچ بازه‌ای علامت‌گذاری نشده است.")

        ws.column_dimensions["A"].width = 20
        for col in "BCDEF":
            ws.column_dimensions[col].width = 18
        ws.sheet_view.rightToLeft = True

    def _write_plate_summary_sheet(self):
        plate_span = self.mode_span[MODE_PLATE]
        has_span = (plate_span["start"] is not None
                    or plate_span["end"] is not None)
        # Also write the sheet when session info (KarabinID) was entered, so
        # it appears in the report even if plate mode itself was not used.
        if not (self.mode_touched[MODE_PLATE] or has_span
                or getattr(self, "karabin_id", "")):
            return
        sheet_name = "خلاصه پلاک‌خوانی"
        self._remove_sheet_if_exists(sheet_name)
        ws = self.report_wb.create_sheet(sheet_name)

        status_col = self.report_header_map.get("وضعیت")
        noplate_col = self.report_header_map.get("وضعیت بدون‌پلاک")
        subtype_col = self.report_header_map.get("زیروضعیت خطا")
        speed_col = self.report_header_map.get("سرعت")

        status_L = get_column_letter(status_col) if status_col else None
        noplate_L = get_column_letter(noplate_col) if noplate_col else None
        subtype_L = get_column_letter(subtype_col) if subtype_col else None
        speed_L = get_column_letter(speed_col) if speed_col else None

        rows = self._get_span_rows(MODE_PLATE)
        r1, r2 = rows if rows else (2, max(2, self.report_ws.max_row))

        status_rng = self._sheet_range(status_L, r1, r2) if status_L else None
        noplate_rng = self._sheet_range(noplate_L, r1, r2) if noplate_L else None
        subtype_rng = self._sheet_range(subtype_L, r1, r2) if subtype_L else None
        speed_rng = self._sheet_range(speed_L, r1, r2) if speed_L else None

        def ct(rng, val):
            return f'COUNTIF({rng},"{val}")' if rng else "0"

        def cts(rng1, v1, rng2, v2):
            return (f'COUNTIFS({rng1},"{v1}",{rng2},"{v2}")'
                    if rng1 and rng2 else "0")

        f_correct = (f'={ct(status_rng, "درست")}'
                     f'+{ct(status_rng, "بدون پلاک")}'
                     f'-{cts(status_rng, "بدون پلاک", noplate_rng, "اشتباه")}'
                     f'+{ct(status_rng, AI_APPROVED_STATUS)}')
        f_noplate_correct = (
            f'={ct(status_rng, "بدون پلاک")}'
            f'-{cts(status_rng, "بدون پلاک", noplate_rng, "اشتباه")}')
        f_wrong = (f'={ct(status_rng, "اشتباه")}'
                   f'+{cts(status_rng, "بدون پلاک", noplate_rng, "اشتباه")}')
        f_noplate_wrong = f'={cts(status_rng, "بدون پلاک", noplate_rng, "اشتباه")}'
        if subtype_rng:
            f_unreadable = (
                f'={cts(status_rng, "اشتباه", subtype_rng, "ناخوانا")}'
                f'+{cts(status_rng, "اشتباه", subtype_rng, "")}'
            )
            f_misread = f'={cts(status_rng, "اشتباه", subtype_rng, "کاراکتر اشتباه خوانده شده")}'
            f_other = f'={cts(status_rng, "اشتباه", subtype_rng, "غیره")}'
        else:
            f_unreadable = f_misread = f_other = "=0"
        f_dup = f'={ct(status_rng, "تکراری")}'
        f_corrupted = f'={ct(status_rng, "مخدوش")}'
        f_ai = f'={ct(status_rng, AI_APPROVED_STATUS)}'

        # Rows with سرعت = 0, excluding the "بدون پلاک" and "مخدوش" ones
        # (مخدوش doesn't count, incl. not in percentages).  The "<>" criteria
        # skip empty (missed / status-less) cells so blanks are not counted
        # as zero speed.
        if speed_rng and status_rng:
            f_zero_speed = (f'=COUNTIFS({speed_rng},"<>",{speed_rng},0,'
                            f'{status_rng},"<>",{status_rng},"<>بدون پلاک",'
                            f'{status_rng},"<>مخدوش")')
        else:
            f_zero_speed = "=0"

        ws.cell(row=1, column=1,
                value="پلاک‌خوانی").font = Font(bold=True, size=13)
        for c, h in enumerate(("وضعیت", "تعداد", "درصد"), start=1):
            ws.cell(row=2, column=c, value=h).font = Font(bold=True)

        total_row = 12

        layout = [
            (3, "درست (شامل تایید هوش مصنوعی)", f_correct, None, True),
            (4, "   - بدون‌پلاکِ درست", f_noplate_correct, None, None),
            (5, "اشتباه", f_wrong, STATUS_FILL_COLORS.get("اشتباه"), True),
            (6, "   - بدون‌پلاکِ اشتباه", f_noplate_wrong, None, None),
            (7, "   - ناخوانا", f_unreadable, None, None),
            (8, "   - کاراکتر اشتباه خوانده‌شده", f_misread, None, None),
            (9, "   - غیره", f_other, None, None),
            (10, "تکراری", f_dup, STATUS_FILL_COLORS.get("تکراری"), True),
            (11, "تایید هوش مصنوعی (زیرمجموعه درست)",
             f_ai, STATUS_FILL_COLORS.get(AI_APPROVED_STATUS), True),
        ]

        for row_i, label, formula, fill_color, bold in layout:
            c1 = ws.cell(row=row_i, column=1, value=label)
            if bold:
                c1.font = Font(bold=True)
            ws.cell(row=row_i, column=2, value=formula)
            ws.cell(row=row_i, column=3,
                    value=f'=IF($B${total_row}=0,0,B{row_i}/$B${total_row})')
            ws.cell(row=row_i, column=3).number_format = '0.0%'
            if fill_color:
                fill = PatternFill(start_color=fill_color,
                                   end_color=fill_color, fill_type="solid")
                for ci in range(1, 4):
                    ws.cell(row=row_i, column=ci).fill = fill

        ws.cell(row=total_row, column=1,
                value="جمع کل (بدون مخدوش)").font = Font(bold=True)
        ws.cell(row=total_row, column=2,
                value="=B3+B5+B10").font = Font(bold=True)
        ws.cell(row=total_row, column=3,
                value=f'=IF($B${total_row}=0,0,1)')
        ws.cell(row=total_row, column=3).number_format = '0.0%'
        ws.cell(row=total_row, column=3).font = Font(bold=True)

        fill_color = STATUS_FILL_COLORS.get("مخدوش")
        ws.cell(row=13, column=1, value="مخدوش (خارج از محاسبات)")
        ws.cell(row=13, column=2, value=f_corrupted)

        zero_speed_row = 14
        ws.cell(row=zero_speed_row, column=1, value="سرعت صفر").font = Font(bold=True)
        ws.cell(row=zero_speed_row, column=2, value=f_zero_speed)
        ws.cell(row=zero_speed_row, column=3,
                value=f'=IF($B${total_row}=0,0,B{zero_speed_row}/$B${total_row})')
        ws.cell(row=zero_speed_row, column=3).number_format = '0.0%'

        ws.cell(row=15, column=1, value="نام پروژه").font = Font(bold=True)
        ws.cell(row=15, column=2, value=getattr(self, "project_name", ""))
        ws.cell(row=16, column=1, value="نام سامانه").font = Font(bold=True)
        ws.cell(row=16, column=2, value=getattr(self, "system_name", ""))
        ws.cell(row=17, column=1, value="KarabinID").font = Font(bold=True)
        ws.cell(row=17, column=2, value=getattr(self, "karabin_id", ""))
        if fill_color:
            fill = PatternFill(start_color=fill_color, end_color=fill_color,
                               fill_type="solid")
            for ci in range(1, 3):
                ws.cell(row=13, column=ci).fill = fill

        ws.column_dimensions["A"].width = 40
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 14
        ws.sheet_view.rightToLeft = True

    def _write_type_summary_sheet(self):
        type_span = self.mode_span[MODE_TYPE]
        has_span = (type_span["start"] is not None
                    or type_span["end"] is not None)
        if not (self.mode_touched[MODE_TYPE] or has_span):
            return
        sheet_name = "خلاصه تشخیص تایپ"
        self._remove_sheet_if_exists(sheet_name)
        ws = self.report_wb.create_sheet(sheet_name)

        type_col = self.report_header_map.get("تشخیص تایپ")
        type_L = get_column_letter(type_col) if type_col else None

        rows = self._get_span_rows(MODE_TYPE)
        r1, r2 = rows if rows else (2, max(2, self.report_ws.max_row))
        type_rng = self._sheet_range(type_L, r1, r2) if type_L else None

        ws.cell(row=1, column=1,
                value="تشخیص تایپ").font = Font(bold=True, size=13)
        for c, h in enumerate(("وضعیت", "تعداد", "درصد"), start=1):
            ws.cell(row=2, column=c, value=h).font = Font(bold=True)

        first_data_row = 3
        total_row = first_data_row + len(TYPE_STATUS_OPTIONS)
        row = first_data_row
        for status in TYPE_STATUS_OPTIONS:
            ws.cell(row=row, column=1, value=status)
            ws.cell(row=row, column=2,
                    value=(f'=COUNTIF({type_rng},"{status}")'
                           if type_rng else "=0"))
            ws.cell(row=row, column=3,
                    value=f'=IF($B${total_row}=0,0,B{row}/$B${total_row})')
            ws.cell(row=row, column=3).number_format = '0.0%'
            fill_color = TYPE_STATUS_FILL_COLORS.get(status)
            if fill_color:
                fill = PatternFill(start_color=fill_color,
                                   end_color=fill_color, fill_type="solid")
                for ci in range(1, 4):
                    ws.cell(row=row, column=ci).fill = fill
            row += 1

        ws.cell(row=total_row, column=1,
                value="جمع کل").font = Font(bold=True)
        ws.cell(row=total_row, column=2,
                value=f'=SUM(B{first_data_row}:B{total_row - 1})').font = Font(bold=True)
        ws.cell(row=total_row, column=3,
                value=f'=IF($B${total_row}=0,0,1)').number_format = '0.0%'

        ws.column_dimensions["A"].width = 20
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 14
        ws.sheet_view.rightToLeft = True

    def _write_image_summary_sheet(self):
        img_span = self.mode_span[MODE_IMAGE_ANALYSIS]
        has_span = (img_span["start"] is not None
                    or img_span["end"] is not None)
        if not (self.mode_touched[MODE_IMAGE_ANALYSIS] or has_span):
            return
        sheet_name = "خلاصه تحلیل عکس"
        self._remove_sheet_if_exists(sheet_name)
        ws = self.report_wb.create_sheet(sheet_name)

        img_col = self.report_header_map.get("وضعیت عکس")
        img_L = get_column_letter(img_col) if img_col else None

        rows = self._get_span_rows(MODE_IMAGE_ANALYSIS)
        r1, r2 = rows if rows else (2, max(2, self.report_ws.max_row))
        img_rng = self._sheet_range(img_L, r1, r2) if img_L else None

        ws.cell(row=1, column=1,
                value="تحلیل عکس").font = Font(bold=True, size=13)
        for c, h in enumerate(("وضعیت", "تعداد", "درصد"), start=1):
            ws.cell(row=2, column=c, value=h).font = Font(bold=True)

        first_data_row = 3
        total_row = first_data_row + len(IMAGE_STATE_OPTIONS)
        row = first_data_row
        for status in IMAGE_STATE_OPTIONS:
            ws.cell(row=row, column=1, value=status)
            ws.cell(row=row, column=2,
                    value=(f'=COUNTIF({img_rng},"{status}")'
                           if img_rng else "=0"))
            ws.cell(row=row, column=3,
                    value=f'=IF($B${total_row}=0,0,B{row}/$B${total_row})')
            ws.cell(row=row, column=3).number_format = '0.0%'
            fill_color = None
            if status in ("تایید", "تایید - عالی"):
                fill_color = "DFF5E1"
            elif status in ("عدم تایید", "عدم تایید - خیلی بد"):
                fill_color = "FDE2D2"
            elif status == IMAGE_STATE_UNSELECTED:
                fill_color = "E7E9EC"
            if fill_color:
                fill = PatternFill(start_color=fill_color,
                                   end_color=fill_color, fill_type="solid")
                for ci in range(1, 4):
                    ws.cell(row=row, column=ci).fill = fill
            row += 1

        ws.cell(row=total_row, column=1,
                value="جمع کل").font = Font(bold=True)
        ws.cell(row=total_row, column=2,
                value=f'=SUM(B{first_data_row}:B{total_row - 1})').font = Font(bold=True)
        ws.cell(row=total_row, column=3,
                value=f'=IF($B${total_row}=0,0,1)').number_format = '0.0%'

        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 14
        ws.sheet_view.rightToLeft = True

    def _write_missed_summary_sheet(self):
        m_span = self.mode_span[MODE_MISSED]
        has_span = (m_span["start"] is not None
                    or m_span["end"] is not None)
        sheet_name = "خلاصه تست میسد"
        sheet_exists = sheet_name in self.report_wb.sheetnames
        if not (self.mode_touched[MODE_MISSED] or has_span or sheet_exists):
            return
        # Refresh the summary in place: the user may have added notes below
        # the generated block, so never drop and recreate the sheet.
        if sheet_exists:
            ws = self.report_wb[sheet_name]
        else:
            ws = self.report_wb.create_sheet(sheet_name)

        status_col = self.report_header_map.get("وضعیت")
        missed_col = self.report_header_map.get("وضعیت میسد")
        missed_count_col = self.report_header_map.get(MISSED_COUNT_COLUMN)
        status_L = get_column_letter(status_col) if status_col else None
        missed_L = get_column_letter(missed_col) if missed_col else None
        missed_count_L = (get_column_letter(missed_count_col)
                          if missed_count_col else None)

        rows = self._get_span_rows(MODE_MISSED)
        r1, r2 = rows if rows else (2, max(2, self.report_ws.max_row))
        status_rng = self._sheet_range(status_L, r1, r2) if status_L else None
        missed_rng = self._sheet_range(missed_L, r1, r2) if missed_L else None
        missed_count_rng = (self._sheet_range(missed_count_L, r1, r2)
                            if missed_count_L else None)

        # COUNTIF(range,"true") does not match the text "true": Excel parses
        # the criterion as the logical value TRUE, so it always returns 0.
        # Sum the numeric "تعداد میسد" column instead (each missed pass has
        # one placeholder row, so the sum equals the number of missed passes).
        if missed_count_rng:
            missed_formula = f"=SUM({missed_count_rng})"
        elif missed_rng:
            missed_formula = f'=SUMPRODUCT(--({missed_rng}="true"))'
        else:
            missed_formula = "=0"

        ws.cell(row=1, column=1,
                value="تست میسد").font = Font(bold=True, size=13)

        ws.cell(row=3, column=1,
                value="تعداد ترددهای شناسایی‌شده (بازه):").font = Font(bold=True)
        ws.cell(row=3, column=2,
                value=(f'=COUNTA({status_rng})' if status_rng else "=0"))

        ws.cell(row=4, column=1,
                value="تعداد ترددهای میسد:").font = Font(bold=True)
        ws.cell(row=4, column=2, value=missed_formula)

        ws.cell(row=5, column=1,
                value="کل ترددهای بازه:").font = Font(bold=True)
        ws.cell(row=5, column=2, value="=B3+B4")

        ws.cell(row=6, column=1,
                value="درصد ترددهای میسد:").font = Font(bold=True)
        ws.cell(row=6, column=2, value="=IF(B5=0,0,B4/B5)")
        ws.cell(row=6, column=2).number_format = '0.0%'

        ws.column_dimensions["A"].width = 42
        ws.column_dimensions["B"].width = 18
        ws.sheet_view.rightToLeft = True


def _load_custom_fonts():
    """Register the bundled fonts for this process only.

    Works both when running from source and from the packaged exe (where
    PyInstaller unpacks the ``fonts`` folder into ``sys._MEIPASS``).
    """
    bases = []
    if getattr(sys, "_MEIPASS", None):
        bases.append(sys._MEIPASS)
    bases.append(os.path.dirname(os.path.abspath(__file__)))
    if getattr(sys, "frozen", False):
        bases.append(os.path.dirname(os.path.abspath(sys.executable)))

    seen = set()
    for base in bases:
        font_dir = os.path.join(base, "fonts")
        if font_dir in seen or not os.path.isdir(font_dir):
            continue
        seen.add(font_dir)
        for root_dir, _, files in os.walk(font_dir):
            for f in files:
                if f.lower().endswith((".ttf", ".otf")):
                    try:
                        ctypes.windll.gdi32.AddFontResourceExW(
                            os.path.join(root_dir, f), 0x10, 0)
                    except Exception:
                        pass

def main():
    _load_custom_fonts()
    root = tk.Tk()
    try:
        root.option_add("*justify", "right")
    except Exception:
        pass
    app = OcrReviewApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()