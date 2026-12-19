# -*- coding: utf-8 -*-
import sys
import os
import json
import hashlib
import hmac
import tempfile
import html
import re
from datetime import datetime, time as datetime_time
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment

from PyQt6.QtCore import QMarginsF, Qt, QTime, QUrl
from PyQt6.QtGui import QFont, QIcon, QPixmap, QTextDocument, QImage, QPainter, QPageLayout
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QPushButton, QLineEdit, QTableWidget, QTableWidgetItem,
    QHeaderView, QDialog, QFormLayout, QComboBox, QTimeEdit,
    QDialogButtonBox, QAbstractItemView, QFrame,
    QCheckBox, QGridLayout, QFileDialog
)
from PyQt6.QtPrintSupport import QPrinter, QPrintDialog

from PyQt6.QtGui import QFont, QIcon, QPixmap, QTextDocument, QImage, QPainter, QPageLayout, QPageSize
from PyQt6.QtCore import Qt, QTime, QUrl, QMarginsF

APP_NAME = "مدیریت کلاس‌های آموزشگاه"
ADMIN_USERNAME = "admin"
DATA_FOLDER = "AcademyClassManager"
DATA_FILE = "academy_data.json"
PBKDF2_ITERATIONS = 310_000
PASSWORD_RESET_MIGRATION_VERSION = 1

FOOTER_TEXT = (
    "created by : Fariborz ekhtiari"
    "     |     "
    "مجتمع فنی تهران نمایندگی اکباتان"
)


def resource_path(filename):
    """مسیر فایل‌های همراه برنامه؛ هم در اجرای Python و هم در EXE."""
    if getattr(sys, "frozen", False):
        root = Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent))
    else:
        root = Path(__file__).resolve().parent
    return root / filename


LOGO_PATH = resource_path("logo.jpg")
ICON_PATH = resource_path("logo.ico")


def get_data_path():
    base = os.environ.get("LOCALAPPDATA")
    root = Path(base) if base else Path.home()
    folder = root / DATA_FOLDER
    folder.mkdir(parents=True, exist_ok=True)
    return folder / DATA_FILE


DATA_PATH = get_data_path()

WEEKDAYS = ["شنبه", "یکشنبه", "دوشنبه", "سه‌شنبه", "چهارشنبه", "پنجشنبه", "جمعه"]
EXCEL_HEADERS = ["ساعت شروع", "ساعت پایان", "نام درس", "روز", "نام استاد", "نوع کلاس", "شماره کلاس"]


def normalize_digits(value):
    text = str(value)
    persian = "۰۱۲۳۴۵۶۷۸۹"
    arabic = "٠١٢٣٤٥٦٧٨٩"
    for index, digit in enumerate(persian):
        text = text.replace(digit, str(index))
    for index, digit in enumerate(arabic):
        text = text.replace(digit, str(index))
    return text


def normalize_header(value):
    text = str(value or "").strip().replace("ي", "ی").replace("ك", "ک")
    return re.sub(r"[\s_\-]+", "", text).casefold()


def parse_excel_time(value):
    if value is None or str(value).strip() == "":
        raise ValueError("ساعت وارد نشده است")
    if isinstance(value, datetime):
        hour, minute = value.hour, value.minute
    elif isinstance(value, datetime_time):
        hour, minute = value.hour, value.minute
    elif isinstance(value, (int, float)) and 0 <= float(value) < 1:
        total_minutes = round(float(value) * 24 * 60)
        hour, minute = divmod(total_minutes, 60)
    else:
        text = normalize_digits(value).strip().replace("٫", ":")
        match = re.fullmatch(r"(\d{1,2})\s*:\s*(\d{1,2})", text)
        if not match:
            raise ValueError("فرمت ساعت باید مانند 08:30 باشد")
        hour, minute = int(match.group(1)), int(match.group(2))
    if not (0 <= hour <= 23 and 0 <= minute <= 59):
        raise ValueError("ساعت خارج از محدوده معتبر است")
    return f"{hour:02d}:{minute:02d}"


def normalize_weekday_token(value):
    """یک نام روز را مستقل از نوع حروف فارسی/عربی و نیم‌فاصله استاندارد می‌کند."""
    text = str(value or "").strip()
    text = text.replace("ي", "ی").replace("ى", "ی").replace("ك", "ک")
    # حذف اعراب، کشیده و نویسه‌های نامرئی راست‌به‌چپ/نیم‌فاصله
    text = re.sub(r"[\u064B-\u065F\u0670\u0640\u200e\u200f\u202a-\u202e]", "", text)
    text = text.replace("‌", "").replace("‍", "")
    compact = re.sub(r"[\s_\-–—]+", "", text)
    if compact.startswith("روز"):
        compact = compact[3:]
    if compact.endswith("ها"):
        compact = compact[:-2]

    canonical = {
        "شنبه": "شنبه",
        "یکشنبه": "یکشنبه",
        "دوشنبه": "دوشنبه",
        "سهشنبه": "سه‌شنبه",
        "چهارشنبه": "چهارشنبه",
        "پنجشنبه": "پنجشنبه",
        "جمعه": "جمعه",
    }
    return canonical.get(compact)


def normalize_days(value):
    """روزهای ذخیره‌شده را برای نمایش و فیلتر به قالب استاندارد تبدیل می‌کند."""
    if value is None or value == "":
        return []
    if isinstance(value, (list, tuple, set)):
        raw_parts = list(value)
    else:
        raw_parts = [value]

    result = []
    for raw_part in raw_parts:
        if raw_part is None or not str(raw_part).strip():
            continue
        # سه شنبه / سه-شنبه / سه‌شنبه همگی یک روز محسوب شوند.
        text = str(raw_part).strip()
        text = text.replace("ي", "ی").replace("ى", "ی").replace("ك", "ک")
        text = re.sub(r"سه[\s‌‍\-–—]*شنبه", "سه‌شنبه", text)
        text = re.sub(r"\s+و\s+", ",", text)
        parts = re.split(r"[,،;؛/|+\n\r\-–—]+", text)
        for part in parts:
            if not part.strip():
                continue
            day = normalize_weekday_token(part)
            if not day:
                raise ValueError(f"روز نامعتبر است: {part.strip()}")
            if day not in result:
                result.append(day)
    return result


def parse_excel_days(value):
    """روزهای یک سلول اکسل را به نام‌های استاندارد روزهای هفته تبدیل می‌کند."""
    if value is None or not str(value).strip():
        raise ValueError("روز برگزاری وارد نشده است")
    try:
        result = normalize_days(value)
    except ValueError:
        raise
    if not result:
        raise ValueError("روز برگزاری وارد نشده است")
    return result


def create_excel_template(file_path):
    """ساخت فایل اکسل استاندارد ورود گروهی کلاس‌ها."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "برنامه کلاس‌ها"
    sheet.sheet_view.rightToLeft = True
    sheet.freeze_panes = "A2"
    sheet.append(EXCEL_HEADERS)

    header_fill = PatternFill("solid", fgColor="17365D")
    header_font = Font(name="Tahoma", size=11, bold=True, color="FFFFFF")
    thin_blue = Side(style="thin", color="B7C9D6")
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(bottom=Side(style="medium", color="5B9BD5"))
    sheet.row_dimensions[1].height = 30

    widths = {"A": 15, "B": 15, "C": 28, "D": 24, "E": 24, "F": 17, "G": 17}
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width

    comments = {
        "A1": "ساعت شروع را به شکل ساعت اکسل یا متن HH:MM وارد کنید؛ نمونه: 08:30",
        "B1": "ساعت پایان باید بعد از ساعت شروع باشد؛ نمونه: 10:00",
        "C1": "نام درس را دقیقاً وارد کنید.",
        "D1": "یک یا چند روز را وارد کنید؛ برای چند روز از ویرگول فارسی استفاده کنید. نمونه: شنبه، دوشنبه",
        "E1": "نام استاد را وارد کنید.",
        "F1": "فقط یکی از دو مقدار عادی یا خصوصی را وارد کنید.",
        "G1": "شماره کلاس باید بین 101 تا 115 باشد."
    }
    for address, comment in comments.items():
        sheet[address].comment = Comment(comment, "Academy Class Manager")

    for row in range(2, 502):
        sheet.cell(row, 1).number_format = "hh:mm"
        sheet.cell(row, 2).number_format = "hh:mm"
        for col in range(1, 8):
            cell = sheet.cell(row, col)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(bottom=thin_blue)
            if row % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F3F7FB")

    class_type_validation = DataValidation(type="list", formula1='"عادی,خصوصی"', allow_blank=True)
    class_type_validation.error = "نوع کلاس فقط می‌تواند عادی یا خصوصی باشد."
    class_type_validation.errorTitle = "نوع کلاس نامعتبر"
    class_type_validation.showErrorMessage = True
    sheet.add_data_validation(class_type_validation)
    class_type_validation.add("F2:F501")

    room_validation = DataValidation(type="list", formula1='"101,102,103,104,105,106,107,108,109,110,111,112,113,114,115"', allow_blank=True)
    room_validation.error = "شماره کلاس باید بین 101 تا 115 باشد."
    room_validation.errorTitle = "شماره کلاس نامعتبر"
    room_validation.showErrorMessage = True
    sheet.add_data_validation(room_validation)
    room_validation.add("G2:G501")

    sheet.auto_filter.ref = "A1:G501"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.tabColor = "1D4ED8"

    guide = workbook.create_sheet("راهنمای تکمیل")
    guide.sheet_view.rightToLeft = True
    guide.column_dimensions["A"].width = 27
    guide.column_dimensions["B"].width = 90
    guide.merge_cells("A1:B1")
    guide["A1"] = "راهنمای ورود برنامه کلاس‌ها از اکسل"
    guide["A1"].font = Font(name="Tahoma", size=14, bold=True, color="FFFFFF")
    guide["A1"].fill = PatternFill("solid", fgColor="17365D")
    guide["A1"].alignment = Alignment(horizontal="center", vertical="center")
    guide.row_dimensions[1].height = 32
    instructions = [
        ("هر ردیف", "هر ردیف در شیت «برنامه کلاس‌ها» فقط مربوط به یک کلاس است."),
        ("ساعت‌ها", "ساعت شروع و پایان را مانند 08:30 وارد کنید. ساعت پایان باید بعد از ساعت شروع باشد."),
        ("روز", "برای یک روز بنویسید: شنبه. برای چند روز در همان سلول بنویسید: شنبه، دوشنبه، چهارشنبه."),
        ("نام درس", "نام درس را در ستون نام درس وارد کنید؛ این ستون فقط یک بار وجود دارد."),
        ("نام استاد", "نام استاد را در ستون نام استاد وارد کنید."),
        ("نوع کلاس", "مقدار مجاز: عادی یا خصوصی. اگر خالی بماند، عادی در نظر گرفته می‌شود."),
        ("شماره کلاس", "شماره کلاس باید یکی از اعداد 101 تا 115 باشد."),
        ("تداخل", "اگر اتاق در همان روز و بازه زمانی برای کلاس دیگری رزرو باشد، آن ردیف وارد نمی‌شود."),
        ("ردیف نامعتبر", "ردیف‌های ناقص یا دارای ساعت، روز، نوع کلاس یا شماره کلاس نامعتبر، وارد نمی‌شوند و در گزارش به شما اعلام می‌شوند."),
        ("عنوان ستون‌ها", "نام ستون‌های ردیف اول را تغییر ندهید و ردیف اول را حذف نکنید."),
        ("ورود به برنامه", "در برنامه وارد پنل مدیریت شوید و دکمه «ورود گروهی از اکسل» را بزنید.")
    ]
    for row_index, (label, description) in enumerate(instructions, start=3):
        guide.cell(row_index, 1, label)
        guide.cell(row_index, 2, description)
        guide.cell(row_index, 1).font = Font(name="Tahoma", size=10, bold=True, color="17365D")
        guide.cell(row_index, 2).font = Font(name="Tahoma", size=10, color="263238")
        for col in (1, 2):
            guide.cell(row_index, col).alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
            guide.cell(row_index, col).border = Border(bottom=thin_blue)
            if row_index % 2:
                guide.cell(row_index, col).fill = PatternFill("solid", fgColor="F3F7FB")
        guide.row_dimensions[row_index].height = 32

    guide["A16"] = "نمونه برای درک نحوه تکمیل (این نمونه را در شیت اصلی وارد نکنید)"
    guide["A16"].font = Font(name="Tahoma", size=10, bold=True, color="C00000")
    guide["A17"] = "ساعت شروع"
    guide["B17"] = "08:30"
    guide["A18"] = "ساعت پایان"
    guide["B18"] = "10:00"
    guide["A19"] = "نام درس"
    guide["B19"] = "پایتون مقدماتی"
    guide["A20"] = "روز"
    guide["B20"] = "شنبه، دوشنبه"
    guide["A21"] = "نام استاد"
    guide["B21"] = "علی رضایی"
    guide["A22"] = "نوع کلاس"
    guide["B22"] = "عادی"
    guide["A23"] = "شماره کلاس"
    guide["B23"] = "101"
    for row in range(17, 24):
        for col in (1, 2):
            guide.cell(row, col).alignment = Alignment(horizontal="right", vertical="center")
            guide.cell(row, col).border = Border(bottom=thin_blue)

    workbook.properties.title = "قالب ورود برنامه کلاس‌های آموزشگاه"
    workbook.properties.subject = "قالب استاندارد ورود گروهی کلاس‌ها"
    workbook.save(file_path)


def find_room_conflict_in_classes(classes, room_no, start_time, end_time, days, exclude_id=None):
    for row in classes:
        if int(row.get("room_no", 0)) != int(room_no):
            continue
        if exclude_id is not None and int(row.get("id", -1)) == int(exclude_id):
            continue
        try:
            existing_days = set(normalize_days(row.get("days") or WEEKDAYS))
        except ValueError:
            existing_days = set()
        candidate_days = set(normalize_days(days))
        if not (candidate_days & existing_days):
            continue
        if start_time < row["end_time"] and end_time > row["start_time"]:
            return row
    return None


APP_STYLE = """
QMainWindow, QWidget {
    background: #f4f6fa;
    color: #1f2937;
    font-family: Tahoma;
    font-size: 10pt;
}
QLabel#mainTitle {
    font-size: 19pt;
    font-weight: bold;
    color: #172554;
}
QLabel#subtitle {
    color: #64748b;
    font-size: 9pt;
}
QLabel#roleBadge {
    background: #e0e7ff;
    color: #3730a3;
    border-radius: 12px;
    padding: 8px 16px;
    font-weight: bold;
}
QLabel#countLabel {
    color: #475569;
    font-weight: bold;
    padding: 6px;
}
QLabel#dialogTitle {
    font-size: 15pt;
    font-weight: bold;
    color: #172554;
}
QLabel#appFooter {
    color: #64748b;
    font-size: 5pt;
    padding-top: 5px;
    padding-bottom: 3px;
}
QLineEdit, QComboBox, QTimeEdit {
    background: white;
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    padding: 9px;
    min-height: 22px;
}
QLineEdit:focus, QComboBox:focus, QTimeEdit:focus {
    border: 1px solid #2563eb;
}
QPushButton {
    background: white;
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    padding: 10px 15px;
    min-height: 20px;
    color: #1e293b;
    font-weight: bold;
}
QPushButton:hover {
    background: #eff6ff;
    border-color: #93c5fd;
}
QPushButton#primaryButton {
    background: #1d4ed8;
    border: 1px solid #1d4ed8;
    color: white;
}
QPushButton#primaryButton:hover {
    background: #1e40af;
}
QPushButton#dangerButton {
    color: #b91c1c;
    border-color: #fecaca;
    background: #fff7f7;
}
QPushButton#dangerButton:hover {
    background: #fee2e2;
}
QTableWidget {
    background: white;
    alternate-background-color: #f8fafc;
    border: 1px solid #dbe2ea;
    border-radius: 10px;
    gridline-color: #e2e8f0;
    selection-background-color: #dbeafe;
    selection-color: #1e3a8a;
}
QTableWidget::item { padding: 7px; }
QHeaderView::section {
    background: #eaf0f8;
    color: #334155;
    border: none;
    border-bottom: 1px solid #cbd5e1;
    padding: 10px 6px;
    font-weight: bold;
}
QStatusBar {
    background: #eef2f7;
    color: #64748b;
}
QDialog { background: #f8fafc; }
"""


def make_logo_label(size=72):
    label = QLabel()
    label.setFixedSize(size, size)
    label.setAlignment(Qt.AlignmentFlag.AlignCenter)

    pixmap = QPixmap(str(LOGO_PATH))
    if not pixmap.isNull():
        label.setPixmap(
            pixmap.scaled(
                size, size,
                Qt.AspectRatioMode.KeepAspectRatio,
                Qt.TransformationMode.SmoothTransformation
            )
        )
    else:
        label.setText("IT")
        label.setStyleSheet(
            "background:#a5dcf5;color:#172554;border-radius:10px;"
            "font-size:18pt;font-weight:bold;"
        )
    return label


def add_brand_header(layout, title, subtitle=None, logo_size=68):
    """لوگو و عنوان مشترک برای تمام پنجره‌های برنامه."""
    row = QHBoxLayout()
    row.setSpacing(12)

    row.addWidget(make_logo_label(logo_size))

    text_col = QVBoxLayout()
    heading = QLabel(title)
    heading.setObjectName("dialogTitle")
    text_col.addWidget(heading)

    if subtitle:
        sub = QLabel(subtitle)
        sub.setWordWrap(True)
        sub.setStyleSheet("color:#64748b;font-size:9pt;")
        text_col.addWidget(sub)

    row.addLayout(text_col, 1)
    layout.addLayout(row)


def add_footer(layout):
    footer = QLabel(FOOTER_TEXT)
    footer.setObjectName("appFooter")
    footer.setAlignment(Qt.AlignmentFlag.AlignCenter)
    font = QFont("Tahoma")
    font.setPointSizeF(5.0)
    footer.setFont(font)
    footer.setTextInteractionFlags(
        Qt.TextInteractionFlag.TextSelectableByMouse
    )
    layout.addWidget(footer)
    return footer


def default_data():
    return {"admin": None, "classes": [], "next_id": 1}


def load_data():
    if not DATA_PATH.exists():
        return default_data()

    try:
        with DATA_PATH.open("r", encoding="utf-8") as file:
            data = json.load(file)

        if not isinstance(data, dict):
            raise ValueError("ساختار فایل اطلاعات معتبر نیست.")

        data.setdefault("admin", None)
        data.setdefault("classes", [])
        data.setdefault("next_id", 1)

        if not isinstance(data["classes"], list):
            raise ValueError("فهرست کلاس‌ها معتبر نیست.")

        # مهاجرت خودکار داده‌های نسخه قبلی: «اختیاری» به «خصوصی» تبدیل می‌شود.
        migrated = False
        for class_row in data["classes"]:
            if isinstance(class_row, dict) and class_row.get("class_type") == "اختیاری":
                class_row["class_type"] = "خصوصی"
                migrated = True
        if migrated:
            save_data(data)

        return data
    except (json.JSONDecodeError, OSError, ValueError) as exc:
        raise RuntimeError(
            f"خطا در خواندن فایل اطلاعات:\n{DATA_PATH}\n\n{exc}"
        )


def save_data(data):
    DATA_PATH.parent.mkdir(parents=True, exist_ok=True)
    temp_path = None

    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            dir=DATA_PATH.parent,
            prefix="academy_tmp_",
            suffix=".json",
            delete=False
        ) as file:
            json.dump(data, file, ensure_ascii=False, indent=2)
            file.flush()
            os.fsync(file.fileno())
            temp_path = Path(file.name)

        os.replace(temp_path, DATA_PATH)
    except OSError:
        if temp_path and temp_path.exists():
            try:
                temp_path.unlink()
            except OSError:
                pass
        raise


def reset_legacy_admin_password_once():
    """رمز نسخه‌های قبلی را فقط یک‌بار پاک می‌کند؛ اطلاعات کلاس‌ها حفظ می‌شوند."""
    data = load_data()
    current_version = int(data.get("admin_password_reset_version", 0) or 0)

    if current_version < PASSWORD_RESET_MIGRATION_VERSION:
        data["admin"] = None
        data["admin_password_reset_version"] = PASSWORD_RESET_MIGRATION_VERSION
        save_data(data)


def hash_password(password, salt, iterations=PBKDF2_ITERATIONS):
    return hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"),
        salt, iterations, dklen=32
    )


def admin_exists():
    return load_data().get("admin") is not None


def create_admin(username, password):
    data = load_data()
    salt = os.urandom(16)
    data["admin"] = {
        "username": username,
        "salt": salt.hex(),
        "password_hash": hash_password(password, salt).hex(),
        "iterations": PBKDF2_ITERATIONS
    }
    save_data(data)


def verify_admin(username, password):
    admin = load_data().get("admin")
    if not admin or username.strip() != admin["username"]:
        return False

    salt = bytes.fromhex(admin["salt"])
    stored_hash = bytes.fromhex(admin["password_hash"])
    iterations = int(admin.get("iterations", PBKDF2_ITERATIONS))
    candidate = hash_password(password, salt, iterations)
    return hmac.compare_digest(candidate, stored_hash)


def update_admin_password(password):
    data = load_data()
    if not data.get("admin"):
        raise RuntimeError("حساب مدیر تعریف نشده است.")

    salt = os.urandom(16)
    data["admin"]["salt"] = salt.hex()
    data["admin"]["password_hash"] = hash_password(password, salt).hex()
    data["admin"]["iterations"] = PBKDF2_ITERATIONS
    save_data(data)


def find_room_conflict(room_no, start_time, end_time, days, exclude_id=None):
    return find_room_conflict_in_classes(
        load_data()["classes"], room_no, start_time, end_time, days, exclude_id
    )



class AppMessageDialog(QDialog):
    def __init__(self, parent, title, message, question=False):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setWindowIcon(QIcon(str(ICON_PATH)))
        self.setMinimumWidth(390)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        add_brand_header(layout, title, logo_size=58)

        label = QLabel(message)
        label.setWordWrap(True)
        layout.addWidget(label)

        buttons = QDialogButtonBox()
        if question:
            buttons.setStandardButtons(
                QDialogButtonBox.StandardButton.Yes |
                QDialogButtonBox.StandardButton.No
            )
            buttons.button(QDialogButtonBox.StandardButton.Yes).setText("بله")
            buttons.button(QDialogButtonBox.StandardButton.No).setText("خیر")
            buttons.button(QDialogButtonBox.StandardButton.Yes).clicked.connect(self.accept)
            buttons.button(QDialogButtonBox.StandardButton.No).clicked.connect(self.reject)
        else:
            buttons.setStandardButtons(QDialogButtonBox.StandardButton.Ok)
            buttons.button(QDialogButtonBox.StandardButton.Ok).setText("متوجه شدم")
            buttons.accepted.connect(self.accept)

        layout.addWidget(buttons)
        add_footer(layout)


def show_message(parent, title, message):
    AppMessageDialog(parent, title, message).exec()


def ask_confirmation(parent, title, message):
    dialog = AppMessageDialog(parent, title, message, question=True)
    return dialog.exec() == QDialog.DialogCode.Accepted


class PasswordSetupDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("تعریف رمز عبور مدیر")
        self.setWindowIcon(QIcon(str(ICON_PATH)))
        self.setMinimumWidth(400)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        add_brand_header(
            layout,
            "ساخت حساب مدیر",
            "برای فعال شدن پنل مدیریت، رمز عبور تعیین کنید. نام کاربری مدیر: admin",
            logo_size=72
        )

        form = QFormLayout()
        self.password = QLineEdit()
        self.password.setEchoMode(QLineEdit.EchoMode.Password)
        self.password.setPlaceholderText("حداقل ۸ نویسه")

        self.confirm = QLineEdit()
        self.confirm.setEchoMode(QLineEdit.EchoMode.Password)
        self.confirm.setPlaceholderText("تکرار رمز عبور")

        form.addRow("رمز عبور:", self.password)
        form.addRow("تکرار رمز:", self.confirm)
        layout.addLayout(form)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok |
            QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("ثبت رمز")
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("خروج")
        buttons.accepted.connect(self.save_password)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        add_footer(layout)

    def save_password(self):
        password = self.password.text()

        if len(password) < 8:
            show_message(self, "رمز نامعتبر", "رمز عبور باید حداقل ۸ نویسه داشته باشد.")
            return

        if password != self.confirm.text():
            show_message(self, "عدم تطابق", "رمز عبور و تکرار آن یکسان نیستند.")
            return

        try:
            create_admin(ADMIN_USERNAME, password)
        except Exception as exc:
            show_message(self, "خطا در ذخیره‌سازی", str(exc))
            return

        self.accept()


class LoginDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("ورود مدیر")
        self.setWindowIcon(QIcon(str(ICON_PATH)))
        self.setMinimumWidth(380)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        add_brand_header(layout, "ورود به پنل مدیریت", logo_size=72)

        form = QFormLayout()
        self.username = QLineEdit(ADMIN_USERNAME)
        self.password = QLineEdit()
        self.password.setEchoMode(QLineEdit.EchoMode.Password)
        self.password.setPlaceholderText("رمز عبور مدیر")
        form.addRow("نام کاربری:", self.username)
        form.addRow("رمز عبور:", self.password)
        layout.addLayout(form)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok |
            QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Ok).setText("ورود")
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("انصراف")
        buttons.accepted.connect(self.check_login)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        add_footer(layout)

    def check_login(self):
        try:
            valid = verify_admin(self.username.text(), self.password.text())
        except Exception as exc:
            show_message(self, "خطا", str(exc))
            return

        if valid:
            self.accept()
        else:
            show_message(self, "ورود ناموفق", "نام کاربری یا رمز عبور اشتباه است.")


class ClassDialog(QDialog):
    def __init__(self, parent=None, class_data=None):
        super().__init__(parent)
        self.setWindowTitle("ویرایش کلاس" if class_data else "افزودن کلاس")
        self.setWindowIcon(QIcon(str(ICON_PATH)))
        self.setMinimumWidth(430)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        add_brand_header(layout, "مشخصات کلاس", logo_size=68)

        form = QFormLayout()

        self.room = QComboBox()
        self.room.addItems([str(n) for n in range(101, 116)])

        self.class_type = QComboBox()
        self.class_type.addItems(["عادی", "خصوصی"])

        self.subject = QLineEdit()
        self.subject.setPlaceholderText("مثلاً پایتون")

        self.teacher = QLineEdit()
        self.teacher.setPlaceholderText("نام استاد")

        # انتخاب روزها با QCheckBox مستقل انجام می‌شود تا کلیک روی متن روز هم
        # مانند کلیک روی مربع، انتخاب را ثبت کند؛ QListWidget قبلی فقط با کلیک
        # روی مربع کوچک تغییر وضعیت می‌داد و ممکن بود کاربر تصور کند روز انتخاب شده است.
        self.weekdays = QWidget()
        self.weekdays.setMinimumHeight(112)
        self.weekdays.setMaximumHeight(132)
        self.weekdays.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        self.weekdays.setStyleSheet(
            "QWidget { background:white; border:1px solid #cbd5e1; border-radius:8px; }"
            "QCheckBox { border:none; padding:3px 6px; spacing:6px; }"
        )
        weekdays_layout = QGridLayout(self.weekdays)
        weekdays_layout.setContentsMargins(6, 4, 6, 4)
        weekdays_layout.setHorizontalSpacing(14)
        weekdays_layout.setVerticalSpacing(3)

        self.weekday_names = [
            "شنبه", "یکشنبه", "دوشنبه", "سه‌شنبه",
            "چهارشنبه", "پنجشنبه", "جمعه"
        ]
        self.weekday_checkboxes = {}
        for index, day in enumerate(self.weekday_names):
            checkbox = QCheckBox(day)
            checkbox.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
            checkbox.setCursor(Qt.CursorShape.PointingHandCursor)
            weekdays_layout.addWidget(checkbox, index // 2, index % 2)
            self.weekday_checkboxes[day] = checkbox

        self.start_time = QTimeEdit()
        self.start_time.setDisplayFormat("HH:mm")
        self.start_time.setTime(QTime(17, 30))
        self.start_time.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        self.start_time.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.end_time = QTimeEdit()
        self.end_time.setDisplayFormat("HH:mm")
        self.end_time.setTime(QTime(22, 0))
        self.end_time.setLayoutDirection(Qt.LayoutDirection.LeftToRight)
        self.end_time.setAlignment(Qt.AlignmentFlag.AlignCenter)

        form.addRow("شماره کلاس:", self.room)
        form.addRow("نوع کلاس:", self.class_type)
        form.addRow("نام درس:", self.subject)
        form.addRow("نام استاد:", self.teacher)
        form.addRow("روزهای برگزاری:", self.weekdays)
        form.addRow("ساعت شروع:", self.start_time)
        form.addRow("ساعت پایان:", self.end_time)
        layout.addLayout(form)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save |
            QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Save).setText("ذخیره")
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("انصراف")
        buttons.accepted.connect(self.validate_and_accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        add_footer(layout)

        if class_data:
            self.room.setCurrentText(str(class_data["room_no"]))
            self.class_type.setCurrentText(class_data["class_type"])
            self.subject.setText(class_data["subject"])
            self.teacher.setText(class_data["teacher"])
            selected_days = set(normalize_days(class_data.get("days") or self.weekday_names))
            for day, checkbox in self.weekday_checkboxes.items():
                checkbox.setChecked(day in selected_days)
            self.start_time.setTime(QTime.fromString(class_data["start_time"], "HH:mm"))
            self.end_time.setTime(QTime.fromString(class_data["end_time"], "HH:mm"))

    def validate_and_accept(self):
        if not self.subject.text().strip():
            show_message(self, "اطلاعات ناقص", "نام درس را وارد کنید.")
            return

        if not self.teacher.text().strip():
            show_message(self, "اطلاعات ناقص", "نام استاد را وارد کنید.")
            return

        if not self.get_selected_days():
            show_message(self, "اطلاعات ناقص", "حداقل یک روز برای برگزاری کلاس انتخاب کنید.")
            return

        if self.start_time.time() >= self.end_time.time():
            show_message(self, "ساعت نامعتبر", "ساعت پایان باید بعد از ساعت شروع باشد.")
            return

        self.accept()

    def get_selected_days(self):
        # از وضعیت واقعی چک‌باکس‌ها می‌خوانیم؛ کلیک روی متن یا مربع هر دو معتبرند.
        return [
            day for day in self.weekday_names
            if self.weekday_checkboxes[day].isChecked()
        ]

    def get_data(self):
        return {
            "room_no": int(self.room.currentText()),
            "class_type": self.class_type.currentText(),
            "subject": self.subject.text().strip(),
            "teacher": self.teacher.text().strip(),
            "days": self.get_selected_days(),
            "start_time": self.start_time.time().toString("HH:mm"),
            "end_time": self.end_time.time().toString("HH:mm")
        }


class ChangePasswordDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("تغییر رمز مدیر")
        self.setWindowIcon(QIcon(str(ICON_PATH)))
        self.setMinimumWidth(410)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        layout = QVBoxLayout(self)
        add_brand_header(layout, "تغییر رمز عبور مدیر", logo_size=68)

        form = QFormLayout()

        self.old_password = QLineEdit()
        self.old_password.setEchoMode(QLineEdit.EchoMode.Password)

        self.new_password = QLineEdit()
        self.new_password.setEchoMode(QLineEdit.EchoMode.Password)

        self.confirm_password = QLineEdit()
        self.confirm_password.setEchoMode(QLineEdit.EchoMode.Password)

        form.addRow("رمز فعلی:", self.old_password)
        form.addRow("رمز جدید:", self.new_password)
        form.addRow("تکرار رمز جدید:", self.confirm_password)
        layout.addLayout(form)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save |
            QDialogButtonBox.StandardButton.Cancel
        )
        buttons.button(QDialogButtonBox.StandardButton.Save).setText("تغییر رمز")
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("انصراف")
        buttons.accepted.connect(self.validate_and_accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        add_footer(layout)

    def validate_and_accept(self):
        try:
            if not verify_admin(ADMIN_USERNAME, self.old_password.text()):
                show_message(self, "خطا", "رمز فعلی اشتباه است.")
                return

            if len(self.new_password.text()) < 8:
                show_message(self, "رمز نامعتبر", "رمز جدید باید حداقل ۸ نویسه داشته باشد.")
                return

            if self.new_password.text() != self.confirm_password.text():
                show_message(self, "عدم تطابق", "تکرار رمز جدید صحیح نیست.")
                return

            update_admin_password(self.new_password.text())

        except Exception as exc:
            show_message(self, "خطا", str(exc))
            return

        show_message(self, "انجام شد", "رمز مدیر با موفقیت تغییر کرد.")
        self.accept()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.is_admin = False

        self.setWindowTitle(APP_NAME)
        self.setWindowIcon(QIcon(str(ICON_PATH)))
        self.resize(1100, 720)
        self.setMinimumSize(920, 600)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(24, 18, 24, 10)
        root.setSpacing(13)

        # سربرگ همراه لوگو
        header = QHBoxLayout()
        header.setSpacing(14)
        header.addWidget(make_logo_label(88))

        title_box = QVBoxLayout()
        title = QLabel("سامانه مدیریت کلاس‌های آموزشگاه")
        title.setObjectName("mainTitle")

        subtitle = QLabel(
            "مجتمع فنی تهران نمایندگی اکباتان | نمایش و مدیریت برنامه کلاس‌ها"
        )
        subtitle.setObjectName("subtitle")

        title_box.addWidget(title)
        title_box.addWidget(subtitle)
        header.addLayout(title_box)
        header.addStretch()

        self.role_label = QLabel("حالت مشاهده")
        self.role_label.setObjectName("roleBadge")
        header.addWidget(self.role_label)
        root.addLayout(header)

        line = QFrame()
        line.setFrameShape(QFrame.Shape.HLine)
        line.setStyleSheet("color:#dbe2ea;")
        root.addWidget(line)

        # جست‌وجو
        search_row = QHBoxLayout()
        self.search = QLineEdit()
        self.search.setPlaceholderText(
            "جست‌وجو بر اساس شماره کلاس، درس یا نام استاد..."
        )
        self.search.textChanged.connect(self.refresh_table)

        self.day_filter = QComboBox()
        self.day_filter.addItem("همه روزها")
        self.day_filter.addItems([
            "شنبه", "یکشنبه", "دوشنبه", "سه‌شنبه",
            "چهارشنبه", "پنجشنبه", "جمعه"
        ])
        self.day_filter.addItem("روز تعریف‌نشده")
        self.day_filter.setMinimumWidth(145)
        self.day_filter.currentTextChanged.connect(self.refresh_table)

        self.count_label = QLabel("۰ کلاس")
        self.count_label.setObjectName("countLabel")

        self.print_button = QPushButton("چاپ برنامه")
        self.print_button.clicked.connect(self.print_schedule)

        self.template_button = QPushButton("ساخت قالب اکسل")
        self.template_button.clicked.connect(self.save_excel_template)

        search_row.addWidget(self.search, 1)
        search_row.addWidget(QLabel("فیلتر روز:"))
        search_row.addWidget(self.day_filter)
        search_row.addWidget(self.template_button)
        search_row.addWidget(self.print_button)
        search_row.addWidget(self.count_label)
        root.addLayout(search_row)

        # جدول کلاس‌ها
        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels([
            "شماره کلاس", "نوع کلاس", "نام درس",
            "نام استاد", "روزهای برگزاری", "ساعت شروع", "ساعت پایان"
        ])
        self.table.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setVisible(False)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.horizontalHeader().setMinimumHeight(42)
        self.table.verticalHeader().setDefaultSectionSize(42)
        root.addWidget(self.table, 1)

        # دکمه‌ها
        actions = QHBoxLayout()

        self.login_button = QPushButton("ورود مدیر")
        self.login_button.setObjectName("primaryButton")
        self.login_button.clicked.connect(self.login_admin)

        self.add_button = QPushButton("＋ افزودن کلاس")
        self.add_button.setObjectName("primaryButton")
        self.add_button.clicked.connect(self.add_class)

        self.edit_button = QPushButton("ویرایش کلاس")
        self.edit_button.clicked.connect(self.edit_class)

        self.delete_button = QPushButton("حذف کلاس")
        self.delete_button.setObjectName("dangerButton")
        self.delete_button.clicked.connect(self.delete_class)

        self.import_button = QPushButton("ورود گروهی از اکسل")
        self.import_button.setObjectName("primaryButton")
        self.import_button.clicked.connect(self.import_from_excel)

        self.password_button = QPushButton("تغییر رمز")
        self.password_button.clicked.connect(self.change_password)

        self.logout_button = QPushButton("خروج از پنل مدیر")
        self.logout_button.clicked.connect(self.logout_admin)

        for button in (
            self.add_button, self.edit_button, self.delete_button,
            self.import_button, self.password_button, self.logout_button
        ):
            button.setVisible(False)

        actions.addWidget(self.login_button)
        actions.addWidget(self.add_button)
        actions.addWidget(self.edit_button)
        actions.addWidget(self.delete_button)
        actions.addWidget(self.import_button)
        actions.addStretch()
        actions.addWidget(self.password_button)
        actions.addWidget(self.logout_button)
        root.addLayout(actions)

        add_footer(root)

        self.statusBar().showMessage(f"فایل اطلاعات: {DATA_PATH}")
        self.refresh_table()

    def refresh_table(self):
        try:
            classes = load_data()["classes"]
        except Exception as exc:
            show_message(self, "خطا در خواندن اطلاعات", str(exc))
            classes = []

        query = self.search.text().strip().casefold()
        selected_day = self.day_filter.currentText()
        selected_day_normalized = (
            normalize_weekday_token(selected_day)
            if selected_day not in ("همه روزها", "روز تعریف‌نشده")
            else selected_day
        )
        # ترتیب نمایش همیشه بر اساس ساعت شروع از صبح تا شب است.
        classes = sorted(
            classes,
            key=lambda x: (x.get("start_time", "00:00"), x.get("end_time", "00:00"), int(x.get("room_no", 0)))
        )

        filtered = []
        for row in classes:
            try:
                row_days = normalize_days(row.get("days") or [])
            except ValueError:
                # رکوردهای قدیمی/دستی با روز نامعتبر در فیلتر روز تعریف‌نشده قرار می‌گیرند.
                row_days = []
            searchable = " ".join([
                str(row["room_no"]), row["class_type"],
                row["subject"], row["teacher"],
                " ".join(row_days),
                row["start_time"], row["end_time"]
            ]).casefold()

            matches_text = not query or query in searchable
            if selected_day == "همه روزها":
                matches_day = True
            elif selected_day == "روز تعریف‌نشده":
                matches_day = not row_days
            else:
                matches_day = selected_day_normalized in row_days

            if matches_text and matches_day:
                filtered.append(row)

        self.table.setRowCount(len(filtered))

        for row_index, row in enumerate(filtered):
            values = [
                str(row["room_no"]), row["class_type"],
                row["subject"], row["teacher"],
                "، ".join(normalize_days(row.get("days") or [])) or "تعریف‌نشده",
                row["start_time"], row["end_time"]
            ]

            for col_index, value in enumerate(values):
                item = QTableWidgetItem(value)
                item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)

                if col_index == 0:
                    item.setData(
                        Qt.ItemDataRole.UserRole,
                        int(row["id"])
                    )

                self.table.setItem(row_index, col_index, item)

        self.count_label.setText(
            f"{len(filtered)} کلاس از {len(classes)} کلاس"
        )

    def print_schedule(self):
        """چاپ برنامه با لوگوی ۳×۴ سانتی‌متری در بالای سمت راست."""
        rows = []
        for row_index in range(self.table.rowCount()):
            values = [
                self.table.item(row_index, col).text()
                if self.table.item(row_index, col) else ""
                for col in range(self.table.columnCount())
            ]
            rows.append(values)

        if not rows:
            show_message(self, "چاپ برنامه", "برای چاپ، کلاسی در فهرست وجود ندارد.")
            return

        headers = [
            self.table.horizontalHeaderItem(col).text()
            for col in range(self.table.columnCount())
        ]
        selected_day = self.day_filter.currentText()
        title = "برنامه کلاس‌های آموزشگاه"
        subtitle = f"فیلتر روز: {selected_day} | تعداد کلاس‌ها: {len(rows)}"

        header_html = "".join(
            f"<th>{html.escape(str(value))}</th>" for value in headers
        )
        body_html = ""
        for values in rows:
            cells = "".join(
                f"<td>{html.escape(str(value))}</td>" for value in values
            )
            body_html += f"<tr>{cells}</tr>"

        document = QTextDocument()
        document.setDefaultFont(QFont("Tahoma", 8))
        # ابعاد قاب لوگو: ۳×۴ سانتی‌متر در وضوح ۳۰۰ DPI.
        logo_src = ""
        logo_width_pt = 3 * 72 / 2.54
        logo_height_pt = 4 * 72 / 2.54

        if LOGO_PATH.exists():
            original_logo = QImage(str(LOGO_PATH))
            if not original_logo.isNull():
                canvas_width = round(3 / 2.54 * 300)
                canvas_height = round(4 / 2.54 * 300)
                background_color = original_logo.pixelColor(
                    min(20, original_logo.width() - 1),
                    min(20, original_logo.height() - 1)
                )
                logo_canvas = QImage(
                    canvas_width,
                    canvas_height,
                    QImage.Format.Format_RGB32
                )
                logo_canvas.fill(background_color)

                dots_per_meter = round(300 / 0.0254)
                logo_canvas.setDotsPerMeterX(dots_per_meter)
                logo_canvas.setDotsPerMeterY(dots_per_meter)

                # نسبت اصلی تصویر حفظ می‌شود و لوگو داخل قاب ۳×۴ قرار می‌گیرد.
                fitted_logo = original_logo.scaled(
                    canvas_width,
                    canvas_height,
                    Qt.AspectRatioMode.KeepAspectRatio,
                    Qt.TransformationMode.SmoothTransformation
                )

                painter = QPainter(logo_canvas)
                x = (canvas_width - fitted_logo.width()) // 2
                y = (canvas_height - fitted_logo.height()) // 2
                painter.drawImage(x, y, fitted_logo)
                painter.end()

                logo_url = QUrl.fromLocalFile(str(LOGO_PATH.resolve()))
                document.addResource(
                    QTextDocument.ResourceType.ImageResource,
                    logo_url,
                    logo_canvas
                )
                logo_src = html.escape(logo_url.toString(), quote=True)

        document.setHtml(f"""
        <html>
        <head>
        <meta charset="utf-8">
        <style>
            body {{ direction: rtl; font-family: Tahoma; color: #172554; }}

            /* لوگو در گوشه بالا-راست و عنوان در مرکز صفحه */
            .print-header {{
                width: 100%;
                border-collapse: collapse;
                table-layout: fixed;
                margin-bottom: 8px;
                direction: rtl;
            }}
            .print-header td {{
                border: none;
                padding: 0;
                vertical-align: middle;
            }}
            .logo-cell {{
                width: 90pt;
                text-align: right;
                vertical-align: top;
            }}
            .logo-cell img {{
                width: 1.5cm;
                height: 2cm;
                max-width: 1.5cm;
                max-height: 2cm;
            }}
            .title-cell {{ text-align: center; }}
            .balance-cell {{ width: 90pt; }}

            h2 {{ text-align: center; margin: 2px 0 3px 0; font-size: 10pt; }}
            .subtitle {{ text-align: center; color: #475569; margin: 0 0 3px 0; font-size: 10pt; }}
            .creator {{
                text-align: center;
                font-family: Tahoma;
                font-size: 8pt;
                font-weight: bold;
                color: #172554;
                padding: 1px;
                margin: 4px 0 0 0;
            }}

            
            .schedule {{
                width: 100%;
                table-layout: fixed;
                border-collapse: collapse;
                margin-left: auto;
                margin-right: auto;
            }}
            .schedule th, .schedule td {{
                border: 0.5px solid #64748b;
                padding: 1.2px 2.4px;
                text-align: center;
                font-family: Tahoma;
                font-size: 7.2pt;
                white-space: nowrap;
            }}
            th {{ background: #eaf0f8; font-weight: bold; }}

            .organization-top {{
                text-align: center;
                font-family: Tahoma;
                font-size: 11pt;
                font-weight: bold;
                color: #475569;
                margin: 4px 0 9px 0;
            }}
        </style>
        </head>
        <body>
            <table class="print-header" dir="rtl">
                <tr>
                    <td class="logo-cell">{f'<img src="{logo_src}" width="56" height="76" style="width:2cm;height:3cm;max-width:2cm;max-height:3cm;" />' if logo_src else ''}</td>
                    <td class="title-cell">
                        <h2>{html.escape(title)}</h2>
                        <p class="subtitle">{html.escape(subtitle)}</p>
                    </td>
                    <td class="balance-cell"></td>
                </tr>
            </table>

            <div class="organization-top">مجتمع فنی تهران نمایندگی اکباتان</div>

            <table class="schedule" align="center" width="100%" dir="rtl">
                <thead><tr>{header_html}</tr></thead>
                <tbody>{body_html}</tbody>
            </table>

            <p class="creator">ساخته شده توسط فریبرز صاحب اختیاری</p>
        </body>
        </html>
        """)

        printer = QPrinter(QPrinter.PrinterMode.HighResolution)

        printer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
        printer.setPageOrientation(QPageLayout.Orientation.Landscape)

        printer.setPageMargins(
            QMarginsF(4, 4, 4, 4),
            QPageLayout.Unit.Millimeter
        )
        printer.setDocName("Academy Class Schedule")
        dialog = QPrintDialog(printer, self)
        dialog.setWindowTitle("چاپ برنامه کلاس‌ها")
        if dialog.exec() == QDialog.DialogCode.Accepted:
            document.setPageSize(printer.pageLayout().paintRect(QPageLayout.Unit.Point).size())
            document.print(printer)

    def save_excel_template(self):
        path, _ = QFileDialog.getSaveFileName(
            self,
            "ذخیره قالب اکسل برنامه کلاس‌ها",
            "قالب_برنامه_کلاس‌ها.xlsx",
            "Excel Workbook (*.xlsx)"
        )
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            create_excel_template(path)
        except Exception as exc:
            show_message(self, "خطا در ساخت قالب", str(exc))
            return
        show_message(self, "قالب آماده شد", f"فایل قالب اکسل ذخیره شد:\n{path}")

    def import_from_excel(self):
        if not self.is_admin:
            return

        path, _ = QFileDialog.getOpenFileName(
            self,
            "انتخاب فایل اکسل برنامه کلاس‌ها",
            "",
            "Excel Workbook (*.xlsx)"
        )
        if not path:
            return

        try:
            workbook = load_workbook(path, data_only=True, read_only=True)
            sheet = workbook["برنامه کلاس‌ها"] if "برنامه کلاس‌ها" in workbook.sheetnames else workbook.active
            header_values = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
            if not header_values:
                raise ValueError("ردیف عنوان ستون‌ها در فایل اکسل پیدا نشد.")

            header_lookup = {}
            for index, value in enumerate(header_values):
                if value is not None:
                    header_lookup[normalize_header(value)] = index

            aliases = {
                "start_time": ["ساعت شروع", "شروع"],
                "end_time": ["ساعت پایان", "پایان"],
                "subject": ["نام درس", "درس"],
                "days": ["روز", "روز برگزاری", "روزهای برگزاری"],
                "teacher": ["نام استاد", "استاد"],
                "class_type": ["نوع کلاس", "نوع"],
                "room_no": ["شماره کلاس", "کلاس", "شماره اتاق"]
            }
            columns = {}
            for field, names in aliases.items():
                for name in names:
                    key = normalize_header(name)
                    if key in header_lookup:
                        columns[field] = header_lookup[key]
                        break

            required = ["start_time", "end_time", "subject", "days", "teacher", "room_no"]
            missing = [field for field in required if field not in columns]
            if missing:
                workbook.close()
                raise ValueError(
                    "ستون‌های ضروری در فایل پیدا نشدند. از قالب استاندارد برنامه استفاده کنید."
                )

            data = load_data()
            existing_classes = list(data["classes"])
            imported = []
            errors = []
            skipped = 0
            next_id = int(data.get("next_id", 1))

            for excel_row, values in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
                if not values or all(value is None or str(value).strip() == "" for value in values):
                    continue
                try:
                    def cell(field):
                        index = columns.get(field)
                        return values[index] if index is not None and index < len(values) else None

                    start_time = parse_excel_time(cell("start_time"))
                    end_time = parse_excel_time(cell("end_time"))
                    if start_time >= end_time:
                        raise ValueError("ساعت پایان باید بعد از ساعت شروع باشد")

                    subject = str(cell("subject") or "").strip()
                    teacher = str(cell("teacher") or "").strip()
                    if not subject:
                        raise ValueError("نام درس خالی است")
                    if not teacher:
                        raise ValueError("نام استاد خالی است")

                    days = parse_excel_days(cell("days"))
                    room_value = normalize_digits(cell("room_no")).strip()
                    room_number = float(room_value)
                    if not room_number.is_integer():
                        raise ValueError("شماره کلاس باید عدد صحیح باشد")
                    room_no = int(room_number)
                    if room_no < 101 or room_no > 115:
                        raise ValueError("شماره کلاس باید بین 101 تا 115 باشد")

                    class_type = str(cell("class_type") or "عادی").strip()
                    class_type = class_type.replace("ي", "ی").replace("ك", "ک")
                    if not class_type:
                        class_type = "عادی"
                    if class_type == "اختیاری":
                        class_type = "خصوصی"  # سازگاری با فایل‌های اکسل قدیمی
                    if class_type not in ("عادی", "خصوصی"):
                        raise ValueError("نوع کلاس باید عادی یا خصوصی باشد")

                    conflict = find_room_conflict_in_classes(
                        existing_classes + imported,
                        room_no, start_time, end_time, days
                    )
                    if conflict:
                        raise ValueError(
                            f"تداخل زمانی با کلاس اتاق {room_no} در روز مشترک وجود دارد"
                        )

                    imported.append({
                        "id": next_id,
                        "room_no": room_no,
                        "class_type": class_type,
                        "subject": subject,
                        "teacher": teacher,
                        "days": days,
                        "start_time": start_time,
                        "end_time": end_time
                    })
                    next_id += 1
                except Exception as row_error:
                    skipped += 1
                    if len(errors) < 15:
                        errors.append(f"ردیف {excel_row}: {row_error}")

            workbook.close()
            if imported:
                data["classes"].extend(imported)
                data["next_id"] = next_id
                save_data(data)
                self.refresh_table()

            summary = (
                f"تعداد کلاس‌های ثبت‌شده: {len(imported)}\n"
                f"تعداد ردیف‌های ردشده: {skipped}"
            )
            if errors:
                summary += "\n\nجزئیات موارد ردشده:\n" + "\n".join(errors)
                if skipped > len(errors):
                    summary += f"\nو {skipped - len(errors)} مورد دیگر..."
            show_message(self, "نتیجه ورود اکسل", summary)

        except Exception as exc:
            show_message(self, "خطا در خواندن اکسل", str(exc))

    def set_admin_mode(self, enabled):
        self.is_admin = enabled
        self.login_button.setVisible(not enabled)

        for button in (
            self.add_button, self.edit_button, self.delete_button,
            self.import_button, self.password_button, self.logout_button
        ):
            button.setVisible(enabled)

        if enabled:
            self.role_label.setText("پنل مدیریت فعال است")
            self.role_label.setStyleSheet(
                "background:#dcfce7;color:#166534;"
                "border-radius:12px;padding:8px 16px;font-weight:bold;"
            )
            self.statusBar().showMessage("وارد پنل مدیریت شده‌اید.")
        else:
            self.role_label.setText("حالت مشاهده")
            self.role_label.setStyleSheet("")
            self.statusBar().showMessage("حالت مشاهده")

    def login_admin(self):
        dialog = LoginDialog(self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.set_admin_mode(True)

    def logout_admin(self):
        self.set_admin_mode(False)
        self.table.clearSelection()

    def selected_class_id(self):
        row = self.table.currentRow()
        if row < 0:
            return None
        item = self.table.item(row, 0)
        return item.data(Qt.ItemDataRole.UserRole) if item else None

    def add_class(self):
        if not self.is_admin:
            return

        dialog = ClassDialog(self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return

        item = dialog.get_data()

        if find_room_conflict(
            item["room_no"], item["start_time"], item["end_time"],
            item["days"]
        ):
            show_message(
                self, "تداخل زمانی",
                f"در کلاس {item['room_no']} در این بازه زمانی کلاس دیگری ثبت شده است."
            )
            return

        try:
            data = load_data()
            item["id"] = int(data.get("next_id", 1))
            data["next_id"] = item["id"] + 1
            data["classes"].append(item)
            save_data(data)
        except Exception as exc:
            show_message(self, "خطا در ذخیره‌سازی", str(exc))
            return

        self.refresh_table()
        show_message(self, "ثبت شد", "کلاس با موفقیت اضافه شد.")

    def edit_class(self):
        if not self.is_admin:
            return

        class_id = self.selected_class_id()
        if class_id is None:
            show_message(self, "انتخاب کلاس", "ابتدا یک کلاس را از جدول انتخاب کنید.")
            return

        try:
            data = load_data()
            existing = next(
                (x for x in data["classes"] if int(x["id"]) == int(class_id)),
                None
            )
        except Exception as exc:
            show_message(self, "خطا", str(exc))
            return

        if existing is None:
            self.refresh_table()
            return

        dialog = ClassDialog(self, existing)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return

        updated = dialog.get_data()

        if find_room_conflict(
            updated["room_no"], updated["start_time"],
            updated["end_time"], updated["days"], exclude_id=class_id
        ):
            show_message(
                self, "تداخل زمانی",
                f"در کلاس {updated['room_no']} در این بازه زمانی کلاس دیگری ثبت شده است."
            )
            return

        try:
            data = load_data()
            for index, row in enumerate(data["classes"]):
                if int(row["id"]) == int(class_id):
                    updated["id"] = int(class_id)
                    data["classes"][index] = updated
                    break
            save_data(data)
        except Exception as exc:
            show_message(self, "خطا در ذخیره‌سازی", str(exc))
            return

        self.refresh_table()
        show_message(self, "ویرایش شد", "اطلاعات کلاس به‌روزرسانی شد.")

    def delete_class(self):
        if not self.is_admin:
            return

        class_id = self.selected_class_id()
        if class_id is None:
            show_message(self, "انتخاب کلاس", "ابتدا یک کلاس را از جدول انتخاب کنید.")
            return

        row_index = self.table.currentRow()
        room = self.table.item(row_index, 0).text()
        subject = self.table.item(row_index, 2).text()

        if not ask_confirmation(
            self, "تأیید حذف",
            f"کلاس «{subject}» در اتاق {room} حذف شود؟"
        ):
            return

        try:
            data = load_data()
            data["classes"] = [
                row for row in data["classes"]
                if int(row["id"]) != int(class_id)
            ]
            save_data(data)
        except Exception as exc:
            show_message(self, "خطا در حذف", str(exc))
            return

        self.refresh_table()
        show_message(self, "حذف شد", "کلاس با موفقیت حذف شد.")

    def change_password(self):
        if self.is_admin:
            ChangePasswordDialog(self).exec()


def main():
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setFont(QFont("Tahoma", 10))
    app.setLayoutDirection(Qt.LayoutDirection.RightToLeft)
    app.setStyleSheet(APP_STYLE)

    if ICON_PATH.exists():
        app.setWindowIcon(QIcon(str(ICON_PATH)))

    try:
        if not DATA_PATH.exists():
            save_data(default_data())

        # فقط رمز مدیرِ نسخه قدیمی پاک می‌شود؛ کلاس‌ها و شناسه‌ها دست‌نخورده می‌مانند.
        reset_legacy_admin_password_once()

        if not admin_exists():
            setup = PasswordSetupDialog()
            if setup.exec() != QDialog.DialogCode.Accepted:
                return 0

        window = MainWindow()
        window.show()
        return app.exec()

    except Exception as exc:
        show_message(None, "خطای اجرای برنامه", str(exc))
        return 1


if __name__ == "__main__":
    sys.exit(main())
