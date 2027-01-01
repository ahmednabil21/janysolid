import os
import re
import uuid
from contextlib import contextmanager
from io import BytesIO
from pathlib import Path
from datetime import datetime
from html import escape
from urllib.parse import urlencode

import cv2
import numpy as np
import pymysql
from pymysql.cursors import DictCursor
import pytesseract
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image, ImageOps, ImageEnhance, UnidentifiedImageError
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Query
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles

# Windows فقط: إذا لم يكن Tesseract مضافاً إلى PATH، أزل التعليق وعدّل المسار:
# pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

APP_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = APP_DIR / "uploads"
STATIC_DIR = APP_DIR / "static"
UPLOAD_DIR.mkdir(exist_ok=True)
STATIC_DIR.mkdir(exist_ok=True)

MAX_FILE_SIZE = 8 * 1024 * 1024  # 8 MB
ALLOWED_FORMATS = {"JPEG": ".jpg", "PNG": ".png", "WEBP": ".webp"}


def load_env():
    env_path = APP_DIR / ".env"
    if not env_path.is_file():
        return
    for raw in env_path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


load_env()

app = FastAPI(title="منصة جني سولد لادارة التحويلات")
app.mount("/uploads", StaticFiles(directory=str(UPLOAD_DIR)), name="uploads")
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


def db():
    return pymysql.connect(
        host=os.getenv("MYSQL_HOST", "127.0.0.1"),
        port=int(os.getenv("MYSQL_PORT", "3306")),
        user=os.getenv("MYSQL_USER", "mastercard_app"),
        password=os.getenv("MYSQL_PASSWORD", ""),
        database=os.getenv("MYSQL_DATABASE", "mastercard_subscriptions"),
        charset="utf8mb4",
        cursorclass=DictCursor,
        autocommit=False,
    )


@contextmanager
def db_cursor():
    conn = db()
    cursor = conn.cursor()
    try:
        yield cursor
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        cursor.close()
        conn.close()


def init_db():
    with db_cursor() as cur:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS subscriptions (
                id INT NOT NULL AUTO_INCREMENT,
                subscriber_name VARCHAR(150) NOT NULL,
                amount VARCHAR(64) NULL,
                transaction_id VARCHAR(64) NULL,
                sender_name VARCHAR(255) NULL,
                merchant_name VARCHAR(255) NULL,
                transfer_date VARCHAR(64) NULL,
                transfer_time VARCHAR(64) NULL,
                image_filename VARCHAR(64) NOT NULL,
                ocr_text MEDIUMTEXT NULL,
                created_at VARCHAR(32) NOT NULL,
                PRIMARY KEY (id)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS expenses (
                id INT NOT NULL AUTO_INCREMENT,
                amount VARCHAR(64) NOT NULL,
                recipient_name VARCHAR(255) NOT NULL,
                reason VARCHAR(500) NOT NULL,
                expense_date VARCHAR(32) NOT NULL,
                created_at VARCHAR(32) NOT NULL,
                PRIMARY KEY (id),
                KEY idx_expenses_expense_date (expense_date)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci
        """)


init_db()


def clean_value(value):
    return re.sub(r"\s+", " ", value).strip(" :-|")


def normalize_digits(value):
    trans = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
    return value.translate(trans)


SHORT_LABELS = {"من", "إلى", "الى", "to"}
NOISE_NAME_VALUES = {
    "تم إرسال المبلغ", "تم ارسال المبلغ", "تم بنجاح", "حساب التوفير",
    "حساب جاري", "حساب جار", "الوقت والتاريخ", "رقم الحركة",
    "تمت المشاركة من", "مدفوعات سريعة وآمنة للجميع",
    "اسم التاجر", "طريقة الدفع", "تفاصيل الحركة", "مشاركة",
    "رقم الجهاز", "رقم التاجر", "رقم الإيصال", "رمز الحركة",
    "اسم الدافع", "رقم طلب التاجر", "نوع عملية الشراء",
    "مشتريات داخل المتجر", "تم بنجاح",
}


def label_matches(line, label):
    low = line.lower()
    needle = label.lower()
    if needle not in low:
        return False
    # التسميات القصيرة مثل "من" يجب أن تكون سطراً مستقلاً حتى لا تطابق "تمت المشاركة من"
    if needle in SHORT_LABELS:
        return clean_value(low) in {needle, needle + ":", needle + " :"}
    return True


def looks_like_account_or_label(value):
    value = clean_value(value)
    if not value:
        return True
    if value in NOISE_NAME_VALUES:
        return True
    if value.startswith("رقم الحساب"):
        return True
    if re.fullmatch(r"[\d\s]+", value):
        return True
    if any(token in value for token in NOISE_NAME_VALUES):
        return True
    if any(token in value for token in [
        "طريقة الدفع", "حساب التوفير", "اسم التاجر", "اسم الدافع",
        "نوع عملية", "رقم الحركة", "الوقت والتاريخ", "مشتريات",
    ]):
        return True
    return False


def find_after_label(lines, labels):
    """استخراج قيمة بجانب التسمية أو في السطر التالي."""
    for i, line in enumerate(lines):
        for label in labels:
            if not label_matches(line, label):
                continue
            pos = line.lower().find(label.lower())
            # جرّب النص بعد التسمية أولاً
            rest = clean_value(line[pos + len(label):]) if pos >= 0 else ""
            if rest and len(rest) > 1 and not looks_like_account_or_label(rest):
                return rest[:120]
            # بعض قوالب العربية يعرض OCR فيها القيمة بالسطر السابق
            if i > 0:
                prev = clean_value(lines[i - 1])
                if prev and len(prev) > 1 and not looks_like_account_or_label(prev):
                    return prev[:120]
            if i + 1 < len(lines):
                nxt = clean_value(lines[i + 1])
                if nxt and len(nxt) > 1 and not looks_like_account_or_label(nxt):
                    return nxt[:120]
    return ""


def is_arabic_person_name(value):
    value = clean_value(value)
    if not value or value in NOISE_NAME_VALUES:
        return False
    if re.search(r"\d|[A-Za-z]", value):
        return False
    words = [w for w in value.split() if w]
    if not 2 <= len(words) <= 6:
        return False
    return all(re.fullmatch(r"[\u0600-\u06FF]+", w) for w in words)


def clean_masked_latin_name(value):
    value = clean_value(value)
    if "superqi" in value.lower():
        return ""
    if not re.search(r"[A-Za-z]", value):
        return ""
    visible = re.split(r"[*\[\]«»]", value, maxsplit=1)[0]
    visible = clean_value(visible)
    visible = re.sub(r"[^A-Za-z .'-]", "", visible).strip()
    if len(visible) < 2:
        return ""
    return visible


def extract_superqi_names(lines):
    """وصل SuperQi يضع اسم المرسل فوق نوع الحساب، واسم المستلم فوق رقم الحساب."""
    sender = ""
    receiver = ""
    for i, line in enumerate(lines):
        if "حساب التوفير" in line or "حساب جاري" in line or "حساب جار" in line:
            if i > 0 and is_arabic_person_name(lines[i - 1]):
                sender = lines[i - 1]
            for nxt in lines[i + 1:i + 5]:
                cleaned = clean_masked_latin_name(nxt)
                if cleaned:
                    receiver = cleaned
                    break
            break
    if not sender:
        for line in lines:
            if is_arabic_person_name(line):
                sender = line
                break
    if not receiver:
        for line in lines:
            cleaned = clean_masked_latin_name(line)
            if cleaned:
                receiver = cleaned
                break
    return sender, receiver


def compact_digit_groups(text):
    return re.sub(r"(?<=\d)[ \t]+(?=\d)", "", normalize_digits(text or ""))


def extract_transaction_id(lines):
    labels = [
        "transaction id", "transaction no", "transaction number",
        "reference no", "reference number", "rrn", "trace no",
        "رقم الحركة", "رقم العملية", "رقم المرجع", "رقم المعاملة", "الحركة"
    ]
    for i, line in enumerate(lines):
        low = line.lower()
        if any(label in low for label in labels):
            # استخرج الأرقام من نفس السطر، ثم ضم السطر التالي إذا كان تكملة رقمية
            candidate = normalize_digits(line)
            chunks = re.findall(r"[A-Z0-9]{5,}", candidate, re.I)
            chunks = [x for x in chunks if not x.isalpha()]
            if chunks:
                result = "".join(chunks)
            else:
                result = ""
            # في OCR العربي قد تظهر قيمة رقم الحركة في السطر السابق للتسمية
            if not result and i > 0:
                prev_digits = re.sub(r"\D", "", normalize_digits(lines[i - 1]))
                if len(prev_digits) >= 8:
                    result = prev_digits
            for nxt in lines[i + 1:i + 3]:
                n = normalize_digits(nxt)
                # رقم الحركة في وصل SuperQi قد يلتف على سطرين
                if len(re.sub(r"\D", "", result)) >= 16 and re.fullmatch(r"[\d\s]{5,}", n):
                    result += re.sub(r"\D", "", n)
                elif result and len(re.sub(r"\D", "", result)) >= 16:
                    extra = re.findall(r"\d{5,}", n)
                    if extra:
                        result += extra[0]
                    break
            if len(result) >= 8:
                return append_wrapped_transaction_suffix(lines, result)
    # Fallback لو OCR لم يتعرف على تسمية "رقم الحركة": ضم سطرين رقميين متتاليين
    for i, line in enumerate(lines):
        first = re.sub(r"\D", "", normalize_digits(line))
        if len(first) >= 16:
            second = ""
            if i + 1 < len(lines):
                next_runs = re.findall(r"\d{5,}", normalize_digits(lines[i + 1]))
                if next_runs:
                    second = next_runs[0]
            candidate = first + second
            if len(candidate) >= 20:
                return append_wrapped_transaction_suffix(lines, candidate)
    # SuperQi قد يضع بقية رقم الحركة في السطر التالي مع بقايا OCR عربية.
    for i, line in enumerate(lines):
        first_runs = re.findall(r"\d{16,}", normalize_digits(line))
        if first_runs:
            result = first_runs[0]
            if i + 1 < len(lines):
                next_runs = re.findall(r"\d{5,}", normalize_digits(lines[i + 1]))
                if next_runs:
                    result += next_runs[0]
            return append_wrapped_transaction_suffix(lines, result)
    joined = compact_digit_groups("\n".join(lines))
    labeled = re.search(r"(?:رقم\s*)?الحركة\s*[:：]?\s*(\d{8,16})", joined)
    if labeled:
        return labeled.group(1)
    if any(token in joined.lower() for token in ["iqd", "contactless", "رقم الجهاز", "مقبولة", "visa", "mastercard"]):
        pos_numbers = re.findall(r"\d{10,16}", joined)
        twelve = [n for n in pos_numbers if len(n) == 12]
        if twelve:
            return sorted(set(twelve), key=lambda item: (-twelve.count(item), item))[0]
        if pos_numbers:
            return max(pos_numbers, key=len)
    return ""


def append_wrapped_transaction_suffix(lines, transaction_id):
    """رقم الحركة في SuperQi قد يلتف: السطر الطويل ثم التسمية ثم بقية الرقم."""
    if not transaction_id:
        return ""
    if len(re.sub(r"\D", "", transaction_id)) < 18:
        return transaction_id
    for i, line in enumerate(lines):
        digits = re.sub(r"\D", "", normalize_digits(line))
        if digits != transaction_id and transaction_id not in digits:
            continue
        for nxt in lines[i + 1:i + 4]:
            extra = re.sub(r"\D", "", normalize_digits(nxt))
            if 5 <= len(extra) <= 10 and extra not in transaction_id:
                return transaction_id + extra
        break
    return transaction_id


AMOUNT_TOKEN = r"\d{1,3}(?:\s*,\s*\d{3})+(?:\.\d{1,3})?|\d{4,7}(?:\.\d{1,3})?"
POS_SKIP_LINES = {
    "بيع", "مقبولة", "contactless", "visa", "mastercard", "qi",
    "تم إرسال المبلغ", "تم ارسال المبلغ", "تم بنجاح",
    "مشتريات داخل المتجر", "نوع عملية الشراء",
}


def normalize_amount_text(value):
    value = normalize_digits(value or "")
    value = re.sub(r"\s*,\s*", ",", value)
    value = re.sub(r"\s+", " ", value)
    return value


def collect_amounts(text):
    text = normalize_amount_text(text)
    found = re.findall(AMOUNT_TOKEN, text)
    cleaned = []
    for item in found:
        item = item.replace(" ", "")
        digits = re.sub(r"\D", "", item)
        if digits and digits != "0" and not set(digits) <= {"0"}:
            cleaned.append(item)
    return cleaned


def comma_amounts(text):
    text = normalize_amount_text(text)
    found = re.findall(r"\d{1,3},\d{3}", text)
    recovered = []
    for item in found:
        recovered.append(item)
        # وهج الشاشة قد يلصق رقماً زائداً قبل المبلغ مثل 445,000
        if len(item.split(",")[0]) == 3:
            recovered.append(item[1:])
    return recovered


def pick_amount(text, crop_section=""):
    blob = normalize_amount_text((text or "") + "\n" + (crop_section or ""))
    labeled = re.search(
        rf"({AMOUNT_TOKEN})\s*(?:IQD|USD|د\.?\s*ع|دينار|دولار)",
        blob,
        re.I,
    )
    if labeled:
        value = labeled.group(1).replace(" ", "")
        if "," in value:
            return value
    comma = comma_amounts(blob)
    if comma:
        # اختر المبلغ الأكثر تكراراً، ثم الأقصر عند الالتباس مثل 445,000 و 45,000
        ranked = sorted(set(comma), key=lambda item: (-comma.count(item), len(item)))
        return ranked[0]
    crop_amounts = collect_amounts(crop_section)
    if crop_amounts:
        return crop_amounts[0]
    amounts = collect_amounts(text)
    return amounts[0] if amounts else ""


def is_pos_receipt(text):
    low = text.lower()
    return any(token in low for token in [
        "contactless", "iqd", "رقم الجهاز", "رقم التاجر", "مقبولة",
        "visa", "mastercard", "mosterc",
    ])


def is_merchant_receipt(text):
    low = text.lower()
    return is_pos_receipt(text) or any(token in low for token in [
        "اسم التاجر", "اسم الدافع", "تم بنجاح", "بيع",
    ])


def clean_masked_payer_name(value):
    value = clean_value(value or "")
    if not value or "superqi" in value.lower():
        return ""
    value = re.sub(r"[*•·]+", " ", value)
    value = re.sub(r"[A-Za-z0-9_]+", " ", value)
    value = clean_value(value)
    arabic = re.findall(r"[\u0600-\u06FF]+", value)
    if not arabic:
        return ""
    cleaned = " ".join(arabic)
    if "*" in (value or "") and len(arabic) < 2:
        return ""
    if not plausible_person_or_merchant(cleaned):
        return ""
    return cleaned


def labeled_field_value(lines, labels):
    value = find_after_label(lines, labels)
    value = re.sub(r"^[\|\.\-:]+", "", value).strip()
    return value


def extract_pos_merchant(lines):
    found = []
    for line in lines:
        value = clean_value(line)
        low = value.lower()
        if not value or low in POS_SKIP_LINES:
            continue
        if re.search(r"\d", value):
            continue
        if re.search(r"[A-Za-z]", value) and "شركة" not in value:
            continue
        if any(token in value for token in ["نوع عملية", "مشتريات", "طريقة الدفع", "اسم الدافع"]):
            continue
        words = [w for w in value.split() if w]
        if 2 <= len(words) <= 6 and re.search(r"[\u0600-\u06FF]", value):
            if value not in NOISE_NAME_VALUES and plausible_person_or_merchant(value):
                found.append(value)
    if not found:
        return ""
    return max(found, key=lambda name: (len(name.split()), len(name), found.count(name)))


def normalize_receipt_date(value):
    value = (value or "").strip()
    match = re.fullmatch(r"(\d{1,2})([-/])(\d{1,2})\2(\d{2,4})", value)
    if not match:
        return value if re.search(r"20\d{2}", value) else ""
    day, sep, month, year = match.groups()
    original_year = year
    if len(year) == 2:
        year = "20" + year
    elif year.startswith("26"):
        year = "20" + year[2:]
    try:
        day_n, month_n, year_n = int(day), int(month), int(year)
    except ValueError:
        return ""
    if not (1 <= day_n <= 31 and 1 <= month_n <= 12 and 2020 <= year_n <= 2035):
        return ""
    if year != original_year:
        return f"{day}{sep}{month}{sep}{year}"
    return value


def extract_fields(text):
    raw_text = text or ""
    crop_section = raw_text.split("AMOUNT_CROP:", 1)[-1] if "AMOUNT_CROP:" in raw_text else ""
    body = raw_text.split("AMOUNT_CROP:", 1)[0]
    lines = [clean_value(x) for x in body.splitlines() if clean_value(x)]
    normalized = normalize_amount_text(normalize_digits("\n".join(lines)))
    lines = [normalize_digits(x) for x in lines]
    joined = "\n".join(lines)

    transaction_id = extract_transaction_id(lines)
    amount = pick_amount(normalized, crop_section)
    if not amount:
        amount = find_after_label(lines, [
            "total amount", "transaction amount", "amount",
            "المبلغ", "قيمة التحويل", "تم إرسال المبلغ", "تم بنجاح", "مقبولة"
        ])
        found = collect_amounts(amount)
        amount = found[0] if found else ""

    merchant_receipt = is_merchant_receipt(raw_text)
    pos_receipt = is_pos_receipt(raw_text)
    sender_name, receiver_name = ("", "")
    if not merchant_receipt:
        sender_name, receiver_name = extract_superqi_names(lines)
    labeled_merchant = labeled_field_value(lines, [
        "merchant name", "اسم التاجر", "اسم المستفيد",
        "إلى", "الى", "to merchant", "beneficiary"
    ])
    labeled_merchant = clean_masked_latin_name(labeled_merchant) or labeled_merchant
    if not receiver_name and plausible_person_or_merchant(labeled_merchant):
        receiver_name = labeled_merchant
    if not receiver_name:
        company = re.search(r"(شركة\s+[\u0600-\u06FF\s]{3,40})", joined)
        if company:
            receiver_name = clean_value(company.group(1))
    if not receiver_name and pos_receipt:
        receiver_name = extract_pos_merchant(lines)
    labeled_payer = labeled_field_value(lines, [
        "sender name", "from name", "payer name", "اسم الدافع",
        "اسم المرسل", "اسم المحول", "اسم المحوّل", "من"
    ])
    if not sender_name:
        sender_name = clean_masked_payer_name(labeled_payer) or labeled_payer
    if sender_name and not plausible_person_or_merchant(sender_name):
        sender_name = clean_masked_payer_name(sender_name)

    # إزالة أرقام الحساب التي قد تأتي بعد اسم المرسل/المستلم
    sender_name = re.sub(r"\s+رقم الحساب.*$", "", sender_name).strip()
    receiver_name = re.sub(r"\s+رقم الحساب.*$", "", receiver_name).strip()
    if looks_like_account_or_label(receiver_name) or not plausible_person_or_merchant(receiver_name):
        receiver_name = ""
    if looks_like_account_or_label(sender_name):
        sender_name = ""
    elif sender_name and not plausible_person_or_merchant(sender_name):
        sender_name = clean_masked_payer_name(sender_name)
    if "اسم الدافع" in joined and sender_name and len(sender_name.split()) < 3:
        sender_name = ""

    # تاريخ الوصل قد يأتي بصيغة 30/12/2026 أو 30/12/2026, 9:35 PM
    date_patterns = [
        r"\b(20\d{2}[-/]\d{1,2}[-/]\d{1,2})\b",
        r"\b(\d{1,2}[-/]\d{1,2}[-/]\d{2,4})\b",
        r"\b(\d{1,2}\s+[A-Za-z]{3,9}\s+20\d{2})\b"
    ]
    transfer_date = ""
    for pattern in date_patterns:
        m = re.search(pattern, normalized, re.I)
        if m:
            transfer_date = normalize_receipt_date(m.group(1))
            if transfer_date:
                break

    time_match = re.search(
        r"\b(?:[01]?\d|2[0-3]):[0-5]\d(?::[0-5]\d)?\s*(?:AM|PM)?\b",
        normalized, re.I
    )
    transfer_time = time_match.group(0).strip() if time_match else ""
    if transfer_time and not re.search(r"(AM|PM)$", transfer_time, re.I):
        suffix = re.search(
            rf"{re.escape(transfer_time)}\s*(AM|PM)\b",
            normalized,
            re.I,
        )
        if suffix:
            transfer_time = f"{transfer_time} {suffix.group(1).upper()}"

    # حقل قاعدة البيانات الحالي merchant_name يستخدم للمستلم أو التاجر.
    return {
        "amount": amount,
        "transaction_id": transaction_id,
        "sender_name": sender_name,
        "merchant_name": receiver_name,
        "transfer_date": transfer_date,
        "transfer_time": (transfer_time or "").strip(),
    }


def limit_bgr_size(bgr, max_width=1600):
    height, width = bgr.shape[:2]
    if width <= max_width:
        return bgr
    scale = max_width / width
    return cv2.resize(
        bgr,
        (max_width, max(1, int(height * scale))),
        interpolation=cv2.INTER_AREA,
    )


def load_bgr(image_path):
    with Image.open(image_path) as original:
        image = ImageOps.exif_transpose(original).convert("RGB")
    rgb = np.array(image)
    return limit_bgr_size(cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR))


def upscale_gray(gray, min_width=1500):
    if gray.shape[1] >= min_width:
        return gray
    scale = min(3.0, min_width / gray.shape[1])
    return cv2.resize(gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)


def resize_for_ocr(gray, max_width=1600, min_width=1200):
    width = gray.shape[1]
    if width > max_width:
        scale = max_width / width
        return cv2.resize(gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA)
    if width < min_width:
        scale = min(2.4, min_width / width)
        return cv2.resize(gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
    return gray


def local_std(gray, k=21):
    values = gray.astype(np.float32)
    mean = cv2.blur(values, (k, k))
    sq = cv2.blur(values * values, (k, k))
    return np.sqrt(np.maximum(sq - mean * mean, 0))


def crop_receipt_document(bgr):
    """قص إيصال ورقي فاتح مصوَّر على خلفية داكنة أو مزدحمة."""
    gray = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
    border = np.concatenate([
        gray[:12, :].ravel(), gray[-12:, :].ravel(),
        gray[:, :12].ravel(), gray[:, -12:].ravel(),
    ])
    # القص مخصص لإيصال ورقي على خلفية داكنة، وليس لصورة شاشة الهاتف
    if float(border.mean()) > 110:
        return bgr
    std = local_std(gray, 21)
    mask = ((gray > 145) & (std < 30)).astype(np.uint8) * 255
    mask = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, np.ones((17, 17), np.uint8))
    mask = cv2.morphologyEx(mask, cv2.MORPH_OPEN, np.ones((7, 7), np.uint8))
    count, _, stats, _ = cv2.connectedComponentsWithStats(mask, connectivity=8)
    if count <= 1:
        return bgr
    areas = stats[1:, cv2.CC_STAT_AREA]
    idx = 1 + int(np.argmax(areas))
    x, y, w, h, area = stats[idx]
    full = gray.shape[0] * gray.shape[1]
    if area < 0.18 * full or area > 0.90 * full:
        return bgr
    pad = 12
    x1 = max(0, x - pad)
    y1 = max(0, y - pad)
    x2 = min(gray.shape[1], x + w + pad)
    y2 = min(gray.shape[0], y + h + pad)
    return bgr[y1:y2, x1:x2]


def reduce_glare(bgr):
    hsv = cv2.cvtColor(bgr, cv2.COLOR_BGR2HSV)
    mask = cv2.inRange(hsv, (0, 0, 215), (180, 80, 255))
    if int(mask.mean()) < 1:
        return bgr
    mask = cv2.dilate(mask, np.ones((5, 5), np.uint8), iterations=1)
    return cv2.inpaint(bgr, mask, 5, cv2.INPAINT_TELEA)


def ocr_array(image, psm=6, lang="eng+ara"):
    return pytesseract.image_to_string(
        image, lang=lang, config=f"--oem 1 --psm {psm}"
    )


def ocr_digits(image, psm=6):
    return pytesseract.image_to_string(
        image,
        lang="eng",
        config=f"--oem 1 --psm {psm} -c tessedit_char_whitelist=0123456789",
    )


def refine_pos_transaction_id(prep, current=""):
    clahe = prep["clahe"]
    height, width = prep["height"], prep["width"]
    crop = clahe[int(height * 0.62):int(height * 0.82), int(width * 0.08):int(width * 0.95)]
    if crop.size == 0:
        return current
    candidates = []
    for scale in (2.2, 3.0):
        resized = cv2.resize(crop, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
        compacted = compact_digit_groups(ocr_digits(resized))
        for item in re.findall(r"\d{12,16}", compacted):
            candidates.append(item[:12])
    if not candidates:
        return current
    return sorted(set(candidates), key=lambda item: (-candidates.count(item), item))[0]


def ocr_amount_bands(gray):
    h, w = gray.shape
    bands = [(0.16, 0.42), (0.34, 0.62)]
    texts = []
    for top, bottom in bands:
        crop = gray[int(h * top):int(h * bottom), int(w * 0.12):int(w * 0.88)]
        if crop.size == 0:
            continue
        crop = cv2.resize(crop, None, fx=2.6, fy=2.6, interpolation=cv2.INTER_CUBIC)
        crop = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8)).apply(crop)
        texts.append(ocr_array(crop, 6, "eng+ara"))
        texts.append(ocr_array(crop, 7, "eng"))
    return "\n".join(texts)


def prepare_fallback_images(image_path):
    original = load_bgr(image_path)
    bgr = crop_receipt_document(original)
    paper_receipt = bgr.shape != original.shape
    gray_preview = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
    glare_ratio = float((gray_preview > 230).mean())
    # الوهج بقع ساطعة محدودة، أما لقطة الشاشة فخلفيتها بيضاء بالكامل
    if 0.006 < glare_ratio < 0.08 and float(gray_preview.mean()) < 200:
        bgr = reduce_glare(bgr)

    gray = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
    gray = upscale_gray(gray)
    clahe = cv2.createCLAHE(clipLimit=2.2, tileGridSize=(8, 8)).apply(gray)
    adaptive = cv2.adaptiveThreshold(
        clahe, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 35, 11
    )
    return {
        "gray": gray,
        "clahe": clahe,
        "adaptive": adaptive,
        "paper_receipt": paper_receipt,
        "height": clahe.shape[0],
        "width": clahe.shape[1],
    }


def iter_primary_ocr_texts(prep):
    clahe = prep["clahe"]
    yield ocr_array(clahe, 6)
    yield ocr_array(clahe, 4)
    yield ocr_array(prep["adaptive"], 6)
    h, w = prep["height"], prep["width"]
    bottom = clahe[int(h * 0.55):int(h * 0.95), int(w * 0.08):int(w * 0.92)]
    if bottom.size:
        bottom = cv2.resize(bottom, None, fx=2.0, fy=2.0, interpolation=cv2.INTER_CUBIC)
        yield ocr_array(bottom, 6)


def iter_pos_ocr_texts(prep):
    # إيصال POS الورقي فيه حبيبات طباعة؛ التنعيم الثنائي يساعد قراءة الأرقام
    gray = prep["gray"]
    clahe = prep["clahe"]
    h, w = prep["height"], prep["width"]
    bilateral = cv2.bilateralFilter(gray, 9, 40, 40)
    bilat_clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8)).apply(bilateral)
    yield ocr_array(bilat_clahe, 6)
    for source in (clahe, bilat_clahe):
        merchant = source[int(h * 0.10):int(h * 0.30), int(w * 0.08):int(w * 0.92)]
        ids = source[int(h * 0.58):int(h * 0.92), int(w * 0.08):int(w * 0.95)]
        if merchant.size:
            merchant = cv2.resize(merchant, None, fx=2.4, fy=2.4, interpolation=cv2.INTER_CUBIC)
            yield ocr_array(merchant, 6)
            yield ocr_array(merchant, 4)
        if ids.size:
            ids = cv2.resize(ids, None, fx=2.2, fy=2.2, interpolation=cv2.INTER_CUBIC)
            yield ocr_array(ids, 6, "eng+ara")
            yield ocr_array(ids, 6, "eng")
    # قراءات إضافية لسطر رقم الحركة بعد تنعيم حبيبات الورق
    id_band = bilat_clahe[int(h * 0.58):int(h * 0.90), int(w * 0.08):int(w * 0.95)]
    if id_band.size:
        if id_band.shape[1] < 1400:
            id_band = cv2.resize(id_band, None, fx=2.0, fy=2.0, interpolation=cv2.INTER_CUBIC)
        yield ocr_array(id_band, 6, "eng")
    tight_ids = clahe[int(h * 0.64):int(h * 0.86), int(w * 0.08):int(w * 0.95)]
    if tight_ids.size:
        tight_ids = cv2.resize(tight_ids, None, fx=2.8, fy=2.8, interpolation=cv2.INTER_CUBIC)
        yield ocr_array(tight_ids, 6, "eng")


def collect_ocr_texts(image_path):
    prep = prepare_fallback_images(image_path)
    texts = list(iter_primary_ocr_texts(prep))
    if prep["paper_receipt"]:
        texts.extend(iter_pos_ocr_texts(prep))
    amount_text = ocr_amount_bands(prep["clahe"])
    return texts, amount_text


def plausible_person_or_merchant(value):
    value = clean_value(value or "")
    if not value or value in NOISE_NAME_VALUES:
        return False
    arabic_chars = len(re.findall(r"[\u0600-\u06FF]", value))
    if arabic_chars >= 4:
        if re.search(r"[^\u0600-\u06FF\s]", value):
            return False
        words = [w for w in value.split() if w]
        if not words or any(len(w) < 2 for w in words):
            return False
        if sum(1 for w in words if len(w) < 3) >= 2:
            return False
        if any(len(set(w)) == 1 for w in words):
            return False
        return True
    words = value.split()
    if 1 <= len(words) <= 4 and all(re.fullmatch(r"[A-Za-z][A-Za-z.'-]*", w) for w in words):
        if not all(w.isupper() or w.istitle() or len(w) == 1 for w in words):
            return False
        return any(len(w) >= 3 for w in words) and len(value) >= 4
    return False


def merge_fields(candidates):
    merged = {
        "amount": "",
        "transaction_id": "",
        "sender_name": "",
        "merchant_name": "",
        "transfer_date": "",
        "transfer_time": "",
    }
    ranked = sorted(candidates, key=field_score, reverse=True)
    arabic_merchants = [
        fields.get("merchant_name") for fields in ranked
        if plausible_person_or_merchant(fields.get("merchant_name"))
        and re.search(r"[\u0600-\u06FF]", fields.get("merchant_name") or "")
    ]
    if arabic_merchants:
        merged["merchant_name"] = max(
            set(arabic_merchants),
            key=lambda name: (
                sum(1 for other in arabic_merchants if other != name and other in name),
                len(name.split()),
                len(name),
                arabic_merchants.count(name),
            ),
        )
    arabic_senders = [
        fields.get("sender_name") for fields in ranked
        if plausible_person_or_merchant(fields.get("sender_name"))
        and re.search(r"[\u0600-\u06FF]", fields.get("sender_name") or "")
    ]
    if arabic_senders:
        merged["sender_name"] = max(
            set(arabic_senders),
            key=lambda name: (
                arabic_senders.count(name),
                len(name.split()),
                len(name),
            ),
        )
    for fields in ranked:
        for key, value in fields.items():
            if key == "merchant_name" and merged["merchant_name"]:
                continue
            if key == "sender_name" and merged["sender_name"]:
                continue
            if key in {"sender_name", "merchant_name"} and not plausible_person_or_merchant(value):
                continue
            if key == "amount" and value in {"0", "000"}:
                continue
            if value and not merged[key]:
                merged[key] = value
    return merged


def field_score(fields):
    score = 0
    amount = fields.get("amount") or ""
    if amount and amount not in {"0", "000"}:
        score += 6
    if fields.get("transaction_id"):
        score += 4
    if plausible_person_or_merchant(fields.get("merchant_name")):
        score += 3
    if plausible_person_or_merchant(fields.get("sender_name")):
        score += 2
    if fields.get("transfer_date"):
        score += 2
    if fields.get("transfer_time"):
        score += 1
    return score


def legacy_ocr(image_path):
    """المسار الأصلي المناسب للقطات الواضحة لوصل SuperQi."""
    with Image.open(image_path) as original:
        image = ImageOps.exif_transpose(original).convert("RGB")

    if image.width > 1600:
        scale = 1600 / image.width
        image = image.resize((1600, max(1, int(image.height * scale))))
    elif image.width < 1500:
        scale = min(3.0, 1800 / image.width)
        image = image.resize((int(image.width * scale), int(image.height * scale)))

    gray = ImageOps.grayscale(image)
    gray = ImageOps.autocontrast(gray, cutoff=1)
    gray = ImageEnhance.Contrast(gray).enhance(1.8)
    gray = ImageEnhance.Sharpness(gray).enhance(1.6)
    threshold = gray.point(lambda px: 255 if px > 175 else 0)

    w, h = image.size
    crop_bottom = 0.36 if w >= 650 else 0.31
    amount_crop = image.crop((int(w * 0.18), int(h * 0.23), int(w * 0.84), int(h * crop_bottom)))
    amount_crop = amount_crop.resize((amount_crop.width * 3, amount_crop.height * 3))
    amount_crop = ImageOps.autocontrast(ImageOps.grayscale(amount_crop))
    amount_crop = ImageEnhance.Contrast(amount_crop).enhance(1.5)
    amount_text = pytesseract.image_to_string(
        amount_crop, lang="eng+ara", config="--oem 1 --psm 6"
    )

    candidates = []
    for candidate, psm in [(gray, 6), (gray, 11), (threshold, 6)]:
        text = pytesseract.image_to_string(
            candidate, lang="eng+ara", config=f"--oem 1 --psm {psm}"
        )
        digits = len(re.findall(r"\d", normalize_digits(text)))
        keywords = sum(k in text.lower() for k in [
            "المبلغ", "رقم الحركة", "الوقت", "التاريخ", "merchant", "transaction"
        ])
        score = len(text.strip()) + digits * 3 + keywords * 30
        candidates.append((score, text))

    candidates.sort(key=lambda item: item[0], reverse=True)
    best_text = candidates[0][1] if candidates else ""
    return best_text + "\nAMOUNT_CROP: " + amount_text


def pick_best_transaction_id(candidates, blob, current=""):
    ids = []
    for fields in candidates:
        tid = re.sub(r"\D", "", fields.get("transaction_id") or "")
        if len(tid) >= 8:
            ids.append(tid)
    compacted = compact_digit_groups(blob or "")
    harvested = re.findall(r"\d{8,40}", compacted)
    ids.extend(harvested)
    current_digits = re.sub(r"\D", "", current or "")

    superqi = [item for item in ids if item.startswith("20") and len(item) >= 20]
    if superqi:
        existing = [
            re.sub(r"\D", "", fields.get("transaction_id") or "")
            for fields in candidates
        ]
        existing = [item for item in existing if item.startswith("20") and len(item) >= 20]
        pool = existing or superqi
        return sorted(set(pool), key=lambda item: (-pool.count(item), abs(len(item) - 35), -len(item)))[0]

    twelve = [item for item in ids if len(item) == 12]
    if twelve:
        return sorted(set(twelve), key=lambda item: (-twelve.count(item), item))[0]
    return current_digits or current


def merge_ocr_results(texts, amount_text=""):
    prepared = [text + "\nAMOUNT_CROP: " + amount_text for text in texts]
    merged_text = "\n".join(texts) + "\nAMOUNT_CROP: " + amount_text
    extracted = [extract_fields(text) for text in prepared]
    extracted.append(extract_fields(merged_text))
    merged_fields = merge_fields(extracted)
    voted = comma_amounts(merged_text)
    if voted:
        merged_fields["amount"] = sorted(set(voted), key=lambda item: (-voted.count(item), len(item)))[0]
    voted_dates = [fields.get("transfer_date") for fields in extracted if fields.get("transfer_date")]
    if voted_dates:
        merged_fields["transfer_date"] = sorted(
            set(voted_dates), key=lambda item: (-voted_dates.count(item), item)
        )[0]
    merged_fields["transaction_id"] = pick_best_transaction_id(
        extracted, merged_text, merged_fields.get("transaction_id") or ""
    )
    transfer_time = merged_fields.get("transfer_time") or ""
    if transfer_time and not re.search(r"(AM|PM)$", transfer_time, re.I):
        if re.search(rf"{re.escape(transfer_time)}\s*PM\b", merged_text, re.I) or (
            "PM" in merged_text and not re.search(r"\b(?:1[3-9]|2[0-3]):[0-5]\d\b", transfer_time)
        ):
            if re.search(r"\bPM\b", merged_text, re.I):
                merged_fields["transfer_time"] = f"{transfer_time} PM"
    if is_pos_receipt(merged_text) or any(is_pos_receipt(text) for text in prepared):
        merged_fields["sender_name"] = ""
        pos_merchants = [
            extract_pos_merchant([clean_value(x) for x in text.split("AMOUNT_CROP:")[0].splitlines() if clean_value(x)])
            for text in prepared
        ]
        pos_merchants = [name for name in pos_merchants if plausible_person_or_merchant(name)]
        if pos_merchants:
            merged_fields["merchant_name"] = max(
                set(pos_merchants),
                key=lambda name: (len(name.split()), len(name), pos_merchants.count(name)),
            )
    if "اسم الدافع" in merged_text:
        sender = merged_fields.get("sender_name") or ""
        if (
            not sender
            or looks_like_account_or_label(sender)
            or len(sender.split()) < 3
            or any(token in sender for token in ["طريقة", "حساب", "تاجر", "دفع", "متجر"])
        ):
            merged_fields["sender_name"] = ""
    if not merged_fields["merchant_name"]:
        company = re.search(r"(شركة\s+[\u0600-\u06FF\s]{3,40})", merged_text)
        if company:
            merged_fields["merchant_name"] = clean_value(company.group(1))
    labeled_merchant = labeled_field_value(
        [clean_value(x) for x in merged_text.split("AMOUNT_CROP:")[0].splitlines() if clean_value(x)],
        ["اسم التاجر"],
    )
    if plausible_person_or_merchant(labeled_merchant):
        merged_fields["merchant_name"] = labeled_merchant
    return merged_text, merged_fields


def receipt_fields_ready(fields, text="", paper_receipt=False, glare=False):
    amount = fields.get("amount") or ""
    if "," not in amount or not fields.get("transfer_date"):
        return False
    if not fields.get("merchant_name") and not fields.get("sender_name"):
        return False
    if paper_receipt and not fields.get("transaction_id"):
        return False
    if glare and not fields.get("merchant_name"):
        return False
    transfer_like = any(token in (text or "") for token in ["تم إرسال المبلغ", "تم ارسال المبلغ", "رقم الحساب"])
    if transfer_like and not fields.get("sender_name"):
        return False
    if not fields.get("transfer_time"):
        return False
    return True


def prepare_receipt_gray(image_path):
    original = load_bgr(image_path)
    bgr = crop_receipt_document(original)
    paper_receipt = bgr.shape != original.shape
    gray_preview = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
    glare_ratio = float((gray_preview > 230).mean())
    glare = 0.006 < glare_ratio < 0.08 and float(gray_preview.mean()) < 200
    if glare:
        bgr = reduce_glare(bgr)
    gray = resize_for_ocr(cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY))
    screenshot = (not paper_receipt) and float(np.mean(gray)) > 185
    return gray, paper_receipt, glare, screenshot


def finalize_merged_fields(merged_text, merged_fields, prep=None, paper_receipt=False):
    if merged_fields.get("amount") and "," not in merged_fields["amount"]:
        voted = comma_amounts(merged_text)
        if voted:
            merged_fields["amount"] = sorted(set(voted), key=lambda item: (-voted.count(item), len(item)))[0]
    if paper_receipt and prep is not None:
        refined = refine_pos_transaction_id(prep, merged_fields.get("transaction_id") or "")
        if refined:
            merged_fields["transaction_id"] = refined
    return merged_text, merged_fields


def read_receipt(image_path):
    gray, paper_receipt, glare, screenshot = prepare_receipt_gray(image_path)
    texts = []
    amount_text = ""
    if not paper_receipt:
        clahe = cv2.createCLAHE(clipLimit=2.2, tileGridSize=(8, 8)).apply(gray)
        texts = [ocr_array(gray, 6), ocr_array(clahe, 6)]
        merged_text, merged_fields = merge_ocr_results(texts)
        transfer_like = any(
            token in merged_text for token in ["تم إرسال المبلغ", "تم ارسال المبلغ", "رقم الحساب"]
        )
        if transfer_like and not merged_fields.get("sender_name"):
            texts.append(ocr_array(gray, 4))
            merged_text, merged_fields = merge_ocr_results(texts)
            if not merged_fields.get("sender_name"):
                h, w = gray.shape
                names_crop = gray[int(h * 0.32):int(h * 0.75), :]
                if names_crop.size:
                    texts.append(ocr_array(names_crop, 6))
                    merged_text, merged_fields = merge_ocr_results(texts)
        if receipt_fields_ready(merged_fields, merged_text, paper_receipt, glare):
            return finalize_merged_fields(merged_text, merged_fields, paper_receipt=paper_receipt)

    # المسار الأثقل يُستخدم فقط إذا بقيت حقول ناقصة، ويتوقف فور اكتمالها
    prep = prepare_fallback_images(image_path)
    paper_receipt = paper_receipt or prep["paper_receipt"]

    def current_result():
        merged_text, merged_fields = merge_ocr_results(texts, amount_text)
        ready = receipt_fields_ready(merged_fields, merged_text, paper_receipt, glare)
        return merged_text, merged_fields, ready

    for text in iter_primary_ocr_texts(prep):
        texts.append(text)
        merged_text, merged_fields, ready = current_result()
        if ready:
            return finalize_merged_fields(merged_text, merged_fields, prep, paper_receipt)

    merged_text, merged_fields, ready = current_result()
    if not ready or "," not in (merged_fields.get("amount") or ""):
        amount_text = ocr_amount_bands(prep["clahe"])
        merged_text, merged_fields, ready = current_result()
        if ready:
            return finalize_merged_fields(merged_text, merged_fields, prep, paper_receipt)

    if paper_receipt:
        for text in iter_pos_ocr_texts(prep):
            texts.append(text)
            merged_text, merged_fields, ready = current_result()
            if ready:
                return finalize_merged_fields(merged_text, merged_fields, prep, paper_receipt)

    texts.append(legacy_ocr(image_path))
    merged_text, merged_fields, _ = current_result()
    return finalize_merged_fields(merged_text, merged_fields, prep, paper_receipt)


def run_ocr(image_path):
    text, _ = read_receipt(image_path)
    return text


DATE_FORMATS = (
    "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%Y/%m/%d",
    "%d/%m/%y", "%d-%m-%y",
)


def parse_iso_date(value):
    value = (value or "").strip()
    if not value:
        return None
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError:
        return None


def parse_flexible_date(value):
    value = normalize_digits(clean_value(value or ""))
    if not value:
        return None
    value = value.split(",")[0].strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            continue
    match = re.search(r"(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})", value)
    if not match:
        return None
    day, month, year = match.groups()
    if len(year) == 2:
        year = "20" + year
    try:
        return datetime(int(year), int(month), int(day)).date()
    except ValueError:
        return None


def record_date(row):
    parsed = parse_flexible_date(row.get("transfer_date") or "")
    if parsed:
        return parsed
    created = row.get("created_at") or ""
    try:
        return datetime.fromisoformat(created).date()
    except ValueError:
        return None


def parse_amount(value):
    cleaned = normalize_digits(str(value or "")).replace(",", "").strip()
    if not cleaned:
        return 0.0
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def format_amount(value):
    number = float(value or 0)
    if number.is_integer():
        return f"{int(number):,}"
    return f"{number:,.2f}"


def fetch_subscriptions():
    with db_cursor() as cur:
        cur.execute("SELECT * FROM subscriptions ORDER BY id DESC")
        return cur.fetchall()


def fetch_expenses():
    with db_cursor() as cur:
        cur.execute("SELECT * FROM expenses ORDER BY id DESC")
        return cur.fetchall()


def expense_date(row):
    parsed = parse_flexible_date(row.get("expense_date") or "")
    if parsed:
        return parsed
    created = row.get("created_at") or ""
    try:
        return datetime.fromisoformat(created).date()
    except ValueError:
        return None


def filter_rows(rows, date_from="", date_to="", date_getter=None):
    start = parse_iso_date(date_from)
    end = parse_iso_date(date_to)
    if start and end and start > end:
        start, end = end, start
    getter = date_getter or record_date
    filtered = []
    for row in rows:
        current = getter(row)
        if start and (current is None or current < start):
            continue
        if end and (current is None or current > end):
            continue
        filtered.append(row)
    return filtered, start, end


def sum_amounts(rows):
    return sum(parse_amount(row.get("amount")) for row in rows)


def remaining_balance(subscriptions=None, expenses=None):
    subscriptions = fetch_subscriptions() if subscriptions is None else subscriptions
    expenses = fetch_expenses() if expenses is None else expenses
    return sum_amounts(subscriptions) - sum_amounts(expenses)


def build_stats(rows, expenses=None):
    expenses = expenses or []
    amounts = [parse_amount(row.get("amount")) for row in rows]
    income_total = sum(amounts)
    expense_total = sum_amounts(expenses)
    total_amount = income_total - expense_total
    subscribers = {clean_value(row.get("subscriber_name") or "") for row in rows}
    subscribers.discard("")
    count = len(rows)
    average = (income_total / count) if count else 0
    return {
        "count": count,
        "subscribers": len(subscribers),
        "income_total": income_total,
        "expense_total": expense_total,
        "total_amount": total_amount,
        "average": average,
    }


def filter_query(date_from="", date_to=""):
    params = {}
    if date_from:
        params["date_from"] = date_from
    if date_to:
        params["date_to"] = date_to
    return ("?" + urlencode(params)) if params else ""


def static_version(filename):
    path = STATIC_DIR / filename
    try:
        return str(int(path.stat().st_mtime))
    except OSError:
        return "1"


def page(content, title="نظام الاشتراكات", active="home"):
    home_cls = "nav-link active" if active == "home" else "nav-link"
    expense_cls = "nav-link active" if active == "expenses" else "nav-link"
    css_v = static_version("app.css")
    js_v = static_version("app.js")
    return HTMLResponse(f"""<!doctype html>
<html lang="ar" dir="rtl">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{escape(title)}</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap" rel="stylesheet">
<link rel="stylesheet" href="/static/app.css?v={css_v}">
</head>
<body>
<header class="topbar">
  <div class="topbar-inner">
    <div class="brand">
      <div class="brand-mark">MC</div>
      <div>
        <h1>منصة جني سولد لادارة التحويلات</h1>
        <p>قراءة وصولات التحويل، حفظ السجلات، ومتابعة الإحصائيات</p>
      </div>
    </div>
    <nav class="nav">
      <a class="{home_cls}" href="/">الاشتراكات</a>
      <a class="{expense_cls}" href="/expenses">صرف</a>
    </nav>
  </div>
</header>
<main class="wrap">{content}</main>
<div id="loading-overlay" class="loading-overlay" hidden>
  <div class="loading-card" role="status" aria-live="polite">
    <div class="spinner" aria-hidden="true"></div>
    <strong>جاري تحليل الصورة</strong>
    <p>يرجى الانتظار حتى تكتمل قراءة الوصل.</p>
  </div>
</div>
<script>
function openFilterModal() {{
  var modal = document.getElementById("filter-modal");
  if (!modal) return;
  modal.hidden = false;
  modal.classList.add("is-open");
  document.body.classList.add("modal-open");
}}
function closeFilterModal() {{
  var modal = document.getElementById("filter-modal");
  if (!modal) return;
  modal.hidden = true;
  modal.classList.remove("is-open");
  document.body.classList.remove("modal-open");
}}
</script>
<script src="/static/app.js?v={js_v}"></script>
</body></html>""")


@app.get("/", response_class=HTMLResponse)
def home(date_from: str = Query(""), date_to: str = Query("")):
    rows = fetch_subscriptions()
    expenses = fetch_expenses()
    filtered, start, end = filter_rows(rows, date_from, date_to)
    filtered_expenses, _, _ = filter_rows(expenses, date_from, date_to, expense_date)
    stats = build_stats(filtered, filtered_expenses)
    query = filter_query(date_from, date_to)
    range_label = "كل السجلات"
    filter_active = bool(start or end)
    if filter_active:
        range_label = f"من {start.strftime('%d/%m/%Y') if start else 'البداية'} إلى {end.strftime('%d/%m/%Y') if end else 'اليوم'}"
    filter_btn_cls = "icon-btn active" if filter_active else "icon-btn"

    table_rows = ""
    for r in filtered:
        table_rows += f"""<tr>
        <td>{r['id']}</td>
        <td>{escape(r['subscriber_name'])}</td>
        <td class="amount">{escape(r['amount'] or '-')}</td>
        <td class="mono">{escape(r['transaction_id'] or '-')}</td>
        <td>{escape(r['sender_name'] or '-')}</td>
        <td>{escape(r['merchant_name'] or '-')}</td>
        <td class="mono">{escape(r['transfer_date'] or '-')} {escape(r['transfer_time'] or '')}</td>
        <td><a href="/uploads/{escape(r['image_filename'])}" target="_blank">عرض الوصل</a></td></tr>"""
    if not table_rows:
        table_rows = '<tr><td class="empty" colspan="8">لا توجد سجلات مطابقة للفلاتر الحالية.</td></tr>'

    return page(f"""
    <section class="stats">
      <article class="stat"><span>عدد الاشتراكات</span><strong>{stats['count']}</strong></article>
      <article class="stat"><span>إجمالي الاشتراكات</span><strong>{format_amount(stats['income_total'])}</strong></article>
      <article class="stat"><span>إجمالي الصرف</span><strong>{format_amount(stats['expense_total'])}</strong></article>
      <article class="stat"><span>الصافي بعد الصرف</span><strong>{format_amount(stats['total_amount'])}</strong></article>
    </section>

    <section class="card">
      <h2>إضافة اشتراك جديد</h2>
      <p class="small">ارفع صورة وصل التحويل، وسيحاول النظام قراءة بياناتها تلقائياً قبل الحفظ.</p>
      <form action="/analyze" method="post" enctype="multipart/form-data" data-loading="analyze">
        <div class="form-grid">
          <div class="field">
            <label>اسم المشترك</label>
            <input name="subscriber_name" required maxlength="150" placeholder="اكتب اسم المشترك">
          </div>
          <div class="field">
            <label>صورة وصل التحويل</label>
            <input type="file" name="image" accept="image/jpeg,image/png,image/webp" required>
          </div>
        </div>
        <div class="actions" style="margin-top:16px">
          <button type="submit">تحليل الصورة</button>
        </div>
      </form>
    </section>

    <section class="card">
      <div class="section-head">
        <div>
          <h2>سجلات الاشتراكات ({len(filtered)})</h2>
          <p class="small">النطاق الحالي: {escape(range_label)}</p>
        </div>
        <button type="button" class="{filter_btn_cls}" id="open-filter-modal" aria-haspopup="dialog" aria-controls="filter-modal" aria-label="الفلاتر والتصدير" title="الفلاتر والتصدير" onclick="openFilterModal()">
          <svg viewBox="0 0 24 24" width="22" height="22" aria-hidden="true">
            <path fill="currentColor" d="M3 5.75A.75.75 0 0 1 3.75 5h16.5a.75.75 0 0 1 .53 1.28L14 13.06V19a.75.75 0 0 1-1.2.6l-3-2.25A.75.75 0 0 1 9.5 16.8v-3.74L3.22 6.28A.75.75 0 0 1 3 5.75Z"/>
          </svg>
        </button>
      </div>
      <div class="table-wrap"><table>
        <thead><tr>
          <th>#</th><th>المشترك</th><th>المبلغ</th><th>رقم الحركة</th>
          <th>المحوّل</th><th>المستلم / التاجر</th><th>التاريخ والوقت</th><th>الصورة</th>
        </tr></thead>
        <tbody>{table_rows}</tbody>
      </table></div>
    </section>

    <div id="filter-modal" class="modal" hidden>
      <div class="modal-backdrop" data-close-modal onclick="closeFilterModal()"></div>
      <div class="modal-card" role="dialog" aria-modal="true" aria-labelledby="filter-modal-title">
        <div class="modal-head">
          <h2 id="filter-modal-title">الفلاتر والتصدير</h2>
          <button type="button" class="icon-btn" data-close-modal aria-label="إغلاق" onclick="closeFilterModal()">×</button>
        </div>
        <p class="small">حدد الفترة حسب تاريخ التحويل، ثم صدّر نفس النتائج إلى Excel.</p>
        <form class="toolbar" method="get" action="/">
          <div class="filters">
            <div class="field">
              <label for="date_from">من تاريخ</label>
              <input id="date_from" type="date" name="date_from" value="{escape(date_from, quote=True)}">
            </div>
            <div class="field">
              <label for="date_to">إلى تاريخ</label>
              <input id="date_to" type="date" name="date_to" value="{escape(date_to, quote=True)}">
            </div>
            <button type="submit">تطبيق الفلتر</button>
            <a class="btn btn-light" href="/">إعادة ضبط</a>
          </div>
          <a class="btn btn-excel" href="/export.xlsx{query}">تصدير Excel</a>
        </form>
      </div>
    </div>
    """)


@app.get("/export.xlsx")
def export_excel(date_from: str = Query(""), date_to: str = Query("")):
    rows = filter_rows(fetch_subscriptions(), date_from, date_to)[0]
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "الاشتراكات"
    sheet.sheet_view.rightToLeft = True
    headers = [
        "الرقم", "اسم المشترك", "المبلغ", "رقم الحركة", "اسم المحوّل",
        "اسم المستلم / التاجر", "تاريخ التحويل", "وقت التحويل", "تاريخ الحفظ"
    ]
    sheet.append(headers)
    header_fill = PatternFill("solid", fgColor="9F1239")
    header_font = Font(name="Cairo", bold=True, color="FFFFFF")
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row in rows:
        amount_value = parse_amount(row.get("amount"))
        sheet.append([
            row["id"],
            row.get("subscriber_name") or "",
            amount_value if amount_value else (row.get("amount") or ""),
            row.get("transaction_id") or "",
            row.get("sender_name") or "",
            row.get("merchant_name") or "",
            row.get("transfer_date") or "",
            row.get("transfer_time") or "",
            row.get("created_at") or "",
        ])

    widths = [10, 24, 14, 36, 28, 24, 16, 14, 22]
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[chr(64 + index)].width = width

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    filename = "subscriptions.xlsx"
    if date_from or date_to:
        filename = f"subscriptions_{date_from or 'start'}_{date_to or 'end'}.xlsx"
    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.post("/analyze", response_class=HTMLResponse)
async def analyze(subscriber_name: str = Form(...), image: UploadFile = File(...)):
    subscriber_name = subscriber_name.strip()
    if not subscriber_name:
        raise HTTPException(400, "اسم المشترك مطلوب")

    data = await image.read()
    if len(data) > MAX_FILE_SIZE:
        raise HTTPException(413, "حجم الصورة أكبر من 8MB")
    try:
        import io
        im = Image.open(io.BytesIO(data))
        fmt = (im.format or "").upper()
        if fmt not in ALLOWED_FORMATS:
            raise HTTPException(400, "صيغة الصورة غير مدعومة. استخدم JPG أو PNG أو WEBP.")
        im.verify()
    except UnidentifiedImageError:
        raise HTTPException(400, "الملف المرفوع ليس صورة صالحة")
    except OSError:
        raise HTTPException(400, "تعذر قراءة الصورة")

    filename = f"{uuid.uuid4().hex}{ALLOWED_FORMATS[fmt]}"
    path = UPLOAD_DIR / filename
    path.write_bytes(data)

    try:
        ocr_text, fields = read_receipt(path)
    except pytesseract.TesseractNotFoundError:
        path.unlink(missing_ok=True)
        return page('<section class="card"><h2>لم يتم العثور على Tesseract</h2><p>ثبت Tesseract OCR واتبع تعليمات README ثم أعد تشغيل التطبيق.</p><a class="btn btn-primary" href="/">رجوع</a></section>')
    except Exception as e:
        path.unlink(missing_ok=True)
        return page(f'<section class="card"><h2>تعذر تحليل الصورة</h2><p>{escape(str(e))}</p><a class="btn btn-primary" href="/">رجوع</a></section>')

    def inp(name, label, value):
        return f'<div class="field"><label>{label}</label><input name="{name}" value="{escape(value or "", quote=True)}"></div>'

    return page(f"""
    <section class="card">
      <h2>مراجعة البيانات المستخرجة</h2>
      <div class="notice">هذه قراءة آلية وقد تخطئ. راجع كل حقل مع صورة الوصل قبل الحفظ.</div>
      <p><img class="preview" src="/uploads/{filename}" alt="صورة الوصل"></p>
      <form action="/save" method="post">
        <input type="hidden" name="image_filename" value="{filename}">
        <input type="hidden" name="ocr_text" value="{escape(ocr_text[:12000], quote=True)}">
        <div class="review-grid">
          {inp("subscriber_name","اسم المشترك",subscriber_name)}
          {inp("amount","مبلغ التحويل",fields["amount"])}
          {inp("transaction_id","رقم الحركة",fields["transaction_id"])}
          {inp("sender_name","اسم المحوّل",fields["sender_name"])}
          {inp("merchant_name","اسم المستلم / التاجر",fields["merchant_name"])}
          {inp("transfer_date","تاريخ التحويل",fields["transfer_date"])}
          {inp("transfer_time","وقت التحويل",fields["transfer_time"])}
        </div>
        <div class="actions" style="margin-top:16px">
          <button type="submit">تأكيد وحفظ الاشتراك</button>
          <a class="btn btn-light" href="/">إلغاء</a>
        </div>
      </form>
      <details><summary>النص الخام الذي قرأه OCR</summary><pre>{escape(ocr_text)}</pre></details>
    </section>
    """)


@app.post("/save")
def save(
    subscriber_name: str = Form(...),
    amount: str = Form(""),
    transaction_id: str = Form(""),
    sender_name: str = Form(""),
    merchant_name: str = Form(""),
    transfer_date: str = Form(""),
    transfer_time: str = Form(""),
    image_filename: str = Form(...),
    ocr_text: str = Form("")
):
    subscriber_name = subscriber_name.strip()
    if not subscriber_name:
        raise HTTPException(400, "اسم المشترك مطلوب")
    # لا نقبل اسم ملف يحتوي مسارات أو أحرفاً غير متوقعة
    if not re.fullmatch(r"[a-f0-9]{32}\.(jpg|png|webp)", image_filename):
        raise HTTPException(400, "اسم ملف غير صالح")
    if not (UPLOAD_DIR / image_filename).is_file():
        raise HTTPException(400, "صورة الوصل غير موجودة")

    with db_cursor() as cur:
        cur.execute("""
            INSERT INTO subscriptions
            (subscriber_name, amount, transaction_id, sender_name, merchant_name,
             transfer_date, transfer_time, image_filename, ocr_text, created_at)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
        """, (
            subscriber_name, amount.strip(), transaction_id.strip(),
            sender_name.strip(), merchant_name.strip(), transfer_date.strip(),
            transfer_time.strip(), image_filename, ocr_text,
            datetime.now().isoformat(timespec="seconds")
        ))
    return RedirectResponse("/", status_code=303)


def expenses_page(error=""):
    expenses = fetch_expenses()
    income_total = sum_amounts(fetch_subscriptions())
    expense_total = sum_amounts(expenses)
    remaining = income_total - expense_total
    today = datetime.now().strftime("%Y-%m-%d")
    error_html = f'<div class="notice">{escape(error)}</div>' if error else ""

    table_rows = ""
    for row in expenses:
        shown_date = parse_flexible_date(row.get("expense_date") or "")
        date_label = shown_date.strftime("%d/%m/%Y") if shown_date else (row.get("expense_date") or "-")
        table_rows += f"""<tr>
        <td>{row['id']}</td>
        <td class="amount">{escape(format_amount(parse_amount(row.get("amount"))))}</td>
        <td>{escape(row.get("recipient_name") or "-")}</td>
        <td>{escape(row.get("reason") or "-")}</td>
        <td class="mono">{escape(date_label)}</td>
        </tr>"""
    if not table_rows:
        table_rows = '<tr><td class="empty" colspan="5">لا توجد صرفيات محفوظة بعد.</td></tr>'

    return page(f"""
    <section class="stats">
      <article class="stat"><span>إجمالي الاشتراكات</span><strong>{format_amount(income_total)}</strong></article>
      <article class="stat"><span>إجمالي الصرف</span><strong>{format_amount(expense_total)}</strong></article>
      <article class="stat"><span>المتبقي</span><strong>{format_amount(remaining)}</strong></article>
      <article class="stat"><span>عدد الصرفيات</span><strong>{len(expenses)}</strong></article>
    </section>

    <section class="card">
      <h2>تسجيل صرف</h2>
      <p class="small">يُطرح المبلغ من الإجمالي ويُحفظ في جدول الصرفيات. المتبقي الحالي: {format_amount(remaining)}</p>
      {error_html}
      <form action="/expenses" method="post">
        <div class="form-grid">
          <div class="field">
            <label for="amount">المبلغ</label>
            <input id="amount" name="amount" required maxlength="64" placeholder="مثال: 25000">
          </div>
          <div class="field">
            <label for="recipient_name">اسم المستلم</label>
            <input id="recipient_name" name="recipient_name" required maxlength="255" placeholder="اسم مستلم المبلغ">
          </div>
          <div class="field">
            <label for="reason">السبب</label>
            <input id="reason" name="reason" required maxlength="500" placeholder="سبب الصرف">
          </div>
          <div class="field">
            <label for="expense_date">التاريخ</label>
            <input id="expense_date" type="date" name="expense_date" required value="{today}">
          </div>
        </div>
        <div class="actions" style="margin-top:16px">
          <button type="submit">حفظ الصرف</button>
        </div>
      </form>
    </section>

    <section class="card">
      <h2>جدول الصرفيات ({len(expenses)})</h2>
      <p class="small">كل عملية صرف محفوظة هنا وتُخصم من إجمالي المبالغ.</p>
      <div class="table-wrap"><table>
        <thead><tr>
          <th>#</th><th>المبلغ</th><th>اسم المستلم</th><th>السبب</th><th>التاريخ</th>
        </tr></thead>
        <tbody>{table_rows}</tbody>
      </table></div>
    </section>
    """, title="صرف", active="expenses")


@app.get("/expenses", response_class=HTMLResponse)
def expenses_home():
    return expenses_page()


@app.post("/expenses", response_class=HTMLResponse)
def save_expense(
    amount: str = Form(...),
    recipient_name: str = Form(...),
    reason: str = Form(...),
    expense_date: str = Form(...),
):
    recipient_name = recipient_name.strip()
    reason = reason.strip()
    expense_date = expense_date.strip()
    amount_value = parse_amount(amount)
    parsed_date = parse_iso_date(expense_date) or parse_flexible_date(expense_date)

    if amount_value <= 0:
        return expenses_page("أدخل مبلغ صرف أكبر من صفر.")
    if not recipient_name:
        return expenses_page("اسم المستلم مطلوب.")
    if not reason:
        return expenses_page("سبب الصرف مطلوب.")
    if not parsed_date:
        return expenses_page("تاريخ الصرف غير صالح.")

    remaining = remaining_balance()
    if amount_value > remaining:
        return expenses_page(
            f"المبلغ أكبر من المتبقي الحالي ({format_amount(remaining)})."
        )

    with db_cursor() as cur:
        cur.execute("""
            INSERT INTO expenses (amount, recipient_name, reason, expense_date, created_at)
            VALUES (%s, %s, %s, %s, %s)
        """, (
            format_amount(amount_value),
            recipient_name,
            reason,
            parsed_date.isoformat(),
            datetime.now().isoformat(timespec="seconds"),
        ))
    return RedirectResponse("/expenses", status_code=303)


@app.get("/health")
def health():
    with db_cursor() as cur:
        cur.execute("SELECT 1")
    return {"status": "ok", "database": "mysql"}
