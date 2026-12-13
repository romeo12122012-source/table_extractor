# مستخرج الجداول — Table Extractor
# Sarki Data Extraction System
# Version 4.3
# Developer: R.A.S
# Date: 2026
#
# الجديد في 4.0:
#   • تحقق قبل الحفظ: الناتج بيتقارن بالأصل المقروء من نص الـ PDF محلياً
#     (بدون أي API) قبل كتابة الملف النهائي.
#   • لو فيه فروق جوهرية: الملف النهائي مايتكتبش، وبيتكتب ملف مراجعة بدلاً منه
#     فيه شيت «مراجعة» بموضع كل فرق وقيمته في الأصل وفي الإخراج.
#   • تكرار القيمة مسموح داخل نفس اليوم/الخلية المدمجة فقط، مش بره حدودها.
#   • كل شكل جدول بياخد شيت لوحده بدل ما يتخلط مع أعمدة أول ملف.
#   • الحفاظ على نوع الخلية: التواريخ تواريخ، والأرقام أرقام، والأكواد (00123) نص.
#   • الصفحات السكان (بدون نص): قراءة تانية للموديل للمقارنة — اتفاق مش تحقق.

# الجديد في 4.1:
#   • لو فيه فروق جوهرية: بيتحفظ ملف المراجعة الأول، وبعدين البرنامج بيسألك
#     سؤال واحد: «راجعت؟ أصدّر الملف النهائي؟» — لو وافقت، بيكتب الملف
#     النهائي بنفس البيانات. لو رفضت، مش بيكتب أي ملف نهائي.
#   • التصدير اليدوي بيتسجّل في شيت «مراجعة» عشان يبان إن إنسان راجعه.

# الجديد في 4.2:
#   • الملف النهائي بقى نسخة من ملف المراجعة نفسه بعد ما تراجعه وتعدّل فيه،
#     مش من بيانات البرنامج — فأي تعديل تعمله في الإكسل بيتحفظ زي ما هو.
#     (متنساش تحفظ في إكسل قبل ما تضغط «نعم».)

# الجديد في 4.3:
#   • أعمدة الساعات بقت بتتحفظ وقت زي ما هي مكتوبة (٨:٣٠)، مش رقم 830.
#   • لو كلمة «إجازة» اتكررت في عمود أرقام (زي الخصم)، بتظهر ملاحظة في
#     شيت «مراجعة» عشان تراجعها، بدل ما تعدّي من غير ما حد ياخد باله.

import time, io, os, sys, re, json, threading, traceback, subprocess, shutil
import unicodedata, datetime
from pathlib import Path
from typing  import List, Dict, Optional

# ─────────────────────────────────────────────────────────────────────────────
# تثبيت المكتبات تلقائياً عند الحاجة
# ─────────────────────────────────────────────────────────────────────────────

REQUIRED = {
    "google.generativeai": "google-generativeai",
    "fitz":                "pymupdf",
    "pandas":              "pandas",
    "openpyxl":            "openpyxl",
    "PIL":                 "Pillow",
}

def _auto_install():
    missing = []
    for mod, pkg in REQUIRED.items():
        try:
            __import__(mod)
        except ImportError:
            missing.append((mod, pkg))
    if not missing:
        return []
    try:
        import tkinter as _tk
        win = _tk.Tk()
        win.title("جاري تثبيت المكتبات…")
        win.geometry("480x160")
        win.configure(bg="#1a1a2e")
        win.resizable(False, False)
        _tk.Label(win, text="⚙  جاري تثبيت المكتبات المطلوبة…",
                  font=("Tahoma", 11, "bold"), bg="#1a1a2e", fg="#00d4aa").pack(pady=(22, 4))
        _tk.Label(win, text=", ".join(p for _, p in missing),
                  font=("Courier", 9), bg="#1a1a2e", fg="#7eb8f7").pack()
        sv = _tk.StringVar(value="يرجى الانتظار…")
        _tk.Label(win, textvariable=sv, font=("Tahoma", 8),
                  bg="#1a1a2e", fg="#666").pack(pady=8)
        win.update()
    except Exception:
        win = None; sv = None

    installed = []
    for mod, pkg in missing:
        if sv: sv.set(f"تثبيت  {pkg}…"); win.update()
        try:
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", pkg, "--quiet"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            installed.append(pkg)
        except Exception:
            if sv: sv.set(f"فشل تثبيت: {pkg}"); win.update()

    if win:
        sv.set("تم التثبيت! جاري إعادة التشغيل…"); win.update()
        win.after(1400, win.destroy); win.mainloop()
    return installed

# SARKI_NO_AUTOINSTALL=1 يمنع أي pip/شبكة وقت الاستيراد (للتشغيل الآلي والاختبار)
_installed = [] if os.environ.get("SARKI_NO_AUTOINSTALL") == "1" else _auto_install()
if _installed:
    os.execv(sys.executable, [sys.executable] + sys.argv)

# ─────────────────────────────────────────────────────────────────────────────
# الاستيراد الرئيسي
# ─────────────────────────────────────────────────────────────────────────────

try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox, scrolledtext
    import pandas as pd
    from PIL import Image, ImageTk
except ImportError as e:
    print(f"خطأ فادح: {e}"); sys.exit(1)

try:
    import google.generativeai as genai
    GENAI_OK = True
except ImportError:
    GENAI_OK = False

try:
    import fitz
    FITZ_OK = True
except ImportError:
    FITZ_OK = False

# ─────────────────────────────────────────────────────────────────────────────
# الإعدادات العامة
# ─────────────────────────────────────────────────────────────────────────────

APP_TITLE       = "مستخرج الجداول"
APP_VERSION     = "4.3"
MODEL_DEFAULT   = "gemini-flash-latest"
PDF_DPI         = 250
IMG_MAX_PX      = 1600
RATE_WAIT_SEC   = 20
FALLBACK_COLS   = ["التاريخ", "من", "إلى", "العدد", "الخصم", "المستلم", "ملاحظات"]
CHART_SHEET     = "مخطط_البيانات"

PREFERRED_MODELS = [
    "gemini-flash-latest", "gemini-1.5-flash", "gemini-1.5-pro",
    "gemini-pro-vision",   "gemini-1.0-pro-vision",
    "gemini-2.0-flash",    "gemini-2.0-flash-lite",
]

# الألوان
C_BG    = "#0f0f1a"
C_PANEL = "#16213e"
C_CARD  = "#1a1a2e"
C_ACC   = "#00d4aa"
C_ACC2  = "#7eb8f7"
C_TXT   = "#e8e8f0"
C_DIM   = "#555577"
C_ERR   = "#ff6b6b"
C_WARN  = "#ffd166"
C_HDR   = "#0a3d62"

SUPPORTED_IMG = [".png", ".jpg", ".jpeg", ".bmp", ".tiff", ".tif", ".webp"]

# ─────────────────────────────────────────────────────────────────────────────
# نصوص الاستخراج (Prompts)
# ─────────────────────────────────────────────────────────────────────────────

DETECT_COLS_PROMPT = """
انظر إلى هذه الصورة التي تحتوي على جدول.
اكتشف أسماء الأعمدة من صف العناوين فقط.
أعد JSON فقط: {"columns": ["العمود1", "العمود2", ...]}
"""

def build_extract_prompt(cols: List[str]) -> str:
    numbered = "\n".join(f'{i+1}. "{c}"' for i, c in enumerate(cols))
    example  = ", ".join(f'"{c}": "..."' for c in cols)
    return f"""
أنت نظام متخصص في استخراج البيانات من جداول السركي العربية المكتوبة بخط اليد.

الأعمدة الموجودة في هذا الجدول:
{numbered}

المطلوب: استخرج جميع صفوف البيانات — تجاهل صف العناوين — وأعدها كـ JSON فقط.
- الخلايا الفارغة: ""
- الخلايا غير الواضحة: "؟"
- اقرأ العربية من اليمين لليسار
- انقل الأرقام والتواريخ حرفياً كما هي مكتوبة: بدون تقريب، بدون تصحيح، وبدون
  تغيير سنة التاريخ.
- لا تكمل أي تسلسل من عندك (مثل زيادة السنة في الصف اللي بعده). لو التاريخ مش
  مكتوب في الصف، اتركه "".
- لو الخلية مدمجة والقيمة مكتوبة مرة واحدة: كرّر نفس القيمة في صفوف الخلية
  المدمجة فقط، ولا تكرّرها خارجها.
- لا تحذف صف الإجمالي/المجموع إذا كان ظاهراً في الجدول.
- لا تضيف صفوفاً غير موجودة في الصورة.

[
  {{ {example} }},
  ...
]
"""

def build_second_prompt(cols: List[str]) -> str:
    """قراءة ثانية مستقلة لنفس الصفحة — للمقارنة فقط (الصفحات السكان)."""
    numbered = "\n".join(f'{i+1}. "{c}"' for i, c in enumerate(cols))
    example  = ", ".join(f'"{c}": "..."' for c in cols)
    return f"""
أنت مدقق بيانات. اقرأ هذا الجدول مرة أخرى بحذر شديد، بغرض التدقيق فقط.

الأعمدة:
{numbered}

قواعد صارمة:
- انقل ما تراه حرفياً. لا تستنتج ولا تكمل أي نمط.
- الأرقام والتواريخ: انقلها كما هي، رقم برقم.
- الخلية الفارغة: ""  — الخلية غير الواضحة: "؟"
- لا تحذف صفوفاً (بما فيها صف الإجمالي إن وُجد).
- لا تكرّر قيمة إلا داخل نفس الخلية المدمجة.

أعد JSON فقط:
[
  {{ {example} }},
  ...
]
"""


# ─────────────────────────────────────────────────────────────────────────────
# تحميل الملفات
# ─────────────────────────────────────────────────────────────────────────────

class FileLoader:

    @staticmethod
    def load(path: str) -> List[Image.Image]:
        return FileLoader._load_pdf(path) \
               if Path(path).suffix.lower() == ".pdf" \
               else [Image.open(path).convert("RGB")]

    @staticmethod
    def _load_pdf(path: str) -> List[Image.Image]:
        if not FITZ_OK:
            raise EnvironmentError("مكتبة pymupdf غير مثبتة")
        doc   = fitz.open(path)
        mat   = fitz.Matrix(PDF_DPI / 72.0, PDF_DPI / 72.0)
        pages = []
        for pg in doc:
            pix = pg.get_pixmap(matrix=mat, alpha=False)
            pages.append(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
        doc.close()
        return pages

    @staticmethod
    def page_count(path: str) -> int:
        if not FITZ_OK or Path(path).suffix.lower() != ".pdf":
            return 1
        doc = fitz.open(path)
        n   = doc.page_count
        doc.close()
        return n

    @staticmethod
    def extract_embedded_images(path: str) -> List[bytes]:
        """
        استخراج الصور المضمنة داخل ملف الـ PDF
        (اللوغو، الرسومات، الأختام).
        """
        if not FITZ_OK or Path(path).suffix.lower() != ".pdf":
            return []
        doc    = fitz.open(path)
        images = []
        for pg in doc:
            for img in pg.get_images(full=True):
                xref = img[0]
                try:
                    raw = doc.extract_image(xref)
                    images.append(raw["image"])
                except Exception:
                    pass
        doc.close()
        return images


def resize_img(img: Image.Image) -> Image.Image:
    w, h = img.size
    if max(w, h) > IMG_MAX_PX:
        s   = IMG_MAX_PX / max(w, h)
        img = img.resize((int(w * s), int(h * s)), Image.LANCZOS)
    return img


# ─────────────────────────────────────────────────────────────────────────────
# التحقق من النتائج قبل التصدير  (جديد في 4.0)
#
#   الفكرة: الناتج اللي بيرجع من الموديل بيتقارن بالأصل قبل ما يتكتب في Excel.
#   المقارنة بتحصل محلياً من نص الـ PDF نفسه (بدون أي API)، فمفيش أي حاجة
#   خاصة بتتبعت لمكان تاني في مرحلة التحقق.
#
#   ثلاث درجات للتحقق:
#     1) جدول مقروء هندسياً من نص الصفحة  → مقارنة صف بصف (الأقوى)
#     2) نص بدون جدول                    → التأكد إن كل تاريخ/رقم موجود في الصفحة
#     3) صفحة سكان بدون نص               → قراءة تانية من الموديل للمقارنة فقط
#                                          (اتفاق مش تحقق من الأصل)
#
#   القواعد المهمة:
#     - لا يتم تعديل أي قيمة ولا تخمينها؛ كل فرق بيتسجل بموضعه في الأصل والإخراج.
#     - تكرار القيمة مسموح داخل نفس اليوم/الخلية المدمجة فقط، مش بره حدودها.
#     - الخلايا الفاضية فعلاً تفضل فاضية.
#     - لو فيه فروق جوهرية، الملف النهائي مش بيتكتب، وبيتكتب ملف مراجعة بدلاً منه.
# ─────────────────────────────────────────────────────────────────────────────

VERIFY_ENABLED   = True    # قارن قبل الحفظ
ASK_BEFORE_FINAL = True    # لو فيه فروق: اسأل المستخدم قبل تصدير الملف النهائي
SECOND_READ_SCAN = True    # قراءة تانية للموديل للصفحات السكان (اتفاق فقط)
MAX_SHOWN        = 6       # أقصى عدد قيم تظهر كدليل في صف المراجعة

AR2EN = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")

# كلمات تدل على صف الإجمالي (بتظهر معكوسة/مقطّعة في نص PDF، فبنقبل أكثر من صورة)
TOTAL_WORDS = ("اجمال", "إجمال", "امجلا", "اجما", "مجلا", "جمالا", "مجموع",
               "عومجم", "total", "grand")

MONTHS_EN = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
             "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12}
MONTHS_AR = {"يناير": 1, "فبراير": 2, "مارس": 3, "ابريل": 4, "أبريل": 4,
             "مايو": 5, "يونيو": 6, "يوليو": 7, "اغسطس": 8, "أغسطس": 8,
             "سبتمبر": 9, "اكتوبر": 10, "أكتوبر": 10, "نوفمبر": 11, "ديسمبر": 12}

_DATE_A   = re.compile(r"^(\d{1,4})[\s\-/.]*([A-Za-z\u0621-\u064A]{3,12})[\s\-/.]*(\d{2,4})$")
_DATE_N   = re.compile(r"^(\d{1,2})[\s\-/.](\d{1,2})[\s\-/.](\d{2,4})$")
_DATE_ISO = re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ].*)?$")
_NUM      = re.compile(r"^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$")
_CODE     = re.compile(r"^(?:\d[\d\-+/.]*\d|[A-Za-z]{1,6}\d[\d\-+]*)$")


def norm(s):
    """توحيد النص: أرقام عربية → لاتينية، إزالة الكشيدة، مسافات مفردة."""
    if s is None:
        return ""
    s = unicodedata.normalize("NFKC", str(s)).translate(AR2EN)
    s = s.replace("٫", ".").replace("٬", "").replace("ـ", "")
    return re.sub(r"\s+", " ", s).strip()


def _year(y):
    y = int(y)
    return (2000 + y if y <= 69 else 1900 + y) if y < 100 else y


def _mkdate(y, m, d):
    try:
        return datetime.date(_year(y), int(m), int(d))
    except Exception:
        return None


def parse_date(v):
    """يرجع datetime.date أو None."""
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    s = norm(v)
    if not s:
        return None
    m = _DATE_ISO.match(s)
    if m:
        return _mkdate(*m.groups())
    m = _DATE_A.match(s)
    if m:
        d, mon, y = m.groups()
        mn = MONTHS_EN.get(mon.strip().lower()[:3]) or MONTHS_AR.get(mon.strip())
        return _mkdate(y, mn, d) if mn else None
    m = _DATE_N.match(s)
    if m:
        a, b, y = m.groups()
        return _mkdate(y, b, a)
    return None


def to_number(v):
    """يرجع float أو None. الأكواد اللي فيها شرطة (1918-7126) مش أرقام."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = norm(v).replace(",", "").replace(" ", "")
    if not s or not _NUM.match(s):
        return None
    try:
        return float(s)
    except Exception:
        return None


def value_key(v):
    """
    مفتاح مقارنة: تاريخ أو رقم أو كود (حروف/أرقام لاتينية).
    النص الحر العربي بيرجع None لأنه غير موثوق في نص PDF (حروف مقلوبة/مقطّعة).
    """
    s = norm(v)
    if not s:
        return None
    d = parse_date(s)
    if d is not None:
        return "D:%04d-%02d-%02d" % (d.year, d.month, d.day)
    n = to_number(s)
    if n is not None:
        return "N:%g" % round(n, 6)
    c = s.replace(" ", "")
    if _CODE.match(c):
        return "C:" + c.lower()
    return None


def is_total_row(values):
    low = re.sub(r"\s+", "", norm(" ".join(norm(v) for v in values if v))).lower()
    return any(w in low for w in TOTAL_WORDS)


def _show_keys(keys, limit=MAX_SHOWN):
    out = []
    for k in keys:
        if not k:
            continue
        out.append(k.split(":", 1)[1])
    return "، ".join(out[:limit]) + (" …" if len(out) > limit else "")


class PageSource:
    """
    مصدر الصفحة:
      tier='table' → جدول مقروء من نص الصفحة (صفوف + أعمدة + تواريخ)
      tier='text'  → نص بدون جدول (تواريخ/أرقام فقط)
      tier='none'  → مفيش نص (سكان)
    """

    def __init__(self, tier, page_no=1):
        self.tier = tier
        self.page_no = page_no
        self.raw_rows = []     # [ [نص الخلية, ...], ... ] لصفوف البيانات فقط
        self.keys = []         # [ [مفتاح, ...], ... ] نفس الترتيب
        self.anchors = []      # [(فهرس صف البيانات, التاريخ)] أول ظهور لكل تاريخ
        self.dates = set()
        self.numbers = set()
        self.header = []
        self.has_total = False

    @property
    def rows(self):
        return len(self.raw_rows)


def _classify(vals, i, model_cols):
    """تصنيف صف داخل الجدول المقروء: عنوان/رأس/إجمالي/بيانات."""
    nonempty = [v for v in vals if v]
    nums = [v for v in nonempty if to_number(v) is not None]
    if not nonempty:
        return "empty"
    if is_total_row(vals):
        return "total"
    if len(nonempty) == 1 and not nums:
        return "title"
    names = {norm(c).lower() for c in model_cols if norm(c)}
    if sum(1 for v in nonempty if norm(v).lower() in names) >= 2:
        return "header"
    if i < 3 and len(nonempty) >= 2 and len(nums) <= 1 \
            and not any(parse_date(v) for v in nonempty):
        return "header"
    return "data"


def read_page_source(page, model_cols, page_no=1):
    """يقرأ الصفحة محلياً من نص الـ PDF. لا يرسل أي شيء لأي API."""
    grid = None
    try:
        tabs = page.find_tables()
        if tabs.tables:
            t = max(tabs.tables, key=lambda tb: tb.row_count * tb.col_count)
            if t.row_count >= 2 and t.col_count >= 2:
                grid = t.extract()
    except Exception:
        grid = None

    if grid:
        rows = [[norm(v) for v in r] for r in grid]
        kinds = [_classify(r, i, model_cols) for i, r in enumerate(rows)]
        data_idx = [i for i, k in enumerate(kinds) if k == "data"]
        ps = PageSource("table", page_no)
        ps.header = next((rows[i] for i, k in enumerate(kinds) if k == "header"), [])
        ps.has_total = any(k == "total" for k in kinds)
        for i in data_idx:
            ps.raw_rows.append(rows[i])
            ks = []
            for v in rows[i]:
                k = value_key(v)
                if k and not k.startswith("D:"):
                    ks.append(k)
            ps.keys.append(ks)
            for v in rows[i]:
                d = parse_date(v)
                if d is not None:
                    ps.anchors.append((len(ps.raw_rows) - 1, d))
                    break
        ps.dates = {d for _, d in ps.anchors}
        ps.numbers = {to_number(v) for r in rows for v in r
                      if to_number(v) is not None}
        return ps

    txt = page.get_text().strip()
    if len(txt) < 20:
        return PageSource("none", page_no)
    ps = PageSource("text", page_no)
    for w in page.get_text("words"):
        v = norm(w[4])
        d = parse_date(v)
        if d is not None:
            ps.dates.add(d)
        n = to_number(v)
        if n is not None:
            ps.numbers.add(round(n, 6))
    return ps


class SourceDoc:
    """
    يفتح الأصل مرة واحدة عشان يقرأ نص الصفحات محلياً.
    ملف صورة أو PDF بدون طبقة نص → tier='none'.
    """

    def __init__(self, path: str):
        self.doc = None
        if FITZ_OK and Path(path).suffix.lower() == ".pdf":
            try:
                self.doc = fitz.open(path)
            except Exception:
                self.doc = None

    def page_source(self, i: int, cols: List[str]) -> "PageSource":
        if self.doc is None or i >= self.doc.page_count:
            return PageSource("none", i + 1)
        try:
            return read_page_source(self.doc[i], cols, i + 1)
        except Exception:
            return PageSource("none", i + 1)

    def close(self):
        try:
            if self.doc is not None:
                self.doc.close()
        except Exception:
            pass


def model_date_of(row, cols):
    """(التاريخ, اسم العمود) لأول خلية في الصف تُقرأ كتاريخ."""
    for c in cols:
        d = parse_date(row.get(c))
        if d is not None:
            return d, c
    return None, ""


def merge_findings(items):
    """دمج الفروق اللي من نفس النوع/العمود/القيمة في نطاق صفوف واحد."""
    groups, order = {}, []
    for it in items:
        k = (it["sev"], it["kind"], it["col"], it["out"])
        if k not in groups:
            groups[k] = dict(it, rows=[])
            order.append(k)
        groups[k]["rows"].extend(it["rows"])
    out = []
    for k in order:
        g = groups[k]
        g["rows"] = sorted(set(g["rows"]))
        out.append(g)
    return out


def _verify_by_row(ps, mrows, mdata, cols):
    """جدول بلا تواريخ: مقارنة صف بصف بنفس الترتيب."""
    f = []
    for k, i in enumerate(mdata):
        if k >= len(ps.keys):
            break
        pool = {}
        for x in ps.keys[k]:
            pool[x] = pool.get(x, 0) + 1
        used = {}
        for c in cols:
            v = mrows[i].get(c)
            key = value_key(v)
            if key is None or key.startswith("D:"):
                continue
            if used.get(key, 0) < pool.get(key, 0):
                used[key] = used.get(key, 0) + 1
            else:
                f.append(dict(sev="conflict", kind="value", col=c, rows=[i], out=norm(v),
                              src=_show_keys(ps.keys[k]),
                              msg="القيمة غير موجودة في نفس الصف بالأصل"))
    return f


def _verify_by_anchor(ps, mrows, mdata, cols):
    """
    جدول فيه تواريخ: تجميع صفوف الإخراج حسب اليوم (يوم/شهر)، ومقارنة كل مجموعة
    بمدى صفوفها في الأصل. التجميع بيوم/شهر (مش بالسنة) مقصود: خطأ السنة في
    الإخراج ما يزحلقش المقارنة كلها، وبيظهر كفرق تاريخ واضح في نفس اليوم.
    """
    f = []
    amap = {}
    for idx, (_, d) in enumerate(ps.anchors):
        amap.setdefault((d.month, d.day), idx)

    groups, cur, unknown = {}, None, []
    for i in mdata:
        d, _ = model_date_of(mrows[i], cols)
        if d is not None:
            idx = amap.get((d.month, d.day))
            if idx is None:
                unknown.append(i)
                groups.setdefault(0 if cur is None else cur, []).append(i)
                continue
            cur = idx
        groups.setdefault(0 if cur is None else cur, []).append(i)

    page_keys = set()
    for ks in ps.keys:
        page_keys.update(ks)

    cursor = 0
    for idx, (_, adate) in enumerate(ps.anchors):
        rows = groups.get(idx, [])
        if not rows:
            f.append(dict(sev="conflict", kind="date_missing", col="", rows=[],
                          src=adate.strftime("%d-%b-%y"), out="",
                          msg="يوم موجود في الأصل وغير موجود في الإخراج"))
            continue
        span = range(cursor, min(cursor + len(rows), len(ps.keys)))
        cursor += len(rows)
        span_keys = set()
        for k in span:
            span_keys.update(ps.keys[k])

        bad = [i for i in rows if model_date_of(mrows[i], cols)[0] not in (None, adate)]
        if bad:
            got, got_col = model_date_of(mrows[bad[0]], cols)
            f.append(dict(sev="conflict", kind="date", col=got_col, rows=bad,
                          out=got.strftime("%d-%b-%y") if got else "",
                          src=adate.strftime("%d-%b-%y"),
                          msg="السنة/التاريخ مختلف عن الأصل في نفس اليوم"))

        model_keys = set()
        for i in rows:
            for c in cols:
                key = value_key(mrows[i].get(c))
                if key and not key.startswith("D:"):
                    model_keys.add(key)
        for i in rows:
            for c in cols:
                v = mrows[i].get(c)
                key = value_key(v)
                if key is None or key.startswith("D:") or key in span_keys:
                    continue
                f.append(dict(sev="conflict", kind="value", col=c, rows=[i], out=norm(v),
                              src=_show_keys(sorted(span_keys)),
                              msg="القيمة غير موجودة في صفوف نفس اليوم بالأصل"))

        lost = span_keys - model_keys
        if lost:
            elsewhere = lost <= page_keys
            f.append(dict(sev="info" if elsewhere else "warning",
                          kind="value_missing", col="", rows=rows, out="",
                          src=_show_keys(sorted(lost)),
                          msg="قيم في الأصل مش ظاهرة في الإخراج لنفس اليوم"
                              + (" (موجودة في يوم آخر — احتمال إزاحة صف)" if elsewhere else "")))

    for i in unknown:
        vals = [norm(mrows[i].get(c)) for c in cols if parse_date(mrows[i].get(c))]
        f.append(dict(sev="conflict", kind="date_unknown", col="", rows=[i],
                      out=vals[0] if vals else "", src="",
                      msg="تاريخ غير موجود في الأصل"))
    return f


def verify_rows(ps, mrows, cols):
    """يقارن صفوف الإخراج بمصدر الصفحة. يرجّع قائمة فروق (dict)."""
    if not VERIFY_ENABLED:
        return []
    if ps.tier == "none":
        return [dict(sev="info", kind="no_text", col="", rows=[], src="", out="",
                     msg="لا يوجد نص في الصفحة (سكان) — لا يمكن التحقق محلياً")]
    if ps.tier == "text":
        f = []
        page_nums = {round(x, 6) for x in ps.numbers}
        for i, r in enumerate(mrows):
            for c in cols:
                v = r.get(c)
                d = parse_date(v)
                if d is not None and d not in ps.dates:
                    f.append(dict(sev="conflict", kind="date", col=c, rows=[i], out=norm(v),
                                  src="، ".join(sorted(x.strftime("%d-%b-%y") for x in ps.dates))[:150],
                                  msg="تاريخ غير موجود في نص الصفحة"))
                    continue
                n = to_number(v)
                if n is not None and round(n, 6) not in page_nums:
                    f.append(dict(sev="conflict", kind="value", col=c, rows=[i], out=norm(v),
                                  src="", msg="قيمة غير موجودة في نص الصفحة"))
        f.append(dict(sev="warning", kind="no_grid", col="", rows=[], src="", out="",
                      msg="الصفحة فيها نص بس مفيش جدول مقروء — التحقق جزئي "
                          "(وجود القيمة في الصفحة فقط، بدون ربطها بصفها)"))
        return merge_findings(f)

    # tier == table
    f = []
    mdata, mtotal = [], []
    for i, r in enumerate(mrows):
        vals = [r.get(c) for c in cols if r.get(c) not in (None, "")]
        if vals and is_total_row(vals):
            mtotal.append(i)
        else:
            mdata.append(i)

    if len(mdata) != len(ps.raw_rows):
        f.append(dict(sev="conflict", kind="row_count", col="", rows=[],
                      src=str(len(ps.raw_rows)), out=str(len(mdata)),
                      msg="عدد صفوف البيانات مختلف عن الجدول في الأصل"))

    f.extend(_verify_by_anchor(ps, mrows, mdata, cols) if ps.anchors
             else _verify_by_row(ps, mrows, mdata, cols))

    if ps.has_total and not mtotal:
        f.append(dict(sev="conflict", kind="missing_total", col="", rows=[], src="", out="",
                      msg="صف الإجمالي موجود في الأصل وغير موجود في الإخراج"))
    elif mtotal and not ps.has_total:
        f.append(dict(sev="warning", kind="extra_total", col="", rows=mtotal, src="", out="",
                      msg="صف إجمالي في الإخراج غير موجود في الأصل"))

    unclear = [i for i, r in enumerate(mrows)
               if any(norm(r.get(c)) in ("؟", "?") for c in cols)]
    if unclear:
        f.append(dict(sev="warning", kind="unclear", col="", rows=unclear, src="", out="",
                      msg="خلايا غير واضحة (؟)"))
    empty = [i for i, r in enumerate(mrows) if all(not norm(r.get(c)) for c in cols)]
    if empty:
        f.append(dict(sev="warning", kind="empty_rows", col="", rows=empty, src="", out="",
                      msg="صفوف فارغة تماماً"))
    return merge_findings(f)


def verify_agreement(rows_a, rows_b, cols):
    """
    مقارنة قراءتين للموديل لنفس الصفحة (للصفحات السكان فقط).
    دي اتفاق بين قراءتين، وليست تحققاً من الأصل.
    """
    f = []
    if len(rows_a) != len(rows_b):
        f.append(dict(sev="conflict", kind="disagree", col="", rows=[],
                      src=str(len(rows_b)), out=str(len(rows_a)),
                      msg="القراءتان أعطتا عدد صفوف مختلفاً"))
    for i, (a, b) in enumerate(zip(rows_a, rows_b)):
        for c in cols:
            ka, kb = value_key(a.get(c)), value_key(b.get(c))
            if ka is None and kb is None:
                if norm(a.get(c)) != norm(b.get(c)):
                    f.append(dict(sev="conflict", kind="disagree", col=c, rows=[i],
                                  src=norm(b.get(c)), out=norm(a.get(c)),
                                  msg="القراءتان مختلفتان في هذه الخلية"))
            elif ka != kb:
                f.append(dict(sev="conflict", kind="disagree", col=c, rows=[i],
                              src=norm(b.get(c)), out=norm(a.get(c)),
                              msg="القراءتان مختلفتان في هذه الخلية"))
    return merge_findings(f)


KIND_LABEL = {
    "date": "تاريخ", "value": "قيمة", "row_count": "عدد الصفوف",
    "missing_total": "صف الإجمالي", "extra_total": "صف إجمالي",
    "date_missing": "يوم ناقص", "date_unknown": "تاريخ غريب",
    "value_missing": "قيمة ناقصة", "disagree": "اختلاف قراءتين",
    "no_text": "بدون نص", "no_grid": "بدون جدول", "unclear": "غير واضح",
    "empty_rows": "صفوف فاضية", "manual_ok": "تصدير بتأكيد",
    "leave_spread": "إجازة في عمود أرقام",
}

# ─────────────────────────────────────────────────────────────────────────────
# محرك الاستخراج
# ─────────────────────────────────────────────────────────────────────────────

def _best_model(api_key: str, log_cb=None) -> str:
    try:
        genai.configure(api_key=api_key)
        available = []
        for m in genai.list_models():
            if "generateContent" in m.supported_generation_methods:
                name = m.name.replace("models/", "")
                available.append(name)
                if log_cb: log_cb(f"  وُجد: {name}")
        for pref in PREFERRED_MODELS:
            for a in available:
                if pref in a:
                    if log_cb: log_cb(f"  ✅ مختار: {a}")
                    return a
        if available:
            return available[0]
    except Exception as e:
        if log_cb: log_cb(f"  ⚠  {e}")
    return MODEL_DEFAULT


class ExtractionEngine:

    def __init__(self, api_key: str, log_cb=None):
        if not GENAI_OK:
            raise EnvironmentError("مكتبة google-generativeai غير مثبتة")
        genai.configure(api_key=api_key)
        if log_cb: log_cb("\n🔍 جاري اكتشاف الموديل المتاح…")
        self._model_name = _best_model(api_key, log_cb=log_cb)
        if log_cb: log_cb(f"✅ الموديل: {self._model_name}")
        self._model = genai.GenerativeModel(self._model_name)

    # الخطوة 1: اكتشاف أسماء الأعمدة
    def detect_columns(self, img: Image.Image, log_cb=None) -> List[str]:
        if log_cb: log_cb("  الخطوة 1: قراءة عناوين الأعمدة…")
        raw = self._call([DETECT_COLS_PROMPT, resize_img(img)], log_cb)
        if not raw:
            return FALLBACK_COLS
        raw = re.sub(r"```(?:json)?", "", raw).strip().strip("`")
        try:
            s, e = raw.find("{"), raw.rfind("}")
            if s != -1 and e != -1:
                data = json.loads(raw[s:e+1])
                cols = [str(c).strip() for c in data.get("columns", []) if str(c).strip()]
                if len(cols) >= 2:
                    if log_cb: log_cb(f"  ✅ الأعمدة: {cols}")
                    return cols
        except Exception as ex:
            if log_cb: log_cb(f"  ⚠  {ex}")
        return FALLBACK_COLS

    # الخطوة 2: استخراج بيانات الصفحة
    def extract_page(self, img: Image.Image,
                     cols: List[str], log_cb=None) -> List[Dict]:
        img_r  = resize_img(img)
        if log_cb: log_cb(f"     الخطوة 2: استخراج البيانات ({img_r.width}×{img_r.height})…")
        raw = self._call([build_extract_prompt(cols), img_r], log_cb)
        if not raw: return []
        return self._parse(raw, cols, log_cb)

    def extract_page_second(self, img: Image.Image,
                            cols: List[str], log_cb=None) -> List[Dict]:
        raw = self._call([build_second_prompt(cols), resize_img(img)], log_cb)
        if not raw: return []
        return self._parse(raw, cols, log_cb)

    def _call(self, parts, log_cb=None) -> Optional[str]:
        while True:
            try:
                return self._model.generate_content(parts).text.strip()
            except Exception as e:
                err = str(e)
                if "429" in err or "ResourceExhausted" in err or "quota" in err.lower():
                    if log_cb: log_cb(f"  ⏳ حد الطلبات — انتظار {RATE_WAIT_SEC}ث…")
                    time.sleep(RATE_WAIT_SEC)
                else:
                    if log_cb: log_cb(f"  ❌ {err[:180]}")
                    raise

    @staticmethod
    def _parse(text: str, cols: List[str], log_cb=None) -> List[Dict]:
        text = re.sub(r"```(?:json)?", "", text).strip().strip("`")
        s, e = text.find("["), text.rfind("]")
        if s == -1 or e == -1:
            if log_cb: log_cb("     ⚠  لم يُعثر على بيانات JSON")
            return []
        try:
            rows = json.loads(text[s:e+1])
            return [{c: str(r.get(c, "")) for c in cols}
                    for r in rows if isinstance(r, dict)]
        except json.JSONDecodeError as ex:
            if log_cb: log_cb(f"     ⚠  {ex}")
            return []

# ─────────────────────────────────────────────────────────────────────────────
# تصدير Excel مع الرسم البياني والصور المضمنة
# ─────────────────────────────────────────────────────────────────────────────

class ExcelExporter:
    """
    يكتب شيت بيانات لكل شكل جدول (مش أعمدة أول ملف بس)، ويحافظ على نوع الخلية
    (تاريخ/رقم/كود نصي)، ويضيف شيت «مراجعة» بالفروق لو فيه أي ملاحظة.
    """

    # ── تحويل القيمة لنوعها الحقيقي ─────────────────────────────────────────
    @staticmethod
    def typed_value(v, col: str = ""):
        if v is None:
            return None
        if isinstance(v, (datetime.date, datetime.datetime)):
            return v
        s = norm(v)
        if not s:
            return None
        if is_time_col(col) and is_time_like(s):      # 4.3: الساعات تفضل وقت
            return as_time_text(s)
        d = parse_date(s)
        if d is not None:
            return d
        n = to_number(s)
        if n is not None:
            if re.match(r"^[+-]?0\d+$", s.replace(",", "")):   # 00123 كود مش رقم
                return str(v).strip()
            return int(n) if float(n).is_integer() else n
        return str(v).strip()

    @staticmethod
    def column_format(values, col: str = ""):
        vs = [norm(v) for v in values if norm(v)]
        if not vs:
            return None
        if is_time_col(col) and any(is_time_like(v) for v in vs):   # 4.3
            return "@"
        if all(parse_date(v) is not None for v in vs):
            return "DD-MMM-YY"
        nums = [to_number(v) for v in vs]
        if all(n is not None for n in nums):
            if all(float(n).is_integer() for n in nums):
                return "0"
            dec = max([len(v.split(".")[1]) for v in vs if "." in v] or [0])
            return ("0." + "0" * min(dec, 6)) if dec else "General"
        return None

    # ── الحفظ ────────────────────────────────────────────────────────────────
    def save(self, sheets: List[Dict], path: str,
             review_rows: List[Dict] = None, summary: str = "") -> Dict:
        """
        sheets: [{"name": اسم الشيت, "rows": [dict], "cols": [str]}]
        review_rows: [{sheet, loc, kind, out, src, msg, sev}]
        """
        from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
        from openpyxl.worksheet.table import Table, TableStyleInfo
        from openpyxl.utils import get_column_letter
        from openpyxl.chart import BarChart, Reference  # noqa: F401  (متاح للاستخدام لاحقاً)

        try:
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                wb = writer.book
                thin = Side(style="thin", color="2d4059")
                border = Border(left=thin, right=thin, top=thin, bottom=thin)
                h_fill = PatternFill("solid", fgColor="0a3d62")
                h_font = Font(bold=True, color="00d4aa", name="Tahoma", size=11)
                d_font = Font(name="Tahoma", size=10, color="e8e8f0")
                a_fill = PatternFill("solid", fgColor="16213e")
                w_fill = PatternFill("solid", fgColor="1a1a2e")

                made = []
                for si, sh in enumerate(sheets):
                    cols = sh["cols"]
                    rows = sh["rows"]
                    df = pd.DataFrame(
                        [{c: self.typed_value(r.get(c), c) for c in cols} for r in rows],
                        columns=cols)
                    name = (sh.get("name") or f"جدول{si + 1}")[:31]
                    df.to_excel(writer, index=False, sheet_name=name)
                    ws = writer.sheets[name]
                    ws.sheet_view.rightToLeft = True

                    fmts = {j + 1: self.column_format([r.get(c) for r in rows], c)
                            for j, c in enumerate(cols)}
                    max_row, max_col = df.shape
                    for ri, row_cells in enumerate(ws.iter_rows(), 1):
                        ws.row_dimensions[ri].height = 20
                        for cell in row_cells:
                            cell.border = border
                            cell.alignment = Alignment(horizontal="center",
                                                       vertical="center", wrap_text=True)
                            if ri == 1:
                                cell.fill = h_fill
                                cell.font = h_font
                            else:
                                cell.font = d_font
                                cell.fill = a_fill if ri % 2 == 0 else w_fill
                                val = cell.value
                                if isinstance(val, (datetime.date, datetime.datetime)):
                                    cell.number_format = "DD-MMM-YY"
                                elif isinstance(val, bool) or val is None:
                                    pass
                                elif isinstance(val, int):
                                    cell.number_format = "0"
                                elif isinstance(val, float):
                                    cell.number_format = fmts.get(cell.column) or "General"
                    for col_cells in ws.columns:
                        mx = max((len(str(c.value)) for c in col_cells if c.value), default=10)
                        ws.column_dimensions[col_cells[0].column_letter].width = min(mx + 6, 40)
                    ws.row_dimensions[1].height = 26
                    ws.freeze_panes = "A2"

                    if max_row > 0:
                        ref = f"A1:{get_column_letter(max_col)}{max_row + 1}"
                        tab = Table(displayName=f"SarkiTable{si + 1}", ref=ref)
                        tab.tableStyleInfo = TableStyleInfo(
                            name="TableStyleMedium2", showRowStripes=True,
                            showColumnStripes=False)
                        ws.add_table(tab)
                    made.append({"name": name, "rows": max_row, "cols": max_col})

                if review_rows:
                    self._review_sheet(wb, review_rows, summary)

            return {"sheets": made, "review": bool(review_rows)}

        except PermissionError:
            raise PermissionError(f"تعذّر الكتابة:\n  {path}\nأغلق الملف في Excel أولاً.")

    # ── شيت المراجعة ────────────────────────────────────────────────────────
    @staticmethod
    def _review_sheet(wb, rows, summary):
        from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
        from openpyxl.utils import get_column_letter

        ws = wb.create_sheet("مراجعة")
        ws.sheet_view.rightToLeft = True
        ws["A1"] = "مراجعة التحقق قبل التصدير"
        ws["A1"].font = Font(bold=True, size=14, color="0a3d62", name="Tahoma")
        ws["A2"] = summary or ""
        ws["A2"].font = Font(size=10, color="333333", name="Tahoma")
        ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells("A2:H2")
        ws.row_dimensions[2].height = 42

        heads = ["الملف", "الشيت", "الصفحة", "الخلية", "النوع",
                 "القيمة في الإخراج", "القيمة في الأصل", "ملاحظة"]
        hrow = 4
        for j, h in enumerate(heads, 1):
            c = ws.cell(row=hrow, column=j, value=h)
            c.font = Font(bold=True, color="ffffff", name="Tahoma", size=10)
            c.fill = PatternFill("solid", fgColor="0a3d62")
            c.alignment = Alignment(horizontal="center", vertical="center")

        colors = {"conflict": "ffd6d6", "warning": "fff2cc", "info": "dbe9f6"}
        thin = Side(style="thin", color="c9c9c9")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        r = hrow + 1
        for it in rows:
            vals = [it.get("file", ""), it.get("sheet", ""), it.get("page", ""),
                    it.get("loc", ""),
                    KIND_LABEL.get(it.get("kind", ""), it.get("kind", "")),
                    it.get("out", ""), it.get("src", ""), it.get("msg", "")]
            fill = PatternFill("solid", fgColor=colors.get(it.get("sev"), "ffffff"))
            for j, v in enumerate(vals, 1):
                c = ws.cell(row=r, column=j, value=v)
                c.fill = fill
                c.border = border
                c.font = Font(name="Tahoma", size=9)
                c.alignment = Alignment(horizontal="center", vertical="center",
                                        wrap_text=True)
            r += 1

        widths = [26, 16, 8, 14, 12, 18, 30, 40]
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = f"A{hrow + 1}"


# ─────────────────────────────────────────────────────────────────────────────
# خط الاستخراج الكامل (بدون أي كود واجهة، عشان يبقى قابل للاختبار)
# ─────────────────────────────────────────────────────────────────────────────

def _safe_sheet_name(path: str, n: int) -> str:
    stem = Path(path).stem
    stem = re.sub(r"[\[\]:*?/\\]", "_", stem).strip() or f"جدول{n}"
    return stem[:31]


# ── مساعدات 4.3: الوقت وكلمة «إجازة» ────────────────────────────────────────

_TIME_COL_HINTS = ("ساع", "وقت", "توقيت", "time")
_NUM_COL_HINTS  = ("خصم", "وزن", "سعر", "مبلغ", "قيمة", "كمية", "اجمالي", "إجمالي",
                   "رصيد", "discount", "weight", "price", "amount", "total")
_TIME_RE = re.compile(r"^(\d{1,2})\s*[:.,]\s*(\d{2})$")


def is_time_col(col) -> bool:
    c = norm(col).lower()
    return any(h in c for h in _TIME_COL_HINTS)


def is_time_like(v) -> bool:
    return bool(_TIME_RE.match(norm(v)))


def as_time_text(v) -> str:
    """«8,30» أو «٨:٣٠» → «8:30». بيرجع النص الأصلي لو مش وقت معقول."""
    m = _TIME_RE.match(norm(v))
    if not m:
        return str(v).strip()
    h, mi = int(m.group(1)), int(m.group(2))
    if h > 23 or mi > 59:
        return str(v).strip()
    return "%d:%02d" % (h, mi)


def _norm_ar(s) -> str:
    """توحيد الهمزات والتاء المربوطة عشان المقارنة بالكلمة."""
    s = norm(s)
    for a, b in (("أ", "ا"), ("إ", "ا"), ("آ", "ا"), ("ة", "ه"), ("ى", "ي")):
        s = s.replace(a, b)
    return s


def is_leave(v) -> bool:
    s = _norm_ar(v)
    return bool(s) and s.startswith("اجاز")


def check_leave_spread(sh) -> List[Dict]:
    """كلمة «إجازة» جوّه عمود أرقام (الخصم، الوزن…) → ملاحظة للمراجعة."""
    out = []
    for ci, c in enumerate(sh.get("cols") or []):
        if not any(h in norm(c).lower() for h in _NUM_COL_HINTS):
            continue
        for i, r in enumerate(sh.get("rows") or []):
            v = r.get(c)
            if is_leave(v):
                out.append({
                    "file": "", "sheet": sh.get("name", ""), "page": "",
                    "loc": _loc(ci, [i]), "kind": "leave_spread",
                    "out": str(v).strip(), "src": "",
                    "msg": "الخلية فيها كلمة «إجازة» في عمود أرقام — غالبًا اتكررت "
                           "من العمود اللي جنبها. راجع الورقة.",
                    "sev": "warning",
                })
    return out


def _loc(col_idx: int, rows: List[int]) -> str:
    """A5 أو A5:A7 من فهارس صفوف الإخراج (0-based)."""
    if not rows:
        return ""
    from openpyxl.utils import get_column_letter
    prefix = ""
    if col_idx >= 0:
        prefix = get_column_letter(col_idx + 1)
    excel_rows = [r + 2 for r in rows]      # +1 للعناوين +1 لأن Excel يبدأ من 1
    if len(excel_rows) == 1:
        return f"{prefix}{excel_rows[0]}"
    if excel_rows == list(range(excel_rows[0], excel_rows[-1] + 1)):
        return f"{prefix}{excel_rows[0]}:{prefix}{excel_rows[-1]}"
    return "، ".join(f"{prefix}{r}" for r in excel_rows[:8]) + \
           (" …" if len(excel_rows) > 8 else "")


def run_extraction(paths: List[str], out_path: str, api_key: str = "",
                   log=None, stat=None, prog=None, engine=None,
                   second_read: Optional[bool] = None, confirm=None) -> Dict:
    """
    يشتغل من غير واجهة. يرجّع dict:
      status: 'ok' | 'blocked' | 'error'
      output / review_path / sheets / conflicts / warnings / unverified / review_rows
      confirm: دالة بترجع True/False — بتتنادى بعد حفظ ملف المراجعة لما يكون فيه فروق.
    """
    log = log or (lambda m, t="": None)
    stat = stat or (lambda m: None)
    prog = prog or (lambda v: None)
    if second_read is None:
        second_read = SECOND_READ_SCAN

    engine = engine or ExtractionEngine(api_key, log_cb=log)
    sheets: List[Dict] = []
    by_sig: Dict[tuple, int] = {}
    review_rows: List[Dict] = []
    counts = {"conflict": 0, "warning": 0, "info": 0}
    unverified = 0
    total = len(paths)

    for fi, fpath in enumerate(paths, 1):
        fname = Path(fpath).name
        log(f"\n[{fi}/{total}] {fname}", "info")
        stat(f"تحميل {fname}…")
        pages = FileLoader.load(fpath)
        log(f"  الصفحات: {len(pages)}", "ok")
        if not pages:
            log("  ⚠  الملف بدون صفحات — تم تخطيه", "warn")
            continue
        srcdoc = SourceDoc(fpath)

        stat("الخطوة 1: اكتشاف الأعمدة…")
        cols = engine.detect_columns(pages[0], log_cb=log)
        log("  📋 الأعمدة (%d): %s" % (len(cols), "  |  ".join(cols)), "info")
        sig = tuple(norm(c) for c in cols)
        if sig not in by_sig:
            by_sig[sig] = len(sheets)
            sheets.append({"name": "بيانات_السركي" if not sheets else _safe_sheet_name(fpath, len(sheets)),
                           "rows": [], "cols": cols})
            if len(sheets) > 1:
                log(f"  ⚠  شكل جدول مختلف ({len(cols)} عمود) — هياخد شيت منفصل: "
                    f"{sheets[-1]['name']}", "warn")
        sh = sheets[by_sig[sig]]

        for pi, page in enumerate(pages):
            lbl = f"صفحة {pi + 1}/{len(pages)}"
            log(f"  ── {lbl}…", "info")
            stat(f"الخطوة 2: {lbl}…")
            prog((fi - 1 + pi / len(pages)) / total * 100)

            rows = engine.extract_page(page, cols=cols, log_cb=log)
            log(f"     ✅ صفوف: {len(rows)}", "ok")

            # ── التحقق (محلياً من نص الصفحة، بدون أي API) ──────────────────
            off = len(sh["rows"])      # موضع أول صف من الصفحة داخل الشيت
            ps = srcdoc.page_source(pi, cols)
            finds = verify_rows(ps, rows, cols)
            if ps.tier == "none":
                unverified += 1
                if second_read:
                    log("     🔁 قراءة ثانية للمقارنة (اتفاق مش تحقق من الأصل)…", "warn")
                    try:
                        rows2 = engine.extract_page_second(page, cols=cols, log_cb=log)
                        finds = [x for x in finds if x["kind"] != "no_text"]
                        finds += verify_agreement(rows, rows2, cols)
                        finds.append(dict(sev="info", kind="no_grid", col="", rows=[],
                                          src="", out="",
                                          msg="قراءتان من الموديل اتفقتا — ده اتفاق بين "
                                              "قراءتين، وليس تحققاً من الأصل"))
                    except Exception as ex:
                        log(f"     ⚠  تعذّرت القراءة الثانية: {ex}", "warn")
                        finds.append(dict(sev="warning", kind="no_text", col="", rows=[],
                                          src="", out="",
                                          msg="الصفحة سكان بدون نص ولم تتم قراءة ثانية — "
                                              "القيم غير متحقق منها"))
                else:
                    finds = [dict(sev="warning", kind="no_text", col="", rows=[], src="",
                                  out="", msg="الصفحة سكان بدون نص — القيم غير متحقق منها")]

            for x in finds:
                counts[x["sev"]] = counts.get(x["sev"], 0) + 1
                col_idx = -1
                if x.get("col") in cols:
                    col_idx = cols.index(x["col"])
                review_rows.append({
                    "file": fname, "sheet": sh["name"], "page": pi + 1,
                    "loc": _loc(col_idx, [off + i for i in (x.get("rows") or [])]),
                    "kind": x["kind"], "out": str(x.get("out", "")),
                    "src": str(x.get("src", "")), "msg": x.get("msg", ""),
                    "sev": x["sev"],
                })
            if finds:
                bad = [x for x in finds if x["sev"] == "conflict"]
                log("     🔎 تحقق: %d فرق جوهري، %d ملاحظة"
                    % (len(bad), len(finds) - len(bad)),
                    "err" if bad else "warn")
                for x in finds[:12]:
                    mark = {"conflict": "✗", "warning": "!", "info": "•"}.get(x["sev"], "•")
                    log(f"       {mark} {x['msg']}"
                        + (f" [{x.get('col') or ''}]" if x.get("col") else "")
                        + (f" الإخراج: {x['out']}" if x.get("out") else "")
                        + (f" / الأصل: {x['src']}" if x.get("src") else ""),
                        "err" if x["sev"] == "conflict" else "warn")
                if len(finds) > 12:
                    log(f"       … و{len(finds) - 12} ملاحظة أخرى في شيت «مراجعة»", "warn")
            else:
                log("     ✅ تحقق: مطابق للأصل", "ok")

            sh["rows"].extend(rows)

            if pi < len(pages) - 1:
                log(f"   ⏳ انتظار {RATE_WAIT_SEC}ث…", "warn")
                time.sleep(RATE_WAIT_SEC)
        srcdoc.close()

    if not sheets or not any(s["rows"] for s in sheets):
        return {"status": "error", "message": "لم يتم استخراج أي صف", "conflicts": 0}

    for sh in sheets:                       # 4.3: «إجازة» في عمود أرقام
        for item in check_leave_spread(sh):
            counts["warning"] = counts.get("warning", 0) + 1
            review_rows.append(item)

    n_rows = sum(len(s["rows"]) for s in sheets)
    summary = ("فروق جوهرية: %d · ملاحظات: %d · صفحات غير متحقق منها: %d · صفوف: %d"
               % (counts["conflict"], counts["warning"], unverified, n_rows))

    prog(100)
    stat("حفظ ملف Excel…")
    exporter = ExcelExporter()
    result = {"sheets": [s["name"] for s in sheets], "rows": n_rows,
              "conflicts": counts["conflict"], "warnings": counts["warning"],
              "unverified": unverified, "review_rows": review_rows, "summary": summary}

    if counts["conflict"]:
        rp = Path(out_path)
        review_path = str(rp.with_name(rp.stem + "_مراجعة" + (rp.suffix or ".xlsx")))
        exporter.save(sheets, review_path, review_rows, summary)
        result.update(status="blocked", output="", review_path=review_path)
        log(f"\n⛔ فيه {counts['conflict']} فرق جوهري — الملف النهائي لم يُكتب.", "err")
        log(f"   ملف المراجعة: {review_path}", "warn")

        # ── 4.1: تصدير الملف النهائي بعد تأكيد المستخدم ────────────────────
        approved = False
        if ASK_BEFORE_FINAL and confirm is not None:
            try:
                approved = bool(confirm(review_path, counts["conflict"], counts["warning"]))
            except Exception as ex:
                log(f"   ⚠  تعذّر سؤال المستخدم: {ex}", "warn")
                approved = False
        if not approved:
            log("   الملف النهائي مااتكتبش. لو الأرقام صح، شغّل تاني ووافق على سؤال التصدير.", "warn")
            return result

        # ── 4.2: الملف النهائي = نسخة من ملف المراجعة اللي راجعه/عدّله ──────
        src_review = Path(review_path)
        if src_review.exists():
            try:
                shutil.copyfile(str(src_review), str(out_path))
                result.update(status="ok", output=out_path, review_path=review_path,
                              confirmed=True, from_review=True)
                log("\n✅  صدّرت الملف النهائي كنسخة من ملف المراجعة اللي راجعته.", "ok")
                log(f"   الملف النهائي: {out_path}", "ok")
                return result
            except Exception as ex:
                log(f"   ⚠  تعذّر نسخ ملف المراجعة: {ex} — هيتم الحفظ من بيانات البرنامج.", "warn")

        exporter.save(sheets, out_path, review_rows, summary)
        result.update(status="ok", output=out_path, review_path=review_path,
                      confirmed=True, from_review=False)
        log("\n⚠  ملف المراجعة مش موجود — اتصدّر من بيانات البرنامج.", "warn")
        log(f"   الملف النهائي: {out_path}", "ok")
        return result

    exporter.save(sheets, out_path, review_rows if review_rows else None, summary)
    result.update(status="ok", output=out_path, review_path="")
    log(f"\n✅  تم الحفظ → {out_path}", "ok")
    return result


# ─────────────────────────────────────────────────────────────────────────────
# واجهة المستخدم
# ─────────────────────────────────────────────────────────────────────────────

class MainWindow(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE}  v{APP_VERSION}")
        self.geometry("1220x770")
        self.configure(bg=C_BG)
        self.resizable(True, True)

        self._paths: List[str] = []
        self._output: str      = ""
        self._thumb            = None
        self._prev_pages: list = []
        self._prev_idx: int    = 0

        self._build_ui()
        self._boot_log()
        if GENAI_OK and FITZ_OK:
            self.after(300, self._add_pdf)

    # ── سجل بدء التشغيل ──────────────────────────────────────────────────────

    def _boot_log(self):
        env = os.environ.get("GEMINI_API_KEY", "")
        if env: self._key_var.set(env)

        self._log("━" * 50)
        self._log(f"  {APP_TITLE}  —  الإصدار {APP_VERSION}")
        self._log("━" * 50)
        self._log(f"  الموديل  : {MODEL_DEFAULT}")
        self._log(f"  المكتبة  : {'✅ جاهزة'    if GENAI_OK else '❌ غير مثبتة'}",
                  "ok" if GENAI_OK else "err")
        self._log(f"  PDF      : {'✅ PyMuPDF'  if FITZ_OK  else '❌ غير مثبتة'}",
                  "ok" if FITZ_OK  else "err")
        self._log(f"  المفتاح  : {'✅ من البيئة' if env     else '⚠️  أدخله بالأسفل'}",
                  "ok" if env else "warn")
        self._log(f"  التحقق   : {'✅ قبل الحفظ (يقارن بالأصل)' if VERIFY_ENABLED else '⚠️  متوقف'}",
                  "ok" if VERIFY_ENABLED else "warn")
        self._log("━" * 50)
        self._log("  ✦ الأعمدة تُكتشف تلقائياً من الجدول", "info")
        self._log("━" * 50 + "\n")

        if not GENAI_OK or not FITZ_OK:
            self._log("⚙  اضغط [ تثبيت المكتبات ] لإصلاح المشكلة", "warn")
        else:
            self._log("✅ كل شيء جاهز — سيفتح مربع اختيار الملف…")

    # ── بناء الواجهة ──────────────────────────────────────────────────────────

    def _build_ui(self):
        # شريط العنوان
        hdr = tk.Frame(self, bg=C_HDR, pady=11)
        hdr.pack(fill="x")
        tk.Label(hdr, text=f"◉  {APP_TITLE}",
                 font=("Tahoma", 16, "bold"),
                 bg=C_HDR, fg=C_ACC).pack(side="left", padx=20)
        tk.Label(hdr,
                 text="حوّل جداول PDF والصور إلى Excel",
                 font=("Tahoma", 9), bg=C_HDR, fg=C_DIM).pack(side="left")
        tk.Label(hdr, text=f"  v{APP_VERSION}  ",
                 font=("Courier", 8, "bold"),
                 bg=C_ACC, fg=C_HDR, padx=6, pady=2).pack(side="right", padx=18)

        body = tk.Frame(self, bg=C_BG)
        body.pack(fill="both", expand=True, padx=12, pady=8)
        self._build_left(body).pack(side="left", fill="y", padx=(0, 10))
        self._build_right(body).pack(side="left", fill="both", expand=True)

    def _build_left(self, parent):
        f = tk.Frame(parent, bg=C_PANEL, width=310)
        f.pack_propagate(False)

        def sec(txt, color=C_DIM):
            tk.Label(f, text=txt, bg=C_PANEL, fg=color,
                     font=("Tahoma", 8, "bold"),
                     anchor="w", pady=5).pack(fill="x", padx=12)

        tk.Frame(f, bg=C_PANEL, height=8).pack()

        # تثبيت المكتبات لو ناقصة
        if not GENAI_OK or not FITZ_OK:
            miss = []
            if not GENAI_OK: miss.append("google-generativeai")
            if not FITZ_OK:  miss.append("pymupdf")
            tk.Button(f, text="⚙  تثبيت المكتبات المطلوبة",
                      command=self._install,
                      bg=C_ERR, fg="#fff",
                      font=("Tahoma", 9, "bold"),
                      relief="flat", cursor="hand2", pady=8,
                      activebackground="#cc0000",
                      activeforeground="#fff").pack(fill="x", padx=12)
            tk.Label(f, text="ناقص: " + ", ".join(miss),
                     bg=C_PANEL, fg=C_ERR,
                     font=("Tahoma", 7), anchor="w").pack(fill="x", padx=12)
            tk.Frame(f, bg=C_PANEL, height=6).pack()

        # مفتاح الـ API
        sec("◈ API KEY (aistudio.google.com مجاناً من )", C_ACC)
        kr = tk.Frame(f, bg=C_PANEL); kr.pack(fill="x", padx=12)
        self._key_var = tk.StringVar()
        self._key_ent = tk.Entry(kr, textvariable=self._key_var,
                                 show="•", font=("Courier", 9),
                                 bg=C_CARD, fg=C_TXT,
                                 insertbackground=C_ACC,
                                 relief="flat", bd=0)
        self._key_ent.pack(side="left", fill="x", expand=True, ipady=6, padx=(0, 4))
        self._show_k = False
        tk.Button(kr, text="👁", command=self._toggle_key,
                  bg=C_CARD, fg=C_DIM, font=("Segoe UI", 9),
                  relief="flat", cursor="hand2", padx=4).pack(side="left")

        lr = tk.Frame(f, bg=C_PANEL); lr.pack(fill="x", padx=12, pady=(3, 0))
        tk.Label(lr, text="🔗 aistudio.google.com",
                 bg=C_PANEL, fg=C_ACC2, font=("Tahoma", 7)).pack(side="left")
        self._mkbtn("🔑 اختبار المفتاح", lr, self._test_key, "right")

        # الملفات
        tk.Frame(f, bg=C_PANEL, height=8).pack()
        sec("◈ الملفات", C_ACC)
        br = tk.Frame(f, bg=C_PANEL); br.pack(fill="x", padx=12)
        self._mkbtn("📄 إضافة PDF",   br, self._add_pdf, "left")
        self._mkbtn("🖼 إضافة صورة", br, self._add_img, "left", 4)

        self._lb = tk.Listbox(f, height=7, selectmode="extended",
                              bg=C_CARD, fg=C_TXT, font=("Tahoma", 8),
                              selectbackground=C_ACC, selectforeground=C_HDR,
                              relief="flat", activestyle="none", highlightthickness=0)
        self._lb.pack(fill="x", padx=12, pady=(6, 2))
        self._lb.bind("<<ListboxSelect>>", self._on_sel)

        br2 = tk.Frame(f, bg=C_PANEL); br2.pack(fill="x", padx=12, pady=2)
        self._mkbtn("✕ حذف", br2, self._remove, "left")
        self._mkbtn("✕ مسح الكل", br2, self._clear, "left", 4)

        # ملف الإخراج
        tk.Frame(f, bg=C_PANEL, height=6).pack()
        sec("◈ ملف Excel للحفظ", C_ACC)
        or_ = tk.Frame(f, bg=C_PANEL); or_.pack(fill="x", padx=12)
        self._outv = tk.StringVar(value="(لم يُحدد بعد)")
        tk.Entry(or_, textvariable=self._outv, font=("Tahoma", 8),
                 bg=C_CARD, fg=C_TXT, insertbackground=C_ACC,
                 relief="flat", bd=0, width=24).pack(
                     side="left", fill="x", expand=True, ipady=4, padx=(0, 4))
        self._mkbtn("…", or_, self._pick_out, "left")

        # خيارات
        tk.Frame(f, bg=C_PANEL, height=6).pack()
        sec("◈ معلومه هامه", C_ACC)

        tk.Label(f,
                 text="✔ يقارن الناتج بالأصل قبل الحفظ\n"
                      "  ولو فيه فرق جوهري بيكتب ملف مراجعة\n"
                      "  بدل الملف النهائي",
                 bg=C_PANEL, fg=C_ACC2, font=("Tahoma", 7),
                 anchor="w", justify="right", wraplength=282).pack(
                     fill="x", padx=12, pady=(0, 4))

        tk.Label(f, text=f"⏳ إعادة المحاولة عند تجاوز الحد ({RATE_WAIT_SEC}ث)",
                 bg=C_PANEL, fg=C_DIM, font=("Tahoma", 7), anchor="w").pack(
                     fill="x", padx=12, pady=(4, 0))

        # شريط التقدم
        tk.Frame(f, bg=C_PANEL, height=8).pack()
        sec("◈ التقدم", C_ACC)
        self._prog = ttk.Progressbar(f, mode="determinate", length=280)
        self._prog.pack(padx=12, fill="x")
        s = ttk.Style(); s.theme_use("default")
        s.configure("TProgressbar", troughcolor=C_CARD, background=C_ACC, thickness=7)
        self._statv = tk.StringVar(value="جاهز")
        tk.Label(f, textvariable=self._statv, bg=C_PANEL, fg=C_ACC2,
                 font=("Tahoma", 8), wraplength=280,
                 justify="right", anchor="e").pack(fill="x", padx=12, pady=3)

        # زر التشغيل
        tk.Frame(f, bg=C_PANEL, height=10).pack()
        self._run_btn = tk.Button(
            f, text="◉  بدء الاستخراج",
            command=self._run,
            bg=C_ACC, fg=C_HDR,
            font=("Tahoma", 12, "bold"),
            relief="flat", cursor="hand2", pady=11,
            activebackground="#00f0bb",
            activeforeground=C_HDR)
        self._run_btn.pack(fill="x", padx=12, pady=(0, 14))
        return f

    def _build_right(self, parent):
        f = tk.Frame(parent, bg=C_BG)

        nav = tk.Frame(f, bg=C_BG); nav.pack(fill="x")
        tk.Label(nav, text="معاينة الملف", bg=C_BG, fg=C_DIM,
                 font=("Tahoma", 8, "bold"), anchor="w").pack(side="left")
        self._pg_lbl = tk.Label(nav, text="", bg=C_BG, fg=C_ACC2,
                                font=("Tahoma", 8))
        self._pg_lbl.pack(side="right")
        self._mkbtn("▶", nav, self._pg_next, "right", 2)
        self._mkbtn("◀", nav, self._pg_prev, "right")

        self._canvas = tk.Canvas(f, bg=C_CARD, height=310,
                                 highlightthickness=1,
                                 highlightbackground="#2d4059")
        self._canvas.pack(fill="x", pady=(3, 10))

        tk.Label(f, text="السجل", bg=C_BG, fg=C_DIM,
                 font=("Tahoma", 8, "bold"), anchor="w").pack(fill="x")
        self._logbox = scrolledtext.ScrolledText(
            f, bg=C_CARD, fg=C_ACC,
            font=("Courier", 9), relief="flat",
            insertbackground=C_ACC, state="disabled")
        self._logbox.pack(fill="both", expand=True)
        self._logbox.tag_config("ok",   foreground=C_ACC)
        self._logbox.tag_config("err",  foreground=C_ERR)
        self._logbox.tag_config("warn", foreground=C_WARN)
        self._logbox.tag_config("info", foreground=C_ACC2)
        return f

    # ── أدوات مساعدة ──────────────────────────────────────────────────────────

    @staticmethod
    def _mkbtn(text, parent, cmd, side="left", padx=0):
        b = tk.Button(parent, text=text, command=cmd,
                      bg=C_CARD, fg=C_TXT,
                      font=("Tahoma", 8), relief="flat", cursor="hand2",
                      activebackground=C_ACC, activeforeground=C_HDR,
                      padx=6, pady=3)
        b.pack(side=side, padx=padx)
        return b

    def _toggle_key(self):
        self._show_k = not self._show_k
        self._key_ent.config(show="" if self._show_k else "•")

    def _log(self, msg, tag=""):
        self._logbox.configure(state="normal")
        self._logbox.insert("end", msg + "\n", tag)
        self._logbox.see("end")
        self._logbox.configure(state="disabled")

    def _alog(self, m, t=""): self.after(0, lambda: self._log(m, t))
    def _astat(self, m):      self.after(0, lambda: self._statv.set(m))
    def _aprog(self, v):      self.after(0, lambda: self._prog.__setitem__("value", v))

    # ── تثبيت المكتبات ────────────────────────────────────────────────────────

    def _install(self):
        self._log("\n⚙  جاري التثبيت…", "warn")
        def _do():
            pkgs = []
            if not GENAI_OK: pkgs.append("google-generativeai")
            if not FITZ_OK:  pkgs.append("pymupdf")
            for pkg in pkgs:
                self._alog(f"  تثبيت {pkg}…", "info")
                try:
                    subprocess.check_call(
                        [sys.executable, "-m", "pip", "install", pkg, "--quiet"],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                    self._alog(f"  ✅ {pkg}", "ok")
                except Exception:
                    self._alog(f"  ❌ فشل: {pkg}", "err"); return
            self._alog("\n✅ تم — إعادة التشغيل…", "ok")
            self.after(1500, lambda: os.execv(sys.executable,
                                              [sys.executable] + sys.argv))
        threading.Thread(target=_do, daemon=True).start()

    # ── اختبار المفتاح ────────────────────────────────────────────────────────

    def _test_key(self):
        key = self._key_var.get().strip()
        if not key:
            messagebox.showwarning(APP_TITLE, "أدخل مفتاح API أولاً"); return
        if not GENAI_OK:
            messagebox.showerror(APP_TITLE, "المكتبة غير مثبتة — اضغط تثبيت"); return
        self._log("\n🔑 اختبار المفتاح…", "info")
        self._astat("جاري الاختبار…")
        def _do():
            try:
                genai.configure(api_key=key)
                self._alog("🔍 الموديلات المتاحة:", "info")
                available = []
                for m in genai.list_models():
                    if "generateContent" in m.supported_generation_methods:
                        name = m.name.replace("models/", "")
                        available.append(name)
                        self._alog(f"   ✅ {name}", "ok")
                if not available:
                    self._alog("❌ لا توجد موديلات", "err"); return
                best = _best_model(key)
                self._alog(f"\n✅ أفضل موديل: {best}", "ok")
                self._astat(f"المفتاح صحيح ✓")
                self.after(0, lambda: messagebox.showinfo(
                    APP_TITLE,
                    f"✅  المفتاح صحيح!\n\nالموديل المختار:\n{best}\n\nجاهز للاستخراج!"))
            except Exception as e:
                self._alog(f"❌  {e}", "err")
                self._astat("فشل الاختبار ✗")
                self.after(0, lambda: messagebox.showerror(
                    APP_TITLE, f"❌  فشل الاتصال:\n{str(e)[:200]}"))
        threading.Thread(target=_do, daemon=True).start()

    # ── إدارة الملفات ─────────────────────────────────────────────────────────

    def _add_pdf(self):
        paths = filedialog.askopenfilenames(
            title="اختر ملف PDF",
            filetypes=[("PDF", "*.pdf"), ("الكل", "*.*")])
        self._enqueue(paths)

    def _add_img(self):
        exts  = " ".join(f"*{e}" for e in SUPPORTED_IMG)
        paths = filedialog.askopenfilenames(
            title="اختر صورة",
            filetypes=[("صور", exts), ("الكل", "*.*")])
        self._enqueue(paths)

    def _enqueue(self, paths):
        added = 0
        for p in paths:
            if p not in self._paths:
                self._paths.append(p)
                npg = f"  [{FileLoader.page_count(p)} صفحة]" \
                      if Path(p).suffix.lower() == ".pdf" else ""
                self._lb.insert("end", f"{Path(p).name}{npg}")
                if not self._output:
                    auto = str(Path(p).with_suffix(".xlsx"))
                    self._output = auto
                    self._outv.set(Path(auto).name)
                    self._log(f"حفظ تلقائي → {auto}", "info")
                added += 1
        if added:
            self._log(f"تم إضافة {added} ملف — الإجمالي: {len(self._paths)}", "ok")
            self._lb.selection_clear(0, "end")
            self._lb.selection_set(len(self._paths) - added)
            self._load_preview(self._paths[-added])

    def _remove(self):
        for i in reversed(self._lb.curselection()):
            self._lb.delete(i); self._paths.pop(i)
        self._canvas.delete("all"); self._prev_pages.clear()

    def _clear(self):
        self._paths.clear(); self._lb.delete(0, "end")
        self._canvas.delete("all"); self._prev_pages.clear()
        self._log("تم المسح.", "warn")

    def _pick_out(self):
        p = filedialog.asksaveasfilename(
            title="حفظ Excel باسم…",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if p:
            self._output = p; self._outv.set(Path(p).name)
            self._log(f"الإخراج → {p}", "info")

    # ── المعاينة ──────────────────────────────────────────────────────────────

    def _on_sel(self, _=None):
        sel = self._lb.curselection()
        if sel: self._load_preview(self._paths[sel[0]])

    def _load_preview(self, path):
        self._prev_pages = []; self._prev_idx = 0
        try:
            if Path(path).suffix.lower() == ".pdf" and FITZ_OK:
                doc = fitz.open(path)
                zm  = fitz.Matrix(96 / 72, 96 / 72)
                for pg in doc:
                    px = pg.get_pixmap(matrix=zm, alpha=False)
                    self._prev_pages.append(
                        Image.frombytes("RGB", (px.width, px.height), px.samples))
                doc.close()
            else:
                self._prev_pages = [Image.open(path).convert("RGB")]
        except Exception as e:
            self._log(f"[معاينة] {e}", "err"); return
        self._show_pg(0)

    def _show_pg(self, idx):
        if not self._prev_pages: return
        idx = max(0, min(idx, len(self._prev_pages) - 1))
        self._prev_idx = idx
        pil = self._prev_pages[idx].copy()
        cw  = max(self._canvas.winfo_width(),  700)
        ch  = max(self._canvas.winfo_height(), 310)
        pil.thumbnail((cw, ch))
        self._thumb = ImageTk.PhotoImage(pil)
        self._canvas.delete("all")
        self._canvas.create_image(cw // 2, ch // 2, anchor="center",
                                  image=self._thumb)
        t = len(self._prev_pages)
        self._pg_lbl.config(text=f"صفحة {idx+1} / {t}" if t > 1 else "")

    def _pg_prev(self): self._show_pg(self._prev_idx - 1)
    def _pg_next(self): self._show_pg(self._prev_idx + 1)

    # ── التشغيل ───────────────────────────────────────────────────────────────

    def _run(self):
        if not GENAI_OK:
            messagebox.showerror(APP_TITLE, "❌  المكتبة غير مثبتة — اضغط تثبيت"); return
        if not FITZ_OK and any(Path(p).suffix.lower() == ".pdf" for p in self._paths):
            messagebox.showerror(APP_TITLE, "❌  pymupdf غير مثبتة — اضغط تثبيت"); return
        key = self._key_var.get().strip()
        if not key:
            messagebox.showwarning(APP_TITLE, "أدخل مفتاح API أولاً")
            self._key_ent.focus(); return
        if not self._paths:
            messagebox.showwarning(APP_TITLE, "أضف ملف PDF أو صورة"); return
        if not self._output:
            messagebox.showwarning(APP_TITLE, "حدد مكان حفظ ملف Excel"); return

        self._run_btn.configure(state="disabled")
        self._aprog(0)
        threading.Thread(target=self._worker, args=(key,), daemon=True).start()

    def _ask_export(self, review_path: str, conflicts: int, warnings: int) -> bool:
        """بتتنادى من الـ worker thread: بتسأل على الـ main thread وبتستنى الرد."""
        ev, box = threading.Event(), {}

        def ask():
            try:
                box["ok"] = messagebox.askyesno(
                    APP_TITLE,
                    f"⛔  فيه {conflicts} فرق جوهري بين القراءتين.\n\n"
                    f"اتحفظ ملف المراجعة:\n{review_path}\n\n"
                    f"افتحه، راجع الأرقام، وعدّل اللي محتاج تعديل — واضغط حفظ "
                    f"في إكسل الأول.\n\n"
                    f"لو ضغطت «نعم»، الملف النهائي هيبقى نسخة من الملف ده زي ما هو.\n"
                    f"لو ضغطت «لا»، مش هيتكتب أي ملف نهائي.")
            except Exception:
                box["ok"] = False
            finally:
                ev.set()

        self.after(0, ask)
        ev.wait()
        return bool(box.get("ok"))

    def _worker(self, key: str):
        try:
            res = run_extraction(
                self._paths, self._output, key,
                log=lambda m, t="": self._alog(m, t),
                stat=lambda m: self._astat(m),
                prog=lambda v: self._aprog(v),
                confirm=self._ask_export)

            if res.get("status") == "error":
                msg = res.get("message") or "لم يتم استخراج أي صف"
                self._alog(f"\n❌ {msg}", "err")
                self.after(0, lambda m=msg: messagebox.showerror(APP_TITLE, m))
                return

            if res["status"] == "blocked":
                self._astat("فيه فروق — لم يُحفظ النهائي ⛔")
                msg = (f"⛔  لم يُحفظ الملف النهائي\n\n"
                       f"فروق جوهرية: {res['conflicts']}\n"
                       f"ملاحظات: {res['warnings']}\n\n"
                       f"اتحفظ ملف مراجعة بنفس البيانات + شيت «مراجعة»:\n"
                       f"{res['review_path']}\n\n"
                       f"مفيش ملف نهائي اتكتب. تقدر تعدّل الملف وتحفظه بنفسك، "
                       f"أو تشغّل تاني وتوافق على سؤال التصدير.\n\n"
                       f"(لو عايز توقف المقارنة مؤقتاً: VERIFY_ENABLED = False\n"
                       f"في أول الكود — مش منصوح بيه.)")
                self.after(0, lambda m=msg: messagebox.showwarning(APP_TITLE, m))
                return

            self._aprog(100)
            self._astat("اكتمل ✓")
            extra = ""
            if res.get("confirmed"):
                extra += ("\nاتصدّر كنسخة من ملف المراجعة اللي راجعته، "
                          "بأي تعديلات عملتها فيه.\n")
            if res["warnings"]:
                extra += f"\nملاحظات محتاجة نظرة: {res['warnings']} (شيت «مراجعة»)\n"
            if res["unverified"]:
                extra += (f"\n⚠ {res['unverified']} صفحة سكان بدون نص: القيم دي "
                          f"غير متحقق منها مقابل الأصل.\n")
            msg = (f"✅  اكتمل الاستخراج!\n\n"
                   f"الشيتات          : {', '.join(res['sheets'])}\n"
                   f"الصفوف المستخرجة : {res['rows']}\n"
                   f"الملف            : {res['output']}\n"
                   + extra)
            self.after(0, lambda m=msg: messagebox.showinfo(APP_TITLE, m))

        except Exception:
            tb = traceback.format_exc()
            self._alog(f"\n❌ خطأ:\n{tb}", "err")
            self.after(0, lambda: messagebox.showerror(
                APP_TITLE, "حدث خطأ — راجع السجل للتفاصيل"))
        finally:
            self.after(0, lambda: self._run_btn.configure(state="normal"))


# ─────────────────────────────────────────────────────────────────────────────
# نقطة الدخول
# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    MainWindow().mainloop()