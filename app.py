# -*- coding: utf-8 -*-
"""
نظام تحليل نتائج الاختبارات - أداة مستقلة
-------------------------------------------------
تطبيق Flask يقرأ ملف درجات (Excel/CSV)، يحسب النسب المئوية والتقديرات،
ويرتب الطلاب على مستوى الفصل وعلى مستوى الصف، مع إحصائيات وتصدير للنتائج.

صيغ الملف المدعومة:
  1. شيت واحد يحتوي أعمدة: اسم الطالب، الفصل، الدرجة
  2. شيت لكل فصل (اسم الشيت = اسم الفصل) يحتوي أعمدة: اسم الطالب، الدرجة
يمكن الجمع بين الصيغتين في الملف نفسه؛ إذا وُجد عمود الفصل داخل الشيت فهو الأولوية.

الترتيب: متسلسل (1، 2، 3...) حسب النسبة تنازليًا، وعند التساوي حسب الاسم أبجديًا.

التشغيل محليًا:
  python app.py
"""
import difflib
import io
import json
import logging
import os
import random
import re
import threading
import time
from collections import defaultdict, deque

import pandas as pd
from flask import Flask, jsonify, render_template, request, send_file
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024  # الحد الأقصى لحجم الملف المرفوع: 10MB

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
)

# ---------------------------------------------------------------------------
# حدّ معدل الطلبات
# ---------------------------------------------------------------------------
# الغرض حماية الخدمة من استهلاك المعالج لا التحقق من الهوية: معالجة ملف واحدة
# تستغرق نحو ٨٠ ملي ثانية، فمئات الطلبات المتتابعة من مصدر واحد تُبطئ الجميع.
# العدّ في الذاكرة لكل عامل على حدة، فالحد الفعلي = العدد × عدد العمال.
RATE_LIMIT = int(os.environ.get("RATE_LIMIT", "40"))     # طلبًا
RATE_WINDOW = int(os.environ.get("RATE_WINDOW", "60"))   # في كم ثانية
_hits = defaultdict(deque)
_hits_lock = threading.Lock()


def client_ip():
    """عنوان الطالب الحقيقي؛ Render يضعه في X-Forwarded-For."""
    forwarded = request.headers.get("X-Forwarded-For", "")
    return forwarded.split(",")[0].strip() or request.remote_addr or "unknown"


@app.before_request
def throttle():
    """الطلبات الثقيلة وحدها تُحسب: قراءة الصفحة وفحص الصحة لا يُحسبان."""
    if request.method != "POST":
        return None
    now = time.monotonic()
    ip = client_ip()
    with _hits_lock:
        window = _hits[ip]
        while window and now - window[0] > RATE_WINDOW:
            window.popleft()
        if len(window) >= RATE_LIMIT:
            app.logger.warning("تجاوز حد الطلبات: %s", ip)
            return jsonify(error="طلبات كثيرة في وقت قصير. انتظري دقيقة ثم أعيدي "
                                 "المحاولة."), 429
        window.append(now)
        if len(_hits) > 5000:   # تنظيف دوري لئلا تنمو الذاكرة بلا حد
            for key in [k for k, v in _hits.items()
                        if not v or now - v[-1] > RATE_WINDOW]:
                del _hits[key]
    return None


@app.after_request
def security_headers(response):
    """ترويسات أمان أساسية. الصفحة تُحمّل الخطوط والرسوم من شبكات توصيل محددة."""
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    response.headers.setdefault("Referrer-Policy", "no-referrer")
    response.headers.setdefault(
        "Content-Security-Policy",
        "default-src 'self'; "
        "script-src 'self' 'unsafe-inline' https://cdn.jsdelivr.net; "
        "style-src 'self' 'unsafe-inline' https://fonts.googleapis.com; "
        "font-src 'self' https://fonts.gstatic.com data:; "
        "img-src 'self' data:; "
        "connect-src 'self'; "
        "frame-ancestors 'self'")
    return response


@app.errorhandler(413)
def too_large(_error):
    return jsonify(error="حجم الملف أكبر من عشرة ميجابايت."), 413


@app.errorhandler(500)
def server_error(error):
    app.logger.exception("خطأ غير متوقع: %s", error)
    return jsonify(error="حدث خطأ غير متوقع أثناء المعالجة. تأكدي من الملف وأعيدي "
                         "المحاولة."), 500

# التقديرات حسب نموذج تحليل النتائج المعتمد في المدارس
LEVEL_NAMES = ["ممتاز", "جيد جدًا", "جيد", "مقبول", "ضعيف"]
DEFAULT_THRESHOLDS = (("t_excellent", 90), ("t_vgood", 80), ("t_good", 70), ("t_pass", 50))

# الأسماء المقبولة لكل عمود (عربي/إنجليزي)، تُطابق بعد التوحيد
COLUMN_ALIASES = {
    "name": ["اسم الطالب", "اسم الطالبة", "الاسم", "اسم", "الطالب", "الطالبة", "name", "student", "student name"],
    "class": ["الفصل", "فصل", "الشعبة", "شعبة", "class", "section"],
    "score": ["الدرجة", "درجة", "الدرجه", "درجه", "المجموع", "score", "grade", "mark", "total"],
}

ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")
SHEET_TITLE_INVALID = re.compile(r"[\\/*?:\[\]]")


# ---------------------------------------------------------------------------
# أدوات مساعدة
# ---------------------------------------------------------------------------
def normalize(text):
    """توحيد النص العربي لأغراض المقارنة (إزالة التشكيل، توحيد الهمزات والتاء المربوطة)."""
    text = str(text).strip().lower()
    text = re.sub(r"[\u064B-\u0652\u0640]", "", text)
    text = text.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    text = text.replace("ة", "ه").replace("ى", "ي")
    return text


def find_column(df, key):
    """إرجاع اسم العمود المطابق للمفتاح المطلوب، أو None إذا لم يوجد."""
    aliases = [normalize(a) for a in COLUMN_ALIASES[key]]
    for col in df.columns:
        if normalize(col) in aliases:
            return col
    for col in df.columns:
        n = normalize(col)
        if any(a in n for a in aliases):
            return col
    return None


def to_number(value):
    """تحويل القيمة إلى رقم مع دعم الأرقام العربية والفواصل، أو None إذا تعذر."""
    if value is None or pd.isna(value):
        return None
    s = str(value).translate(ARABIC_DIGITS).replace("٫", ".").replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


def level_of(pct, thresholds):
    """تحديد التقدير بناءً على النسبة المئوية وحدود التقديرات (تنازلية)."""
    for threshold, name in zip(thresholds, LEVEL_NAMES):
        if pct >= threshold:
            return name
    return LEVEL_NAMES[-1]


def level_ranges(thresholds, total):
    """نطاق الدرجات الخام لكل تقدير، بالشكل المستخدم في النموذج الرسمي (مثال: 17.1 - 19)."""
    bounds = [round(t / 100 * total, 2) for t in thresholds]
    ranges = {}
    upper = total
    for name, low in zip(LEVEL_NAMES[:-1], bounds):
        ranges[name] = {"low": low, "high": upper}
        upper = round(low - 0.01, 2)
    ranges[LEVEL_NAMES[-1]] = {"low": 0, "high": upper}
    return ranges


def group_stats(df, pass_threshold, total):
    """إحصائيات وصفية لمجموعة من الطلاب (فصل أو الصف كامل)."""
    pct = df["pct"]
    score = df["score"]
    n = len(df)
    return {
        "count": int(n),
        "avg": round(float(pct.mean()), 2) if n else 0,
        "median": round(float(pct.median()), 2) if n else 0,
        "std": round(float(pct.std(ddof=0)), 2) if n > 1 else 0,
        "max": round(float(pct.max()), 2) if n else 0,
        "min": round(float(pct.min()), 2) if n else 0,
        "score_max": round(float(score.max()), 2) if n else 0,
        "score_min": round(float(score.min()), 2) if n else 0,
        "score_avg": round(float(score.mean()), 2) if n else 0,
        "score_sum": round(float(score.sum()), 2) if n else 0,
        # نسبة التحصيل = مجموع الدرجات ÷ (عدد الطلاب × الدرجة الكلية)
        "attainment": round(float(score.sum() / (n * total) * 100), 2) if n else 0,
        "pass_rate": round(float((pct >= pass_threshold).mean() * 100), 1) if n else 0,
        "levels": {name: int((df["level"] == name).sum()) for name in LEVEL_NAMES},
    }


HEADER_SCAN_ROWS = 30   # عدد الصفوف الأولى التي يُبحث فيها عن صف العناوين
MIN_DATA_ROWS = 1       # أقل عدد صفوف بيانات أسفل العنوان ليُقبل الصف كعنوان


def match_alias(cell, keys):
    """
    مطابقة نص خلية مع أسماء الأعمدة المعروفة.
    ترجع (المفتاح، نوع المطابقة) حيث النوع 2 لمطابقة تامة و1 لمطابقة جزئية، أو (None, 0).
    """
    text = normalize(cell)
    if not text or text in ("nan", "none"):
        return None, 0
    for key in keys:
        if any(text == normalize(a) for a in COLUMN_ALIASES[key]):
            return key, 2
    for key in keys:
        if any(normalize(a) in text for a in COLUMN_ALIASES[key]):
            return key, 1
    return None, 0


def detect_header(raw, keys, required=("name",)):
    """
    تحديد صف العناوين داخل ورقة خام (مقروءة بدون عناوين).

    يُفحص كل صف من الصفوف الأولى وتُحسب أعمدته المطابقة لأسماء معروفة؛ يفوز الصف
    صاحب أعلى عدد مطابقات تامة ثم جزئية، بشرط أن يحتوي الأعمدة المطلوبة وأن يليه
    صف بيانات واحد على الأقل. يتيح ذلك تجاوز الصفوف الفارغة أو العناوين التمهيدية
    (اسم المدرسة، عنوان التقرير) التي تسبق الجدول.

    ترجع (رقم صف العنوان، {المفتاح: رقم العمود}) أو (None, {}).
    """
    best_row, best_map, best_score = None, {}, (0, 0)
    limit = min(HEADER_SCAN_ROWS, len(raw))
    for i in range(limit):
        exact, partial, mapping = {}, {}, {}
        for j, cell in enumerate(raw.iloc[i]):
            key, kind = match_alias(cell, keys)
            if not key:
                continue
            if kind == 2 and key not in exact:
                exact[key] = j
            elif kind == 1 and key not in partial:
                partial[key] = j
        mapping = {**partial, **exact}
        if not all(k in mapping for k in required):
            continue
        # يجب أن يتبع صف العنوان بيانات فعلية
        below = raw.iloc[i + 1:]
        if below.dropna(how="all").shape[0] < MIN_DATA_ROWS:
            continue
        score = (len(exact), len(mapping))
        if score > best_score:
            best_row, best_map, best_score = i, mapping, score
    return best_row, best_map


def read_sheets(file):
    """
    قراءة الملف المرفوع وإرجاع قائمة (اسم الورقة، DataFrame خام بدون عناوين).
    تُقرأ الأوراق بلا عناوين ليجري تحديد صف العنوان لاحقًا، فتُتجاوز الصفوف
    التمهيدية أو الفارغة التي قد تسبق الجدول. ملفات CSV تُعامل كورقة واحدة.
    """
    name = (file.filename or "").lower()
    if name.endswith(".csv"):
        return [("الدرجات", pd.read_csv(file, header=None, dtype=object))]
    sheets = pd.read_excel(file, sheet_name=None, header=None, dtype=object)
    return [(n, df) for n, df in sheets.items() if not df.dropna(how="all").empty]


# ---------------------------------------------------------------------------
# تصدير Microsoft Forms
# ---------------------------------------------------------------------------
# تصدير Forms يضع لكل سؤال ثلاثة أعمدة متتالية: إجابة الطالبة، ثم "النقاط - س"،
# ثم "الملاحظات - س". هذا الشكل مقبول في كل الصفحات: يُكتشف تلقائيًا ويُحوَّل إلى
# الأعمدة الثلاثة المعتادة (الاسم، الفصل، الدرجة) بجمع نقاط الأسئلة.
POINTS_PREFIX = "النقاط - "
NOTES_PREFIX = "الملاحظات - "
META_FIELDS = {
    "name": ("اسم الطالب", "اسم الطالبة", "الاسم", "اسم الطالب/ة"),
    "class": ("الفصل", "الشعبة", "الفصل (الشعبة)", "الصف"),
    "school": ("اسم المدرسة", "المدرسة"),
}


def forms_meta_col(headers, keys):
    """
    عمود بيانات في تصدير Forms. تُجرَّب المسميات بترتيبها لا بترتيب الأعمدة، لأن
    Forms يضيف عمودًا عامًا اسمه «الاسم» يسبق سؤال «اسم الطالب» ويبقى فارغًا في
    النماذج المجهولة.
    """
    for key in keys:
        flat_key = normalize(key)
        for i, h in enumerate(headers):
            if normalize(h) == flat_key and not h.startswith((POINTS_PREFIX, NOTES_PREFIX)):
                return i
    for key in keys:
        flat_key = normalize(key)
        for i, h in enumerate(headers):
            if flat_key in normalize(h) and not h.startswith((POINTS_PREFIX, NOTES_PREFIX)):
                return i
    return None


def forms_layout(raw):
    """
    قراءة بنية تصدير Forms من ورقة خام، أو None إن لم تكن بهذا الشكل.
    ترجع قاموسًا فيه صف العناوين وعمودا الاسم والفصل وأعمدة نقاط الأسئلة.
    """
    if raw.shape[0] < 2:
        return None
    headers = ["" if pd.isna(v) else str(v).strip() for v in raw.iloc[0]]
    if not any(h.startswith(POINTS_PREFIX) for h in headers):
        return None
    name_col = forms_meta_col(headers, META_FIELDS["name"])
    if name_col is None:
        return None
    class_col = forms_meta_col(headers, META_FIELDS["class"])
    school_col = forms_meta_col(headers, META_FIELDS["school"])
    meta_cols = {c for c in (name_col, class_col, school_col) if c is not None}
    meta_titles = {normalize(headers[c]) for c in meta_cols}

    questions = []
    for i, h in enumerate(headers):
        if not h.startswith(POINTS_PREFIX):
            continue
        base = h[len(POINTS_PREFIX):].strip()
        # حقول البيانات تأخذ شكل السؤال نفسه في التصدير، فتُستبعد
        if normalize(base) in meta_titles or i - 1 in meta_cols:
            continue
        answer_col = i - 1 if i > 0 and normalize(headers[i - 1]) == normalize(base) else None
        questions.append({"points_col": i, "answer_col": answer_col, "base": base})
    if not questions:
        return None
    return {"headers": headers, "name_col": name_col, "class_col": class_col,
            "school_col": school_col, "questions": questions}


def forms_to_frame(raw, layout, fallback=""):
    """
    تحويل تصدير Forms إلى الأعمدة المعتادة: الاسم والفصل ومجموع النقاط.
    الفصل من خلايا الورقة إن حملت قيمة، وإلا من fallback (اسم الورقة عادةً)،
    لأن النموذج قد يخلو من سؤال الفصل أو تتركه بعض الطالبات فارغًا.
    """
    body = raw.iloc[1:].reset_index(drop=True)
    points = [q["points_col"] for q in layout["questions"]]
    scores = body.iloc[:, points].apply(pd.to_numeric, errors="coerce").fillna(0).sum(axis=1)
    names = body.iloc[:, layout["name_col"]].map(clean_person)
    if layout["class_col"] is not None:
        classes = body.iloc[:, layout["class_col"]].map(clean_person)
        # كل صف استجابة مستقلة، فالفراغ يعود إلى اسم الورقة لا إلى صف قبله
        classes = classes.replace({"nan": "", "None": ""}).replace("", pd.NA)
        classes = classes.fillna(fallback).astype(str)
    else:
        classes = pd.Series([fallback] * len(body), index=body.index)
    df = pd.DataFrame({"name": names, "class": classes, "score": scores})
    df = df[df["name"].astype(bool) & ~df["name"].isin(["nan", "None"])]
    # إعادة إرسال النموذج: تُبقى آخر محاولة لكل طالبة
    df = df.drop_duplicates(subset=["name", "class"], keep="last")
    return df.reset_index(drop=True)


def forms_total(layout, raw):
    """الدرجة الكلية للاختبار: مجموع أعلى نقاط لوحظت في كل سؤال."""
    body = raw.iloc[1:]
    total = 0.0
    for q in layout["questions"]:
        col = pd.to_numeric(body.iloc[:, q["points_col"]], errors="coerce")
        top = col.max()
        total += float(top) if pd.notna(top) and top > 0 else 1.0
    return round(total, 2)


def plain_question_layout(raw):
    """
    ورقة درجات عادية فيها عمود لكل سؤال: الاسم والفصل ثم أعمدة رقمية.
    تُقبل إلى جانب تصدير Forms حتى تعمل الصفحة مع كشوف أُعدّت يدويًا.
    ترجع مخططًا بالشكل نفسه الذي يرجعه forms_layout، أو None.
    """
    header_row, cols = detect_header(raw, ["name", "class"], required=("name",))
    if header_row is None or "name" not in cols:
        return None
    headers = ["" if pd.isna(v) else str(v).strip() for v in raw.iloc[header_row]]
    body = raw.iloc[header_row + 1:].reset_index(drop=True)
    if body.empty:
        return None
    taken = {cols.get("name"), cols.get("class"), cols.get("score")}

    questions = []
    for i, head in enumerate(headers):
        if i in taken or not head:
            continue
        column = pd.to_numeric(body.iloc[:, i], errors="coerce")
        # عمود سؤال: أغلب خلاياه أرقام، وقيمه صغيرة (درجة سؤال لا مجموع)
        filled = column.notna().sum()
        if filled < max(1, len(body) * 0.6):
            continue
        top = column.max()
        if pd.isna(top) or top <= 0 or top > 20:
            continue
        questions.append({"points_col": i, "answer_col": None, "base": head})
    if len(questions) < 2:
        return None
    return {"headers": headers, "name_col": cols["name"], "class_col": cols.get("class"),
            "school_col": None, "questions": questions, "header_row": header_row}


def roster_absent(roster_file, present):
    """
    من في كشف الطالبات ولم تظهر في الملف المرفوع.
    present: DataFrame بأعمدة name و class لمن أدّين الاختبار.
    ترجع (الغائبات، ما يحتاج مراجعة، رسالة خطأ إن تعذّرت القراءة).
    """
    if not roster_file or not roster_file.filename:
        return [], [], ""
    try:
        roster_df, errors, _ = build_dataset(read_sheets(roster_file), need_score=False)
    except Exception:
        return [], [], "تعذّرت قراءة كشف الطالبات."
    if roster_df.empty:
        return [], [], (errors[0] if errors else "كشف الطالبات لا يحتوي أسماء.")

    absent, review = [], []
    results, _used = match_students(roster_df, present)
    for item in results:
        student = item["student"]
        if item["match"] is None:
            absent.append({"name": short_name(student["name"]),
                           "class": clean_person(student["class"])})
        elif item["how"] in ("tokens", "fuzzy"):
            review.append({"name": short_name(student["name"]),
                           "class": clean_person(student["class"]),
                           "matched": short_name(present.at[item["match"], "name"]),
                           "how": "ترتيب الكلمات مختلف" if item["how"] == "tokens"
                                  else "تشابه تقريبي في الكتابة"})
    absent.sort(key=lambda e: (e["class"], e["name"]))
    return absent, review, ""


def build_dataset(sheets, need_score=True, class_fallback=None):
    """
    دمج أوراق الملف في جدول واحد بالأعمدة: name, class, score.

    لكل ورقة يُحدَّد صف العناوين تلقائيًا ثم تُقرأ البيانات أسفله. مصدر الفصل:
    عمود الفصل داخل الورقة إن وُجد، وإلا class_fallback إن مُرِّر وإلا اسم الورقة.
    يُمرَّر class_fallback="" حين تكون أسماء الأوراق أسماء اختبارات لا فصول.
    عند need_score=False لا تُشترط الدرجة (يُستخدم لشهادات لا تعتمد على درجات).

    ترجع (DataFrame، قائمة أخطاء، قائمة ملاحظات تشخيصية).
    """
    # عمود الدرجة يُكتشف دائمًا؛ need_score يحدد هل وجوده شرط لقبول الورقة
    keys = ["name", "class", "score"]
    required = ("name", "score") if need_score else ("name",)

    frames, errors, notes = [], [], []
    for sheet_name, raw in sheets:
        # تصدير Forms له شكله الخاص؛ يُحوَّل قبل محاولة كشف صف العناوين
        layout = forms_layout(raw)
        if layout is not None:
            sheet_class = str(sheet_name).strip() if class_fallback is None else class_fallback
            frame = forms_to_frame(raw, layout, fallback=sheet_class)
            if not frame.empty:
                frames.append(frame)
                notes.append(f"الورقة «{sheet_name}»: تصدير Microsoft Forms — "
                             f"{len(layout['questions'])} سؤالًا، "
                             f"الدرجة الكلية {forms_total(layout, raw):g}، "
                             f"{len(frame)} طالبة.")
                continue
        # يُحتفظ بالفهرس الأصلي ليعكس رقم الصف كما هو في ملف Excel
        raw = raw.dropna(how="all")
        if raw.empty:
            continue
        excel_rows = list(raw.index)
        raw = raw.reset_index(drop=True)

        header_row, mapping = detect_header(raw, keys, required)
        if header_row is None:
            preview = "، ".join(
                str(c).strip() for c in raw.iloc[0].tolist()[:6]
                if not pd.isna(c) and str(c).strip()
            ) or "صفوف فارغة"
            missing = "اسم الطالبة" + ("" if not need_score else " والدرجة")
            errors.append(f"الورقة «{sheet_name}»: لم يُعثر على جدول يحتوي عمود {missing}. "
                          f"أول صف فيها: {preview}")
            continue

        body = raw.iloc[header_row + 1:].reset_index(drop=True)
        name_col = mapping["name"]
        class_col = mapping.get("class")
        score_col = mapping.get("score")

        fallback = str(sheet_name).strip() if class_fallback is None else class_fallback
        data = {"name": body[name_col].astype(str).str.strip()}
        if class_col is not None:
            class_values = body[class_col].astype(str).str.strip()
            class_values = class_values.replace({"nan": "", "None": ""})
            # الخلايا المدموجة تترك فراغات أسفل قيمة الفصل، فتُملأ بالقيمة السابقة
            class_values = class_values.replace("", pd.NA).ffill().fillna(fallback)
            class_source = "عمود داخل الورقة"
        else:
            class_values = pd.Series([fallback] * len(body), index=body.index)
            class_source = "اسم الورقة" if class_fallback is None else "غير محدد"
        data["class"] = class_values.astype(str).str.translate(ARABIC_DIGITS)
        data["score"] = body[score_col].map(to_number) if score_col is not None else pd.NA

        frame = pd.DataFrame(data)
        frames.append(frame)

        header_cells = [str(raw.iloc[header_row, c]).strip()
                        for c in (name_col, class_col, score_col) if c is not None]
        notes.append(f"الورقة «{sheet_name}»: الجدول يبدأ من الصف {excel_rows[header_row] + 1} "
                     f"(الأعمدة: {'، '.join(header_cells)}) — الفصل من {class_source}")

    if not frames:
        return pd.DataFrame(columns=["name", "class", "score"]), errors, notes
    return pd.concat(frames, ignore_index=True), errors, notes


# كلمات نسب تُحذف قبل المقارنة لأنها تظهر في كشف دون آخر
NAME_FILLERS = {"بنت", "بن", "ابن", "ابنه", "الطالبه", "الطالب"}
FUZZY_THRESHOLD = 0.88   # أدنى تشابه يُقبل كتطابق تقريبي يحتاج مراجعة


def name_key(name):
    """مفتاح مقارنة للاسم: توحيد الحروف، إزالة الرموز وكلمات النسب، وضغط المسافات."""
    text = normalize(name)
    text = re.sub(r"[^\w\s]", " ", text)
    # «عبد الرحمن» و«عبدالرحمن» اسم واحد: وصلهما حتى يتطابق عدد الكلمات
    text = re.sub(r"\bعبد\s+(?=\w)", "عبد", text)
    parts = [w for w in text.split() if w and w not in NAME_FILLERS]
    return " ".join(parts)


def short_name(name, parts=3):
    """
    الاسم للعرض: الاسم الأول ثم الأوسط ثم اسم العائلة.
    الكشوف تُكتب بالاسم الرباعي والتقارير تُقرأ بالثلاثي، فيُختصر ليتسق معها.
    """
    words = [w for w in clean_person(name).split() if w not in NAME_FILLERS]
    if len(words) <= parts:
        return " ".join(words)
    return " ".join(words[:parts - 1] + [words[-1]])


def class_key(value):
    """مفتاح مقارنة للفصل يتجاهل الفواصل وصيغة الأرقام (6/أ و6-أ سواء)."""
    text = normalize(str(value)).translate(ARABIC_DIGITS)
    return re.sub(r"[\s/\-_.]", "", text)


def is_subsequence(short_tokens, full_tokens):
    """هل تظهر كلمات الاسم المختصر داخل الاسم الكامل بالترتيب نفسه؟"""
    it = iter(full_tokens)
    return all(any(tok == f for f in it) for tok in short_tokens)


def expand_names(entries, roster):
    """
    استكمال الأسماء المختصرة (ثنائية غالبًا) من كشف الطالبات إلى أسمائها الكاملة.

    يُبحث أولًا داخل فصل الطالبة إن ذُكر، فإن لم يُذكر أو لم يُعثر على مرشح يُبحث
    في الكشف كله. يُقبل الاسم الكامل إذا وردت كلمات الاسم المختصر داخله بالترتيب
    نفسه، فيغطي ذلك «نورة محمد» ← «نورة محمد العتيبي» و«نورة العتيبي» ← الاسم ذاته.

    لا يُختار اسم عند تعدد المرشحين: يُترك الاسم كما هو ويُعلَّم للمراجعة، لأن
    الاختيار العشوائي بين طالبتين يطبع شهادة باسم خاطئ.

    ترجع قائمة مدخلات، لكل منها name وclass وoriginal وstatus وchoices.
    """
    by_class, everyone = {}, []
    for _, row in roster.iterrows():
        full = str(row["name"]).strip()
        tokens = name_key(full).split()
        if not tokens:
            continue
        record = (tokens, full, str(row["class"]).strip())
        everyone.append(record)
        by_class.setdefault(class_key(row["class"]), []).append(record)

    def search(tokens, pool):
        exact = [r for r in pool if r[0] == tokens]
        if exact:
            return exact, True
        return [r for r in pool if is_subsequence(tokens, r[0])], False

    results = []
    for entry in entries:
        original = str(entry.get("name", "")).strip()
        cls = str(entry.get("class", "")).strip()
        tokens = name_key(original).split()
        item = {"name": original, "class": cls, "original": original,
                "status": "notfound", "choices": []}
        if not tokens:
            results.append(item)
            continue

        pool = by_class.get(class_key(cls), []) if cls else []
        found, was_exact = search(tokens, pool) if pool else ([], False)
        scope = "class"
        if not found:
            found, was_exact = search(tokens, everyone)
            scope = "all"

        if len(found) == 1:
            matched_tokens, full, full_cls = found[0]
            item["name"] = full
            if not cls:
                item["class"] = full_cls
            if was_exact or matched_tokens == tokens:
                item["status"] = "exact"
            elif scope == "class":
                item["status"] = "expanded"
            else:
                item["status"] = "expanded_noclass"
                item["matched_class"] = full_cls
        elif len(found) > 1:
            item["status"] = "ambiguous"
            item["choices"] = [f"{full} ({c})" for _, full, c in found[:6]]
        results.append(item)
    return results


def match_students(roster, grades):
    """
    مطابقة كشف الطالبات بملف الدرجات. تجري على درجات يقين مرتبة، وفي كل درجة
    تُحسم المطابقات الوحيدة قبل المحتملة، لأن ترتيب الكشف لا يدل على شيء:
    مطابقة ظنية مبكرة كانت تستهلك صف طالبة أخرى تطابقه يقينًا فتظهر كأنها لم تختبر.

    درجات اليقين:
      exact   تطابق تام للمفتاح.
      tokens  نفس الكلمات بترتيب مختلف.
      kin     الاسم الأول واسم الأب واسم العائلة متطابقة، وما بينها يختلف —
              فالطالبة قد تكتب اسم جدها مرة وتُسقطه مرة.
      nested  اسم أقصر داخل اسم أطول بترتيبه نفسه (أسقطت العائلة أو الأب).
      fuzzy   تشابه نصي يتجاوز الحد المعتمد.

    ولا يُسنَد صف واحد إلى طالبتين أبدًا.

    ترجع (قائمة نتائج الكشف، مجموعة فهارس صفوف الدرجات المستخدمة).
    """
    by_key, by_first, words_of = {}, {}, {}
    for idx, row in grades.iterrows():
        key = name_key(row["name"])
        words = key.split()
        words_of[idx] = words
        by_key.setdefault(key, []).append(idx)
        if words:
            by_first.setdefault(words[0], []).append(idx)

    entries = []
    for _, student in roster.iterrows():
        key = name_key(student["name"])
        entries.append({"student": student, "key": key, "words": key.split(),
                        "cls": class_key(student["class"]), "match": None, "how": None})

    used = set()

    def kin(a, b):
        """
        الاسم الأول واسم الأب واسم العائلة متطابقة. ما بينها (اسم الجد) قد
        يُكتب مرة ويُسقط مرة أو يُكتب جدًّا أبعد، والطالبة واحدة: فتاتان تشتركان
        في الثلاثة تشتركان في الجد أيضًا، فاختلافه دليل كتابة لا دليل اختلاف.
        """
        return (len(a) >= 3 and len(b) >= 3
                and a[0] == b[0] and a[1] == b[1] and a[-1] == b[-1])

    def candidates(entry, tier):
        """الصفوف المتاحة التي تطابق الطالبة عند درجة اليقين المطلوبة."""
        words = entry["words"]
        if not words:
            return []
        if tier == "exact":
            return [i for i in by_key.get(entry["key"], []) if i not in used]
        pool = [i for i in by_first.get(words[0], []) if i not in used]
        if tier == "tokens":
            target = frozenset(words)
            return [i for i in pool if frozenset(words_of[i]) == target]
        if tier == "kin":
            return [i for i in pool if kin(words, words_of[i])]
        if tier == "nested":
            return [i for i in pool
                    if is_subsequence(words, words_of[i])
                    or is_subsequence(words_of[i], words)]
        return []

    def assign(entry, choices, how):
        same = [i for i in choices if class_key(grades.at[i, "class"]) == entry["cls"]]
        entry["match"] = (same or choices)[0]
        entry["how"] = how
        used.add(entry["match"])

    pending = list(entries)
    for tier in ("exact", "tokens", "kin", "nested"):
        # الوحيدات أولًا، ثم يُعاد الحساب لأن كل إسناد يحرّر الالتباس عن غيرها
        while True:
            singles = []
            for e in pending:
                c = candidates(e, tier)
                if len(c) == 1:
                    singles.append((e, c))
            if not singles:
                break
            for e, c in singles:
                if c[0] not in used:
                    assign(e, c, tier)
            pending = [e for e in pending if e["match"] is None]
        # ما بقي ملتبسًا: يُرجَّح بالفصل ويُسجَّل للمراجعة
        for e in list(pending):
            c = candidates(e, tier)
            if c:
                assign(e, c, tier if tier in ("exact", "tokens") else "tokens")
        pending = [e for e in pending if e["match"] is None]

    # تشابه نصي بين من بقين والصفوف الحرة، الأقوى تشابهًا أولًا
    free = [i for i in grades.index if i not in used]
    scored = []
    for e in pending:
        for i in free:
            r = difflib.SequenceMatcher(None, e["key"], " ".join(words_of[i])).ratio()
            if r >= FUZZY_THRESHOLD:
                scored.append((r, id(e), e, i))
    for r, _, e, i in sorted(scored, key=lambda t: -t[0]):
        if e["match"] is None and i not in used:
            assign(e, [i], "fuzzy")

    results = [{"student": e["student"], "match": e["match"], "how": e["how"]} for e in entries]
    return results, used


def style_sheet(ws, headers, rows):
    """كتابة جدول منسق في ورقة عمل: رؤوس ملونة، حدود، محاذاة، اتجاه من اليمين لليسار."""
    head_fill = PatternFill("solid", fgColor="1E9E8A")
    head_font = Font(bold=True, color="FFFFFF", name="Arial")
    thin = Side(style="thin", color="C8D3CC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    ws.sheet_view.rightToLeft = True
    # شبكة أمان: صف أطول من العناوين كان يكتب قيمًا بلا رأس فتبدو الأعمدة منزاحة
    rows = [list(r)[:len(headers)] + [None] * max(0, len(headers) - len(r)) for r in rows]
    ws.append(headers)
    for cell in ws[1]:
        cell.fill, cell.font, cell.alignment, cell.border = head_fill, head_font, center, border
    for row in rows:
        ws.append(row)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment, cell.border = center, border
    for i, header in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(14, len(str(header)) + 6)
    ws.freeze_panes = "A2"


# ---------------------------------------------------------------------------
# المسارات
# ---------------------------------------------------------------------------
LOGO_DIRS = ("static", ".")
LOGO_EXTENSIONS = (".png", ".jpg", ".jpeg", ".svg", ".webp", ".gif")
# أسماء الملفات المقبولة لكل نوع صورة
IMAGE_STEMS = {
    "logo": ("logo",),                              # شعار يظهر في الترويسة
    "emblem": ("emblem", "شعار", "نخلة"),            # شعار المملكة: النخلة والسيفان
    "flag": ("flag", "علم", "saudi-flag", "saudiflag"),  # علم المملكة
    "stamp": ("stamp", "ختم", "طبعة"),               # ختم المعلمة بجانب اسمها
}


def find_image(kind):
    """البحث عن ملف صورة بالأسماء المقبولة للنوع المطلوب، في مجلد static أو مجلد المشروع."""
    stems = IMAGE_STEMS[kind]
    base = os.path.dirname(os.path.abspath(__file__))
    for folder in LOGO_DIRS:
        path = os.path.join(base, folder)
        if not os.path.isdir(path):
            continue
        for entry in sorted(os.listdir(path)):
            stem, ext = os.path.splitext(entry)
            if stem.lower() in stems and ext.lower() in LOGO_EXTENSIONS:
                return os.path.join(path, entry)
    return None


def find_logo():
    return find_image("logo")


@app.route("/")
def index():
    return render_template("index.html")


# ذاكرة مؤقتة للشعار بعد إزالة الخلفية، مفتاحها المسار وزمن آخر تعديل
_logo_cache = {}

# حدود اعتبار البكسل جزءًا من الخلفية البيضاء
BG_MIN_BRIGHTNESS = 232   # أقل قناة لونية تعتبر بعدها البكسل فاتحًا
BG_MAX_SATURATION = 22    # أقصى فرق بين القنوات ليعتبر البكسل رماديًا/أبيض
EDGE_SOFT_START = 190     # بداية التدرج لتنعيم حواف الشعار


def strip_background(path):
    """
    إزالة الخلفية البيضاء من صورة الشعار وإرجاعها بصيغة PNG شفافة.

    تُزال فقط المساحات الفاتحة المتصلة بحواف الصورة (تعبئة انتشارية)، حتى لا
    تُفقد المساحات البيضاء داخل الشعار نفسه. حواف الرسم تُنعَّم بشفافية متدرجة.
    تُرجع None إذا تعذّرت المعالجة، ليُقدَّم الملف الأصلي كما هو.
    """
    try:
        from PIL import Image
    except ImportError:
        return None

    try:
        img = Image.open(path).convert("RGBA")
    except Exception:
        return None

    # صورة تحمل شفافية فعلية تُقدَّم كما هي؛ معالجتها قد تقضم حوافها
    alpha = img.getchannel("A")
    if alpha.getextrema()[0] < 250:
        buf = io.BytesIO()
        img.save(buf, format="PNG", optimize=True)
        return buf.getvalue()

    w, h = img.size
    if w * h > 4_000_000:  # صورة كبيرة جدًا للمعالجة البكسلية
        return None

    px = img.load()

    def is_light(x, y):
        r, g, b, a = px[x, y]
        if a == 0:
            return True
        return min(r, g, b) >= BG_MIN_BRIGHTNESS and max(r, g, b) - min(r, g, b) <= BG_MAX_SATURATION

    # تعبئة انتشارية من حواف الصورة لتحديد بكسلات الخلفية
    background = bytearray(w * h)
    queue = deque()
    for x in range(w):
        for y in (0, h - 1):
            if not background[y * w + x] and is_light(x, y):
                background[y * w + x] = 1
                queue.append((x, y))
    for y in range(h):
        for x in (0, w - 1):
            if not background[y * w + x] and is_light(x, y):
                background[y * w + x] = 1
                queue.append((x, y))

    while queue:
        x, y = queue.popleft()
        for nx, ny in ((x - 1, y), (x + 1, y), (x, y - 1), (x, y + 1)):
            if 0 <= nx < w and 0 <= ny < h and not background[ny * w + nx] and is_light(nx, ny):
                background[ny * w + nx] = 1
                queue.append((nx, ny))

    span = BG_MIN_BRIGHTNESS - EDGE_SOFT_START
    for y in range(h):
        row = y * w
        for x in range(w):
            r, g, b, a = px[x, y]
            if background[row + x]:
                px[x, y] = (r, g, b, 0)
            else:
                low = min(r, g, b)
                if low > EDGE_SOFT_START and max(r, g, b) - low <= BG_MAX_SATURATION:
                    # حافة فاتحة ملاصقة للرسم: شفافية متدرجة بدل قطع حاد
                    alpha = int(a * max(0.0, (BG_MIN_BRIGHTNESS - low) / span))
                    px[x, y] = (r, g, b, alpha)

    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


@app.route("/logo")
@app.route("/emblem")
@app.route("/flag")
@app.route("/stamp")
def logo():
    """
    إرجاع صورة بخلفية شفافة حسب المسار:
      /logo   شعار اختياري يظهر في ترويسة التقرير والشهادات
      /stamp  ختم المعلمة، يظهر بجانب اسمها في جميع الشهادات
      /emblem شعار المملكة (النخلة والسيفان)، يظهر في شهادات ثيم اليوم الوطني
      /flag   علم المملكة، يظهر بجوار الشعار في ثيم اليوم الوطني
    المعامل raw=1 يُرجع الملف الأصلي دون معالجة.
    تُرجع 404 عند غياب الملف، فيُخفي القالب العنصر أو يعرض نصًا بديلًا.
    """
    path = find_image(request.path.lstrip("/"))
    if not path:
        return "", 404
    if request.args.get("raw") or path.lower().endswith(".svg"):
        return send_file(path)

    key = (path, os.path.getmtime(path))
    if key not in _logo_cache:
        _logo_cache.clear()
        _logo_cache[key] = strip_background(path)
    data = _logo_cache[key]
    if data is None:
        return send_file(path)
    return send_file(io.BytesIO(data), mimetype="image/png", download_name="logo.png")


# ---------------------------------------------------------------------------
# التحليل التفصيلي لملف Microsoft Forms: سؤال سؤال لكل طالبة
# ---------------------------------------------------------------------------
# تصدير Forms يضع لكل سؤال ثلاثة أعمدة متتالية: إجابة الطالبة، ثم "النقاط - س"،
# ثم "الملاحظات - س". تُكتشف الأسئلة من أعمدة النقاط، وتُستبعد منها حقول
# البيانات (اسم الطالبة والمدرسة والفصل) لأنها تأخذ الشكل نفسه بلا درجة.
QUESTION_NO = re.compile(r"السؤال\s*\(\s*([0-9٠-٩]+)\s*\)")
EMOJI = re.compile("[\U0001F000-\U0001FAFF☀-➿️‍]+")

# ترجيح اسم المادة من كلمات أسئلتها
SUBJECT_HINTS = {
    "الرياضيات": ("عدد", "أعداد", "جمع", "طرح", "ضرب", "قسمة", "مساحة", "محيط", "كسر",
                  "منزلة", "تقريب", "العبارة", "النمط", "المتوسط", "حجم", "منشور",
                  "التمثيل بالنقاط", "قيمة", "سم", "لتر"),
    "العلوم": ("مادة", "موصلة", "عازلة", "كهرباء", "نبات", "زلزال", "بكتيريا", "طاقة",
               "حرارة", "الإخصاب", "المحيط", "خلية", "ضوء", "مصباح", "تربة", "صخور",
               "جبلية", "الترشيح", "مياه الصرف"),
    "القراءة": ("النص", "النصِّ", "اقرأ", "اقْرَأ", "معنى", "كلمة", "كلمةِ", "جملة",
                "الجمل", "الحقل الدلالي", "الأسلوب", "الفقرة", "المبتدأ", "الفاعل",
                "التاء", "حقيقة", "تسلسل", "عبارة"),
}


# مؤشرات مختصرة تُرجَّح من كلمات السؤال. الهدف عبارة قصيرة تصلح أن تُقرأ في
# بطاقة الطالبة وخطة العلاج، والمعلمة تعدّلها متى شاءت. المؤشرات مقيّدة بمادتها
# لأن كلمات كثيرة مشتركة بين المواد («المحيط» هندسةً وجغرافيةً)، والمطابقة
# بحدود الكلمة لا بالاحتواء حتى لا تُطابق «كم» داخل «تكمل».
INDICATOR_HINTS = [
    ("الرياضيات", ("منزلة", "تقريب", "الآلاف", "الملايين"), "القيمة المنزلية والتقريب"),
    ("الرياضيات", ("العبارة", "تعويض", "مجهول"), "تعويض قيمة في عبارة جبرية"),
    ("الرياضيات", ("يوزعها", "القاسم", "عوامل مشتركة"), "القاسم المشترك الأكبر"),
    ("الرياضيات", ("المضاعف", "المضاعفات"), "المضاعف المشترك الأصغر"),
    ("الرياضيات", ("ضعف", "النمط", "قاعدة", "متتابعة", "يتضاعف"), "الأنماط العددية والتتابع"),
    ("الرياضيات", ("منشور", "حجم", "سعة", "مكعب"), "حجم المنشور والسعة"),
    ("الرياضيات", ("التمثيل بالنقاط", "التمثيل بالأعمدة", "الرسم البياني"),
     "قراءة التمثيلات البيانية"),
    ("الرياضيات", ("المتوسط", "الوسيط", "المنوال", "المدى"), "المتوسط ومقاييس النزعة المركزية"),
    ("الرياضيات", ("مساحة", "محيط"), "المساحة والمحيط"),
    ("الرياضيات", ("كسر", "الكسور", "نسبة مئوية", "عشري"), "الكسور والنسب المئوية"),
    ("الرياضيات", ("دقيقة", "ساعة", "لتر", "جرام", "سم", "متر"), "تحويل الوحدات والمقارنة"),
    ("العلوم", ("موصلة", "عازلة", "كهرباء", "دارة"), "الموصلات والعوازل"),
    ("العلوم", ("الجبلية", "الصفائح", "البراكين", "قاع المحيط"), "حركة الصفائح وتكوّن التضاريس"),
    ("العلوم", ("بكتيريا", "الصرف", "تعقيم", "ترشيح", "تنقية"), "معالجة المياه وتنقيتها"),
    ("العلوم", ("الإخصاب", "الحزازي", "تكاثر", "بذور", "النبات"), "تكاثر النباتات"),
    ("العلوم", ("الزلزال", "الرصد", "المركز السطحي"), "الزلازل ومحطات الرصد"),
    ("العلوم", ("مصباحان", "مصباح", "ضوئية", "كفاءة", "حرارة"), "تحولات الطاقة وكفاءتها"),
    ("العلوم", ("التبخر", "التكاثف", "دورة الماء"), "دورة الماء في الطبيعة"),
    ("القراءة", ("الدلالي",), "الحقل الدلالي"),
    ("القراءة", ("تكمل", "المثنى", "الأسلوب", "الإعراب", "الفراغ"),
     "التراكيب والأساليب النحوية"),
    ("القراءة", ("المعنى", "مرادف", "معنى"), "فهم معاني المفردات"),
    ("القراءة", ("حقيقة", "رأي"), "التمييز بين الحقيقة والرأي"),
    ("القراءة", ("تسلسل", "مراحل", "ترتيب"), "ترتيب الأحداث وتسلسلها"),
    ("القراءة", ("الفرق", "المقارنة"), "المقارنة واستخلاص الفروق"),
    ("القراءة", ("الفكرة", "العنوان"), "تحديد الفكرة الرئيسة"),
]


# المؤشرات الرسمية لاختبار «القياس المعمق الأول» — رياضيات الصف السادس، كما وردت
# في نموذج الإجابة المعتمد. تُطابَق بعبارة مميزة من نص السؤال، وتعبّأ منها أعمدة
# «المؤشر» و«ناتج التعلم» و«المجال الفرعي» في ملف الوزارة.
# label: صيغة مختصرة تُعرض في بطاقات الطالبات وخطة العلاج، لأن نص المؤشر الرسمي
# أطول من أن يُقرأ في بطاقة.
OFFICIAL_BANKS = {
    "math6-deep1": [
        {"match": "منزلة الآلاف", "label": "القيمة المنزلية والتقريب",
         "domain": "الأعداد والعمليات عليها",
         "outcome": "(6-4-1-1-1) فهم القيمة المنزلية للأعداد ضمن 12 منزلة وتمثيلها "
                    "وقراءتها وكتابتها والمقارنة بينها وترتيبها وتقريبها",
         "indicator": "يحدد القيمة المنزلية للأرقام في الأعداد ضمن 12 منزلة، ويمثلها "
                      "على خط الأعداد، ويقربها إلى أقرب منزلة معطاة"},
        {"match": "قيمة العبارة", "label": "تعويض قيمة في عبارة جبرية",
         "domain": "الجبر والتحليل",
         "outcome": "(6-4-2-2-1) تمييز العبارات الجبرية وحل المعادلة الخطية البسيطة، "
                    "وكتابتها وإيجاد قيمها، وحل مسائل رياضية عليها تتضمن تطبيقات حياتية",
         "indicator": "يميز العبارة الجبرية، ويكتبها مستخدمًا الأقواس، ويوجد قيمتها "
                      "باستخدام ترتيب العمليات"},
        {"match": "يوزعها", "label": "القاسم المشترك الأكبر",
         "domain": "الأعداد والعمليات عليها",
         "outcome": "(6-4-1-2-2) تمييز عوامل عدد ومضاعفاته، وتمثيلها، وإيجادها، وحل "
                    "مسائل رياضية عليها تتضمن تطبيقات حياتية",
         "indicator": "يحلل عددًا إلى عوامله الأولية، ويستخدم التحليل إلى عوامل ليوجد "
                      "القاسم المشترك الأكبر، والمضاعف المشترك الأصغر لعددين أو أكثر"},
        {"match": "أشواط", "label": "الأنماط العددية المتنامية",
         "domain": "الجبر والتحليل",
         "outcome": "(6-4-2-1-1) تمييز الأنماط العددية والهندسية المتنامية وتكوينها "
                    "وتعميمها، واستكشاف العلاقات من جداول البيانات، وحل مسائل رياضية "
                    "عليها تتضمن تطبيقات حياتية",
         "indicator": "يميز الأنماط العددية المتنامية (تتضمن قاعدتها عمليتين حسابيتين "
                      "على الأكثر)، ويعبر عنها، ويوسعها، ويكمل العناصر المفقودة فيها، "
                      "ويكونها، ويعممها"},
        {"match": "دقيقة في القراءة", "label": "التحويل بين وحدات الزمن",
         "domain": "الهندسة والقياس",
         "outcome": "(6-4-3-3-1) تمييز العلاقات بين وحدات الطول والكتلة والسعة والزمن، "
                    "واستخدامها والتحويل بينها",
         "indicator": "يميز العلاقات بين وحدات الزمن: (الدقيقة، الثانية)، (الساعة، "
                      "الدقيقة)، (اليوم، الساعة)، (الأسبوع، اليوم)، (السنة، الشهر)، "
                      "ويستخدمها في التحويل بينها"},
        {"match": "حوض أسماك", "label": "حجم المنشور الرباعي القائم",
         "domain": "الهندسة والقياس",
         "outcome": "(6-4-3-3-3) فهم الحجم والمساحة السطحية ووحدات قياسها، وتمييز "
                    "صيغتيهما للمنشور الرباعي القائم واستخدامها في إيجادهما، وحل مسائل "
                    "رياضية عليهما تتضمن تطبيقات حياتية",
         "indicator": "يميز صيغة حجم المنشور الرباعي القائم، ويستخدمها في حساب حجمه"},
        {"match": "التمثيل بالنقاط", "label": "قراءة التمثيل بالنقاط",
         "domain": "الإحصاء والاحتمالات",
         "outcome": "(6-4-4-1-1) جمع بيانات كمية ونوعية واقعية وتنظيمها، وتمثيلها، "
                    "وقراءتها، وتفسيرها",
         "indicator": "يقرأ البيانات الممثلة بالنقاط، والخطوط البيانية، والأعمدة "
                      "البيانية، والقطاعات الدائرية، ويفسرها"},
        {"match": "طالب خامس", "label": "القيم المتطرفة وأثرها في المتوسط",
         "domain": "الإحصاء والاحتمالات",
         "outcome": "(6-4-4-2-1) فهم مقاييس النزعة المركزية والمدى والتمييز بينها، "
                    "وإيجادها، وتفسيرها",
         "indicator": "يحدد القيم المتطرفة لمجموعة من البيانات، ويصف أثرها على المتوسط "
                      "الحسابي"},
    ],
    "arabic6-deep1": [
        {"match": "الحارسان", "label": "توظيف المفردات ومرادفاتها",
         "domain": "اكتساب المفردات وتوظيف الدلالات اللفظية",
         "outcome": "استنتاج مرادفات المفردات الواردة في النص المقروء ومعانيها، وتمييز "
                    "المفردات المتشابهة في المعنى وتصنيفها والتمثيل لها، واستخدامها "
                    "ومرادفاتها وأضدادها في جمل مفيدة",
         "indicator": "يستخدم المفردات ومرادفاتها وأضدادها في جمل مفيدة وسياقات قرائية "
                      "مختلفة"},
        {"match": "بقدر الحاجة", "label": "معاني المفردات في السياق",
         "domain": "اكتساب المفردات وتوظيف الدلالات اللفظية",
         "outcome": "استنتاج مرادفات المفردات الواردة في النص المقروء ومعانيها، وتمييز "
                    "المفردات المتشابهة في المعنى وتصنيفها والتمثيل لها، واستخدامها "
                    "ومرادفاتها وأضدادها في جمل مفيدة",
         "indicator": "يستنتج مرادفات المفردات الواردة في النص المقروء، ويوضح معاني "
                      "مفردات تغيرت دلالاتها بتغير السياق"},
        {"match": "الدلالي", "label": "الحقل الدلالي: المترادفات والأضداد",
         "domain": "اكتساب المفردات وتوظيف الدلالات اللفظية",
         "outcome": "استنتاج مرادفات المفردات الواردة في النص المقروء ومعانيها، وتمييز "
                    "المفردات المتشابهة في المعنى وتصنيفها والتمثيل لها، واستخدامها "
                    "ومرادفاتها وأضدادها في جمل مفيدة",
         "indicator": "يصنف المترادفات والأضداد للمفردات المتشابهة في المعنى حسب معانيها "
                      "في النص المقروء"},
        {"match": "حقيقة", "label": "استخراج الحقائق من النص",
         "domain": "الفهم القرائي",
         "outcome": "تمييز الأفكار الرئيسة والفرعية للنص المقروء واستخراج المعلومات "
                    "الواردة فيه، وتفسيرها، وتحليلها، وتحديد نوع النص وغرضه وموضوعه",
         "indicator": "يستخرج المعلومات والحقائق المباشرة الواردة في النص، ويميز نوع "
                      "النص، ويحدد غرضه وموضوعه"},
        {"match": "مراحل عمل الفريق", "label": "ترتيب الأحداث وتسلسلها",
         "domain": "الفهم القرائي",
         "outcome": "تمييز الأفكار الرئيسة والفرعية للنص المقروء واستخراج المعلومات "
                    "الواردة فيه، وتفسيرها، وتحليلها، وتحديد نوع النص وغرضه وموضوعه",
         "indicator": "يصف الشخصيات والأحداث الواردة في النص المقروء، ويميز العلاقات بين "
                      "الشخصيات، ويرتب الأحداث"},
        {"match": "الفرق بين التسجيل", "label": "المقارنة واستخلاص الفروق",
         "domain": "الفهم القرائي",
         "outcome": "تمييز الأفكار الرئيسة والفرعية للنص المقروء واستخراج المعلومات "
                    "الواردة فيه، وتفسيرها، وتحليلها، وتحديد نوع النص وغرضه وموضوعه",
         "indicator": "يقارن بين مفهومين أو أكثر في النص المقروء، ويستنتج أوجه التشابه "
                      "والاختلاف بينهما"},
    ],
}


def official_entry(text):
    """البحث عن مؤشر رسمي يطابق السؤال بعبارة مميزة من نصه."""
    flat = normalize(question_text(text))
    for bank in OFFICIAL_BANKS.values():
        for entry in bank:
            if normalize(entry["match"]) in flat:
                return entry
    return None


def guess_indicator(text, subject=None, limit=38):
    """
    عبارة قصيرة تصف المهارة التي يقيسها السؤال. تُجرَّب مؤشرات المادة المرجّحة
    أولًا، فإن لم يُطابق شيء فمطلع نص السؤال.
    """
    flat = question_text(text)
    for scope, hints, label in INDICATOR_HINTS:
        if subject and scope != subject:
            continue
        if any(re.search(r"\b" + re.escape(h) + r"\b", flat) for h in hints):
            return label
    t = re.split(r"[.؟?]", flat)[0].strip()
    return t if len(t) <= limit else t[:limit].rstrip() + "…"


def clean_person(text):
    """تنظيف اسم مكتوب يدويًا في نموذج: رموز تعبيرية ومسافات زائدة وتشكيل."""
    t = EMOJI.sub("", str(text or ""))
    t = re.sub(r"[ً-ْـ]", "", t)
    t = re.sub(r"[^\w\s؀-ۿ/أ-ي-]", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def question_text(text):
    """نص السؤال وحده: ما بعد علامة «السؤال(ن)»، بلا تشكيل ولا مقدمة قرائية."""
    t = re.sub(r"[\u064B-\u0652\u0640]", "", str(text or ""))
    t = re.sub(r"\s+", " ", t).strip()
    m = QUESTION_NO.search(t)
    if m:
        t = t[m.end():]
    return t.strip(" :：-–—«»")


def short_text(text, limit=70):
    """نص السؤال مختصرًا ليصلح عنوانًا لعمود أو بطاقة."""
    t = question_text(text)
    return t if len(t) <= limit else t[:limit].rstrip() + "…"


def guess_subject(texts, taken):
    """ترجيح اسم المادة بعدّ كلماتها الدالة في نصوص أسئلة المجموعة."""
    blob = normalize(" ".join(texts))
    scores = {name: sum(blob.count(normalize(h)) for h in hints)
              for name, hints in SUBJECT_HINTS.items()}
    best = max(scores, key=scores.get)
    if scores[best] == 0 or best in taken:
        for name in SUBJECT_HINTS:
            if name not in taken:
                return name
        return f"المادة {len(taken) + 1}"
    return best


@app.route("/detail", methods=["POST"])
def detail():
    """تفكيك تصدير Forms إلى أسئلة ومجموعات مواد ومصفوفة إجابات لكل طالبة."""
    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify(error="لم يتم رفع الملف."), 400
    try:
        sheets = read_sheets(file)
    except Exception:
        return jsonify(error="تعذّرت قراءة الملف. الصيغ المدعومة: Excel (.xlsx) أو CSV."), 400
    if not sheets:
        return jsonify(error="الملف فارغ."), 400

    raw = sheets[0][1]
    # الكشف نفسه المستعمل في بقية الصفحات، فلا تتفرع قراءة Forms في موضعين
    layout = forms_layout(raw)
    source = "تصدير Microsoft Forms"
    if layout is None:
        layout = plain_question_layout(raw)
        source = "ورقة درجات بعمود لكل سؤال"
    if layout is None:
        return jsonify(error="لم يُعثر على أعمدة أسئلة. يُقبل شكلان: تصدير Microsoft "
                             "Forms (عمود «النقاط - ...» لكل سؤال)، أو ورقة فيها اسم "
                             "الطالبة والفصل ثم عمود لكل سؤال."), 400
    headers = layout["headers"]
    body = raw.iloc[layout.get("header_row", 0) + 1:].reset_index(drop=True)
    name_col, class_col = layout["name_col"], layout["class_col"]

    questions = []
    for q in layout["questions"]:
        base = q["base"]
        i = q["points_col"]
        answer_col = q["answer_col"]
        m = QUESTION_NO.search(base)
        num = int(str(m.group(1)).translate(ARABIC_DIGITS)) if m else len(questions) + 1
        col = pd.to_numeric(body.iloc[:, i], errors="coerce")
        questions.append({
            "points_col": i, "answer_col": answer_col, "num": num,
            "text": re.sub(r"\s+", " ", base).strip(),
            "short": short_text(base),
            "max": float(col.max()) if col.notna().any() and col.max() > 0 else 1.0,
        })

    # مجموعة مادة جديدة كلما عاد ترقيم الأسئلة إلى البداية
    sections, current = [], []
    for i, q in enumerate(questions):
        if current and q["num"] <= questions[i - 1]["num"]:
            sections.append(current)
            current = []
        current.append(q)
    if current:
        sections.append(current)

    taken, section_meta = [], []
    for si, group in enumerate(sections):
        label = guess_subject([q["text"] for q in group], taken)
        taken.append(label)
        section_meta.append({"name": label, "count": len(group),
                             "max": round(sum(q["max"] for q in group), 2)})
        for q in group:
            q["section"] = si
            official = official_entry(q["text"])
            if official:
                q["label"] = official["label"]
                q["indicator"] = official["indicator"]
                q["outcome"] = official["outcome"]
                q["domain"] = official["domain"]
                q["official"] = True
            else:
                q["label"] = guess_indicator(q["text"], label)
                q["indicator"] = q["label"]
                q["outcome"] = ""
                q["domain"] = ""
                q["official"] = False

    students, skipped, seen = [], [], {}
    for r in range(len(body)):
        name = clean_person(body.iat[r, name_col])
        if not name or name.lower() in ("nan", "none"):
            skipped.append(r + 2)
            continue
        scores, answers = [], []
        for q in questions:
            v = to_number(body.iat[r, q["points_col"]])
            scores.append(float(v) if v is not None else 0.0)
            a = body.iat[r, q["answer_col"]] if q["answer_col"] is not None else None
            answers.append("" if a is None or (isinstance(a, float) and pd.isna(a))
                           else re.sub(r"\s+", " ", str(a)).strip())
        entry = {
            "row": r + 2,
            "name": name,
            "class": clean_person(body.iat[r, class_col]) if class_col is not None else "",
            "scores": scores,
            "answers": answers,
            "total": round(sum(scores), 2),
        }
        # إعادة إرسال النموذج: يُبقى آخر محاولة وتُذكر الأولى للمراجعة
        key = (normalize(entry["name"]), normalize(entry["class"]))
        if key in seen:
            entry["duplicate_of"] = seen[key]["row"]
        seen[key] = entry
        students.append(entry)

    dupes = [{"name": e["name"], "class": e["class"], "rows": [e["duplicate_of"], e["row"]]}
             for e in students if "duplicate_of" in e]
    kept = list({(normalize(e["name"]), normalize(e["class"])): e for e in students}.values())
    kept.sort(key=lambda e: (e["class"], -e["total"], e["name"]))

    # كشف الطالبات اختياري: من فيه ولم تظهر في الملف فهي غائبة عن الاختبار
    present = pd.DataFrame([{"name": e["name"], "class": e["class"]} for e in kept])
    absent, roster_review, roster_error = roster_absent(request.files.get("roster"), present)

    return jsonify({
        "questions": [{"num": q["num"], "section": q["section"], "text": q["text"],
                       "short": q["short"], "label": q["label"],
                       "indicator": q["indicator"], "outcome": q["outcome"],
                       "domain": q["domain"], "official": q["official"], "max": q["max"]}
                      for q in questions],
        "sections": section_meta,
        "students": kept,
        "classes": sorted({e["class"] for e in kept if e["class"]}),
        "max_total": round(sum(q["max"] for q in questions), 2),
        "duplicates": dupes,
        "skipped_rows": skipped,
        "source_rows": len(body),
        "source": source,
        "absent": absent,
        "roster_review": roster_review,
        "roster_error": roster_error,
    })


@app.route("/detail_export", methods=["POST"])
def detail_export():
    """تصدير التحليل التفصيلي: بطاقة لكل طالبة، وتحليل للأسئلة، وخطة علاج."""
    payload = request.get_json(silent=True) or {}
    students = payload.get("students") or []
    questions = payload.get("questions") or []
    if not students or not questions:
        return jsonify(error="لا توجد بيانات للتصدير."), 400
    sections = payload.get("sections") or []
    max_total = payload.get("max_total") or sum(q.get("max", 1) for q in questions)

    wb = Workbook()

    ws = wb.active
    ws.title = "بطاقات الطالبات"
    sec_names = [s.get("name", f"مادة {i+1}") for i, s in enumerate(sections)]
    headers = ["م", "اسم الطالبة", "الفصل", "الدرجة", "النسبة ٪", "التقدير"]
    # عمود نسبة المادة يكرر عمود النسبة حين يكون التحليل لمادة واحدة
    per_subject = len(sec_names) > 1
    if per_subject:
        headers += [f"{n} ٪" for n in sec_names]
    headers += ["نقاط القوة", "نقاط الضعف"]
    rows = []
    for i, st in enumerate(students, 1):
        row = [i, st["name"], st.get("class", ""), st.get("total"),
               st.get("pct"), st.get("level")]
        if per_subject:
            row += [(st.get("section_pct") or {}).get(str(k), (st.get("section_pct") or {}).get(k))
                    for k in range(len(sec_names))]
        row += ["، ".join(st.get("strong") or []), "، ".join(st.get("weak") or [])]
        rows.append(row)
    style_sheet(ws, headers, rows)

    ws2 = wb.create_sheet("تحليل الأسئلة")
    style_sheet(ws2, ["م", "المادة", "رقم السؤال", "المؤشر", "نص السؤال",
                      "الدرجة القصوى", "عدد المتقنات", "نسبة الإتقان ٪", "حالة المؤشر"],
                [[i, q.get("subject", ""), f"س{q.get('num', i)}", q.get("indicator", ""),
                  q.get("text", ""), q.get("max", 1), q.get("right"), q.get("rate"),
                  q.get("status", "")] for i, q in enumerate(questions, 1)])

    stats = payload.get("class_stats") or []
    if stats:
        style_sheet(wb.create_sheet("ملخص الفصول"),
                    ["الفصل", "عدد الطالبات", "متوسط الدرجة", "متوسط النسبة ٪",
                     "أعلى درجة", "أدنى درجة", "عدد الضعيفات"],
                    [[c.get("name"), c.get("count"), c.get("avg"), c.get("avg_pct"),
                      c.get("best"), c.get("worst"), c.get("weak_count")] for c in stats])

    plan = payload.get("plan") or []
    if plan:
        style_sheet(wb.create_sheet("خطة العلاج والمتابعة"),
                    ["م", "المادة", "الأولوية", "المؤشر المستهدف", "نسبة الإتقان ٪",
                     "عدد غير المتقنات", "الإجراء العلاجي المقترح"],
                    [[i, p.get("subject"), p.get("priority"), p.get("indicator"),
                      p.get("rate"), p.get("missing"), p.get("action")]
                     for i, p in enumerate(plan, 1)])

    ws5 = wb.create_sheet("مصفوفة الإجابات")
    # تُقرأ الدرجة بفهرس السؤال، لأن scores تضم أسئلة الملف كلها بينما questions
    # تقتصر على المادة المحلَّلة؛ النسخ بالترتيب كان يُدخل أسئلة مواد أخرى.
    def mark(st, q):
        scores = st.get("scores") or []
        i = q.get("i")
        if i is None or i >= len(scores):
            return ""
        return "✓" if scores[i] >= (q.get("max") or 1) else "✗"

    style_sheet(ws5,
                ["اسم الطالبة", "الفصل"]
                + [f"س{q.get('num')} - {q.get('indicator') or q.get('short', '')}"[:60]
                   for q in questions]
                + ["المجموع"],
                [[st["name"], st.get("class", "")]
                 + [mark(st, q) for q in questions]
                 + [st.get("total")] for st in students])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="التحليل_التفصيلي.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------------------------------------------------------------------------
# تعبئة ملف الوزارة (تحليل المؤشرات) من نتيجة التحليل التفصيلي
# ---------------------------------------------------------------------------
MOE_TEMPLATE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            "static", "moe-template.xlsx")
# مواضع الإدخال في القالب. ما عداها صيغ يعيد Excel حسابها عند الفتح.
MOE_IND_FIRST, MOE_IND_LAST = 9, 48      # صفوف جدول المؤشرات
MOE_STU_FIRST, MOE_STU_LAST = 12, 311    # صفوف جدول الدرجات
MOE_SCORE_FIRST_COL = 7                  # العمود G: درجة السؤال الأول
MOE_CLASS_FIRST, MOE_CLASS_LAST = 9, 73  # صفوف جدول الصفوف والفصول
# القيم المسموح بها في قائمة «الصفوف المستهدفة» داخل القالب
MOE_GRADES = {
    "الصف الثالث": "الصف الثالث الابتدائي",
    "الصف السادس": "الصف السادس الابتدائي",
    "الصف الثالث المتوسط": "الصف الثالث المتوسط",
}
GRADE_WORDS = [("سادس", "الصف السادس"), ("ثالث متوسط", "الصف الثالث المتوسط"),
               ("ثالث", "الصف الثالث")]


def split_class(raw):
    """
    فصل «سادس أ» إلى (الصف السادس، أ) بما يوافق قوائم القالب.
    ما لا يُعرف صفه يُترك صفه فارغًا وتوضع القيمة كاملة في الشعبة.
    """
    text = re.sub(r"\s+", " ", str(raw or "")).strip()
    if not text:
        return "", ""
    flat = normalize(text)
    for word, grade in GRADE_WORDS:
        if normalize(word) in flat:
            rest = re.sub(r"(الصف|صف)?\s*" + word.split()[0] + r"\w*\s*", "", text, count=1).strip()
            rest = rest.strip("/-— ").strip()
            return grade, rest
    parts = text.split()
    return "", parts[-1] if parts else text


MOE_SUBJECT_SHEETS = {
    "الرياضيات": ("مؤشرات_الرياضيات", "درجات_الرياضيات"),
    "القراءة": ("مؤشرات_القراءة", "درجات_القراءة"),
    "العلوم": ("مؤشرات_العلوم", "درجات_العلوم"),
}


@app.route("/moe_export", methods=["POST"])
def moe_export():
    """تعبئة قالب «ملف تحليل المؤشرات» بمواد التحليل المختارة وإرجاعه."""
    payload = request.get_json(silent=True) or {}
    students = payload.get("students") or []
    questions = payload.get("questions") or []
    sections = payload.get("sections") or []
    if not students or not questions:
        return jsonify(error="لا توجد بيانات للتصدير."), 400
    if not os.path.exists(MOE_TEMPLATE):
        return jsonify(error="قالب ملف الوزارة غير موجود في مجلد static."), 400

    # كل مادة تُكتب في زوج أوراقها. مادة بلا ورقة مطابقة تُترك وتُذكر للمعلمة.
    plan, skipped = {}, []
    for si, sec in enumerate(sections):
        sheet = (sec.get("sheet") or "").strip()
        if sheet not in MOE_SUBJECT_SHEETS:
            if sheet != "-":
                skipped.append(sec.get("name") or f"مادة {si + 1}")
            continue
        rows = [q for q in questions if q.get("section") == si]
        if rows:
            plan[sheet] = rows
    if not plan:
        return jsonify(error="لم تُحدَّد ورقة في ملف الوزارة لأي مادة. اختاري لكل مادة "
                             "ورقتها: الرياضيات أو القراءة أو العلوم."), 400

    cap_q = MOE_IND_LAST - MOE_IND_FIRST + 1
    cap_s = MOE_STU_LAST - MOE_STU_FIRST + 1
    for sheet, rows in plan.items():
        if len(rows) > cap_q:
            return jsonify(error=f"ورقة {sheet} تتسع لـ{cap_q} سؤالًا، والمادة فيها "
                                 f"{len(rows)}."), 400
    absent = payload.get("absent") or []
    if len(students) + len(absent) > cap_s:
        return jsonify(error=f"القالب يتسع لـ{cap_s} طالبة، والملف فيه "
                             f"{len(students) + len(absent)}."), 400

    meta = payload.get("meta") or {}
    wb = load_workbook(MOE_TEMPLATE)   # بلا data_only حتى تبقى الصيغ كما هي

    gen = wb["البيانات العامة"]
    for cell, value in (("C9", meta.get("school")), ("C14", meta.get("principal")),
                        ("C15", meta.get("teacher")), ("C20", meta.get("exam")),
                        ("C6", meta.get("term")), ("C16", meta.get("date"))):
        if value:
            gen[cell] = value

    # الصفوف والفصول تُستخرج من بيانات الطالبات
    pairs, seen = [], set()
    for st in students:
        grade, section = split_class(st.get("class", ""))
        key = (grade, section)
        if key not in seen and (grade or section):
            seen.add(key)
            pairs.append(key)
    subject_cell = ("جميع المواد (الرياضيات، القراءة، العلوم)" if len(plan) > 1
                    else next(iter(plan)))
    rooms = wb["الصفوف والمواد"]
    for i in range(MOE_CLASS_FIRST, MOE_CLASS_LAST + 1):
        for col in (2, 3, 6, 7):
            rooms.cell(i, col).value = None
    for i, (grade, section) in enumerate(pairs):
        row = MOE_CLASS_FIRST + i
        rooms.cell(row, 2).value = grade or None
        rooms.cell(row, 3).value = section or None
        rooms.cell(row, 6).value = subject_cell
    grades_used = {g for g, _ in pairs if g}
    if len(grades_used) == 1:
        gen["C12"] = MOE_GRADES.get(next(iter(grades_used)), gen["C12"].value)

    for subject, (ind_name, grade_name) in MOE_SUBJECT_SHEETS.items():
        ind = wb[ind_name]
        marks = wb[grade_name]
        # يُمسح ما في القالب من بيانات تجريبية، ثم تُكتب مادة التحليل إن وُجدت
        for row in range(MOE_IND_FIRST, MOE_IND_LAST + 1):
            for col in (3, 4, 5, 8):
                ind.cell(row, col).value = None
        for row in range(MOE_STU_FIRST, MOE_STU_LAST + 1):
            for col in list(range(1, 7)) + list(range(MOE_SCORE_FIRST_COL,
                                                      MOE_SCORE_FIRST_COL + 40)):
                marks.cell(row, col).value = None

        rows = plan.get(subject)
        if not rows:
            continue
        for i, q in enumerate(rows):
            row = MOE_IND_FIRST + i
            ind.cell(row, 2).value = f"س{i + 1}"
            ind.cell(row, 3).value = q.get("indicator") or q.get("label") or q.get("short")
            ind.cell(row, 4).value = q.get("outcome") or ""
            ind.cell(row, 5).value = q.get("domain") or ""
            ind.cell(row, 6).value = q.get("max") or 1
            if not q.get("official"):
                ind.cell(row, 8).value = "مؤشر مقترح — يُراجع"
        for i, st in enumerate(students):
            row = MOE_STU_FIRST + i
            grade, section = split_class(st.get("class", ""))
            marks.cell(row, 1).value = i + 1
            marks.cell(row, 3).value = st.get("name")
            marks.cell(row, 4).value = grade or None
            marks.cell(row, 5).value = section or None
            marks.cell(row, 6).value = "حاضر"
            scores = st.get("scores") or []
            for j, q in enumerate(rows):
                k = q.get("i")
                marks.cell(row, MOE_SCORE_FIRST_COL + j).value = (
                    scores[k] if k is not None and k < len(scores) else None)
        # الغائبات تُدرج بعد الحاضرات بحالة «غائب» وبلا درجات، ليحتسبهن القالب
        for j, st in enumerate(absent):
            row = MOE_STU_FIRST + len(students) + j
            grade, section = split_class(st.get("class", ""))
            marks.cell(row, 1).value = len(students) + j + 1
            marks.cell(row, 3).value = st.get("name")
            marks.cell(row, 4).value = grade or None
            marks.cell(row, 5).value = section or None
            marks.cell(row, 6).value = "غائب"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    response = send_file(buf, as_attachment=True,
                         download_name="ملف_تحليل_المؤشرات_معبأ.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument."
                                  "spreadsheetml.sheet")
    if skipped:
        response.headers["X-Skipped-Subjects"] = ", ".join(skipped)
    return response


# ---------------------------------------------------------------------------
# ملف تجريبي
# ---------------------------------------------------------------------------
# أسماء وبيانات من نسج الخيال، كي تُجرَّب الأداة قبل رفع بيانات طالبات حقيقيات.
SAMPLE_FIRST = ["نورة", "سارة", "ريم", "لمى", "دانة", "هيا", "جواهر", "منال", "شهد",
                "وعد", "رغد", "أسماء", "بشائر", "تالا", "جنى", "رزان", "سلمى", "غادة"]
SAMPLE_MID = ["محمد", "فهد", "خالد", "سعد", "علي", "تركي", "ناصر", "عبدالله", "سلطان"]
SAMPLE_LAST = ["العتيبي", "القحطاني", "الدوسري", "الشهري", "الزهراني", "المطيري",
               "الحربي", "السبيعي", "الغامدي"]
SAMPLE_QUESTIONS = [
    ("ما القيمة المنزلية للرقم ٤ في العدد ١٤٨٬٢٣٠؟", 0.93),
    ("ما قيمة العبارة ٥ × (ن + ٣) عندما ن = ٤؟", 0.88),
    ("ما القاسم المشترك الأكبر للعددين ٢٤ و٣٦؟", 0.74),
    ("أكملي النمط: ٣، ٦، ١٢، ٢٤، ...", 0.81),
    ("كم ساعة في ٢١٠ دقيقة؟", 0.69),
    ("ما حجم منشور أبعاده ٥ سم و٤ سم و٣ سم؟", 0.63),
    ("ما المنوال في التمثيل بالنقاط المجاور؟", 0.52),
    ("كيف تتأثر القيمة المتوسطة بإضافة قيمة متطرفة؟", 0.47),
]


@app.route("/sample")
def sample():
    """ملف تجريبي بشكل تصدير Microsoft Forms، ببيانات من نسج الخيال."""
    rnd = random.Random(20261216)          # بذرة ثابتة ليخرج الملف نفسه كل مرة
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    headers = ["Id", "وقت البدء", "وقت الإكمال", "البريد الإلكتروني", "الاسم"]
    headers += ["اسم الطالب", POINTS_PREFIX + "اسم الطالب", NOTES_PREFIX + "اسم الطالب"]
    headers += ["الفصل", POINTS_PREFIX + "الفصل", NOTES_PREFIX + "الفصل"]
    for i, (text, _) in enumerate(SAMPLE_QUESTIONS, 1):
        title = f"السؤال({i}): {text}"
        headers += [title, POINTS_PREFIX + title, NOTES_PREFIX + title]
    ws.append(headers)

    seen = set()
    for i in range(1, 61):
        while True:
            name = (f"{rnd.choice(SAMPLE_FIRST)} {rnd.choice(SAMPLE_MID)} "
                    f"{rnd.choice(SAMPLE_LAST)}")
            if name not in seen:
                seen.add(name)
                break
        section = rnd.choice(["سادس أ", "سادس ب", "سادس ج"])
        # قدرة الطالبة تُزيح احتمال الإجابة الصحيحة، فتظهر فروق حقيقية بين الطالبات
        ability = rnd.uniform(-0.18, 0.18)
        row = [i, "", "", "", "", name, 0, "", section, 0, ""]
        for text, rate in SAMPLE_QUESTIONS:
            row += ["", 1 if rnd.random() < min(0.98, max(0.05, rate + ability)) else 0, ""]
        ws.append(row)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="ملف_تجريبي.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument."
                              "spreadsheetml.sheet")


@app.route("/health")
def health():
    """طلب خفيف تستدعيه الصفحة عند فتحها لإيقاظ الخدمة قبل أول رفع ملف."""
    return jsonify(ok=True)


@app.route("/analyze", methods=["POST"])
def analyze():
    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify(error="لم يتم رفع ملف الدرجات."), 400

    thresholds = [to_number(request.form.get(k, d)) for k, d in DEFAULT_THRESHOLDS]
    if any(t is None for t in thresholds) or thresholds != sorted(thresholds, reverse=True):
        return jsonify(error="حدود التقديرات غير صحيحة؛ يجب أن تكون تنازلية "
                             "(ممتاز > جيد جدًا > جيد > مقبول)."), 400

    support_threshold = to_number(request.form.get("support", 60)) or 60

    try:
        sheets = read_sheets(file)
    except Exception:
        return jsonify(error="تعذّرت قراءة الملف. الصيغ المدعومة: Excel (.xlsx) أو CSV."), 400
    if not sheets:
        return jsonify(error="الملف لا يحتوي على أي بيانات."), 400

    # تصدير Forms يحمل درجة كل سؤال، فتُستنتج منه الدرجة الكلية عند إغفالها
    total = to_number(request.form.get("total", ""))
    layout = forms_layout(sheets[0][1])
    detected_total = forms_total(layout, sheets[0][1]) if layout is not None else None
    if (not total or total <= 0) and detected_total:
        total = detected_total
    if not total or total <= 0:
        return jsonify(error="لم تُستنتج الدرجة الكلية من الملف. إن كان الملف تصدير "
                             "Microsoft Forms فتأكدي من وجود أعمدة «النقاط - ...»، "
                             "وإلا فاكتبي الدرجة الكلية في خانتها ثم أعيدي التحليل."), 400

    data, errors, notes = build_dataset(sheets)
    if data.empty:
        return jsonify(error=" | ".join(errors) or "لا توجد بيانات صالحة في الملف."), 400

    # استبعاد الصفوف بدون اسم أو بدرجة غير رقمية
    invalid_mask = data["score"].isna() | data["name"].isin(["", "nan", "None"])
    skipped = int(invalid_mask.sum())
    data = data[~invalid_mask].reset_index(drop=True)
    if data.empty:
        return jsonify(error="لا توجد صفوف صالحة؛ يجب أن يحتوي عمود الدرجة على أرقام."), 400

    over = data[data["score"] > total]
    if not over.empty:
        return jsonify(error=f"يوجد {len(over)} طالب درجته أعلى من الدرجة الكلية ({total:g})، "
                             f"مثال: {over.iloc[0]['name']} = {over.iloc[0]['score']:g}."), 400

    # كشف الطالبات اختياري: الغائبات تُعرض ولا تدخل المتوسطات ولا الترتيب
    absent, roster_review, roster_error = roster_absent(
        request.files.get("roster"), data[["name", "class"]].reset_index(drop=True))

    # الحسابات الأساسية
    data["pct"] = (data["score"] / total * 100).round(2)
    data["level"] = data["pct"].map(lambda p: level_of(p, thresholds))

    # ترتيب متسلسل بدون تكرار: النسبة تنازليًا ثم الاسم أبجديًا
    data = data.sort_values(["pct", "name"], ascending=[False, True]).reset_index(drop=True)
    data["rank_grade"] = range(1, len(data) + 1)
    data["rank_class"] = data.groupby("class").cumcount() + 1

    classes = sorted(data["class"].unique().tolist())
    grade_stats = group_stats(data, thresholds[3], total)
    class_stats = {}
    for c in classes:
        st = group_stats(data[data["class"] == c], thresholds[3], total)
        st["gap"] = round(st["avg"] - grade_stats["avg"], 2)  # الفرق عن متوسط الصف
        class_stats[c] = st

    # توزيع النسب على فئات بعرض 10% (الفئة الأخيرة تشمل 100)
    bins = list(range(0, 100, 10))
    labels = [f"{b}–{b + 9}" for b in bins]
    labels[-1] = "90–100"

    def in_bin(series, b):
        return (series >= b) & ((series < b + 10) | (b == 90))

    histogram = {
        "labels": labels,
        "grade": [int(in_bin(data["pct"], b).sum()) for b in bins],
        "classes": {c: [int(in_bin(data.loc[data["class"] == c, "pct"], b).sum()) for b in bins]
                    for c in classes},
    }

    needs_support = data[data["pct"] < support_threshold].sort_values("pct")
    students = data[["name", "class", "score", "pct", "level", "rank_class", "rank_grade"]].to_dict("records")

    return jsonify({
        "total": total,
        "detected_total": detected_total,
        "absent": absent,
        "roster_review": roster_review,
        "roster_error": roster_error,
        "thresholds": thresholds,
        "ranges": level_ranges(thresholds, total),
        "support_threshold": support_threshold,
        "levels": LEVEL_NAMES,
        "classes": classes,
        "students": students,
        "grade_stats": grade_stats,
        "class_stats": class_stats,
        "histogram": histogram,
        "top10": students[:10],
        "needs_support": needs_support[["name", "class", "score", "pct", "level"]].to_dict("records"),
        "skipped": skipped,
        "warnings": errors,
        "detection": notes,
    })


@app.route("/names", methods=["POST"])
def names():
    """
    استخراج أسماء الطالبات من ملف Excel أو CSV دون اشتراط وجود درجات.
    يُستخدم في شهادات المشاركة والتقدير التي لا تعتمد على اختبار.
    """
    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify(error="لم يتم رفع ملف."), 400

    try:
        sheets = read_sheets(file)
    except Exception:
        return jsonify(error="تعذّرت قراءة الملف. الصيغ المدعومة: Excel (.xlsx) أو CSV."), 400
    if not sheets:
        return jsonify(error="الملف لا يحتوي على أي بيانات."), 400

    data, errors, notes = build_dataset(sheets, need_score=False)
    if data.empty:
        return jsonify(error=" | ".join(errors)
                       or "لم يُعثر على عمود باسم الطالبات في الملف."), 400

    data = data[~data["name"].isin(["", "nan", "None"])]
    data = data.drop_duplicates(subset=["name", "class"]).reset_index(drop=True)
    if data.empty:
        return jsonify(error="لا توجد أسماء صالحة في الملف."), 400

    return jsonify({
        "students": data[["name", "class"]].to_dict("records"),
        "warnings": errors,
        "detection": notes,
    })


def read_roster(file, label):
    """قراءة ملف أسماء وإرجاع (DataFrame, أخطاء, ملاحظات) أو رفع ValueError برسالة عربية."""
    try:
        sheets = read_sheets(file)
    except Exception:
        raise ValueError(f"تعذّرت قراءة {label}. الصيغ المدعومة: Excel (.xlsx) أو CSV.")
    if not sheets:
        raise ValueError(f"{label} لا يحتوي على أي بيانات.")

    data, errors, notes = build_dataset(sheets, need_score=False)
    data = data[~data["name"].isin(["", "nan", "None"])].reset_index(drop=True)
    if data.empty:
        raise ValueError(" | ".join(errors) or f"لم يُعثر على عمود أسماء في {label}.")
    return data, [f"{label}: {e}" for e in errors], [f"{label} — {n}" for n in notes]


@app.route("/expand_names", methods=["POST"])
def expand_names_route():
    """
    استكمال أسماء الطالبات من كشف الطالبات، لاستخدامها في الشهادات.

    يُرفع كشف الطالبات، وتُرسل معه قائمة الأسماء الحالية بصيغة JSON في الحقل
    names. يُرجَع لكل اسم صيغته الكاملة إن وُجد مرشح واحد، وإلا يُترك كما هو
    مع بيان سبب التعذّر.
    """
    try:
        roster, errors, notes = read_roster(request.files.get("roster"), "كشف الطالبات")
    except ValueError as exc:
        return jsonify(error=str(exc)), 400
    except (AttributeError, TypeError):
        return jsonify(error="يجب رفع كشف الطالبات."), 400

    try:
        entries = json.loads(request.form.get("names", "[]"))
        if not isinstance(entries, list):
            raise ValueError
    except (ValueError, TypeError):
        return jsonify(error="قائمة الأسماء غير صالحة."), 400
    if not entries:
        return jsonify(error="لا توجد أسماء لاستكمالها."), 400

    results = expand_names(entries, roster)
    counts = {}
    for r in results:
        counts[r["status"]] = counts.get(r["status"], 0) + 1

    return jsonify({
        "students": results,
        "counts": counts,
        "roster_size": int(len(roster)),
        "warnings": errors,
        "detection": notes,
    })


@app.route("/absent", methods=["POST"])
def absent():
    """
    مقارنة كشف الطالبات الكامل بملف الدرجات لتحديد من لم تختبر.

    تُعدّ الطالبة مختبِرة إذا طوبقت بصف في ملف الدرجات يحمل درجة رقمية. وما عدا
    ذلك يُصنَّف: غير مدرجة في ملف الدرجات، أو مدرجة بلا درجة. كما تُرجَع أسماء
    وردت في ملف الدرجات ولا مقابل لها في الكشف، لأنها غالبًا اختلاف إملائي.
    """
    try:
        roster, r_err, r_notes = read_roster(request.files.get("roster"), "كشف الطالبات")
        grades, g_err, g_notes = read_roster(request.files.get("grades"), "ملف الدرجات")
    except ValueError as exc:
        return jsonify(error=str(exc)), 400
    except (AttributeError, TypeError):
        return jsonify(error="يجب رفع الملفين: كشف الطالبات وملف الدرجات."), 400

    roster = roster.drop_duplicates(subset=["name", "class"]).reset_index(drop=True)
    results, _ = match_students(roster, grades)

    absent_rows, review_rows = [], []
    tested_idx = set()
    for item in results:
        student, idx, how = item["student"], item["match"], item["how"]
        entry = {"name": student["name"], "class": student["class"]}
        if idx is None:
            absent_rows.append({**entry, "reason": "غير مدرجة في ملف الدرجات"})
            continue
        score = grades.at[idx, "score"]
        if score is None or pd.isna(score):
            absent_rows.append({**entry, "reason": "مدرجة في ملف الدرجات بلا درجة"})
        else:
            tested_idx.add(idx)
        if how in ("tokens", "fuzzy"):
            review_rows.append({**entry, "matched": str(grades.at[idx, "name"]),
                                "how": "ترتيب مختلف للكلمات" if how == "tokens" else "تشابه إملائي"})

    matched_any = {it["match"] for it in results if it["match"] is not None}
    extra_rows = [
        {"name": grades.at[i, "name"], "class": grades.at[i, "class"]}
        for i in grades.index if i not in matched_any
    ]

    absent_keys = {(r["name"], r["class"]) for r in absent_rows}
    classes = sorted({str(c).strip() for c in roster["class"] if str(c).strip()})
    stats = {}
    for cls in classes:
        rows = roster[roster["class"].astype(str).str.strip() == cls]
        total = int(len(rows))
        missing = sum(1 for _, r in rows.iterrows() if (r["name"], r["class"]) in absent_keys)
        stats[cls] = {"total": total, "absent": missing, "tested": total - missing}

    absent_rows.sort(key=lambda r: (str(r["class"]), str(r["name"])))
    return jsonify({
        "classes": classes,
        "absent": absent_rows,
        "extra": extra_rows,
        "review": review_rows,
        "stats": stats,
        "totals": {"roster": int(len(roster)), "graded": int(len(tested_idx)),
                   "absent": len(absent_rows)},
        "warnings": r_err + g_err,
        "detection": r_notes + g_notes,
    })


@app.route("/absent_export", methods=["POST"])
def absent_export():
    """تصدير نتيجة المقارنة إلى Excel: ورقة لمن لم تختبر، وورقة إحصائيات، وورقتا مراجعة."""
    payload = request.get_json(silent=True) or {}
    absent_rows = payload.get("absent", [])
    if not absent_rows:
        return jsonify(error="لا توجد نتائج للتصدير."), 400

    wb = Workbook()
    ws = wb.active
    ws.title = "لم تختبر"
    style_sheet(ws, ["م", "اسم الطالبة", "الفصل", "الحالة"],
                [[i, r["name"], r["class"], r["reason"]] for i, r in enumerate(absent_rows, 1)])

    stats = payload.get("stats", {})
    style_sheet(wb.create_sheet("إحصائية الفصول"),
                ["الفصل", "عدد الطالبات", "اختبرن", "لم تختبر", "نسبة الغياب %"],
                [[c, v["total"], v["tested"], v["absent"],
                  round(v["absent"] / v["total"] * 100, 1) if v["total"] else 0]
                 for c, v in stats.items()])

    review = payload.get("review", [])
    if review:
        style_sheet(wb.create_sheet("تطابق يحتاج مراجعة"),
                    ["اسم الطالبة في الكشف", "الفصل", "الاسم في ملف الدرجات", "سبب المراجعة"],
                    [[r["name"], r["class"], r["matched"], r["how"]] for r in review])

    extra = payload.get("extra", [])
    if extra:
        style_sheet(wb.create_sheet("في الدرجات وليست بالكشف"),
                    ["اسم الطالبة", "الفصل"], [[r["name"], r["class"]] for r in extra])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="من_لم_تختبر.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------------------------------------------------------------------------
# تحليل التحسن بين اختبار قبلي واختبار بعدي
# ---------------------------------------------------------------------------
PRE_HINTS = ("قبلي", "القبلي", "قبل", "التشخيصي", "تشخيصي", "pre", "before")
POST_HINTS = ("بعدي", "البعدي", "بعد", "الختامي", "ختامي", "post", "after")


def guess_test_sheets(names):
    """ترجيح أي ورقة هي الاختبار القبلي وأيها البعدي من أسماء الأوراق."""
    def hit(name, hints):
        text = normalize(name)
        return any(h in text for h in (normalize(x) for x in hints))

    pre = next((n for n in names if hit(n, PRE_HINTS)), None)
    post = next((n for n in names if hit(n, POST_HINTS) and n != pre), None)
    # بلا دلالة في الأسماء: الترتيب هو المرجّح حين تكون ورقتان فقط
    if pre is None and post is None and len(names) == 2:
        pre, post = names[0], names[1]
    elif pre is not None and post is None:
        post = next((n for n in names if n != pre), None)
    elif post is not None and pre is None:
        pre = next((n for n in names if n != post), None)
    return pre, post


def one_sheet_frame(sheets, wanted, label):
    """قراءة ورقة واحدة بعينها وإرجاع (DataFrame، ملاحظة التشخيص)."""
    chosen = [(n, df) for n, df in sheets if n == wanted]
    if not chosen:
        return None, f"لم يُعثر على الورقة «{wanted}» ({label})."
    data, errors, notes = build_dataset(chosen, need_score=True, class_fallback="")
    if data.empty:
        return None, (errors[0] if errors else
                      f"الورقة «{wanted}» ({label}) لا تحتوي جدول أسماء ودرجات.")
    data = data[~(data["score"].isna() | data["name"].isin(["", "nan", "None"]))]
    data = data.reset_index(drop=True)
    if data.empty:
        return None, f"الورقة «{wanted}» ({label}): لا توجد صفوف بدرجات رقمية."
    return data, (notes[0] if notes else "")


@app.route("/sheets", methods=["POST"])
def sheets_route():
    """أسماء أوراق الملف المرفوع، مع ترجيح أي ورقة قبلية وأيها بعدية."""
    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify(error="لم يتم رفع ملف."), 400
    try:
        sheets = read_sheets(file)
    except Exception:
        return jsonify(error="تعذّرت قراءة الملف. الصيغ المدعومة: Excel (.xlsx) أو CSV."), 400
    names = [n for n, _ in sheets]
    if len(names) < 2:
        return jsonify(sheets=names, pre=names[0] if names else None, post=None,
                       single=True)
    pre, post = guess_test_sheets(names)
    return jsonify(sheets=names, pre=pre, post=post, single=False)


def skill_matrix(raw):
    """
    أسئلة الورقة موسومة بمهاراتها، ودرجة كل طالبة في كل سؤال.
    يُستخدم لقياس الأثر على مستوى المهارة بدل الدرجة الكلية وحدها.
    """
    layout = forms_layout(raw)
    if layout is None:
        layout = plain_question_layout(raw)
    if layout is None:
        return None

    body = raw.iloc[layout.get("header_row", 0) + 1:].reset_index(drop=True)
    questions = []
    for q in layout["questions"]:
        col = pd.to_numeric(body.iloc[:, q["points_col"]], errors="coerce")
        text = re.sub(r"\s+", " ", str(q["base"])).strip()
        official = official_entry(text)
        questions.append({
            "col": q["points_col"],
            "text": text,
            "label": official["label"] if official else guess_indicator(text),
            "indicator": official["indicator"] if official else "",
            "official": bool(official),
            "max": float(col.max()) if col.notna().any() and col.max() > 0 else 1.0,
        })

    name_col, class_col = layout["name_col"], layout["class_col"]
    rows = []
    for r in range(len(body)):
        name = clean_person(body.iat[r, name_col])
        if not name or name.lower() in ("nan", "none"):
            continue
        scores = []
        for q in questions:
            v = to_number(body.iat[r, q["col"]])
            scores.append(float(v) if v is not None else 0.0)
        rows.append({
            "name": name,
            "class": clean_person(body.iat[r, class_col]) if class_col is not None else "",
            "scores": scores,
        })
    return {"questions": questions, "rows": rows}


SKILL_MATCH_THRESHOLD = 0.82   # أدنى تشابه بين مهارتين لتُعدّا مهارة واحدة


def pair_skills(pre_qs, post_qs):
    """
    مطابقة مهارات الاختبارين بنص المؤشر لا برقم السؤال، فقد يتغير الترتيب
    أو الصياغة بين الاختبارين وتبقى المهارة واحدة.

    ترجع (أزواج مطابقة، مهارات في القبلي وحده، مهارات في البعدي وحده).
    """
    def ratio(a, b):
        return difflib.SequenceMatcher(None, normalize(a), normalize(b)).ratio()

    used, pairs, only_pre = set(), [], []
    for i, q in enumerate(pre_qs):
        best, score = None, 0.0
        for j, p in enumerate(post_qs):
            if j in used:
                continue
            r = max(ratio(q["label"], p["label"]), ratio(q["text"], p["text"]))
            if r > score:
                best, score = j, r
        if best is not None and score >= SKILL_MATCH_THRESHOLD:
            used.add(best)
            pairs.append({"pre": i, "post": best, "ratio": round(score, 3)})
        else:
            only_pre.append(i)
    only_post = [j for j in range(len(post_qs)) if j not in used]
    return pairs, only_pre, only_post


def cohens_d(before, after):
    """حجم الأثر: فرق المتوسطين منسوبًا إلى الانحراف المعياري المشترك."""
    n = len(before)
    if n < 2:
        return None
    mean_a = sum(before) / n
    mean_b = sum(after) / n
    var_a = sum((x - mean_a) ** 2 for x in before) / (n - 1)
    var_b = sum((x - mean_b) ** 2 for x in after) / (n - 1)
    pooled = ((var_a + var_b) / 2) ** 0.5
    if pooled < 1e-9:
        return None
    return round((mean_b - mean_a) / pooled, 2)


def skill_verdict(diff, d):
    """حكم على المهارة: الفرق بالنقاط المئوية أولًا، وحجم الأثر يرجّح عند التقارب."""
    if diff <= -5:
        return "تراجع"
    if diff < 4:
        return "ثبات"
    if diff >= 15 or (d is not None and d >= 0.5):
        return "تحسّن قوي"
    return "تحسّن طفيف"


def compare_skills(pre_mx, post_mx, linked, mastery):
    """
    لكل مهارة مشتركة: نسبتها في الاختبارين، والفرق، وحجم الأثر، وعدد من أتقنّها.
    linked: قائمة (اسم الطالبة في القبلي، فهرس صفها في القبلي، فهرس صفها في البعدي).
    ترجع (جدول المهارات، مكاسب كل طالبة لكل مهارة).
    """
    pairs, only_pre, only_post = pair_skills(pre_mx["questions"], post_mx["questions"])
    skills, gains = [], {}
    for pair in pairs:
        qp = pre_mx["questions"][pair["pre"]]
        qo = post_mx["questions"][pair["post"]]
        before, after = [], []
        for name, ri, rj in linked:
            a = pre_mx["rows"][ri]["scores"][pair["pre"]] / qp["max"] * 100
            b = post_mx["rows"][rj]["scores"][pair["post"]] / qo["max"] * 100
            before.append(a)
            after.append(b)
            gains.setdefault(name, []).append({"label": qo["label"], "pre": round(a, 1),
                                               "post": round(b, 1), "gain": round(b - a, 1)})
        n = len(before) or 1
        pre_pct = round(sum(before) / n, 1)
        post_pct = round(sum(after) / n, 1)
        diff = round(post_pct - pre_pct, 1)
        d = cohens_d(before, after)
        skills.append({
            "label": qo["label"],
            "indicator": qo["indicator"] or qp["indicator"],
            "official": qo["official"] or qp["official"],
            "text_pre": qp["text"], "text_post": qo["text"],
            "pre_pct": pre_pct, "post_pct": post_pct, "diff": diff,
            "effect": d,
            "mastered": sum(1 for b in after if b >= mastery),
            "count": len(after),
            "verdict": skill_verdict(diff, d),
            "match_ratio": pair["ratio"],
        })
    skills.sort(key=lambda s: -s["diff"])
    unmatched = ([{"side": "pre", "label": pre_mx["questions"][i]["label"],
                   "text": pre_mx["questions"][i]["text"]} for i in only_pre] +
                 [{"side": "post", "label": post_mx["questions"][j]["label"],
                   "text": post_mx["questions"][j]["text"]} for j in only_post])
    return skills, gains, unmatched


@app.route("/progress", methods=["POST"])
def progress():
    """
    قياس أثر التحسن بين اختبارين: على مستوى الدرجة الكلية وعلى مستوى كل مهارة.
    تسمية الفترتين تأتي من الواجهة (قبلي/بعدي أو فترة أولى/ثانية أو غيرهما).
    """
    label_pre = clean_person(request.form.get("label_pre", "")) or "القبلي"
    label_post = clean_person(request.form.get("label_post", "")) or "البعدي"
    mastery = to_number(request.form.get("mastery", "")) or 80.0
    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify(error="لم يتم رفع الملف."), 400

    thresholds = [to_number(request.form.get(k, d)) for k, d in DEFAULT_THRESHOLDS]
    if any(t is None for t in thresholds) or thresholds != sorted(thresholds, reverse=True):
        return jsonify(error="حدود التقديرات غير صحيحة؛ يجب أن تكون تنازلية."), 400

    # ملفان منفصلان (تصديرا Forms مثلًا) أو ملف واحد فيه ورقتان
    post_file = request.files.get("file_post")
    try:
        sheets = read_sheets(file)
        if post_file and post_file.filename:
            post_sheets = read_sheets(post_file)
            if not post_sheets:
                return jsonify(error="ملف الاختبار البعدي فارغ."), 400
            sheets = [(label_pre, sheets[0][1]), (label_post, post_sheets[0][1])]
    except Exception:
        return jsonify(error="تعذّرت قراءة الملف. الصيغ المدعومة: Excel (.xlsx) أو CSV."), 400
    names = [n for n, _ in sheets]
    if len(names) < 2:
        return jsonify(error=f"يلزم ملفان: ملف لاختبار {label_pre} وملف لاختبار "
                             f"{label_post}. ارفعي الملف الثاني في خانته."), 400

    guess_pre, guess_post = guess_test_sheets(names)
    if post_file and post_file.filename:
        # مع ملف بعدي منفصل تُتجاهل أسماء الأوراق المرسلة: الورقتان مصنوعتان هنا
        sheet_pre, sheet_post = names[0], names[1]
    else:
        sheet_pre = request.form.get("sheet_pre") or guess_pre
        sheet_post = request.form.get("sheet_post") or guess_post
    if not sheet_pre or not sheet_post:
        return jsonify(error="حددي ورقة الاختبار القبلي وورقة الاختبار البعدي.",
                       sheets=names), 400
    if sheet_pre == sheet_post:
        return jsonify(error="ورقة الاختبار القبلي وورقة البعدي يجب أن تكونا مختلفتين.",
                       sheets=names), 400

    pre, note_pre = one_sheet_frame(sheets, sheet_pre, label_pre)
    if pre is None:
        return jsonify(error=note_pre, sheets=names), 400
    post, note_post = one_sheet_frame(sheets, sheet_post, label_post)
    if post is None:
        return jsonify(error=note_post, sheets=names), 400

    # الدرجة الكلية لكل اختبار: ما تُدخله المعلمة، وإلا ما يحمله تصدير Forms
    by_name = dict(sheets)
    total_pre = to_number(request.form.get("total_pre", ""))
    total_post = to_number(request.form.get("total_post", ""))
    for key, sheet_name in (("pre", sheet_pre), ("post", sheet_post)):
        current = total_pre if key == "pre" else total_post
        if current and current > 0:
            continue
        layout = forms_layout(by_name[sheet_name])
        if layout is None:
            continue
        guessed = forms_total(layout, by_name[sheet_name])
        if key == "pre":
            total_pre = guessed
        else:
            total_post = guessed
    if not total_pre or total_pre <= 0 or not total_post or total_post <= 0:
        return jsonify(error="الدرجة الكلية لكل اختبار يجب أن تكون رقمًا أكبر من صفر."), 400

    for frame, total, label in ((pre, total_pre, label_pre), (post, total_post, label_post)):
        over = frame[frame["score"] > total]
        if not over.empty:
            return jsonify(error=f"في الاختبار {label}: {len(over)} طالبة درجتها أعلى من الدرجة "
                                 f"الكلية ({total:g})، مثال: {over.iloc[0]['name']} "
                                 f"= {over.iloc[0]['score']:g}."), 400

    results, used = match_students(pre, post)

    # المهارات تُقرأ من الورقتين نفسيهما، وتُقارَن لمن أدّت الاختبارين فقط
    by_sheet = dict(sheets)
    pre_mx = skill_matrix(by_sheet[sheet_pre])
    post_mx = skill_matrix(by_sheet[sheet_post])
    row_of = {}
    for mx, side in ((pre_mx, "pre"), (post_mx, "post")):
        if mx is not None:
            for i, row in enumerate(mx["rows"]):
                row_of.setdefault(side, {})[name_key(row["name"])] = i

    same_total = abs(total_pre - total_post) < 1e-9
    students, review, missing_post, linked = [], [], [], []
    for item in results:
        student, idx = item["student"], item["match"]
        if idx is None:
            missing_post.append({"name": student["name"], "class": student["class"],
                                 "score": round(float(student["score"]), 2)})
            continue
        pre_score = float(student["score"])
        post_score = float(post.at[idx, "score"])
        pre_pct = round(pre_score / total_pre * 100, 2)
        post_pct = round(post_score / total_post * 100, 2)
        gain = round(post_pct - pre_pct, 2)
        level_pre = level_of(pre_pct, thresholds)
        level_post = level_of(post_pct, thresholds)
        # الفارق بين رتبتي التقدير: موجب يعني ارتفاع التقدير
        level_up = LEVEL_NAMES.index(level_pre) - LEVEL_NAMES.index(level_post)
        students.append({
            "name": student["name"],
            "class": student["class"] or post.at[idx, "class"],
            "pre_score": round(pre_score, 2),
            "post_score": round(post_score, 2),
            "pre_pct": pre_pct,
            "post_pct": post_pct,
            # فرق الدرجات الخام لا معنى له حين تختلف الدرجة الكلية بين الاختبارين
            "gain_score": round(post_score - pre_score, 2) if same_total else None,
            "gain": gain,
            # نسبة التحسن منسوبة إلى مستواها السابق، وتسقط حين يكون القبلي صفرًا
            "gain_rel": round(gain / pre_pct * 100, 1) if pre_pct > 0 else None,
            "level_pre": level_pre,
            "level_post": level_post,
            "level_up": level_up,
            "status": "تحسنت" if gain > 0 else ("تراجعت" if gain < 0 else "ثبتت"),
        })
        if item["how"] in ("tokens", "fuzzy"):
            review.append({"name": short_name(student["name"]),
                           "class": clean_person(student["class"]),
                           "matched": short_name(post.at[idx, "name"]),
                           "how": "ترتيب الكلمات مختلف" if item["how"] == "tokens"
                                  else "تشابه تقريبي في الكتابة"})
        # ربط الطالبة بصفّها في مصفوفتي المهارات لحساب مكاسبها لكل مهارة
        if pre_mx is not None and post_mx is not None:
            ri = row_of.get("pre", {}).get(name_key(student["name"]))
            rj = row_of.get("post", {}).get(name_key(post.at[idx, "name"]))
            if ri is not None and rj is not None:
                linked.append((student["name"], ri, rj))

    missing_pre = [{"name": post.at[i, "name"], "class": post.at[i, "class"],
                    "score": round(float(post.at[i, "score"]), 2)}
                   for i in post.index if i not in used]

    # كشف الطالبات اختياري: من لم تؤدِّ أيًّا من الاختبارين
    sat = pd.concat([pre[["name", "class"]], post[["name", "class"]]]).reset_index(drop=True)
    absent, roster_review, roster_error = roster_absent(request.files.get("roster"), sat)

    if not students:
        return jsonify(error="لم تتطابق أي طالبة بين الورقتين. تأكدي من اختيار الورقتين "
                             "الصحيحتين ومن تقارب كتابة الأسماء."), 400

    students.sort(key=lambda s: (-s["gain"], s["name"]))

    def summarize(rows):
        n = len(rows)
        if not n:
            return None
        gains = [r["gain"] for r in rows]
        return {
            "count": n,
            "improved": sum(1 for g in gains if g > 0),
            "same": sum(1 for g in gains if g == 0),
            "declined": sum(1 for g in gains if g < 0),
            "level_up": sum(1 for r in rows if r["level_up"] > 0),
            "avg_pre": round(sum(r["pre_pct"] for r in rows) / n, 2),
            "avg_post": round(sum(r["post_pct"] for r in rows) / n, 2),
            "avg_gain": round(sum(gains) / n, 2),
            "best": round(max(gains), 2),
            "worst": round(min(gains), 2),
            "levels_pre": {name: sum(1 for r in rows if r["level_pre"] == name)
                           for name in LEVEL_NAMES},
            "levels_post": {name: sum(1 for r in rows if r["level_post"] == name)
                            for name in LEVEL_NAMES},
        }

    classes = sorted({s["class"] for s in students if s["class"]})
    class_stats = {c: summarize([s for s in students if s["class"] == c]) for c in classes}

    # أثر التحسن على مستوى المهارة
    skills, skills_unmatched, skills_note = [], [], ""
    if pre_mx is None or post_mx is None:
        skills_note = ("تحليل المهارات يحتاج عمودًا لكل سؤال في كلا الملفين "
                       "(تصدير Forms أو ورقة بعمود لكل سؤال)؛ هذان الملفان يحملان "
                       "الدرجة الكلية فقط، فاقتُصر على مقارنة الدرجات.")
    elif not linked:
        skills_note = "لم تُربَط أي طالبة بين مصفوفتي الأسئلة، فتعذّر تحليل المهارات."
    else:
        skills, gains, skills_unmatched = compare_skills(pre_mx, post_mx, linked, mastery)
        # لكل طالبة: أكثر مهارة تحسّنت، وأضعف مهارة ما زالت دون حد الإتقان
        for st in students:
            rows = gains.get(st["name"]) or []
            if not rows:
                continue
            best = max(rows, key=lambda r: r["gain"])
            st["best_skill"] = best["label"] if best["gain"] > 0 else ""
            weak = [r for r in rows if r["post"] < mastery]
            st["weak_skill"] = min(weak, key=lambda r: r["post"])["label"] if weak else ""

    # توزيع الطالبات حسب مقدار التحسن بالنقاط المئوية
    buckets = [("تراجَعن", lambda g: g < -3), ("ثبتن", lambda g: -3 <= g <= 3),
               ("تحسّن طفيف", lambda g: 3 < g <= 10), ("تحسّن واضح", lambda g: 10 < g <= 25),
               ("قفزة كبيرة", lambda g: g > 25)]
    distribution = [{"label": name, "count": sum(1 for st in students if test(st["gain"]))}
                    for name, test in buckets]

    return jsonify({
        "label_pre": label_pre,
        "label_post": label_post,
        "mastery": mastery,
        "skills": skills,
        "skills_unmatched": skills_unmatched,
        "skills_note": skills_note,
        "distribution": distribution,
        "sheet_pre": sheet_pre,
        "sheet_post": sheet_post,
        "sheets": names,
        "total_pre": total_pre,
        "total_post": total_post,
        "same_total": same_total,
        "thresholds": thresholds,
        "levels": LEVEL_NAMES,
        "classes": classes,
        "students": students,
        "overall": summarize(students),
        "class_stats": class_stats,
        "top": students[:10],
        "review": review,
        "missing_post": missing_post,
        "missing_pre": missing_pre,
        "absent": absent,
        "roster_review": roster_review,
        "roster_error": roster_error,
        "detection": [n for n in (note_pre, note_post) if n],
    })


@app.route("/progress_export", methods=["POST"])
def progress_export():
    """
    تصدير تحليل الأثر إلى ملف Excel: أثر المهارات، كل الطالبات، متابعة فردية،
    ملخص الفصول، وغير المطابقات.
    """
    payload = request.get_json(silent=True) or {}
    students = payload.get("students") or []
    if not students:
        return jsonify(error="لا توجد بيانات للتصدير."), 400
    same_total = payload.get("same_total")
    label_pre = payload.get("label_pre") or "القبلي"
    label_post = payload.get("label_post") or "البعدي"

    wb = Workbook()
    ws = wb.active
    ws.title = "التحسن"
    headers = ["م", "اسم الطالبة", "الفصل", f"درجة {label_pre}", f"نسبة {label_pre} ٪",
               f"درجة {label_post}", f"نسبة {label_post} ٪"]
    if same_total:
        headers.append("فرق الدرجات")
    headers += ["مقدار التحسن (نقطة مئوية)", "نسبة التحسن ٪",
                f"تقدير {label_pre}", f"تقدير {label_post}", "الحالة"]
    rows = []
    for i, s in enumerate(students, 1):
        row = [i, s["name"], s["class"], s["pre_score"], s["pre_pct"],
               s["post_score"], s["post_pct"]]
        if same_total:
            row.append(s.get("gain_score"))
        row += [s["gain"], s.get("gain_rel"), s["level_pre"], s["level_post"], s["status"]]
        if payload.get("skills"):
            row += [s.get("best_skill", ""), s.get("weak_skill", "")]
        rows.append(row)
    if payload.get("skills"):
        headers += ["أكثر مهارة تحسّنت", "ما زالت تحتاج"]
    style_sheet(ws, headers, rows)

    # ورقة أثر المهارات تتصدّر الملف لأنها جوهر التقرير
    skills = payload.get("skills") or []
    if skills:
        ws_sk = wb.create_sheet("أثر المهارات", 0)
        style_sheet(ws_sk,
                    ["م", "المهارة", "المؤشر", f"{label_pre} ٪", f"{label_post} ٪",
                     "الفرق (نقطة مئوية)", "حجم الأثر", "أتقنّها", "عدد الطالبات", "الحكم"],
                    [[i, k["label"], k.get("indicator") or k["label"], k["pre_pct"],
                      k["post_pct"], k["diff"], k.get("effect"), k["mastered"],
                      k["count"], k["verdict"]] for i, k in enumerate(skills, 1)])

        unmatched = payload.get("skills_unmatched") or []
        if unmatched:
            style_sheet(wb.create_sheet("مهارات لم تُطابَق"),
                        ["الاختبار", "المهارة", "نص السؤال"],
                        [[label_pre if u["side"] == "pre" else label_post,
                          u["label"], u["text"]] for u in unmatched])

    # متابعة فردية: من ثبتن أو تراجَعن، وهنّ المقصودات بخطة المعالجة
    held = [s for s in students if s["gain"] <= 3]
    if held:
        style_sheet(wb.create_sheet("متابعة فردية"),
                    ["م", "اسم الطالبة", "الفصل", f"نسبة {label_pre} ٪",
                     f"نسبة {label_post} ٪", "مقدار التحسن", "ما زالت تحتاج", "الحالة"],
                    [[i, s["name"], s["class"], s["pre_pct"], s["post_pct"], s["gain"],
                      s.get("weak_skill", ""), s["status"]] for i, s in enumerate(held, 1)])

    stats = payload.get("class_stats") or {}
    if stats:
        ws2 = wb.create_sheet("ملخص الفصول")
        srows = [[c, v["count"], v["improved"], v["same"], v["declined"], v["level_up"],
                  v["avg_pre"], v["avg_post"], v["avg_gain"]]
                 for c, v in stats.items() if v]
        overall = payload.get("overall")
        if overall:
            srows.append(["الصف كامل", overall["count"], overall["improved"], overall["same"],
                          overall["declined"], overall["level_up"], overall["avg_pre"],
                          overall["avg_post"], overall["avg_gain"]])
        style_sheet(ws2, ["الفصل", "عدد الطالبات", "تحسّن", "ثبات", "تراجع", "ارتفع تقديرها",
                          "متوسط القبلي ٪", "متوسط البعدي ٪", "متوسط التحسن"], srows)

    for key, title, label in (("missing_post", "لم تؤدِ البعدي", "درجة القبلي"),
                              ("missing_pre", "لم تؤدِ القبلي", "درجة البعدي")):
        items = payload.get(key) or []
        if items:
            ws3 = wb.create_sheet(title)
            style_sheet(ws3, ["اسم الطالبة", "الفصل", label],
                        [[r["name"], r["class"], r["score"]] for r in items])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="تحليل_التحسن.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/export", methods=["POST"])
def export():
    """تصدير النتائج إلى ملف Excel: ترتيب الصف، شيت لكل فصل، الإحصائيات، الأوائل، والطلاب الذين يحتاجون متابعة."""
    payload = request.get_json(silent=True) or {}
    students = payload.get("students", [])
    classes = payload.get("classes", [])
    class_stats = payload.get("class_stats", {})
    grade_stats = payload.get("grade_stats", {})
    total = payload.get("total", "")
    if not students:
        return jsonify(error="لا توجد نتائج للتصدير."), 400

    wb = Workbook()
    ws = wb.active
    ws.title = "ترتيب الصف"
    style_sheet(ws,
                ["م", "اسم الطالب", "الفصل", "الدرجة", f"النسبة % (من {total})", "التقدير"],
                [[s["rank_grade"], s["name"], s["class"], s["score"], s["pct"], s["level"]] for s in students])

    for c in classes:
        ws = wb.create_sheet(SHEET_TITLE_INVALID.sub("-", f"فصل {c}")[:31])
        rows = sorted((s for s in students if s["class"] == c), key=lambda s: s["rank_class"])
        style_sheet(ws,
                    ["م", "اسم الطالب", "الدرجة", "النسبة %", "التقدير", "الترتيب على الصف"],
                    [[s["rank_class"], s["name"], s["score"], s["pct"], s["level"], s["rank_grade"]] for s in rows])

    ws = wb.create_sheet("الإحصائيات")
    headers = ["المجموعة", "عدد الطلاب", "أعلى درجة", "أقل درجة", "متوسط الدرجات", "نسبة التحصيل %",
               "مجموع الدرجات", "نسبة الاجتياز %"] + LEVEL_NAMES
    rows = []
    groups = [(f"فصل {c}", class_stats.get(c, {})) for c in classes] + [("الصف كامل", grade_stats)]
    for label, st in groups:
        rows.append([label, st.get("count"), st.get("score_max"), st.get("score_min"), st.get("score_avg"),
                     st.get("attainment"), st.get("score_sum"), st.get("pass_rate")]
                    + [st.get("levels", {}).get(l, 0) for l in LEVEL_NAMES])
    style_sheet(ws, headers, rows)

    top10 = payload.get("top10", [])
    style_sheet(wb.create_sheet("الأوائل"),
                ["م", "اسم الطالب", "الفصل", "الدرجة", "النسبة %"],
                [[s["rank_grade"], s["name"], s["class"], s["score"], s["pct"]] for s in top10])

    support = payload.get("needs_support", [])
    threshold = payload.get("support_threshold", "")
    style_sheet(wb.create_sheet("يحتاجون متابعة"),
                ["اسم الطالب", "الفصل", "الدرجة", f"النسبة % (أقل من {threshold})", "التقدير"],
                [[s["name"], s["class"], s["score"], s["pct"], s["level"]] for s in support])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="نتائج_التحليل.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/template")
def template():
    """نموذج Excel جاهز: شيت لكل فصل، واسم الشيت هو اسم الفصل."""
    wb = Workbook()
    wb.remove(wb.active)
    for cls, rows in (("6-أ", [["نورة محمد", 45], ["سارة فهد", 42]]),
                      ("6-ب", [["ريم خالد", 38], ["هند عمر", 30]]),
                      ("6-ج", [["لمى ناصر", 47], ["جود علي", 29]])):
        style_sheet(wb.create_sheet(cls), ["اسم الطالب", "الدرجة"], rows)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="نموذج_الدرجات.xlsx")


if __name__ == "__main__":
    # للتطوير المحلي فقط؛ على الخادم يشغّل gunicorn التطبيق. وضع التنقيح يُفعَّل
    # بمتغير بيئة صريح لأنه يفتح مصحح Werkzeug الذي ينفّذ كودًا عن بعد.
    app.run(host="127.0.0.1",
            port=int(os.environ.get("PORT", 5000)),
            debug=os.environ.get("FLASK_DEBUG") == "1")
