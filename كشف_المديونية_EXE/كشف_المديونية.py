# -*- coding: utf-8 -*-
"""
برنامج فصل مديونية الزبائن + تسديدات وخصومات القوائم من ملفات PDF
------------------------------------------------------------------
- يقرأ ملف المديونية بنفس القالب (رقم السند، النوع، العميل، التاريخ، ...).
- يقرأ ملفات PDF (أو Excel) للتسديدات والخصومات ويطابقها مع رقم القائمة (رقم السند).
- يحفظ كل التسديدات في سجل دائم (سجل_التسديدات.xlsx) حتى لا تضيع ولا تتكرر.
- ينشئ ملف Excel لكل زبون + ملف ملخص لجميع الزبائن.

التحديث: ضع ملف المديونية الجديد (نفس القالب) وشغّل البرنامج مرة أخرى.
التسديدات التي تاريخها قبل أو يساوي تاريخ الكشف تُعرض كسجل فقط ولا تُخصم مرة ثانية
(لأنها تكون محسوبة أصلاً في عمود "المسدد" في الكشف الجديد).

التشغيل:
    python كشف_المديونية.py                      ← واجهة رسومية
    python كشف_المديونية.py مديونية.xlsx a.pdf b.pdf -o مجلد_الإخراج
"""
import os
import re
import sys
import json
import hashlib
import shutil
import datetime as dt
from collections import defaultdict, OrderedDict

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# عند التحويل إلى EXE يكون مكان الملف التنفيذي هو مجلد البرنامج (وليس مجلد الاستخراج المؤقت)
APP_DIR = (os.path.dirname(sys.executable) if getattr(sys, "frozen", False)
           else os.path.dirname(os.path.abspath(__file__)))
CONFIG_PATH = os.path.join(APP_DIR, "إعدادات.json")

# ------------------------------------------------------------------ إعدادات
DEFAULT_CONFIG = {
    # كلمات تُستخدم للتعرف على أعمدة جدول التسديد داخل PDF (يمكن الإضافة عليها)
    "pdf_columns": {
        "invoice":  ["رقم السند", "رقم القائمة", "رقم القائمه", "القائمة", "القائمه",
                     "رقم الفاتورة", "رقم الفاتوره", "الفاتورة", "فاتورة", "سند", "invoice"],
        "paid":     ["المبلغ المسدد", "المسدد", "مبلغ التسديد", "التسديد", "تسديد",
                     "الواصل", "واصل", "المقبوض", "مقبوض", "دفعة", "الدفعة", "المبلغ", "paid", "amount"],
        "discount": ["الخصم", "خصم", "مبلغ الخصم", "discount"],
        "date":     ["تاريخ التسديد", "التاريخ", "تاريخ", "date"],
        "receipt":  ["رقم الوصل", "رقم الوصل", "الوصل", "وصل", "رقم الإيصال", "ايصال", "receipt"],
        "customer": ["العميل", "الزبون", "اسم العميل", "اسم الزبون", "customer"],
        "note":     ["البيان", "ملاحظات", "الملاحظات", "note"],
    },
    # أقل مبلغ يعتبر مبلغاً (لتمييز المبالغ عن أرقام القوائم في القراءة النصية)
    "min_amount": 1000,
}


def load_config():
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                cfg = json.load(f)
            merged = json.loads(json.dumps(DEFAULT_CONFIG))
            merged.update({k: v for k, v in cfg.items() if k != "pdf_columns"})
            for k, v in cfg.get("pdf_columns", {}).items():
                merged["pdf_columns"][k] = v
            return merged
        except Exception:
            pass
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(DEFAULT_CONFIG, f, ensure_ascii=False, indent=2)
    return DEFAULT_CONFIG


# ------------------------------------------------------------------ أدوات نصية
AR_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def norm(s):
    """توحيد النص العربي/الكردي للمقارنة."""
    if s is None:
        return ""
    s = str(s).translate(AR_DIGITS)
    s = s.replace("ـ", "")
    s = re.sub("[إأآٱ]", "ا", s)
    s = s.replace("ة", "ه").replace("ى", "ي").replace("ي", "ي").replace("ی", "ي")
    s = s.replace("ک", "ك").replace("ە", "ه").replace("ۆ", "و").replace("ێ", "ي")
    s = re.sub(r"[ً-ْ]", "", s)  # التشكيل
    s = re.sub(r"\s+", " ", s).strip().lower()
    return s


def to_number(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).translate(AR_DIGITS).replace("٬", ",").replace("٫", ".")
    s = s.replace(",", "").replace(" ", "").replace("\n", "")
    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    m = re.search(r"-?\d+(\.\d+)?", s)
    if not m:
        return None
    n = float(m.group(0))
    return -n if neg else n


def to_date(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).translate(AR_DIGITS).strip()
    for pat, order in [(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", "ymd"),
                       (r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", "dmy")]:
        m = re.search(pat, s)
        if m:
            a, b, c = map(int, m.groups())
            try:
                return dt.date(a, b, c) if order == "ymd" else dt.date(c, b, a)
            except ValueError:
                try:  # ربما الشهر أولاً
                    return dt.date(c, a, b)
                except ValueError:
                    return None
    return None


def safe_filename(name):
    name = re.sub(r'[\\/:*?"<>|\n\r\t]', "-", str(name)).strip(" .")
    return name[:120] or "بدون_اسم"


# ------------------------------------------------------------------ قراءة ملف المديونية
TEMPLATE_HEADERS = OrderedDict([
    ("invoice", ["رقم السند"]),
    ("type", ["النوع"]),
    ("customer", ["العميل", "الزبون"]),
    ("date", ["التاريخ"]),
    ("due", ["تاريخ الإستحقاق", "تاريخ الاستحقاق"]),
    ("days", ["عدد الأيام المتبقية", "عدد الايام المتبقية"]),
    ("value", ["القيمة"]),
    ("returns", ["مرتجع", "المرتجع"]),
    ("paid", ["المسدد"]),
    ("remaining", ["الباقي"]),
    ("note", ["البيان"]),
])


def read_debts(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    header_row, colmap = None, {}
    for r in range(1, min(ws.max_row, 15) + 1):
        vals = [norm(c.value) for c in ws[r]]
        found = {}
        for key, names in TEMPLATE_HEADERS.items():
            for i, v in enumerate(vals):
                if v and any(norm(n) == v for n in names):
                    found[key] = i
                    break
        if "invoice" in found and "customer" in found:
            header_row, colmap = r, found
            break
    if header_row is None:
        raise ValueError("لم يتم العثور على صف العناوين (رقم السند / العميل) في ملف المديونية.")

    title = str(ws.cell(1, 1).value or "")
    report_date = to_date(title) or to_date(os.path.basename(path)) or dt.date.today()

    rows = []
    for r in ws.iter_rows(min_row=header_row + 1, values_only=True):
        g = lambda k: r[colmap[k]] if k in colmap and colmap[k] < len(r) else None
        if g("customer") in (None, "") and g("invoice") in (None, ""):
            continue
        rows.append({
            "invoice": g("invoice"),
            "type": g("type"),
            "customer": str(g("customer") or "").strip(),
            "date": to_date(g("date")),
            "due": to_date(g("due")),
            "days": to_number(g("days")),
            "value": to_number(g("value")) or 0,
            "returns": to_number(g("returns")) or 0,
            "paid": to_number(g("paid")) or 0,
            "remaining": to_number(g("remaining")) or 0,
            "note": g("note"),
        })
    return title.strip(), report_date, rows


# ------------------------------------------------------------------ قراءة PDF
def _match_header(cell, cfg):
    c = norm(cell)
    if not c:
        return None
    c_rev = c[::-1]
    best, best_len = None, 0
    for key, words in cfg["pdf_columns"].items():
        for w in words:
            nw = norm(w)
            if nw and (nw in c or nw in c_rev) and len(nw) > best_len:
                best, best_len = key, len(nw)
    return best


def _rows_from_table(table, cfg, src, page_no):
    """يبحث عن صف العناوين داخل الجدول ثم يقرأ الصفوف."""
    out = []
    colmap, start = None, None
    for i, row in enumerate(table[:6]):
        m = {}
        for j, cell in enumerate(row):
            k = _match_header(cell, cfg)
            if k and k not in m:
                m[k] = j
        if "invoice" in m and ("paid" in m or "discount" in m):
            colmap, start = m, i + 1
            break
    if not colmap:
        return out
    for k, row in enumerate(table[start:]):
        g = lambda key: row[colmap[key]] if key in colmap and colmap[key] < len(row) else None
        inv = to_number(g("invoice"))
        paid = to_number(g("paid")) or 0
        disc = to_number(g("discount")) or 0
        if inv is None and not g("customer"):
            continue
        if paid == 0 and disc == 0:
            continue
        out.append({
            "invoice": int(inv) if inv is not None else None,
            "customer": (g("customer") or "").strip() if g("customer") else "",
            "date": to_date(g("date")),
            "receipt": str(g("receipt") or "").strip(),
            "paid": paid, "discount": disc,
            "note": (g("note") or "") if g("note") else "",
            "source": f"{os.path.basename(src)} ص{page_no}",
            "row_key": f"{os.path.basename(src)}|{page_no}|{start + k}",
            "method": "جدول",
        })
    return out


def _rows_from_text(text, cfg, src, page_no, known_invoices):
    """قراءة احتياطية: كل سطر فيه رقم قائمة معروف + مبلغ."""
    out = []
    for ln_no, line in enumerate(text.splitlines()):
        nline = norm(line)
        nums = [n for n in re.findall(r"\d[\d,]*\.?\d*", nline)]
        vals = [to_number(n) for n in nums]
        inv = None
        for v in vals:
            if v is not None and v == int(v) and int(v) in known_invoices and v < cfg["min_amount"] * 100:
                inv = int(v)
                break
        if inv is None:
            continue
        dte = to_date(nline)
        amounts = [v for v in vals if v is not None and v >= cfg["min_amount"] and v != inv]
        if dte:  # إزالة أرقام التاريخ
            amounts = [a for a in amounts if a not in (dte.year,)]
        if not amounts:
            continue
        has_disc = "خصم" in nline or "خصم"[::-1] in nline
        paid, disc = amounts[0], 0
        if has_disc and len(amounts) >= 2:
            disc = amounts[-1]
        elif has_disc and len(amounts) == 1 and not any(w in nline for w in ["تسديد", "واصل", "مسدد"]):
            paid, disc = 0, amounts[0]
        out.append({
            "invoice": inv, "customer": "", "date": dte, "receipt": "",
            "paid": paid, "discount": disc, "note": "قراءة نصية - تحتاج مراجعة",
            "source": f"{os.path.basename(src)} ص{page_no}",
            "row_key": f"{os.path.basename(src)}|{page_no}|t{ln_no}",
            "method": "نص",
        })
    return out


def read_payments_pdf(path, cfg, known_invoices):
    import pdfplumber
    rows = []
    with pdfplumber.open(path) as pdf:
        for p_no, page in enumerate(pdf.pages, 1):
            page_rows = []
            for table in page.extract_tables() or []:
                page_rows += _rows_from_table(table, cfg, path, p_no)
            if not page_rows:
                page_rows = _rows_from_text(page.extract_text() or "", cfg, path, p_no, known_invoices)
            rows += page_rows
    return rows


def read_payments_xlsx(path, cfg):
    wb = openpyxl.load_workbook(path, data_only=True)
    rows = []
    for ws in wb.worksheets:
        table = [[c for c in r] for r in ws.iter_rows(values_only=True)]
        for i in range(len(table)):
            table[i] = ["" if c is None else c for c in table[i]]
        for r in _rows_from_table(table, cfg, path, ws.title):
            r["source"] = f"{os.path.basename(path)} / {ws.title}"
            rows.append(r)
    return rows


def read_payment_file(path, cfg, known_invoices):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        return read_payments_pdf(path, cfg, known_invoices)
    if ext in (".xlsx", ".xlsm"):
        return read_payments_xlsx(path, cfg)
    raise ValueError(f"نوع ملف غير مدعوم: {path}")


# ------------------------------------------------------------------ السجل الدائم
LEDGER_HEADERS = ["المعرف", "تاريخ الإدخال", "التاريخ", "رقم القائمة", "العميل",
                  "رقم الوصل", "المبلغ المسدد", "الخصم", "البيان", "المصدر", "طريقة القراءة"]


def payment_id(p):
    if p.get("receipt"):
        base = f"{p['invoice']}|{p['date']}|{p['paid']}|{p['discount']}|{p['receipt']}"
    else:
        base = f"{p['invoice']}|{p['date']}|{p['paid']}|{p['discount']}|{p['row_key']}"
    return hashlib.md5(base.encode("utf-8")).hexdigest()[:12]


def load_ledger(path):
    items = []
    if not os.path.exists(path):
        return items
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r or not r[0]:
            continue
        items.append({
            "id": r[0], "imported": to_date(r[1]), "date": to_date(r[2]),
            "invoice": int(r[3]) if to_number(r[3]) is not None else None,
            "customer": r[4] or "", "receipt": r[5] or "",
            "paid": to_number(r[6]) or 0, "discount": to_number(r[7]) or 0,
            "note": r[8] or "", "source": r[9] or "", "method": r[10] or "",
        })
    return items


def save_ledger(path, items):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "سجل التسديدات"
    ws.sheet_view.rightToLeft = True
    ws.append(LEDGER_HEADERS)
    for p in items:
        ws.append([p["id"], p["imported"], p["date"], p["invoice"], p["customer"], p["receipt"],
                   p["paid"], p["discount"], p["note"], p["source"], p["method"]])
    _style_header(ws, 1, len(LEDGER_HEADERS))
    for row in ws.iter_rows(min_row=2):
        row[1].number_format = row[2].number_format = "yyyy-mm-dd"
        row[6].number_format = row[7].number_format = "#,##0;(#,##0);-"
    _autowidth(ws)
    wb.save(path)


# ------------------------------------------------------------------ تنسيق
FONT = "Arial"
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF7")
NUM = "#,##0;(#,##0);-"


def _style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row, c)
        cell.font = Font(name=FONT, bold=True, color="FFFFFF")
        cell.fill = HEAD_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def _style_body(ws, r1, r2, ncols):
    for r in range(r1, r2 + 1):
        for c in range(1, ncols + 1):
            cell = ws.cell(r, c)
            cell.font = Font(name=FONT)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")


def _autowidth(ws, minw=10, maxw=45):
    widths = defaultdict(int)
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None and not str(c.value).startswith("="):
                widths[c.column] = max(widths[c.column], len(str(c.value)))
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = max(minw, min(maxw, w + 3))


# ------------------------------------------------------------------ ملف الزبون
INV_HEADERS = ["رقم السند", "النوع", "التاريخ", "تاريخ الإستحقاق", "عدد الأيام المتبقية",
               "القيمة", "مرتجع", "المسدد (حسب الكشف)", "الباقي (حسب الكشف)",
               "تسديد جديد", "خصم جديد", "الباقي بعد التسديد والخصم", "الحالة", "البيان"]
PAY_HEADERS = ["التاريخ", "رقم القائمة", "رقم الوصل", "المبلغ المسدد", "الخصم",
               "نسبة الخصم من القائمة", "يُحتسب؟", "البيان", "المصدر"]
PAY_SHEET = "تفاصيل التسديد"


def write_customer_file(path, customer, title, report_date, invoices, payments):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "كشف الحساب"
    ws.sheet_view.rightToLeft = True
    nc = len(INV_HEADERS)

    ws.cell(1, 1, f"كشف حساب الزبون: {customer}").font = Font(name=FONT, bold=True, size=14)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=nc)
    ws.cell(2, 1, f"المصدر: {title}  |  تاريخ الكشف: {report_date:%Y-%m-%d}  |  "
                  f"تاريخ الإنشاء: {dt.date.today():%Y-%m-%d}").font = Font(name=FONT, italic=True, color="595959")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=nc)
    ws.cell(1, 1).alignment = ws.cell(2, 1).alignment = Alignment(horizontal="center")

    hr = 4
    for i, h in enumerate(INV_HEADERS, 1):
        ws.cell(hr, i, h)
    _style_header(ws, hr, nc)

    # ورقة التسديد أولاً (الصفوف) لأن الصيغ تعتمد عليها
    ps = wb.create_sheet(PAY_SHEET)
    ps.sheet_view.rightToLeft = True
    for i, h in enumerate(PAY_HEADERS, 1):
        ps.cell(1, i, h)
    _style_header(ps, 1, len(PAY_HEADERS))
    payments = sorted(payments, key=lambda p: (p["date"] or dt.date.min, str(p["invoice"])))
    for k, p in enumerate(payments, 2):
        counted = "نعم" if p["counted"] else "لا - ضمن الكشف"
        vals = [p["date"], p["invoice"], p["receipt"], p["paid"], p["discount"], None,
                counted, p["note"], p["source"]]
        for i, v in enumerate(vals, 1):
            ps.cell(k, i, v)
        # نسبة الخصم من قيمة القائمة
        ps.cell(k, 6, f"=IFERROR(E{k}/INDEX('كشف الحساب'!$F:$F,MATCH(B{k},'كشف الحساب'!$A:$A,0)),\"\")")
        ps.cell(k, 1).number_format = "yyyy-mm-dd"
        ps.cell(k, 4).number_format = ps.cell(k, 5).number_format = NUM
        ps.cell(k, 6).number_format = "0.0%"
    last_p = max(len(payments) + 1, 2)
    if payments:
        _style_body(ps, 2, last_p, len(PAY_HEADERS))
    tp = last_p + 1
    ps.cell(tp, 1, "المجموع")
    ps.cell(tp, 4, f"=SUM(D2:D{last_p})")
    ps.cell(tp, 5, f"=SUM(E2:E{last_p})")
    for c in range(1, len(PAY_HEADERS) + 1):
        ps.cell(tp, c).font = Font(name=FONT, bold=True)
        ps.cell(tp, c).fill = TOTAL_FILL
        ps.cell(tp, c).border = BORDER
    ps.cell(tp, 4).number_format = ps.cell(tp, 5).number_format = NUM
    ps.cell(tp + 2, 1, "ملاحظة: التسديدات التي تاريخها قبل أو يساوي تاريخ الكشف تظهر هنا للسجل فقط "
                       "(يُحتسب؟ = لا) لأنها موجودة أصلاً في عمود المسدد بالكشف.").font = Font(name=FONT, italic=True, color="7F7F7F")
    _autowidth(ps)
    rng = lambda col: f"'{PAY_SHEET}'!${col}$2:${col}${last_p}"

    r = hr + 1
    for inv in invoices:
        vals = [inv["invoice"], inv["type"], inv["date"], inv["due"], inv["days"],
                inv["value"], inv["returns"], inv["paid"], inv["remaining"]]
        for i, v in enumerate(vals, 1):
            ws.cell(r, i, v)
        ws.cell(r, 10, f'=SUMIFS({rng("D")},{rng("B")},A{r},{rng("G")},"نعم")')
        ws.cell(r, 11, f'=SUMIFS({rng("E")},{rng("B")},A{r},{rng("G")},"نعم")')
        ws.cell(r, 12, f"=I{r}-J{r}-K{r}")
        ws.cell(r, 13, f'=IF(L{r}<=0,"مصفاة",IF(H{r}+J{r}+K{r}>0,"مسددة جزئياً","غير مسددة"))')
        ws.cell(r, 14, inv["note"])
        r += 1
    last = r - 1
    _style_body(ws, hr + 1, last, nc)
    for rr in range(hr + 1, last + 1):
        ws.cell(rr, 3).number_format = ws.cell(rr, 4).number_format = "yyyy-mm-dd"
        for c in range(6, 13):
            ws.cell(rr, c).number_format = NUM
        ws.cell(rr, 5).number_format = "0;[Red]-0"

    t = last + 1
    ws.cell(t, 1, "المجموع")
    for c in range(6, 13):
        L = get_column_letter(c)
        ws.cell(t, c, f"=SUM({L}{hr + 1}:{L}{last})")
        ws.cell(t, c).number_format = NUM
    for c in range(1, nc + 1):
        ws.cell(t, c).font = Font(name=FONT, bold=True)
        ws.cell(t, c).fill = TOTAL_FILL
        ws.cell(t, c).border = BORDER

    # تسديدات بدون رقم قائمة (على الحساب)
    s = t + 2
    ws.cell(s, 1, "تسديدات على الحساب (بدون رقم قائمة)").font = Font(name=FONT, bold=True)
    ws.cell(s, 12, f'=SUMIFS({rng("D")},{rng("B")},"",{rng("G")},"نعم")+SUMIFS({rng("E")},{rng("B")},"",{rng("G")},"نعم")')
    ws.cell(s + 1, 1, "صافي مديونية الزبون").font = Font(name=FONT, bold=True, size=12)
    ws.cell(s + 1, 12, f"=L{t}-L{s}")
    ws.cell(s + 1, 12).font = Font(name=FONT, bold=True, size=12, color="C00000")
    ws.cell(s, 12).number_format = ws.cell(s + 1, 12).number_format = NUM
    ws.cell(s + 2, 1, "عدد القوائم المصفاة").font = Font(name=FONT, bold=True)
    ws.cell(s + 2, 12, f'=COUNTIF(M{hr + 1}:M{last},"مصفاة")')

    _autowidth(ws)
    ws.column_dimensions["B"].width = 24
    ws.freeze_panes = ws.cell(hr + 1, 1)
    wb.save(path)
    return last, t


# ------------------------------------------------------------------ ملف الملخص
def write_summary(path, title, report_date, customers, files, unmatched, new_count):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ملخص الزبائن"
    ws.sheet_view.rightToLeft = True
    heads = ["#", "العميل", "عدد القوائم", "القيمة", "مرتجع", "المسدد (حسب الكشف)",
             "الباقي (حسب الكشف)", "تسديد جديد", "خصم جديد", "صافي المديونية", "أقدم استحقاق",
             "أكثر أيام تأخير", "ملف الزبون"]
    ws.cell(1, 1, f"ملخص {title}").font = Font(name=FONT, bold=True, size=14)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(heads))
    ws.cell(1, 1).alignment = Alignment(horizontal="center")
    for i, h in enumerate(heads, 1):
        ws.cell(3, i, h)
    _style_header(ws, 3, len(heads))

    r = 4
    for n, (cust, d) in enumerate(customers.items(), 1):
        inv = d["invoices"]
        overdue = [x["days"] for x in inv if x["days"] is not None]
        vals = [n, cust, len(inv), sum(x["value"] for x in inv), sum(x["returns"] for x in inv),
                sum(x["paid"] for x in inv), sum(x["remaining"] for x in inv),
                d["new_paid"], d["new_disc"], None,
                min((x["due"] for x in inv if x["due"]), default=None),
                -min(overdue) if overdue and min(overdue) < 0 else 0, None]
        for i, v in enumerate(vals, 1):
            ws.cell(r, i, v)
        ws.cell(r, 10, f"=G{r}-H{r}-I{r}")
        link = ws.cell(r, 13, "فتح")
        link.hyperlink = os.path.relpath(files[cust], os.path.dirname(path))
        link.font = Font(name=FONT, color="0563C1", underline="single")
        r += 1
    last = r - 1
    _style_body(ws, 4, last, len(heads))
    for rr in range(4, last + 1):
        for c in range(4, 11):
            ws.cell(rr, c).number_format = NUM
        ws.cell(rr, 11).number_format = "yyyy-mm-dd"
        ws.cell(rr, 13).font = Font(name=FONT, color="0563C1", underline="single")
    t = last + 1
    ws.cell(t, 2, "المجموع الكلي")
    ws.cell(t, 3, f"=SUM(C4:C{last})")
    for c in range(4, 11):
        L = get_column_letter(c)
        ws.cell(t, c, f"=SUM({L}4:{L}{last})")
        ws.cell(t, c).number_format = NUM
    for c in range(1, len(heads) + 1):
        ws.cell(t, c).font = Font(name=FONT, bold=True)
        ws.cell(t, c).fill = TOTAL_FILL
        ws.cell(t, c).border = BORDER
    ws.cell(t + 2, 2, f"تاريخ الكشف: {report_date:%Y-%m-%d} | تسديدات جديدة مُدخلة في هذا التشغيل: {new_count}"
            ).font = Font(name=FONT, italic=True, color="595959")
    _autowidth(ws)
    ws.column_dimensions["B"].width = 48
    ws.freeze_panes = "C4"

    # تسديدات غير مطابقة
    us = wb.create_sheet("تسديدات غير مطابقة")
    us.sheet_view.rightToLeft = True
    uh = ["التاريخ", "رقم القائمة", "العميل (من الملف)", "رقم الوصل", "المبلغ المسدد", "الخصم", "السبب", "المصدر"]
    for i, h in enumerate(uh, 1):
        us.cell(1, i, h)
    _style_header(us, 1, len(uh))
    for k, p in enumerate(unmatched, 2):
        for i, v in enumerate([p["date"], p["invoice"], p["customer"], p["receipt"],
                               p["paid"], p["discount"], p["reason"], p["source"]], 1):
            us.cell(k, i, v)
        us.cell(k, 1).number_format = "yyyy-mm-dd"
        us.cell(k, 5).number_format = us.cell(k, 6).number_format = NUM
    if unmatched:
        _style_body(us, 2, len(unmatched) + 1, len(uh))
    _autowidth(us)
    wb.save(path)


# ------------------------------------------------------------------ التشغيل الرئيسي
# ------------------------------------------------------------------ قاعدة بيانات Access
DB_FILE_NAME = "قاعدة_المديونية.accdb"
DEFAULT_DB = os.path.join(APP_DIR, DB_FILE_NAME)


def resource_path(name):
    """ملف مضمّن داخل EXE (أو بجانب السكربت عند التشغيل من بايثون)."""
    return os.path.join(getattr(sys, "_MEIPASS", APP_DIR), name)


def db_connect(path):
    """اتصال Access عبر ODBC (يتطلب تعريف Microsoft Access Database Engine)."""
    import pyodbc
    return pyodbc.connect(r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=%s;" % path,
                          autocommit=False)


DB_CONNECT = db_connect  # يمكن استبداله عند الاختبار


def ensure_db(path, log=print):
    """إذا لم توجد قاعدة البيانات تُنسخ من القالب المضمّن في البرنامج."""
    if os.path.exists(path):
        return
    tpl = resource_path(DB_FILE_NAME)
    if not os.path.exists(tpl):
        raise FileNotFoundError("ملف القالب غير موجود داخل البرنامج")
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    shutil.copyfile(tpl, path)
    log(f"تم إنشاء قاعدة البيانات من القالب: {path}")


def _one(cur, sql, *params):
    cur.execute(sql, *params)
    row = cur.fetchone()
    return row[0] if row else None


def _money(v):
    return round(float(to_number(v) or 0), 2)


def sync_db(conn, title, report_date, debts, ledger, log=print):
    """يحفظ الكشف والزبائن والقوائم والتسديدات في قاعدة Access (بدون تكرار)."""
    def D(v):  # تاريخ -> datetime (يقبله ODBC وكل المحركات)
        if isinstance(v, dt.date) and not isinstance(v, dt.datetime):
            return dt.datetime(v.year, v.month, v.day)
        return v

    cur = conn.cursor()
    today = D(dt.date.today())
    report_date = D(report_date)
    debts = [dict(d, date=D(d["date"]), due=D(d["due"])) for d in debts]
    ledger = [dict(p, date=D(p["date"]), imported=D(p["imported"])) for p in ledger]
    stats = {"زبائن": 0, "قوائم جديدة": 0, "قوائم محدثة": 0, "تسديدات جديدة": 0, "تسديدات مكررة": 0}

    # الزبائن
    cust_id = {}
    for name in sorted({d["customer"] for d in debts if d["customer"]}):
        cid = _one(cur, "SELECT [رقم الزبون] FROM [الزبائن] WHERE [اسم الزبون]=?", name)
        if cid is None:
            cur.execute("INSERT INTO [الزبائن] ([اسم الزبون]) VALUES (?)", name)
            cid = _one(cur, "SELECT [رقم الزبون] FROM [الزبائن] WHERE [اسم الزبون]=?", name)
            stats["زبائن"] += 1
        cust_id[name] = cid

    # الكشف
    sid = _one(cur, "SELECT [رقم الكشف] FROM [كشوف المديونية] WHERE [عنوان الكشف]=? AND [تاريخ الكشف]=?",
               title, report_date)
    if sid is None:
        cur.execute("INSERT INTO [كشوف المديونية] ([عنوان الكشف],[تاريخ الكشف],[تاريخ الاستيراد]) VALUES (?,?,?)",
                    title, report_date, today)
        sid = _one(cur, "SELECT [رقم الكشف] FROM [كشوف المديونية] WHERE [عنوان الكشف]=? AND [تاريخ الكشف]=?",
                   title, report_date)

    # القوائم (السندات): إضافة أو تحديث
    doc_nums = set()
    for d in debts:
        inv = to_number(d["invoice"])
        if inv is None:
            continue
        inv = int(inv)
        doc_nums.add(inv)
        vals = (sid, cust_id.get(d["customer"]), d["type"], d["date"], d["due"],
                _money(d["value"]), _money(d["returns"]), _money(d["paid"]), _money(d["remaining"]), d["note"])
        if _one(cur, "SELECT [رقم السند] FROM [القوائم] WHERE [رقم السند]=?", inv) is None:
            cur.execute("INSERT INTO [القوائم] ([رقم السند],[رقم الكشف],[رقم الزبون],[النوع],[التاريخ],"
                        "[تاريخ الاستحقاق],[القيمة],[المرتجع],[المسدد حسب الكشف],[الباقي حسب الكشف],[البيان])"
                        " VALUES (?,?,?,?,?,?,?,?,?,?,?)", inv, *vals)
            stats["قوائم جديدة"] += 1
        else:
            cur.execute("UPDATE [القوائم] SET [رقم الكشف]=?,[رقم الزبون]=?,[النوع]=?,[التاريخ]=?,"
                        "[تاريخ الاستحقاق]=?,[القيمة]=?,[المرتجع]=?,[المسدد حسب الكشف]=?,"
                        "[الباقي حسب الكشف]=?,[البيان]=? WHERE [رقم السند]=?", *vals, inv)
            stats["قوائم محدثة"] += 1

    # التسديدات (مطابقة بالمفتاح، ثم بالبيانات لمنع التكرار مع الإصدارات القديمة)
    for p in ledger:
        if _one(cur, "SELECT [رقم التسديد] FROM [التسديدات] WHERE [مفتاح التكرار]=?", p["id"]) is not None:
            stats["تسديدات مكررة"] += 1
            continue
        inv = int(p["invoice"]) if p["invoice"] is not None else None
        paid, disc = _money(p["paid"]), _money(p["discount"])
        receipt = p["receipt"] or ""
        if inv is not None and inv in doc_nums or (inv is not None and _one(
                cur, "SELECT [رقم السند] FROM [القوائم] WHERE [رقم السند]=?", inv) is not None):
            dup = _one(cur, "SELECT [رقم التسديد] FROM [التسديدات] WHERE [رقم السند]=? AND [تاريخ التسديد]=? "
                            "AND [المبلغ المسدد]=? AND [الخصم]=? AND [رقم الوصل]=?",
                       inv, p["date"] or p["imported"] or today, paid, disc, receipt)
            if dup is not None:
                stats["تسديدات مكررة"] += 1
                continue
        note = p["note"] or ""
        cid = None
        if inv is not None and _one(cur, "SELECT [رقم السند] FROM [القوائم] WHERE [رقم السند]=?", inv) is None:
            note = (note + " | رقم القائمة غير موجود في الكشف: %s" % inv).strip(" |")
            inv = None
        if inv is None and p["customer"] in cust_id:
            cid = cust_id[p["customer"]]
        cur.execute("INSERT INTO [التسديدات] ([تاريخ التسديد],[رقم السند],[رقم الزبون],[رقم الوصل],"
                    "[المبلغ المسدد],[الخصم],[البيان],[المصدر],[تاريخ الإدخال],[مفتاح التكرار])"
                    " VALUES (?,?,?,?,?,?,?,?,?,?)",
                    p["date"] or p["imported"] or today, inv, cid, receipt, paid, disc, note,
                    p["source"] or "", p["imported"] or today, p["id"])
        stats["تسديدات جديدة"] += 1

    conn.commit()
    log("قاعدة البيانات: " + "، ".join(f"{k}: {v}" for k, v in stats.items()))
    return stats


def run(debt_path, payment_files, out_dir, log=print, db_path=DEFAULT_DB):
    cfg = load_config()
    title, report_date, debts = read_debts(debt_path)
    log(f"تم قراءة {len(debts)} قائمة من الكشف ({title}) بتاريخ {report_date}")

    os.makedirs(out_dir, exist_ok=True)
    cust_dir = os.path.join(out_dir, "ملفات الزبائن")
    os.makedirs(cust_dir, exist_ok=True)

    inv_to_cust = {}
    for d in debts:
        if to_number(d["invoice"]) is not None:
            inv_to_cust[int(to_number(d["invoice"]))] = d["customer"]
    cust_by_norm = {norm(d["customer"]): d["customer"] for d in debts}

    # السجل الدائم
    ledger_path = os.path.join(out_dir, "سجل_التسديدات.xlsx")
    ledger = load_ledger(ledger_path)
    ids = {p["id"] for p in ledger}
    new_count = 0
    for f in payment_files:
        try:
            rows = read_payment_file(f, cfg, set(inv_to_cust))
        except Exception as e:
            log(f"⚠ تعذر قراءة {os.path.basename(f)}: {e}")
            continue
        added = 0
        for p in rows:
            pid = payment_id(p)
            if pid in ids:
                continue
            ids.add(pid)
            ledger.append({"id": pid, "imported": dt.date.today(), **{k: p[k] for k in
                           ("date", "invoice", "customer", "receipt", "paid", "discount", "note", "source", "method")}})
            added += 1
        new_count += added
        log(f"{os.path.basename(f)}: {len(rows)} سطر مقروء، {added} جديد")
    save_ledger(ledger_path, ledger)

    if db_path:
        try:
            ensure_db(db_path, log)
            conn = DB_CONNECT(db_path)
            try:
                sync_db(conn, title, report_date, debts, ledger, log)
            finally:
                conn.close()
        except Exception as e:
            log(f"⚠ تعذر الحفظ في قاعدة البيانات (ملفات الإكسل حُفظت): {e}")

    # توزيع على الزبائن
    customers = OrderedDict()
    for d in sorted(debts, key=lambda x: x["customer"]):
        customers.setdefault(d["customer"], {"invoices": [], "payments": [], "new_paid": 0, "new_disc": 0})
        customers[d["customer"]]["invoices"].append(d)

    unmatched = []
    for p in ledger:
        cust = None
        if p["invoice"] is not None:
            cust = inv_to_cust.get(p["invoice"])
        if cust is None and p["customer"]:
            cust = cust_by_norm.get(norm(p["customer"]))
            if cust and p["invoice"] is not None:
                cust = None  # رقم قائمة غير موجود في الكشف
        if cust is None:
            reason = ("رقم القائمة غير موجود في الكشف الحالي (ربما صُفيت سابقاً)"
                      if p["invoice"] is not None else "لا يوجد رقم قائمة ولا اسم زبون مطابق")
            unmatched.append({**p, "reason": reason})
            continue
        counted = (p["date"] or p["imported"] or dt.date.today()) > report_date
        q = {**p, "counted": counted}
        customers[cust]["payments"].append(q)
        if counted:
            customers[cust]["new_paid"] += p["paid"]
            customers[cust]["new_disc"] += p["discount"]

    files = {}
    for cust, d in customers.items():
        fp = os.path.join(cust_dir, safe_filename(cust) + ".xlsx")
        write_customer_file(fp, cust, title, report_date, d["invoices"], d["payments"])
        files[cust] = fp
    log(f"تم إنشاء {len(files)} ملف زبون في: {cust_dir}")

    summary_path = os.path.join(out_dir, f"ملخص المديونية {report_date:%d-%m-%Y}.xlsx")
    write_summary(summary_path, title, report_date, customers, files, unmatched, new_count)
    log(f"ملف الملخص: {summary_path}")
    if unmatched:
        log(f"⚠ يوجد {len(unmatched)} تسديد غير مطابق — راجع ورقة (تسديدات غير مطابقة) في الملخص")
    return summary_path


# ------------------------------------------------------------------ واجهة رسومية
def gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext

    root = tk.Tk()
    root.title("كشف المديونية - فصل الزبائن والتسديدات")
    root.geometry("720x520")
    state = {"debt": tk.StringVar(), "out": tk.StringVar(value=os.path.join(APP_DIR, "الإخراج")),
             "db": tk.StringVar(value=DEFAULT_DB), "pays": []}

    def pick_debt():
        p = filedialog.askopenfilename(title="ملف المديونية", filetypes=[("Excel", "*.xlsx *.xlsm")])
        if p:
            state["debt"].set(p)

    def add_pays():
        ps = filedialog.askopenfilenames(title="ملفات التسديد (PDF أو Excel)",
                                         filetypes=[("PDF / Excel", "*.pdf *.xlsx"), ("PDF", "*.pdf")])
        for p in ps:
            if p not in state["pays"]:
                state["pays"].append(p)
                lst.insert("end", os.path.basename(p))

    def clear_pays():
        state["pays"].clear()
        lst.delete(0, "end")

    def pick_db():
        p = filedialog.askopenfilename(title="قاعدة بيانات Access", filetypes=[("Access", "*.accdb *.mdb")])
        if p:
            state["db"].set(p)

    def no_db():
        state["db"].set("")

    def pick_out():
        p = filedialog.askdirectory(title="مجلد الإخراج")
        if p:
            state["out"].set(p)

    def log(msg):
        txt.insert("end", msg + "\n")
        txt.see("end")
        root.update()

    def go():
        if not state["debt"].get():
            messagebox.showwarning("تنبيه", "اختر ملف المديونية أولاً")
            return
        txt.delete("1.0", "end")
        try:
            sp = run(state["debt"].get(), state["pays"], state["out"].get(), log,
                     db_path=state["db"].get() or None)
            if messagebox.askyesno("تم", "تم الإنشاء بنجاح. فتح مجلد الإخراج؟"):
                os.startfile(os.path.dirname(sp)) if os.name == "nt" else None
        except Exception as e:
            log(f"خطأ: {e}")
            messagebox.showerror("خطأ", str(e))

    pad = {"padx": 8, "pady": 4}
    f1 = tk.Frame(root); f1.pack(fill="x", **pad)
    tk.Button(f1, text="اختيار ملف المديونية", width=22, command=pick_debt).pack(side="right")
    tk.Entry(f1, textvariable=state["debt"]).pack(side="right", fill="x", expand=True, padx=6)

    f2 = tk.Frame(root); f2.pack(fill="x", **pad)
    tk.Button(f2, text="إضافة ملفات تسديد PDF", width=22, command=add_pays).pack(side="right")
    tk.Button(f2, text="مسح القائمة", command=clear_pays).pack(side="right", padx=6)
    lst = tk.Listbox(root, height=5); lst.pack(fill="x", **pad)

    f3 = tk.Frame(root); f3.pack(fill="x", **pad)
    tk.Button(f3, text="مجلد الإخراج", width=22, command=pick_out).pack(side="right")
    tk.Entry(f3, textvariable=state["out"]).pack(side="right", fill="x", expand=True, padx=6)

    f4 = tk.Frame(root); f4.pack(fill="x", **pad)
    tk.Button(f4, text="قاعدة Access", width=22, command=pick_db).pack(side="right")
    tk.Button(f4, text="بدون قاعدة", command=no_db).pack(side="right", padx=6)
    tk.Entry(f4, textvariable=state["db"]).pack(side="right", fill="x", expand=True, padx=6)

    tk.Button(root, text="تشغيل", bg="#1F4E78", fg="white", font=("Arial", 12, "bold"),
              command=go).pack(fill="x", **pad)
    txt = scrolledtext.ScrolledText(root, height=12); txt.pack(fill="both", expand=True, **pad)
    root.mainloop()


if __name__ == "__main__":
    args = sys.argv[1:]
    if not args:
        gui()
    else:
        out = os.path.join(APP_DIR, "الإخراج")
        if "-o" in args:
            i = args.index("-o")
            out = args[i + 1]
            args = args[:i] + args[i + 2:]
        run(args[0], args[1:], out)
