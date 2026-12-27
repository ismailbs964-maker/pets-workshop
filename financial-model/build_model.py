#!/usr/bin/env python3
"""
Builds PetsWorkshop-Financial-Model.xlsx — a complete, ready-to-use
financial & accounting workbook (Arabic UI, English formulas).

Sheets: README, Assumptions, Products, Sales, Expenses, Inventory,
Monthly_Summary, Cashflow, BreakEven, ChartData, Dashboard, Lists
"""
import math
import random
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------- palette ---
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(bold=True, color="FFFFFF", size=10)
TITLE_FONT = Font(bold=True, size=14, color="1F4E78")
SUB_FONT = Font(bold=True, size=11, color="1F4E78")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")   # yellow  = input
FORMULA_FILL = PatternFill("solid", fgColor="F2F2F2") # gray    = formula
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
RED_FONT = Font(color="9C0006", bold=True)
GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")
GREEN_FONT = Font(color="006100", bold=True)
AMBER_FILL = PatternFill("solid", fgColor="FFEB9C")
AMBER_FONT = Font(color="9C6500", bold=True)
CARD_FILL = PatternFill("solid", fgColor="EAF1F8")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0.00'
PCT = '0.0%'
DATE_FMT = 'yyyy-mm-dd'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

SALES_ROWS = 300      # pre-filled formula rows in Sales / Expenses
PRODUCT_ROWS = 60     # pre-filled formula rows in Products
INV_ROWS = 30         # pre-filled formula rows in Inventory


def setup_sheet(ws, widths, freeze=None, rtl=True):
    """Common sheet setup: RTL view, column widths, freeze panes."""
    if rtl:
        ws.sheet_view.rightToLeft = True
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    if freeze:
        ws.freeze_panes = freeze


def write_headers(ws, row, headers, start_col=1):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.alignment = CENTER
        c.border = BORDER


def mark_input(ws, cell, fmt=None):
    c = ws[cell]
    c.fill = INPUT_FILL
    c.border = BORDER
    if fmt:
        c.number_format = fmt


def mark_formula(ws, cell, fmt=None):
    c = ws[cell]
    c.fill = FORMULA_FILL
    c.border = BORDER
    if fmt:
        c.number_format = fmt


def add_list_dv(ws, source, cell_range, title):
    dv = DataValidation(type="list", formula1=source, allow_blank=True,
                        showDropDown=False)
    dv.showInputMessage = True
    dv.showErrorMessage = True
    dv.promptTitle = title
    dv.prompt = "اختر من القائمة"
    dv.error = "اختر قيمة من القائمة المنسدلة"
    dv.errorTitle = "قيمة غير صحيحة"
    ws.add_data_validation(dv)
    dv.add(cell_range)


# ------------------------------------------------------------------- data ---
PRODUCTS = [
    ("P001", "طعام قطط جاف 2kg",   "طعام",        "منتج", 115, 195),
    ("P002", "طعام كلاب جاف 3kg",  "طعام",        "منتج", 145, 249),
    ("P003", "رمل قطط متجمد 5 لتر", "رمل ونظافة", "منتج",  32,  55),
    ("P004", "طوق وسلسلة",          "أدوات",       "منتج",  48,  85),
    ("P005", "ألعاب حيوانات أليفة", "إكسسوارات",   "منتج",  36,  65),
    ("P006", "سرير صغير للحيوانات", "إكسسوارات",   "منتج", 115, 210),
    ("S001", "استحمام وتجفيف",      "خدمات",       "خدمة",  65, 180),
    ("S002", "قص أظافر وتنظيف أذن", "خدمات",       "خدمة",  15,  60),
]
PROD_WEIGHTS = [30, 20, 20, 8, 8, 6, 5, 3]
CUSTOMERS = ["أحمد محمود", "سارة علي", "محمد حسن", "نور خالد", "منى السيد",
             "علي فتحي", "كريم عادل", "هدى إبراهيم", "عمر يوسف", "فاطمة عبد الله"]
METHODS = (["كاش"] * 8 + ["بطاقة"] * 4 + ["إنستاباي"] * 3 +
           ["فودافون كاش"] * 2 + ["تحويل بنكي"] + ["محفظة"] + ["آجل"])
ORDERS_PER_MONTH = [7, 8, 9, 10, 12, 13, 15, 16, 18, 19, 21, 22]

FIXED_MONTHLY = [("إيجار", "إيجار المحل", 2800),
                 ("رواتب", "رواتب الموظفين", 5200),
                 ("مرافق", "إنترنت وتليفون", 400),
                 ("برامج", "اشتراك برنامج المحاسبة", 250)]


def generate_sales():
    random.seed(42)
    rows, sold_qty = [], {p[0]: 0 for p in PRODUCTS}
    oid = 1001
    for month in range(1, 13):
        base = 8 + month * 1.5          # demand grows month over month
        for _ in range(ORDERS_PER_MONTH[month - 1]):
            p = random.choices(PRODUCTS, weights=PROD_WEIGHTS, k=1)[0]
            if p[3] == "خدمة":
                qty = random.randint(1, 4)
            else:
                qty = max(3, random.randint(int(base) - 3, int(base) + 5))
            disc = random.choice([0, 0, 0, 0, 0, 0.05, 0.10])
            method = random.choice(METHODS)
            d = date(2026, month, random.randint(1, 28))
            total = round(qty * p[5] * (1 - disc), 2)
            if method == "آجل":
                status = random.choice(["جزئي", "غير مدفوع"])
            else:
                status = "مدفوع"
            if status == "مدفوع":
                received, receipt = total, d
            elif status == "جزئي":
                received = round(total * random.uniform(0.3, 0.7), 2)
                receipt = d + timedelta(days=random.randint(3, 25))
            else:
                received, receipt = 0, None
            rows.append([f"ORD-{oid}", d, random.choice(CUSTOMERS), p[1], qty,
                         disc, method, status, received, receipt, ""])
            sold_qty[p[0]] += qty
            oid += 1
    return rows, sold_qty


def generate_expenses():
    random.seed(7)
    rows, eid = [], 1
    for month in range(1, 13):
        for cat, desc, amt in FIXED_MONTHLY:
            rows.append([f"EXP-{eid:03d}", date(2026, month, 1), cat, "ثابت",
                         f"{desc} — {month:02d}", amt, "تحويل بنكي", ""])
            eid += 1
        if month in (3, 9):
            rows.append([f"EXP-{eid:03d}", date(2026, month, 10), "صيانة", "ثابت",
                         "صيانة أجهزة وماكينات", 300, "كاش", ""])
            eid += 1
        rows.append([f"EXP-{eid:03d}", date(2026, month, 5), "تسويق", "متغير",
                     "إعلانات ممولة (فيسبوك/تيك توك)", random.randint(1200, 2600),
                     "بطاقة", ""])
        eid += 1
        rows.append([f"EXP-{eid:03d}", date(2026, month, 15), "شحن", "متغير",
                     "توصيل طلبات العملاء", random.randint(400, 900), "كاش", ""])
        eid += 1
        rows.append([f"EXP-{eid:03d}", date(2026, month, 20), "مستلزمات", "متغير",
                     "عبوات وتغليف ومستهلكات", random.randint(500, 1000), "كاش", ""])
        eid += 1
        if month % 4 == 0:
            rows.append([f"EXP-{eid:03d}", date(2026, month, 25), "أخرى", "متغير",
                         "مصروفات إدارية متنوعة", random.randint(150, 400), "كاش", ""])
            eid += 1
    return rows


SALES_DATA, SOLD_QTY = generate_sales()
EXPENSES_DATA = generate_expenses()

wb = Workbook()
wb.properties.title = "النموذج المالي والمحاسبي — Pets Workshop"
wb.properties.creator = "Senior Financial Model"

# ================================================================ README ====
ws = wb.active
ws.title = "README"
setup_sheet(ws, {"A": 4, "B": 26, "C": 88})
ws["B1"] = "النموذج المالي والمحاسبي — Pets Workshop"
ws["B1"].font = Font(bold=True, size=16, color="1F4E78")
ws.merge_cells("B1:C1")
lines = [
    "",
    "دليل الاستخدام السريع",
    "• الخلايا الصفراء = مدخلات تكتب فيها بنفسك (أسعار، تكاليف، عمليات).",
    "• الخلايا الرمادية = معادلات جاهزة — لا تعدّلها.",
    "• سجّل كل عملية بيع في ورقة Sales، وكل مصروف في ورقة Expenses.",
    "• حدّث أسعار المنتجات وتكاليفها في ورقة Products.",
    "• راجع لوحة التحكم Dashboard يومياً، ونقطة التعادل BreakEven شهرياً.",
    "• العملة: جنيه مصري (EGP). السنة المالية تُحدَّد في Assumptions.",
    "• البيانات الموجودة تجريبية (سنة 2026 كاملة) — استبدلها ببياناتك.",
    "",
    "تنبيه ضريبي: النموذج يحتسب ضريبة على صافي الربح فقط. ضريبة القيمة المضافة (14%)",
    "تُضاف على أسعار البيع للمسجلين وليست إيراداً — راجع محاسباً مرخصاً قبل الاعتماد.",
    "",
    "فهرس الأوراق",
]
r = 2
for ln in lines:
    c = ws.cell(row=r, column=3, value=ln)
    c.alignment = Alignment(vertical="center", wrap_text=False)
    if ln in ("دليل الاستخدام السريع", "فهرس الأوراق"):
        c.font = SUB_FONT
    r += 1
index = [
    ("Assumptions", "الافتراضات: السنة، الضرائب، الهامش المستهدف، الرصيد الافتتاحي"),
    ("Products", "كتالوج المنتجات والخدمات: التكلفة، السعر، الهامش، السعر المقترح"),
    ("Sales", "سجل المبيعات اليومي مع الربح والتحصيل والمتبقي"),
    ("Expenses", "سجل المصروفات مصنّفاً إلى ثابتة ومتغيرة"),
    ("Inventory", "المخزون: الافتتاحي والمشترات والمبيعات وحالة إعادة الطلب"),
    ("Monthly_Summary", "قائمة الدخل الشهرية: الإيرادات حتى صافي الربح"),
    ("Cashflow", "التدفق النقدي الشهري والأرصدة والتحذير من العجز"),
    ("BreakEven", "نقطة التعادل بالوحدات والمبيعات + تحليل الحساسية للسعر"),
    ("ChartData", "جداول مساعدة تغذي الرسوم البيانية في لوحة التحكم"),
    ("Dashboard", "لوحة التحكم: بطاقات المؤشرات + 4 رسوم بيانية"),
    ("Lists", "قوائم القوائم المنسدلة (عدّلها لإضافة تصنيفات جديدة)"),
]
write_headers(ws, r, ["الورقة", "الغرض منها"], start_col=2)
r += 1
for name, purpose in index:
    ws.cell(row=r, column=2, value=name).border = BORDER
    ws.cell(row=r, column=3, value=purpose).border = BORDER
    r += 1

# =========================================================== Assumptions ====
ws = wb.create_sheet("Assumptions")
setup_sheet(ws, {"A": 3, "B": 42, "C": 22, "D": 62}, freeze="A4")
ws["B1"] = "الافتراضات والمدخلات الرئيسية"
ws["B1"].font = TITLE_FONT
assumptions = [
    ("اسم المشروع", "Pets Workshop — مستلزمات الحيوانات الأليفة", None,
     "قابل للتعديل"),
    ("السنة المالية", 2026, "0", "تُستخدم لتوليد أشهر الملخص الشهري والتدفق النقدي"),
    ("ضريبة صافي الربح", 0.225, PCT, "ضريبة أرباح الشركات في مصر 22.5% — للغير شركات تختلف، راجع محاسبك"),
    ("ضريبة القيمة المضافة", 0.14, PCT, "14% — تُضاف على أسعار البيع للمسجلين وليست إيراداً"),
    ("هامش الربح المستهدف (من السعر)", 0.15, PCT, "يُستخدم لحساب السعر المقترح في ورقة Products"),
    ("الرصيد النقدي الافتتاحي", 50000, MONEY, "رصيد الصندوق/البنك في بداية السنة"),
    ("هدف المبيعات الشهرية", 40000, MONEY, "هدف تسويقي للمقارنة في لوحة التحكم"),
]
r = 3
for label, val, fmt, note in assumptions:
    ws.cell(row=r, column=2, value=label).border = BORDER
    c = ws.cell(row=r, column=3, value=val)
    mark_input(ws, f"C{r}", fmt)
    n = ws.cell(row=r, column=4, value=note)
    n.border = BORDER
    n.font = Font(size=9, color="595959")
    r += 1

# =============================================================== Products ====
ws = wb.create_sheet("Products")
setup_sheet(ws, {"A": 9, "B": 28, "C": 15, "D": 10, "E": 14, "F": 14, "G": 14,
                 "H": 12, "I": 15, "J": 12, "K": 14, "L": 14, "M": 15},
            freeze="C2")
prod_headers = ["الكود", "اسم المنتج / الخدمة", "التصنيف", "النوع",
                "تكلفة الوحدة (متغيرة)", "سعر البيع الحالي",
                "مساهمة الربح / وحدة", "هامش الربح %",
                "السعر المقترح (هامش مستهدف)", "الكمية المباعة",
                "إيرادات البيع", "تكلفة البضاعة", "إجمالي مساهمة الربح"]
write_headers(ws, 1, prod_headers)
for r in range(2, PRODUCT_ROWS + 2):
    if r - 2 < len(PRODUCTS):
        pid, name, cat, typ, cost, price = PRODUCTS[r - 2]
        ws.cell(row=r, column=1, value=pid)
        ws.cell(row=r, column=2, value=name)
        ws.cell(row=r, column=3, value=cat)
        ws.cell(row=r, column=4, value=typ)
        ws.cell(row=r, column=5, value=cost)
        ws.cell(row=r, column=6, value=price)
        for col in (1, 2, 3, 4, 5, 6):
            mark_input(ws, f"{get_column_letter(col)}{r}",
                       MONEY if col in (5, 6) else None)
    ws.cell(row=r, column=7, value=f'=IF($B{r}="","",$F{r}-$E{r})')
    ws.cell(row=r, column=8, value=f'=IFERROR($G{r}/$F{r},0)')
    ws.cell(row=r, column=9,
            value=f'=IF($B{r}="","",IFERROR($E{r}/(1-Assumptions!$C$7),0))')
    ws.cell(row=r, column=10,
            value=f'=IF($B{r}="","",SUMIFS(Sales!$F:$F,Sales!$E:$E,$B{r}))')
    ws.cell(row=r, column=11, value=f'=IF($B{r}="","",$J{r}*$F{r})')
    ws.cell(row=r, column=12, value=f'=IF($B{r}="","",$J{r}*$E{r})')
    ws.cell(row=r, column=13, value=f'=IF($B{r}="","",$K{r}-$L{r})')
    for col in range(7, 14):
        fmt = PCT if col == 8 else MONEY
        mark_formula(ws, f"{get_column_letter(col)}{r}", fmt)
add_list_dv(ws, "Lists!$E$2:$E$6", f"C2:C{PRODUCT_ROWS + 1}", "تصنيف المنتج")
add_list_dv(ws, "Lists!$F$2:$F$3", f"D2:D{PRODUCT_ROWS + 1}", "نوع العنصر")
ws.conditional_formatting.add(f"H2:H{PRODUCT_ROWS + 1}",
    CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add(f"M2:M{PRODUCT_ROWS + 1}",
    CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add(f"K2:K{PRODUCT_ROWS + 1}",
    DataBarRule(start_type="min", end_type="max", color="5B9BD5"))

# =================================================================== Sales ===
ws = wb.create_sheet("Sales")
setup_sheet(ws, {"A": 11, "B": 12, "C": 10, "D": 16, "E": 26, "F": 9, "G": 12,
                 "H": 10, "I": 13, "J": 13, "K": 13, "L": 14, "M": 12, "N": 13,
                 "O": 12, "P": 12, "Q": 10, "R": 20}, freeze="A2")
sales_headers = ["رقم الطلب", "التاريخ", "الشهر", "العميل", "المنتج / الخدمة",
                 "الكمية", "سعر الوحدة", "نسبة الخصم", "إجمالي البيع",
                 "تكلفة البضاعة", "إجمالي الربح", "طريقة الدفع", "حالة الدفع",
                 "المبلغ المستلم", "المتبقي", "تاريخ التحصيل", "شهر التحصيل",
                 "ملاحظات"]
write_headers(ws, 1, sales_headers)
for r in range(2, SALES_ROWS + 2):
    if r - 2 < len(SALES_DATA):
        oid, d, cust, prod, qty, disc, method, status, received, receipt, note = \
            SALES_DATA[r - 2]
        ws.cell(row=r, column=1, value=oid)
        ws.cell(row=r, column=2, value=d)
        ws.cell(row=r, column=4, value=cust)
        ws.cell(row=r, column=5, value=prod)
        ws.cell(row=r, column=6, value=qty)
        ws.cell(row=r, column=8, value=disc)
        ws.cell(row=r, column=12, value=method)
        ws.cell(row=r, column=13, value=status)
        ws.cell(row=r, column=14, value=received)
        if receipt:
            ws.cell(row=r, column=16, value=receipt)
        ws.cell(row=r, column=18, value=note)
        for col, fmt in ((1, None), (2, DATE_FMT), (4, None), (5, None),
                         (6, "0"), (8, "0%"), (12, None), (13, None),
                         (14, MONEY), (16, DATE_FMT), (18, None)):
            mark_input(ws, f"{get_column_letter(col)}{r}", fmt)
    ws.cell(row=r, column=3, value=f'=IF($B{r}="","",TEXT($B{r},"yyyy-mm"))')
    ws.cell(row=r, column=7,
            value=f'=IF($B{r}="","",IFERROR(VLOOKUP($E{r},Products!$B$2:$F$61,5,FALSE),0))')
    ws.cell(row=r, column=9,
            value=f'=IF($B{r}="","",ROUND($F{r}*$G{r}*(1-$H{r}),2))')
    ws.cell(row=r, column=10,
            value=f'=IF($B{r}="","",$F{r}*IFERROR(VLOOKUP($E{r},Products!$B$2:$E$61,4,FALSE),0))')
    ws.cell(row=r, column=11, value=f'=IF($B{r}="","",$I{r}-$J{r})')
    ws.cell(row=r, column=15, value=f'=IF($B{r}="","",$I{r}-$N{r})')
    ws.cell(row=r, column=17,
            value=(f'=IF($B{r}="","",IF($P{r}<>"",TEXT($P{r},"yyyy-mm"),'
                   f'IF($N{r}>0,$C{r},"")))'))
    for col, fmt in ((3, None), (7, MONEY), (9, MONEY), (10, MONEY),
                     (11, MONEY), (15, MONEY), (17, None)):
        mark_formula(ws, f"{get_column_letter(col)}{r}", fmt)
ws.auto_filter.ref = f"A1:R{SALES_ROWS + 1}"
add_list_dv(ws, "Products!$B$2:$B$61", f"E2:E{SALES_ROWS + 1}", "اختر المنتج")
add_list_dv(ws, "Lists!$A$2:$A$8", f"L2:L{SALES_ROWS + 1}", "طريقة الدفع")
add_list_dv(ws, "Lists!$B$2:$B$4", f"M2:M{SALES_ROWS + 1}", "حالة الدفع")
last = SALES_ROWS + 1
ws.conditional_formatting.add(f"K2:K{last}",
    CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add(f"O2:O{last}",
    CellIsRule(operator="greaterThan", formula=["0"], fill=AMBER_FILL, font=AMBER_FONT))
ws.conditional_formatting.add(f"M2:M{last}",
    FormulaRule(formula=['$M2="مدفوع"'], fill=GREEN_FILL, font=GREEN_FONT))
ws.conditional_formatting.add(f"M2:M{last}",
    FormulaRule(formula=['$M2="غير مدفوع"'], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add(f"I2:I{last}",
    DataBarRule(start_type="min", end_type="max", color="A9D08E"))

# =============================================================== Expenses ===
ws = wb.create_sheet("Expenses")
setup_sheet(ws, {"A": 11, "B": 12, "C": 10, "D": 14, "E": 16, "F": 34, "G": 13,
                 "H": 14, "I": 20}, freeze="A2")
exp_headers = ["رقم المصروف", "التاريخ", "الشهر", "التصنيف",
               "النوع (ثابت/متغير)", "الوصف", "المبلغ", "طريقة الدفع", "ملاحظات"]
write_headers(ws, 1, exp_headers)
for r in range(2, SALES_ROWS + 2):
    if r - 2 < len(EXPENSES_DATA):
        eid, d, cat, typ, desc, amt, method, note = EXPENSES_DATA[r - 2]
        ws.cell(row=r, column=1, value=eid)
        ws.cell(row=r, column=2, value=d)
        ws.cell(row=r, column=4, value=cat)
        ws.cell(row=r, column=5, value=typ)
        ws.cell(row=r, column=6, value=desc)
        ws.cell(row=r, column=7, value=amt)
        ws.cell(row=r, column=8, value=method)
        ws.cell(row=r, column=9, value=note)
        for col, fmt in ((1, None), (2, DATE_FMT), (4, None), (5, None),
                         (6, None), (7, MONEY), (8, None), (9, None)):
            mark_input(ws, f"{get_column_letter(col)}{r}", fmt)
    ws.cell(row=r, column=3, value=f'=IF($B{r}="","",TEXT($B{r},"yyyy-mm"))')
    mark_formula(ws, f"C{r}")
ws.auto_filter.ref = f"A1:I{SALES_ROWS + 1}"
add_list_dv(ws, "Lists!$D$2:$D$10", f"D2:D{SALES_ROWS + 1}", "تصنيف المصروف")
add_list_dv(ws, "Lists!$C$2:$C$3", f"E2:E{SALES_ROWS + 1}", "نوع المصروف")
add_list_dv(ws, "Lists!$A$2:$A$8", f"H2:H{SALES_ROWS + 1}", "طريقة الدفع")
last = SALES_ROWS + 1
ws.conditional_formatting.add(f"E2:E{last}",
    FormulaRule(formula=['$E2="ثابت"'], fill=PatternFill("solid", fgColor="DDEBF7"),
                font=Font(color="1F4E78", bold=True)))
ws.conditional_formatting.add(f"E2:E{last}",
    FormulaRule(formula=['$E2="متغير"'], fill=PatternFill("solid", fgColor="FCE4D6"),
                font=Font(color="833C00", bold=True)))
ws.conditional_formatting.add(f"G2:G{last}",
    DataBarRule(start_type="min", end_type="max", color="F4B183"))

# ============================================================== Inventory ===
ws = wb.create_sheet("Inventory")
setup_sheet(ws, {"A": 28, "B": 14, "C": 14, "D": 14, "E": 14, "F": 14, "G": 16},
            freeze="B2")
inv_headers = ["اسم المنتج", "الكمية الافتتاحية", "الكمية المشتراة",
               "الكمية المباعة", "الكمية الختامية", "حد إعادة الطلب", "الحالة"]
write_headers(ws, 1, inv_headers)
inv_targets = {"P001": (40, 15), "P002": (25, 10), "P003": (50, 20),
               "P004": (3, 5), "P005": (20, 8), "P006": (8, 3)}
r = 2
for pid, name, cat, typ, cost, price in PRODUCTS:
    if typ == "خدمة":
        continue
    closing, reorder = inv_targets[pid]
    sold = SOLD_QTY[pid]
    opening = math.ceil(sold * 0.45)
    purchased = sold - opening + closing
    ws.cell(row=r, column=1, value=name)
    ws.cell(row=r, column=2, value=opening)
    ws.cell(row=r, column=3, value=purchased)
    ws.cell(row=r, column=6, value=reorder)
    for col in (1, 2, 3, 6):
        mark_input(ws, f"{get_column_letter(col)}{r}", "0" if col > 1 else None)
    r += 1
for rr in range(2, INV_ROWS + 2):
    ws.cell(row=rr, column=4,
            value=f'=IF($A{rr}="","",SUMIFS(Sales!$F:$F,Sales!$E:$E,$A{rr}))')
    ws.cell(row=rr, column=5,
            value=f'=IF($A{rr}="","",$B{rr}+$C{rr}-$D{rr})')
    ws.cell(row=rr, column=7,
            value=(f'=IF($A{rr}="","",IF($E{rr}<=$F{rr},"⚠ إعادة طلب","✅ كافٍ"))'))
    for col in (4, 5, 7):
        mark_formula(ws, f"{get_column_letter(col)}{rr}", "0" if col < 7 else None)
add_list_dv(ws, "Products!$B$2:$B$61", f"A2:A{INV_ROWS + 1}", "اختر المنتج")
last = INV_ROWS + 1
ws.conditional_formatting.add(f"G2:G{last}",
    FormulaRule(formula=['ISNUMBER(SEARCH("إعادة",$G2))'], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add(f"G2:G{last}",
    FormulaRule(formula=['ISNUMBER(SEARCH("كافٍ",$G2))'], fill=GREEN_FILL, font=GREEN_FONT))
ws.conditional_formatting.add(f"E2:E{last}",
    CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL, font=RED_FONT))

# ======================================================== Monthly_Summary ===
ws = wb.create_sheet("Monthly_Summary")
setup_sheet(ws, {"A": 11, "B": 13, "C": 13, "D": 13, "E": 12, "F": 13, "G": 13,
                 "H": 13, "I": 13, "J": 12, "K": 13, "L": 12, "M": 12, "N": 14},
            freeze="B2")
ms_headers = ["الشهر", "الإيرادات", "تكلفة البضاعة", "إجمالي الربح",
              "هامش إجمالي الربح %", "مصروفات ثابتة", "مصروفات متغيرة",
              "إجمالي المصروفات", "الربح التشغيلي", "الضريبة", "صافي الربح",
              "هامش صافي الربح %", "عدد الوحدات المباعة", "متوسط قيمة الطلب"]
write_headers(ws, 1, ms_headers)
for r in range(2, 14):
    if r == 2:
        ws.cell(row=r, column=1,
                value='=TEXT(DATE(Assumptions!$C$4,1,1),"yyyy-mm")')
    else:
        ws.cell(row=r, column=1,
                value=f'=TEXT(EDATE(DATE(Assumptions!$C$4,1,1),ROW()-2),"yyyy-mm")')
    ws.cell(row=r, column=2, value=f'=SUMIFS(Sales!$I:$I,Sales!$C:$C,$A{r})')
    ws.cell(row=r, column=3, value=f'=SUMIFS(Sales!$J:$J,Sales!$C:$C,$A{r})')
    ws.cell(row=r, column=4, value=f'=$B{r}-$C{r}')
    ws.cell(row=r, column=5, value=f'=IFERROR($D{r}/$B{r},0)')
    ws.cell(row=r, column=6,
            value=f'=SUMIFS(Expenses!$G:$G,Expenses!$C:$C,$A{r},Expenses!$E:$E,"ثابت")')
    ws.cell(row=r, column=7,
            value=f'=SUMIFS(Expenses!$G:$G,Expenses!$C:$C,$A{r},Expenses!$E:$E,"متغير")')
    ws.cell(row=r, column=8, value=f'=$F{r}+$G{r}')
    ws.cell(row=r, column=9, value=f'=$D{r}-$H{r}')
    ws.cell(row=r, column=10, value=f'=MAX(0,$I{r})*Assumptions!$C$5')
    ws.cell(row=r, column=11, value=f'=$I{r}-$J{r}')
    ws.cell(row=r, column=12, value=f'=IFERROR($K{r}/$B{r},0)')
    ws.cell(row=r, column=13, value=f'=SUMIFS(Sales!$F:$F,Sales!$C:$C,$A{r})')
    ws.cell(row=r, column=14,
            value=f'=IFERROR($B{r}/COUNTIFS(Sales!$C:$C,$A{r}),0)')
    for col in range(1, 15):
        fmt = MONEY
        if col in (5, 12):
            fmt = PCT
        elif col == 13:
            fmt = "0"
        elif col == 14:
            fmt = MONEY
        elif col == 1:
            fmt = None
        mark_formula(ws, f"{get_column_letter(col)}{r}", fmt)
ws.cell(row=15, column=1, value="الإجمالي السنوي").font = Font(bold=True)
for col in (2, 3, 4, 6, 7, 8, 9, 10, 11, 13):
    L = get_column_letter(col)
    c = ws.cell(row=15, column=col, value=f"=SUM({L}2:{L}13)")
    c.font = Font(bold=True)
    c.number_format = "0" if col == 13 else MONEY
    c.border = BORDER
ws.cell(row=15, column=5, value="=IFERROR(D15/B15,0)").number_format = PCT
ws.cell(row=15, column=12, value="=IFERROR(K15/B15,0)").number_format = PCT
ws.cell(row=15, column=14,
        value='=IFERROR(B15/COUNTIFS(Sales!$C:$C,Assumptions!$C$4&"-*"),0)'
        ).number_format = MONEY
for col in (5, 12, 14):
    ws.cell(row=15, column=col).font = Font(bold=True)
    ws.cell(row=15, column=col).border = BORDER
ws.conditional_formatting.add("K2:K13",
    CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add("K2:K13",
    CellIsRule(operator="greaterThan", formula=["0"], fill=GREEN_FILL, font=GREEN_FONT))
ws.conditional_formatting.add("D2:D13",
    CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add("I2:I13",
    CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL, font=RED_FONT))

# ============================================================== Cashflow ====
ws = wb.create_sheet("Cashflow")
setup_sheet(ws, {"A": 11, "B": 15, "C": 16, "D": 16, "E": 14, "F": 15, "G": 20},
            freeze="B2")
cf_headers = ["الشهر", "الرصيد الافتتاحي", "التدفقات النقدية الداخلة",
              "التدفقات النقدية الخارجة", "صافي التدفق", "الرصيد الختامي", "الحالة"]
write_headers(ws, 1, cf_headers)
for r in range(2, 14):
    ws.cell(row=r, column=1, value=f"=Monthly_Summary!A{r}")
    ws.cell(row=r, column=2,
            value="=Assumptions!$C$8" if r == 2 else f"=F{r-1}")
    ws.cell(row=r, column=3, value=f'=SUMIFS(Sales!$N:$N,Sales!$Q:$Q,$A{r})')
    ws.cell(row=r, column=4, value=f'=SUMIFS(Expenses!$G:$G,Expenses!$C:$C,$A{r})')
    ws.cell(row=r, column=5, value=f'=$C{r}-$D{r}')
    ws.cell(row=r, column=6, value=f'=$B{r}+$E{r}')
    ws.cell(row=r, column=7,
            value=f'=IF($F{r}<0,"⚠ عجز نقدي متوقع","✅ مستقر")')
    for col in range(1, 8):
        mark_formula(ws, f"{get_column_letter(col)}{r}",
                     MONEY if 2 <= col <= 6 else None)
ws.cell(row=15, column=1,
        value="ملاحظة: المصروفات تُفترض مدفوعة نقداً في شهرها. المبيعات الآجلة تُحتسب "
              "عند التحصيل (تاريخ التحصيل في ورقة Sales).").font = Font(
    size=9, color="595959")
ws.merge_cells("A15:G15")
ws.conditional_formatting.add("F2:F13",
    CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add("G2:G13",
    FormulaRule(formula=['ISNUMBER(SEARCH("عجز",$G2))'], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add("G2:G13",
    FormulaRule(formula=['ISNUMBER(SEARCH("مستقر",$G2))'], fill=GREEN_FILL, font=GREEN_FONT))

# ============================================================= BreakEven ====
ws = wb.create_sheet("BreakEven")
setup_sheet(ws, {"A": 3, "B": 42, "C": 18, "D": 16, "E": 18})
ws["B2"] = "نقطة التعادل — شهرياً"
ws["B2"].font = TITLE_FONT
be_rows = [
    ("متوسط التكاليف الثابتة الشهرية",
     '=IFERROR(AVERAGEIF(Monthly_Summary!$F$2:$F$13,">0"),0)', MONEY),
    ("متوسط سعر البيع للوحدة (مرجّح بالمبيعات)",
     "=IFERROR(SUMPRODUCT(Products!$F$2:$F$61,Products!$J$2:$J$61)/SUM(Products!$J$2:$J$61),0)", MONEY),
    ("متوسط تكلفة البضاعة للوحدة (مرجّح)",
     "=IFERROR(SUMPRODUCT(Products!$E$2:$E$61,Products!$J$2:$J$61)/SUM(Products!$J$2:$J$61),0)", MONEY),
    ("متوسط المصروفات المتغيرة للوحدة",
     '=IFERROR(SUMIFS(Expenses!$G:$G,Expenses!$E:$E,"متغير")/SUM(Sales!$F:$F),0)', MONEY),
    ("إجمالي التكلفة المتغيرة للوحدة", "=$C$6+$C$7", MONEY),
    ("مساهمة الربح للوحدة", "=$C$5-$C$8", MONEY),
    ("نسبة مساهمة الربح", "=IFERROR($C$9/$C$5,0)", PCT),
    ("نقطة التعادل — وحدات شهرياً", '=IFERROR(ROUNDUP($C$4/$C$9,0),"")', "0"),
    ("نقطة التعادل — مبيعات شهرياً", "=IFERROR($C$4/$C$10,0)", MONEY),
    ("متوسط الإيرادات الشهرية الحالية",
     '=IFERROR(AVERAGEIF(Monthly_Summary!$B$2:$B$13,">0"),0)', MONEY),
    ("هامش الأمان %", "=IFERROR(($C$13-$C$12)/$C$13,0)", PCT),
    ("الحالة", '=IF($C$13>=$C$12,"✅ فوق نقطة التعادل","⚠ تحت نقطة التعادل")', None),
]
r = 4
for label, formula, fmt in be_rows:
    ws.cell(row=r, column=2, value=label).border = BORDER
    c = ws.cell(row=r, column=3, value=formula)
    mark_formula(ws, f"C{r}", fmt)
    r += 1
ws["B17"] = "تحليل الحساسية — أثر تغيّر سعر البيع على نقطة التعادل"
ws["B17"].font = SUB_FONT
write_headers(ws, 18, ["سعر البيع", "التكلفة المتغيرة للوحدة",
                       "مساهمة الربح للوحدة", "نقطة التعادل (وحدات)"], start_col=2)
for i, mult in enumerate((0.90, 0.95, 1.00, 1.05, 1.10)):
    rr = 19 + i
    ws.cell(row=rr, column=2, value=f"=$C$5*{mult}")
    ws.cell(row=rr, column=3, value="=$C$8")
    ws.cell(row=rr, column=4, value=f"=$B{rr}-$C{rr}")
    ws.cell(row=rr, column=5, value=f'=IFERROR(ROUNDUP($C$4/$D{rr},0),"")')
    for col in range(2, 6):
        mark_formula(ws, f"{get_column_letter(col)}{rr}",
                     "0" if col == 5 else MONEY)
ws.conditional_formatting.add("C15",
    FormulaRule(formula=['ISNUMBER(SEARCH("تحت",$C$15))'], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add("C15",
    FormulaRule(formula=['ISNUMBER(SEARCH("فوق",$C$15))'], fill=GREEN_FILL, font=GREEN_FONT))

# ============================================================= ChartData ====
ws = wb.create_sheet("ChartData")
setup_sheet(ws, {"A": 18, "B": 14, "D": 28, "E": 14})
write_headers(ws, 1, ["تصنيف المصروف", "الإجمالي"], start_col=1)
for i in range(9):
    r = 2 + i
    ws.cell(row=r, column=1, value=f"=Lists!$D${r}")
    ws.cell(row=r, column=2, value=f'=SUMIFS(Expenses!$G:$G,Expenses!$D:$D,$A{r})')
    mark_formula(ws, f"A{r}")
    mark_formula(ws, f"B{r}", MONEY)
write_headers(ws, 1, ["المنتج", "الإيرادات"], start_col=4)
for i in range(len(PRODUCTS)):
    r = 2 + i
    ws.cell(row=r, column=4, value=f"=Products!$B${r}")
    ws.cell(row=r, column=5, value=f'=SUMIFS(Sales!$I:$I,Sales!$E:$E,$D{r})')
    mark_formula(ws, f"D{r}")
    mark_formula(ws, f"E{r}", MONEY)

# ============================================================= Dashboard ====
ws = wb.create_sheet("Dashboard")
widths = {"A": 2}
for col in "BCDEFGHIJKLMNOP":
    widths[col] = 11
setup_sheet(ws, widths)
ws["B1"] = "لوحة التحكم — Pets Workshop"
ws["B1"].font = Font(bold=True, size=16, color="1F4E78")
ws.merge_cells("B1:P1")
ws["B2"] = '=TEXT(TODAY(),"yyyy-mm-dd")&"  —  تحديث تلقائي"'
ws["B2"].font = Font(size=9, color="595959")
ws.merge_cells("B2:P2")

cards = [
    # (label, formula, fmt, col_start, row, note)
    ("إجمالي الإيرادات (السنة)", "=SUM(Sales!$I$2:$I$1000)", MONEY, "B", 4,
     "من سجل المبيعات"),
    ("صافي الربح (السنة)", "=SUM(Monthly_Summary!$K$2:$K$13)", MONEY, "F", 4,
     "بعد المصروفات والضريبة"),
    ("هامش صافي الربح",
     "=IFERROR(SUM(Monthly_Summary!$K$2:$K$13)/SUM(Sales!$I$2:$I$1000),0)",
     PCT, "J", 4, "صافي الربح ÷ الإيرادات"),
    ("الرصيد النقدي الحالي",
     "=IFERROR(LOOKUP(9.99E+307,Cashflow!$F$2:$F$13),Assumptions!$C$8)",
     MONEY, "N", 4, "آخر رصيد ختامي"),
    ("مبيعات هذا الشهر",
     '=SUMIFS(Sales!$I:$I,Sales!$C:$C,TEXT(TODAY(),"yyyy-mm"))', MONEY, "B", 8,
     "الشهر الحالي فقط"),
    ("الذمم غير المحصّلة", "=SUM(Sales!$O$2:$O$1000)", MONEY, "F", 8,
     "مبالغ على العملاء"),
    ("نقطة التعادل الشهرية", "=BreakEven!$C$12", MONEY, "J", 8,
     "الحد الأدنى للمبيعات"),
    ("حالة نقطة التعادل", "=BreakEven!$C$15", None, "N", 8,
     "مقارنة بمتوسط الإيرادات"),
]
for label, formula, fmt, col, row, note in cards:
    ci = ws[col + "1"].column
    for rr, txt, font in ((row, label, Font(size=9, color="595959")),
                          (row + 1, formula, Font(size=15, bold=True, color="1F4E78")),
                          (row + 2, note, Font(size=8, color="808080"))):
        ws.merge_cells(start_row=rr, start_column=ci,
                       end_row=rr, end_column=ci + 2)
        c = ws.cell(row=rr, column=ci, value=txt)
        c.font = font
        c.alignment = CENTER
        c.fill = CARD_FILL
        if rr == row + 1 and fmt:
            c.number_format = fmt
    for rr in range(row, row + 3):
        for cc in range(ci, ci + 3):
            ws.cell(row=rr, column=cc).fill = CARD_FILL
            ws.cell(row=rr, column=cc).border = BORDER

# conditional colors on profit-related card values
ws.conditional_formatting.add("F5",
    CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT))
ws.conditional_formatting.add("F5",
    CellIsRule(operator="greaterThan", formula=["0"], font=GREEN_FONT))
ws.conditional_formatting.add("J5",
    CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT))
ws.conditional_formatting.add("N5",
    CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT))
ws.conditional_formatting.add("F9",
    CellIsRule(operator="greaterThan", formula=["0"], font=AMBER_FONT))

# ---- charts ----
ms = wb["Monthly_Summary"]
cf = wb["Cashflow"]
cd = wb["ChartData"]

ch1 = BarChart()
ch1.type = "col"
ch1.style = 10
ch1.title = "الإيرادات والمصروفات وصافي الربح شهرياً"
ch1.y_axis.title = "ج.م"
for col in (2, 8, 11):
    ch1.add_data(Reference(ms, min_col=col, min_row=1, max_row=13),
                 titles_from_data=True)
ch1.set_categories(Reference(ms, min_col=1, min_row=2, max_row=13))
ch1.width, ch1.height = 17, 8.5
ws.add_chart(ch1, "B12")

ch2 = LineChart()
ch2.style = 12
ch2.title = "مسار الرصيد النقدي الختامي"
ch2.y_axis.title = "ج.م"
ch2.add_data(Reference(cf, min_col=6, min_row=1, max_row=13),
             titles_from_data=True)
ch2.set_categories(Reference(cf, min_col=1, min_row=2, max_row=13))
ch2.width, ch2.height = 17, 8.5
ws.add_chart(ch2, "J12")

ch3 = PieChart()
ch3.title = "توزيع المصروفات حسب التصنيف"
ch3.add_data(Reference(cd, min_col=2, min_row=1, max_row=10),
             titles_from_data=True)
ch3.set_categories(Reference(cd, min_col=1, min_row=2, max_row=10))
ch3.dataLabels = DataLabelList()
ch3.dataLabels.showPercent = True
ch3.width, ch3.height = 17, 9
ws.add_chart(ch3, "B30")

ch4 = BarChart()
ch4.type = "bar"
ch4.style = 11
ch4.title = "الإيرادات حسب المنتج / الخدمة"
ch4.add_data(Reference(cd, min_col=5, min_row=1, max_row=9),
             titles_from_data=True)
ch4.set_categories(Reference(cd, min_col=4, min_row=2, max_row=9))
ch4.width, ch4.height = 17, 9
ws.add_chart(ch4, "J30")

# ================================================================= Lists ====
ws = wb.create_sheet("Lists")
setup_sheet(ws, {"A": 16, "B": 14, "C": 14, "D": 16, "E": 16, "F": 12})
lists = {
    "A": ("طرق الدفع", ["كاش", "بطاقة", "إنستاباي", "فودافون كاش",
                          "تحويل بنكي", "محفظة", "آجل"]),
    "B": ("حالات الدفع", ["مدفوع", "جزئي", "غير مدفوع"]),
    "C": ("نوع المصروف", ["ثابت", "متغير"]),
    "D": ("تصنيفات المصروفات", ["إيجار", "رواتب", "تسويق", "مرافق",
                                  "مستلزمات", "شحن", "برامج", "صيانة", "أخرى"]),
    "E": ("تصنيفات المنتجات", ["طعام", "أدوات", "إكسسوارات", "خدمات",
                                 "رمل ونظافة"]),
    "F": ("نوع العنصر", ["منتج", "خدمة"]),
}
for col, (title, values) in lists.items():
    c = ws[f"{col}1"]
    c.value = title
    c.fill = HDR_FILL
    c.font = HDR_FONT
    c.alignment = CENTER
    c.border = BORDER
    for i, v in enumerate(values):
        cc = ws[f"{col}{i + 2}"]
        cc.value = v
        cc.fill = INPUT_FILL
        cc.border = BORDER

# ------------------------------------------------------------------ save ---
from pathlib import Path

OUT = str(Path(__file__).resolve().parent / "PetsWorkshop-Financial-Model.xlsx")
wb.save(OUT)

# ---------------------------------------------------------------- report ---
tot_rev = sum(qty * p[5] for p in PRODUCTS for qty in [SOLD_QTY[p[0]]])
print(f"Saved {OUT}")
print(f"Sales rows: {len(SALES_DATA)} | Expense rows: {len(EXPENSES_DATA)}")
print(f"Units sold per product: {SOLD_QTY}")
print(f"Total units: {sum(SOLD_QTY.values())}")
