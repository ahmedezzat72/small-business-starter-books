#!/usr/bin/env python3
"""Build small-business-starter-books.xlsx — 7 Arabic RTL sheets.

Yellow cells are inputs, blue cells are formulas. All data is fictional SAMPLE.
Run: python3 build_workbook.py
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(__file__).with_name("small-business-starter-books.xlsx")

DEEP = "0B2E28"
DEEP2 = "123F36"
GOLD = "C9A24B"
IVORY = "F7F1E3"
YELLOW = PatternFill("solid", fgColor="FFF2CC")   # inputs
BLUE = PatternFill("solid", fgColor="DDEBF7")     # formulas
HEADER_FILL = PatternFill("solid", fgColor=DEEP)
TITLE_FILL = PatternFill("solid", fgColor=DEEP2)
TOTAL_FILL = PatternFill("solid", fgColor="F4ECD7")
WHITE_BOLD = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
SUB_FONT = Font(name="Calibri", size=11, color="FFFFFF")
BOLD = Font(name="Calibri", size=11, bold=True, color=DEEP)
NORMAL = Font(name="Calibri", size=11, color="10231F")
SMALL = Font(name="Calibri", size=10, color="5C6F68")
THIN = Side(style="thin", color="E3D9C2")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0.00'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

ACCOUNTS = [
    ("1000", "النقدية بالخزنة", "أصل", 15000, 0),
    ("1010", "البنك", "أصل", 40000, 0),
    ("1100", "عملاء (مدينون)", "أصل", 8000, 0),
    ("1200", "مخزون بضاعة", "أصل", 20000, 0),
    ("1300", "أصول ثابتة (أثاث ومعدات)", "أصل", 30000, 0),
    ("2000", "موردون (دائنون)", "التزام", 0, 12000),
    ("2100", "مصروفات مستحقة", "التزام", 0, 3000),
    ("3000", "رأس المال", "حقوق ملكية", 0, 98000),
    ("3100", "مسحوبات المالك", "حقوق ملكية", 0, 0),
    ("4000", "إيرادات المبيعات", "إيراد", 0, 0),
    ("4100", "إيرادات أخرى", "إيراد", 0, 0),
    ("5000", "مشتريات بضاعة", "مصروف", 0, 0),
    ("5100", "إيجار", "مصروف", 0, 0),
    ("5200", "رواتب وأجور", "مصروف", 0, 0),
    ("5300", "مرافق واتصالات", "مصروف", 0, 0),
    ("5400", "تسويق وإعلان", "مصروف", 0, 0),
    ("5500", "مصروفات أخرى", "مصروف", 0, 0),
]
# date, ref, desc, account, debit, credit  (fictional SAMPLE, matches sample-data.csv)
JOURNAL = [
    ("2026-12-02", "S-001", "بيع نقدي — عميل تجريبي أ", "1000", 6500, 0),
    ("2026-12-02", "S-001", "بيع نقدي — عميل تجريبي أ", "4000", 0, 6500),
    ("2026-12-03", "S-002", "بيع آجل — عميل تجريبي ب", "1100", 4200, 0),
    ("2026-12-03", "S-002", "بيع آجل — عميل تجريبي ب", "4000", 0, 4200),
    ("2026-12-04", "P-001", "شراء بضاعة آجل — مورد تجريبي", "5000", 9000, 0),
    ("2026-12-04", "P-001", "شراء بضاعة آجل — مورد تجريبي", "2000", 0, 9000),
    ("2026-12-05", "E-001", "إيجار المحل الشهري", "5100", 5000, 0),
    ("2026-12-05", "E-001", "إيجار المحل الشهري", "1010", 0, 5000),
    ("2026-12-07", "R-001", "تحصيل من عميل تجريبي", "1010", 3000, 0),
    ("2026-12-07", "R-001", "تحصيل من عميل تجريبي", "1100", 0, 3000),
    ("2026-12-08", "P-002", "سداد جزء لمورد تجريبي", "2000", 6000, 0),
    ("2026-12-08", "P-002", "سداد جزء لمورد تجريبي", "1010", 0, 6000),
    ("2026-12-10", "S-003", "بيع بنكي — عميل تجريبي ج", "1010", 7800, 0),
    ("2026-12-10", "S-003", "بيع بنكي — عميل تجريبي ج", "4000", 0, 7800),
    ("2026-12-12", "E-002", "كهرباء وإنترنت", "5300", 850, 0),
    ("2026-12-12", "E-002", "كهرباء وإنترنت", "1000", 0, 850),
    ("2026-12-15", "E-003", "رواتب نصف شهر", "5200", 7000, 0),
    ("2026-12-15", "E-003", "رواتب نصف شهر", "1010", 0, 7000),
    ("2026-12-18", "E-004", "إعلان ممول تجريبي", "5400", 600, 0),
    ("2026-12-18", "E-004", "إعلان ممول تجريبي", "1000", 0, 600),
    ("2026-12-20", "D-001", "مسحوبات مالك تجريبية", "3100", 2000, 0),
    ("2026-12-20", "D-001", "مسحوبات مالك تجريبية", "1000", 0, 2000),
    ("2026-12-22", "S-004", "بيع نقدي — عميل تجريبي د", "1000", 5100, 0),
    ("2026-12-22", "S-004", "بيع نقدي — عميل تجريبي د", "4000", 0, 5100),
]
QUICK_TYPES = ["بيع نقدي / بنكي", "بيع آجل", "شراء نقدي / بنكي", "شراء آجل",
               "مصروف", "تحصيل من عميل", "سداد لمورد", "إيداع رأس مال", "مسحوبات مالك"]
CHECKLIST = [
    "سجّلت كل مبيعات الشهر (نقدي وآجل) وراجعت فواتيرها",
    "سجّلت كل المشتريات ومطابقتها مع فواتير الموردين",
    "سجّلت الإيجار والرواتب والمرافق وكل المصروفات",
    "عددت النقدية بالخزنة وطابقتها مع رصيد حساب النقدية",
    "راجعت كشف البنك وطابقت رصيده مع حساب البنك",
    "راجعت أرصدة العملاء وتابعت المتأخرات",
    "راجعت أرصدة الموردين ومواعيد السداد القادمة",
    "جردت المخزون فعليًا وقارنته بالدفاتر",
    "سجّلت مسحوبات وإيداعات المالك منفصلة عن مصروفات النشاط",
    "راجعت ميزان المراجعة وتأكدت أن الفرق صفر",
    "راجعت ملخّص الأرباح والخسائر وفهمت أسباب النتيجة",
    "حفظت نسخة احتياطية من الملف في مكان آمن",
]

# Row layout constants (shared by formulas)
ACC_FIRST, ACC_LAST = 5, 5 + len(ACCOUNTS) - 1          # chart rows 5..21
JRN_FIRST, JRN_LAST = 5, 5 + len(JOURNAL) - 1 + 20      # journal rows 5..48 (20 spare)
ACC_ROW = {a[0]: ACC_FIRST + i for i, a in enumerate(ACCOUNTS)}


def setup(ws, title, subtitle, widths):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.35
    ws.page_margins.top = ws.page_margins.bottom = 0.45
    ws.print_title_rows = "1:4"
    ws.oddFooter.center.text = "دفاتر بداية المشروع — SAMPLE — أحمد عزت أحمد — صفحة &P من &N"
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    last = get_column_letter(len(widths))
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]; c.value = title; c.font = TITLE_FONT; c.fill = TITLE_FILL; c.alignment = RIGHT
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]; c.value = subtitle; c.font = SUB_FONT; c.fill = TITLE_FILL; c.alignment = RIGHT
    ws.merge_cells(f"A3:{last}3")
    c = ws["A3"]
    c.value = "أصفر = إدخال يدوي · أزرق = معادلة لا تُكتب فوقها · كل البيانات خيالية SAMPLE — أداة تعلّم ومتابعة، ليست إقفالًا كاملًا ولا إقرارًا ضريبيًا ولا تدقيقًا."
    c.font = Font(name="Calibri", size=10, bold=True, color=DEEP)
    c.fill = PatternFill("solid", fgColor="F4ECD7"); c.alignment = RIGHT
    return ws


def header_row(ws, row, labels):
    for i, label in enumerate(labels, start=1):
        c = ws.cell(row=row, column=i, value=label)
        c.font = WHITE_BOLD; c.fill = HEADER_FILL; c.alignment = CENTER; c.border = BORDER
    ws.row_dimensions[row].height = 34
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(labels))}{row}"


def put(ws, row, col, value, *, fill=None, font=NORMAL, fmt=None, align=RIGHT):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font; c.alignment = align; c.border = BORDER
    if fill is not None:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    return c


def build():
    wb = Workbook()

    # ---------- 1) لوحة المتابعة ----------
    ws = wb.active
    ws.title = "لوحة المتابعة"
    setup(ws, "دفاتر بداية المشروع — لوحة المتابعة",
          "مؤشرات وفحوص فرق صفري محسوبة من دليل الحسابات وقيود اليومية. إعداد: أحمد عزت أحمد (محاسب) — بيانات SAMPLE اختيارية. الاصدار 2 — 2026-12-27.",
          [34, 22, 34, 22])
    header_row(ws, 4, ["المؤشر", "القيمة (جنيه)", "فحص التوازن", "الفرق (يجب أن يكون صفرًا)"])
    acc = "'دليل الحسابات'"
    jrn = "'قيود اليومية'"
    rep = "'التقارير'"
    kpis = [
        ("النقدية بالخزنة", f"={acc}!H{ACC_ROW['1000']}"),
        ("البنك", f"={acc}!H{ACC_ROW['1010']}"),
        ("إجمالي النقدية والبنك", f"=B5+B6"),
        ("مستحق من العملاء", f"={acc}!H{ACC_ROW['1100']}"),
        ("مستحق للموردين", f"=-{acc}!H{ACC_ROW['2000']}"),
        ("إجمالي الإيرادات", f"={rep}!B8"),
        ("إجمالي المصروفات", f"={rep}!B17"),
        ("صافي نتيجة الفترة", f"={rep}!B18"),
        ("إجمالي الأصول", f"={rep}!E11"),
    ]
    checks = [
        ("قيود اليومية: مدين − دائن", f"=SUM({jrn}!F{JRN_FIRST}:F{JRN_LAST})-SUM({jrn}!G{JRN_FIRST}:G{JRN_LAST})"),
        ("ميزان المراجعة: مدين − دائن", f"='ميزان المراجعة'!C{ACC_LAST + 3}-'ميزان المراجعة'!D{ACC_LAST + 3}"),
        ("المركز المالي: أصول − (التزامات+ملكية+نتيجة)", f"={rep}!E23"),
        ("ربط النقدية والبنك بالحركة", f"=B7-(({acc}!D{ACC_ROW['1000']}-{acc}!E{ACC_ROW['1000']}+{acc}!F{ACC_ROW['1000']}-{acc}!G{ACC_ROW['1000']})+({acc}!D{ACC_ROW['1010']}-{acc}!E{ACC_ROW['1010']}+{acc}!F{ACC_ROW['1010']}-{acc}!G{ACC_ROW['1010']}))"),
        ("الأرصدة الافتتاحية: مدين − دائن", f"=SUM({acc}!D{ACC_FIRST}:D{ACC_LAST})-SUM({acc}!E{ACC_FIRST}:E{ACC_LAST})"),
    ]
    for i in range(max(len(kpis), len(checks))):
        r = 5 + i
        if i < len(kpis):
            put(ws, r, 1, kpis[i][0], font=BOLD)
            put(ws, r, 2, kpis[i][1], fill=BLUE, fmt=MONEY, align=CENTER)
        if i < len(checks):
            put(ws, r, 3, checks[i][0], font=BOLD)
            put(ws, r, 4, checks[i][1], fill=BLUE, fmt=MONEY, align=CENTER)
    r = 5 + max(len(kpis), len(checks)) + 1
    ws.merge_cells(f"A{r}:D{r}")
    put(ws, r, 1, "كيف تبدأ؟ ١) راجع الأرصدة الافتتاحية في «دليل الحسابات». ٢) جرّب عملية في «الإدخال السريع» لترى القيد الناتج، ثم انسخ سطريه إلى «قيود اليومية». ٣) راقب فحوص الفرق الصفري هنا وفي «ميزان المراجعة» و«التقارير». ٤) في نهاية الشهر امشِ على «قائمة الشهر».",
        font=SMALL)
    ws.row_dimensions[r].height = 52
    ws.sheet_properties.tabColor = GOLD

    # ---------- 2) دليل الحسابات ----------
    ws = wb.create_sheet("دليل الحسابات")
    setup(ws, "دليل الحسابات والأرصدة الافتتاحية",
          "عدّل الأرصدة الافتتاحية الصفراء فقط. الحركة والأرصدة الحالية معادلات من قيود اليومية.",
          [12, 30, 16, 17, 17, 17, 17, 18, 17, 17])
    header_row(ws, 4, ["الكود", "اسم الحساب", "النوع", "افتتاحي مدين", "افتتاحي دائن",
                       "حركة مدين", "حركة دائن", "الرصيد الصافي (مدين +)", "رصيد مدين", "رصيد دائن"])
    for i, (code, name, typ, od, oc) in enumerate(ACCOUNTS):
        r = ACC_FIRST + i
        put(ws, r, 1, code, fill=YELLOW, align=CENTER)
        put(ws, r, 2, name, fill=YELLOW)
        put(ws, r, 3, typ, fill=YELLOW, align=CENTER)
        put(ws, r, 4, od, fill=YELLOW, fmt=MONEY, align=CENTER)
        put(ws, r, 5, oc, fill=YELLOW, fmt=MONEY, align=CENTER)
        put(ws, r, 6, f"=SUMIF({jrn}!D{JRN_FIRST}:D{JRN_LAST},A{r},{jrn}!F{JRN_FIRST}:F{JRN_LAST})", fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 7, f"=SUMIF({jrn}!D{JRN_FIRST}:D{JRN_LAST},A{r},{jrn}!G{JRN_FIRST}:G{JRN_LAST})", fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 8, f"=D{r}-E{r}+F{r}-G{r}", fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 9, f"=MAX(H{r},0)", fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 10, f"=MAX(-H{r},0)", fill=BLUE, fmt=MONEY, align=CENTER)
    r = ACC_LAST + 1
    put(ws, r, 2, "الإجمالي", fill=TOTAL_FILL, font=BOLD)
    for col in (4, 5, 6, 7, 9, 10):
        L = get_column_letter(col)
        put(ws, r, col, f"=SUM({L}{ACC_FIRST}:{L}{ACC_LAST})", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, r + 1, 2, "فرق الأرصدة الافتتاحية (يجب أن يكون صفرًا)", font=BOLD)
    put(ws, r + 1, 4, f"=D{r}-E{r}", fill=BLUE, font=BOLD, fmt=MONEY, align=CENTER)
    dv = DataValidation(type="list", formula1='"أصل,التزام,حقوق ملكية,إيراد,مصروف"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"C{ACC_FIRST}:C{ACC_LAST + 10}")
    ws.sheet_properties.tabColor = DEEP2

    # ---------- 3) الإدخال السريع ----------
    ws = wb.create_sheet("الإدخال السريع")
    setup(ws, "الإدخال السريع — العملية تتحوّل إلى قيد",
          "اختر نوع العملية والمبلغ في الخلايا الصفراء، وستظهر الحسابات المدينة والدائنة. انسخ السطرين الناتجين إلى «قيود اليومية» لترحيلهما فعليًا (حتى لا يتكرر القيد).",
          [14, 22, 16, 15, 15, 30, 15, 15, 16, 16, 14])
    header_row(ws, 4, ["التاريخ", "نوع العملية", "المبلغ", "حساب النقدية/البنك", "حساب المصروف",
                       "البيان", "الحساب المدين", "الحساب الدائن", "مدين", "دائن", "الفرق"])
    examples = [
        ("2026-12-23", "بيع نقدي / بنكي", 2500, "1000", "5500", "مثال: بيع نقدي تجريبي"),
        ("2026-12-23", "مصروف", 400, "1000", "5300", "مثال: فاتورة اتصالات"),
        ("2026-12-24", "تحصيل من عميل", 1200, "1010", "5500", "مثال: تحصيل جزء من عميل"),
    ]
    debit_formula = ('=IF(B{r}="بيع نقدي / بنكي",D{r},IF(B{r}="بيع آجل","1100",'
                     'IF(OR(B{r}="شراء نقدي / بنكي",B{r}="شراء آجل"),"5000",'
                     'IF(B{r}="مصروف",E{r},IF(B{r}="تحصيل من عميل",D{r},'
                     'IF(B{r}="سداد لمورد","2000",IF(B{r}="إيداع رأس مال",D{r},'
                     'IF(B{r}="مسحوبات مالك","3100",""))))))))')
    credit_formula = ('=IF(OR(B{r}="بيع نقدي / بنكي",B{r}="بيع آجل"),"4000",'
                      'IF(B{r}="شراء آجل","2000",IF(B{r}="شراء نقدي / بنكي",D{r},'
                      'IF(B{r}="مصروف",D{r},IF(B{r}="تحصيل من عميل","1100",'
                      'IF(B{r}="سداد لمورد",D{r},IF(B{r}="إيداع رأس مال","3000",'
                      'IF(B{r}="مسحوبات مالك",D{r},""))))))))')
    for i in range(15):
        r = 5 + i
        vals = examples[i] if i < len(examples) else ("", "", "", "1000", "5500", "")
        for col, v in enumerate(vals, start=1):
            put(ws, r, col, v if v != "" else None, fill=YELLOW,
                fmt=MONEY if col == 3 else None, align=CENTER if col != 6 else RIGHT)
        put(ws, r, 7, debit_formula.format(r=r), fill=BLUE, align=CENTER)
        put(ws, r, 8, credit_formula.format(r=r), fill=BLUE, align=CENTER)
        put(ws, r, 9, f"=IF(C{r}=\"\",\"\",C{r})", fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 10, f"=IF(C{r}=\"\",\"\",C{r})", fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 11, f"=IF(C{r}=\"\",\"\",I{r}-J{r})", fill=BLUE, fmt=MONEY, align=CENTER)
    dv = DataValidation(type="list", formula1='"' + ",".join(QUICK_TYPES) + '"', allow_blank=True)
    ws.add_data_validation(dv); dv.add("B5:B19")
    dv2 = DataValidation(type="list", formula1='"1000,1010"', allow_blank=True)
    ws.add_data_validation(dv2); dv2.add("D5:D19")
    dv3 = DataValidation(type="list", formula1='"5000,5100,5200,5300,5400,5500"', allow_blank=True)
    ws.add_data_validation(dv3); dv3.add("E5:E19")
    ws.sheet_properties.tabColor = GOLD

    # ---------- 4) قيود اليومية ----------
    ws = wb.create_sheet("قيود اليومية")
    setup(ws, "قيود اليومية",
          "كل قيد سطران أو أكثر بنفس المرجع، ومجموع المدين يساوي الدائن. عمود «فرق المرجع» يكشف أي قيد غير متوازن.",
          [14, 12, 38, 14, 30, 16, 16, 16, 14])
    header_row(ws, 4, ["التاريخ", "المرجع", "البيان", "كود الحساب", "اسم الحساب", "مدين", "دائن", "فرق المرجع", "الحالة"])
    for i in range(JRN_LAST - JRN_FIRST + 1):
        r = JRN_FIRST + i
        if i < len(JOURNAL):
            date, ref, desc, code, debit, credit = JOURNAL[i]
        else:
            date = ref = desc = code = None
            debit = credit = None
        put(ws, r, 1, date, fill=YELLOW, align=CENTER)
        put(ws, r, 2, ref, fill=YELLOW, align=CENTER)
        put(ws, r, 3, desc, fill=YELLOW)
        put(ws, r, 4, code, fill=YELLOW, align=CENTER)
        put(ws, r, 5, f'=IF(D{r}="","",IFERROR(VLOOKUP(D{r},{acc}!A{ACC_FIRST}:B{ACC_LAST},2,FALSE),"حساب غير معروف"))',
            fill=BLUE)
        put(ws, r, 6, debit, fill=YELLOW, fmt=MONEY, align=CENTER)
        put(ws, r, 7, credit, fill=YELLOW, fmt=MONEY, align=CENTER)
        put(ws, r, 8, f'=IF(B{r}="","",SUMIF(B{JRN_FIRST}:B{JRN_LAST},B{r},F{JRN_FIRST}:F{JRN_LAST})-SUMIF(B{JRN_FIRST}:B{JRN_LAST},B{r},G{JRN_FIRST}:G{JRN_LAST}))',
            fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 9, "مرحل" if i < len(JOURNAL) else None, fill=YELLOW, align=CENTER)
    r = JRN_LAST + 1
    put(ws, r, 3, "إجمالي القيود", fill=TOTAL_FILL, font=BOLD)
    put(ws, r, 6, f"=SUM(F{JRN_FIRST}:F{JRN_LAST})", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, r, 7, f"=SUM(G{JRN_FIRST}:G{JRN_LAST})", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, r + 1, 3, "فرق القيود الكلي (يجب أن يكون صفرًا)", font=BOLD)
    put(ws, r + 1, 6, f"=F{r}-G{r}", fill=BLUE, font=BOLD, fmt=MONEY, align=CENTER)
    codes = ",".join(a[0] for a in ACCOUNTS)
    dv = DataValidation(type="list", formula1=f'"{codes}"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"D{JRN_FIRST}:D{JRN_LAST}")
    dvs = DataValidation(type="list", formula1='"مسودة,مرحل,معكوس"', allow_blank=True)
    ws.add_data_validation(dvs); dvs.add(f"I{JRN_FIRST}:I{JRN_LAST}")
    ws.sheet_properties.tabColor = DEEP2

    # ---------- 5) ميزان المراجعة ----------
    ws = wb.create_sheet("ميزان المراجعة")
    setup(ws, "ميزان المراجعة",
          "أرصدة كل حساب من دليل الحسابات، مصنفة مدينًا أو دائنًا. الإجماليان يجب أن يتساويا.",
          [12, 34, 20, 20])
    header_row(ws, 4, ["الكود", "الحساب", "مدين", "دائن"])
    for i in range(len(ACCOUNTS)):
        r = ACC_FIRST + i
        put(ws, r, 1, f"={acc}!A{r}", fill=BLUE, align=CENTER)
        put(ws, r, 2, f"={acc}!B{r}", fill=BLUE)
        put(ws, r, 3, f"={acc}!I{r}", fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 4, f"={acc}!J{r}", fill=BLUE, fmt=MONEY, align=CENTER)
    r = ACC_LAST + 3
    put(ws, r, 2, "إجمالي ميزان المراجعة", fill=TOTAL_FILL, font=BOLD)
    put(ws, r, 3, f"=SUM(C{ACC_FIRST}:C{ACC_LAST})", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, r, 4, f"=SUM(D{ACC_FIRST}:D{ACC_LAST})", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, r + 1, 2, "الفرق (يجب أن يكون صفرًا)", font=BOLD)
    put(ws, r + 1, 3, f"=C{r}-D{r}", fill=BLUE, font=BOLD, fmt=MONEY, align=CENTER)
    ws.sheet_properties.tabColor = GOLD

    # ---------- 6) التقارير ----------
    ws = wb.create_sheet("التقارير")
    setup(ws, "التقارير الملخّصة — أرباح وخسائر ومركز مالي",
          "ملخّص مبسّط للفهم والمتابعة من نفس القيود، وليس قوائم مالية مدققة.",
          [34, 20, 4, 34, 20])
    # P&L in A:B rows 4..18
    put(ws, 4, 1, "ملخّص الأرباح والخسائر", fill=HEADER_FILL, font=WHITE_BOLD)
    put(ws, 4, 2, "جنيه", fill=HEADER_FILL, font=WHITE_BOLD, align=CENTER)
    pl_rows = [("4000", -1), ("4100", -1)]
    r = 5
    for code, sign in pl_rows:
        put(ws, r, 1, f"={acc}!B{ACC_ROW[code]}", fill=BLUE)
        put(ws, r, 2, f"={sign}*{acc}!H{ACC_ROW[code]}" if sign < 0 else f"={acc}!H{ACC_ROW[code]}",
            fill=BLUE, fmt=MONEY, align=CENTER)
        r += 1
    # rows 5,6 revenue; row 7 spacer label; row 8 total revenue
    put(ws, 7, 1, "المصروفات:", font=BOLD)
    put(ws, 8, 1, "إجمالي الإيرادات", fill=TOTAL_FILL, font=BOLD)
    put(ws, 8, 2, "=SUM(B5:B6)", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    r = 9
    for code in ("5000", "5100", "5200", "5300", "5400", "5500"):
        put(ws, r, 1, f"={acc}!B{ACC_ROW[code]}", fill=BLUE)
        put(ws, r, 2, f"={acc}!H{ACC_ROW[code]}", fill=BLUE, fmt=MONEY, align=CENTER)
        r += 1
    # expenses rows 9..14; totals at 17/18 keep dashboard refs stable
    put(ws, 17, 1, "إجمالي المصروفات", fill=TOTAL_FILL, font=BOLD)
    put(ws, 17, 2, "=SUM(B9:B14)", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, 18, 1, "صافي نتيجة الفترة (ربح + / خسارة −)", fill=TOTAL_FILL, font=BOLD)
    put(ws, 18, 2, "=B8-B17", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, 20, 1, "مستحق من العملاء", font=BOLD)
    put(ws, 20, 2, f"={acc}!H{ACC_ROW['1100']}", fill=BLUE, fmt=MONEY, align=CENTER)
    put(ws, 21, 1, "مستحق للموردين", font=BOLD)
    put(ws, 21, 2, f"=-{acc}!H{ACC_ROW['2000']}", fill=BLUE, fmt=MONEY, align=CENTER)
    # Balance sheet in D:E
    put(ws, 4, 4, "ملخّص المركز المالي", fill=HEADER_FILL, font=WHITE_BOLD)
    put(ws, 4, 5, "جنيه", fill=HEADER_FILL, font=WHITE_BOLD, align=CENTER)
    r = 5
    for code in ("1000", "1010", "1100", "1200", "1300"):
        put(ws, r, 4, f"={acc}!B{ACC_ROW[code]}", fill=BLUE)
        put(ws, r, 5, f"={acc}!H{ACC_ROW[code]}", fill=BLUE, fmt=MONEY, align=CENTER)
        r += 1
    # assets 5..9, row 10 spacer, row 11 total assets
    put(ws, 11, 4, "إجمالي الأصول", fill=TOTAL_FILL, font=BOLD)
    put(ws, 11, 5, "=SUM(E5:E9)", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    r = 12
    for code in ("2000", "2100", "3000", "3100"):
        put(ws, r, 4, f"={acc}!B{ACC_ROW[code]}", fill=BLUE)
        put(ws, r, 5, f"=-{acc}!H{ACC_ROW[code]}", fill=BLUE, fmt=MONEY, align=CENTER)
        r += 1
    # liab/equity 12..15
    put(ws, 16, 4, "نتيجة الفترة (من الأرباح والخسائر)", fill=BLUE)
    put(ws, 16, 5, "=B18", fill=BLUE, fmt=MONEY, align=CENTER)
    put(ws, 22, 4, "التزامات + ملكية + نتيجة الفترة", fill=TOTAL_FILL, font=BOLD)
    put(ws, 22, 5, "=SUM(E12:E16)", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, 23, 4, "فرق توازن المركز المالي (يجب أن يكون صفرًا)", font=BOLD)
    put(ws, 23, 5, "=E11-E22", fill=BLUE, font=BOLD, fmt=MONEY, align=CENTER)
    ws.freeze_panes = "A5"
    ws.sheet_properties.tabColor = DEEP2

    # ---------- 7) قائمة الشهر ----------
    ws = wb.create_sheet("قائمة الشهر")
    setup(ws, "قائمة مراجعة الشهر وحدود الأداة",
          "علّم «تم» في العمود الأصفر عند إنجاز كل خطوة. النسبة تُحسب تلقائيًا.",
          [8, 72, 16, 30])
    header_row(ws, 4, ["#", "الخطوة", "الحالة", "ملاحظة"])
    for i, item in enumerate(CHECKLIST):
        r = 5 + i
        put(ws, r, 1, i + 1, align=CENTER)
        put(ws, r, 2, item)
        put(ws, r, 3, None, fill=YELLOW, align=CENTER)
        put(ws, r, 4, None, fill=YELLOW)
    r = 5 + len(CHECKLIST) + 1
    put(ws, r, 2, "نسبة الإنجاز", font=BOLD)
    put(ws, r, 3, f'=IF(COUNTA(C5:C{4 + len(CHECKLIST)})=0,0,COUNTIF(C5:C{4 + len(CHECKLIST)},"تم")/{len(CHECKLIST)})',
        fill=BLUE, font=BOLD, fmt="0%", align=CENTER)
    dv = DataValidation(type="list", formula1='"تم,قيد التنفيذ,لا ينطبق"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"C5:C{4 + len(CHECKLIST)}")
    notes = [
        "حدود الأداة بصراحة: دفاتر بداية للتعلّم والتنظيم اليومي ومراجعة التوازن.",
        "ليست إقفالًا محاسبيًا كاملًا لنهاية الشهر، ولا إعدادًا أو تقديمًا لأي إقرار ضريبي، ولا تدقيقًا أو مراجعة خارجية.",
        "كل الأسماء والمبالغ خيالية SAMPLE. استبدل الأرصدة الافتتاحية والقيود ببيانات مشروعك الحقيقية على نسختك الخاصة.",
        "قبل أي قرار رسمي راجع محاسبك ومتطلبات جهة التسجيل والضرائب المختصة.",
        "الاصدار 2: في تطبيق الويب بداية فارغة ومسودة وترحيل وعكس وقفل فترة ونسخة JSON. اعداد: احمد عزت احمد — محاسب.",
    ]
    for i, note in enumerate(notes):
        rr = r + 2 + i
        ws.merge_cells(f"A{rr}:D{rr}")
        put(ws, rr, 1, note, font=SMALL)
    ws.sheet_properties.tabColor = GOLD

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "دفاتر بداية المشروع الاصدار 2 — Small Business Starter Books"
    wb.properties.description = "Starter books learning tool: chart of accounts, journal, trial balance, P&L and balance-sheet summary. Fictional SAMPLE data."
    wb.active = wb["لوحة المتابعة"]
    wb.save(OUT)
    print(f"Wrote {OUT} with {len(wb.sheetnames)} sheets: {wb.sheetnames}")


if __name__ == "__main__":
    build()
