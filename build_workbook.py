#!/usr/bin/env python3
"""Build small-business-starter-books.xlsx — 11 Arabic RTL sheets, Home first and guide last.

Yellow cells are inputs, blue cells are formulas. All data is fictional SAMPLE.
Run: python3 build_workbook.py
"""
from datetime import date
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
    "سجلت كل مبيعات الشهر (نقدي وآجل) وراجعت فواتيرها",
    "سجلت كل المشتريات وطابقتها مع فواتير الموردين",
    "سجلت الإيجار والرواتب والمرافق وكل المصروفات",
    "عددت النقدية بالخزنة وطابقتها مع رصيد حساب النقدية",
    "راجعت كشف البنك وطابقت رصيده مع حساب البنك",
    "راجعت أرصدة العملاء وتابعت المتأخرات",
    "راجعت أرصدة الموردين ومواعيد السداد القادمة",
    "جردت المخزون فعليًا وقارنته بالدفاتر",
    "سجلت مسحوبات وإيداعات المالك منفصلة عن مصروفات النشاط",
    "راجعت ميزان المراجعة وتأكدت أن الفرق صفر",
    "راجعت ملخص الأرباح والخسائر وفهمت أسباب النتيجة",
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
    ws.oddFooter.center.text = "دفاتر بداية المشروع، بيانات تجريبية SAMPLE، أحمد عزت أحمد، صفحة &P من &N"
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    last = get_column_letter(len(widths))
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]; c.value = title; c.font = TITLE_FONT; c.fill = TITLE_FILL; c.alignment = RIGHT
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]; c.value = subtitle; c.font = SUB_FONT; c.fill = TITLE_FILL; c.alignment = RIGHT
    prev = get_column_letter(max(1, len(widths) - 1))
    ws.merge_cells(f"A3:{prev}3")
    c = ws["A3"]
    c.value = "الأصفر للإدخال، والأزرق للمعادلات فلا تكتب فوقه. كل البيانات خيالية وموسومة SAMPLE. هذه أداة تعلم ومتابعة، وليست إقفالًا كاملًا ولا إقرارًا ضريبيًا ولا تدقيقًا."
    c.font = Font(name="Calibri", size=10, bold=True, color=DEEP)
    c.fill = PatternFill("solid", fgColor="F4ECD7"); c.alignment = RIGHT
    home = ws.cell(row=3, column=len(widths), value="الرئيسية")
    home.hyperlink = "#'الرئيسية'!A1"; home.font = Font(name="Calibri", size=11, bold=True, color="1D5FAE", underline="single")
    home.alignment = CENTER
    return ws


def header_row(ws, row, labels):
    for i, label in enumerate(labels, start=1):
        c = ws.cell(row=row, column=i, value=label)
        c.font = WHITE_BOLD; c.fill = HEADER_FILL; c.alignment = CENTER; c.border = BORDER
    ws.row_dimensions[row].height = 34
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(labels))}{row}"


def put(ws, row, col, value, *, fill=None, font=NORMAL, fmt=None, align=RIGHT):
    if isinstance(value, str) and len(value) == 10 and value[4] == "-" and value[7] == "-":
        try:
            value = date.fromisoformat(value)
            fmt = fmt or "dd/mm/yyyy"
        except ValueError:
            pass
    c = ws.cell(row=row, column=col, value=value)
    c.font = font; c.alignment = align; c.border = BORDER
    if fill is not None:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    return c


def build():
    wb = Workbook()


    # ---------- الرئيسية Home ----------
    ws = wb.active
    ws.title = "الرئيسية"
    setup(ws, "دفاتر بداية المشروع — الرئيسية",
          "الإصدار 4: بنود مفتوحة، وقواعد تصنيف اقتراحية، ومقارنة شهر بشهر، مع قوالب متكررة وتوقع نقدية وموازنة ومطابقة وحالة الدفاتر. إعداد: أحمد عزت أحمد (محاسب). البيانات التجريبية (SAMPLE) اختيارية وخيالية.",
          [34, 58, 24])
    header_row(ws, 4, ["الشيت", "يستخدم في ماذا", "رابط"])
    home_rows = [
        ("لوحة المتابعة", "مؤشرات وفحوصات مطابقة يجب أن يكون فرقها صفرًا"),
        ("دليل الحسابات", "حسابات وأرصدة افتتاحية وحركة"),
        ("الإدخال السريع", "عملية يومية تتحول إلى قيد متوازن"),
        ("قيود اليومية", "سطور القيود وفرق كل مرجع"),
        ("ميزان المراجعة", "المدين والدائن والفرق الذي يجب أن يكون صفرًا"),
        ("التقارير الملخصة", "الأرباح والخسائر والمركز المالي والعملاء والموردون"),
        ("التخطيط والمطابقة", "القوالب المتكررة وتوقع ثمانية أسابيع والموازنة الشهرية ومطابقة النقدية والبنك"),
        ("البنود المفتوحة والقواعد", "أسئلة لم تحسم بمسؤول وموعد، وقواعد تصنيف اقتراحية، ومقارنة شهر بالشهر السابق"),
        ("قائمة الشهر", "خطوات مراجعة الشهر وحدود الأداة"),
        ("دليل الاستخدام", "شرح البدء والعمل اليومي والحدود"),
    ]
    for i, (name, use) in enumerate(home_rows):
        r = 5 + i
        put(ws, r, 1, name, font=BOLD)
        put(ws, r, 2, use)
        c = put(ws, r, 3, "افتح الشيت", align=CENTER)
        c.hyperlink = f"#'{name}'!A1"
        c.font = Font(name="Calibri", size=11, bold=True, color="1D5FAE", underline="single")
    ws.sheet_properties.tabColor = GOLD

    # ---------- 1) لوحة المتابعة ----------
    ws = wb.create_sheet("لوحة المتابعة")
    setup(ws, "دفاتر بداية المشروع — لوحة المتابعة",
          "مؤشرات وفحوصات مطابقة يجب أن يكون فرقها صفرًا محسوبة من دليل الحسابات وقيود اليومية. إعداد: أحمد عزت أحمد (محاسب) — بيانات SAMPLE اختيارية. الإصدار 4 — 01/01/2027.",
          [34, 22, 34, 22])
    header_row(ws, 4, ["المؤشر", "القيمة (جنيه)", "فحص التوازن", "الفرق (يجب أن يكون صفرًا)"])
    acc = "'دليل الحسابات'"
    jrn = "'قيود اليومية'"
    rep = "'التقارير الملخصة'"
    kpis = [
        ("النقدية بالخزنة", f"={acc}!H{ACC_ROW['1000']}"),
        ("البنك", f"={acc}!H{ACC_ROW['1010']}"),
        ("إجمالي النقدية والبنك", f"=B5+B6"),
        ("المستحق من العملاء", f"={acc}!H{ACC_ROW['1100']}"),
        ("المستحق للموردين", f"=-{acc}!H{ACC_ROW['2000']}"),
        ("إجمالي الإيرادات", f"={rep}!B8"),
        ("إجمالي المصروفات", f"={rep}!B17"),
        ("صافي نتيجة الفترة", f"={rep}!B18"),
        ("إجمالي الأصول", f"={rep}!E11"),
    ]
    checks = [
        ("قيود اليومية: مدين − دائن", f"=SUM({jrn}!F{JRN_FIRST}:F{JRN_LAST})-SUM({jrn}!G{JRN_FIRST}:G{JRN_LAST})"),
        ("ميزان المراجعة: مدين − دائن", f"='ميزان المراجعة'!C{ACC_LAST + 3}-'ميزان المراجعة'!D{ACC_LAST + 3}"),
        ("المركز المالي: أصول − (التزامات+ملكية+نتيجة)", f"={rep}!E23"),
        ("مطابقة النقدية والبنك مع حركة القيود", f"=B7-(({acc}!D{ACC_ROW['1000']}-{acc}!E{ACC_ROW['1000']}+{acc}!F{ACC_ROW['1000']}-{acc}!G{ACC_ROW['1000']})+({acc}!D{ACC_ROW['1010']}-{acc}!E{ACC_ROW['1010']}+{acc}!F{ACC_ROW['1010']}-{acc}!G{ACC_ROW['1010']}))"),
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
    put(ws, r, 1, "كيف تبدأ؟ ١) راجع الأرصدة الافتتاحية في «دليل الحسابات». ٢) جرب عملية في «الإدخال السريع» لترى القيد الناتج، ثم انسخ سطريه إلى «قيود اليومية». ٣) راقب فحوص الفرق الصفري هنا وفي «ميزان المراجعة» و«التقارير الملخصة». ٤) في نهاية الشهر امشِ على «قائمة الشهر».",
        font=SMALL)
    ws.row_dimensions[r].height = 52
    ws.sheet_properties.tabColor = GOLD

    # ---------- 2) دليل الحسابات ----------
    ws = wb.create_sheet("دليل الحسابات")
    setup(ws, "دليل الحسابات والأرصدة الافتتاحية",
          "عدل الأرصدة الافتتاحية في الخلايا الصفراء فقط. الحركة والأرصدة الحالية معادلات من قيود اليومية.",
          [12, 30, 16, 17, 17, 17, 17, 18, 17, 17])
    header_row(ws, 4, ["الكود", "اسم الحساب", "النوع", "رصيد افتتاحي مدين", "رصيد افتتاحي دائن",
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
    setup(ws, "الإدخال السريع — العملية تتحول إلى قيد",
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

    # ---------- 6) التقارير الملخصة ----------
    ws = wb.create_sheet("التقارير الملخصة")
    setup(ws, "التقارير الملخصة — أرباح وخسائر ومركز مالي",
          "ملخص مبسط للفهم والمتابعة من نفس القيود، وليس قوائم مالية مدققة.",
          [34, 20, 4, 34, 20])
    # P&L in A:B rows 4..18
    put(ws, 4, 1, "ملخص الأرباح والخسائر", fill=HEADER_FILL, font=WHITE_BOLD)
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
    put(ws, 20, 1, "المستحق من العملاء", font=BOLD)
    put(ws, 20, 2, f"={acc}!H{ACC_ROW['1100']}", fill=BLUE, fmt=MONEY, align=CENTER)
    put(ws, 21, 1, "المستحق للموردين", font=BOLD)
    put(ws, 21, 2, f"=-{acc}!H{ACC_ROW['2000']}", fill=BLUE, fmt=MONEY, align=CENTER)
    # Balance sheet in D:E
    put(ws, 4, 4, "ملخص المركز المالي", fill=HEADER_FILL, font=WHITE_BOLD)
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
    put(ws, 22, 4, "الالتزامات وحقوق الملكية ونتيجة الفترة", fill=TOTAL_FILL, font=BOLD)
    put(ws, 22, 5, "=SUM(E12:E16)", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, 23, 4, "فرق توازن المركز المالي (يجب أن يكون صفرًا)", font=BOLD)
    put(ws, 23, 5, "=E11-E22", fill=BLUE, font=BOLD, fmt=MONEY, align=CENTER)
    ws.freeze_panes = "A5"
    ws.sheet_properties.tabColor = DEEP2


    # ---------- التخطيط والمطابقة v3 ----------
    ws = wb.create_sheet("التخطيط والمطابقة")
    setup(ws, "التخطيط والمطابقة",
          "قوالب متكررة، وتوقع نقدية لثمانية أسابيع، وموازنة شهرية، ومطابقة بنك. الأصفر للإدخال والأزرق للمعادلات، وكل البيانات تجريبية (SAMPLE).",
          [30, 18, 18, 18, 18, 18, 22])
    header_row(ws, 4, ["اسم القالب المتكرر (SAMPLE)", "المبلغ", "التكرار", "الموعد التالي", "الاتجاه: مبلغ داخل أو مبلغ خارج", "الحالة", "ملحوظة"])
    recurring = [("إيجار المحل SAMPLE", 5000, "شهري", "2027-01-05", "مبلغ خارج"),
                 ("مرافق واتصالات SAMPLE", 850, "شهري", "2027-01-08", "مبلغ خارج"),
                 ("بيع نقدي متكرر SAMPLE", 6000, "شهري", "2027-01-15", "مبلغ داخل")]
    for i, (name, amt, freq, due, direction) in enumerate(recurring):
        r = 5 + i
        put(ws, r, 1, name, fill=YELLOW); put(ws, r, 2, amt, fill=YELLOW, fmt=MONEY, align=CENTER)
        put(ws, r, 3, freq, fill=YELLOW, align=CENTER); put(ws, r, 4, due, fill=YELLOW, align=CENTER)
        put(ws, r, 5, direction, fill=YELLOW, align=CENTER)
        put(ws, r, 6, f'=IF(D{r}="","",IF(D{r}<TODAY(),"فات موعده",IF(D{r}<=TODAY()+7,"موعد قريب","مجدول")))', fill=BLUE, align=CENTER)
        put(ws, r, 7, "ينشئ مسودة في التطبيق ولا يرحل أي قيد وحده")
    put(ws, 9, 1, "توقع النقدية لثمانية أسابيع بدءا من 29/12/2026، بيانات تجريبية (SAMPLE)", font=BOLD)
    put(ws, 9, 2, "الحد الأدنى الآمن للنقدية", font=BOLD); put(ws, 9, 3, 5000, fill=YELLOW, fmt=MONEY, align=CENTER)
    header_row(ws, 10, ["الأسبوع", "رصيد أول الأسبوع", "المبالغ الداخلة المتوقعة", "المبالغ الخارجة المتوقعة", "صافي الحركة", "الرصيد المتوقع في نهاية الأسبوع", "تنبيه"])
    forecast_in = [0, 4000, 6000, 0, 0, 0, 6000, 0]
    forecast_out = [0, 5850, 0, 7000, 0, 5850, 0, 0]
    for i in range(8):
        r = 11 + i
        put(ws, r, 1, i + 1, align=CENTER)
        put(ws, r, 2, "='لوحة المتابعة'!B7" if i == 0 else f"=F{r-1}", fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 3, forecast_in[i], fill=YELLOW, fmt=MONEY, align=CENTER)
        put(ws, r, 4, forecast_out[i], fill=YELLOW, fmt=MONEY, align=CENTER)
        put(ws, r, 5, f"=C{r}-D{r}", fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 6, f"=B{r}+E{r}", fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 7, f'=IF(F{r}<$C$9,"تحت الحد الأدنى الآمن","فوق الحد الأدنى الآمن")', fill=BLUE, align=CENTER)
    put(ws, 19, 1, "أدنى رصيد متوقع في نهاية الأسبوع", font=BOLD); put(ws, 19, 6, "=MIN(F11:F18)", fill=BLUE, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, 20, 1, "فحص التوقع: الرصيد في نهاية آخر أسبوع − (رصيد البداية + المبالغ الداخلة − المبالغ الخارجة)", font=BOLD)
    put(ws, 20, 6, "=F18-(B11+SUM(C11:C18)-SUM(D11:D18))", fill=BLUE, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, 22, 1, "الموازنة الشهرية مقابل الفعلي، ديسمبر، بيانات تجريبية (SAMPLE)", font=BOLD)
    header_row(ws, 23, ["الحساب", "الموازنة الشهرية", "المبلغ الفعلي", "المتبقي من الموازنة الشهرية", "نسبة الاستهلاك", "الحالة", "الكود"])
    budgets = [("4000", 25000), ("5000", 10000), ("5100", 5000), ("5200", 14000), ("5300", 1000), ("5400", 1000)]
    acc_names = {a[0]: a[1] for a in ACCOUNTS}
    for i, (code, budget) in enumerate(budgets):
        r = 24 + i; ar = ACC_ROW[code]
        put(ws, r, 1, acc_names[code]); put(ws, r, 2, budget, fill=YELLOW, fmt=MONEY, align=CENTER)
        actual = f"='دليل الحسابات'!G{ar}-'دليل الحسابات'!F{ar}" if code.startswith("4") else f"='دليل الحسابات'!F{ar}-'دليل الحسابات'!G{ar}"
        put(ws, r, 3, actual, fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 4, f"=B{r}-C{r}", fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 5, f"=IF(B{r}=0,0,C{r}/B{r})", fill=BLUE, fmt="0.0%", align=CENTER)
        put(ws, r, 6, f'=IF(C{r}>B{r},"تجاوز الموازنة",IF(E{r}>=0.9,"قريب من حد الموازنة","داخل الموازنة"))', fill=BLUE, align=CENTER)
        put(ws, r, 7, code, align=CENTER)
    put(ws, 31, 1, "مطابقة بنك تجريبية (SAMPLE) حتى 31/12/2026", font=BOLD)
    recon_rows = [("رصيد البنك الافتتاحي", f"='دليل الحسابات'!D{ACC_ROW['1010']}-'دليل الحسابات'!E{ACC_ROW['1010']}"),
                  ("صافي مبلغ الحركات المطابقة", 2800),
                  ("الرصيد المطابق", "=B32+B33"),
                  ("رصيد كشف البنك المدخل", 42800),
                  ("فرق المطابقة (رصيد الكشف − الرصيد المطابق)", "=B35-B34"),
                  ("رصيد البنك في الدفاتر", f"='دليل الحسابات'!H{ACC_ROW['1010']}"),
                  ("المبلغ غير المطابق (رصيد الدفاتر − الرصيد المطابق)", "=B37-B34"),
                  ("فحص مطابقة: رصيد الدفاتر − (الرصيد المطابق + المبلغ غير المطابق)", "=B37-(B34+B38)")]
    for i, (label, value) in enumerate(recon_rows):
        r = 32 + i
        put(ws, r, 1, label, font=BOLD)
        fill = YELLOW if isinstance(value, (int, float)) else BLUE
        put(ws, r, 2, value, fill=fill, fmt=MONEY, align=CENTER)
    put(ws, 40, 1, "لا تغلق المطابقة إلا إذا كان فرق المطابقة صفرًا. وحالة الدفاتر في التطبيق تنبيه للمتابعة فقط، وليست حكم تدقيق.", font=SMALL)
    ws.sheet_properties.tabColor = GOLD


    # ---------- البنود المفتوحة والقواعد v4 ----------
    ws = wb.create_sheet("البنود المفتوحة والقواعد")
    setup(ws, "البنود المفتوحة وقواعد التصنيف ومقارنة الفترات",
          "سجل كل سؤال لم يحسم بسؤال ومسؤول وموعد، ووثق الحل بدل حذف البند. وقواعد التصنيف تقترح فقط ولا ترحل أي قيد. الأصفر للإدخال والأزرق للمعادلات، وكل البيانات تجريبية (SAMPLE). الإصدار 4.",
          [20, 15, 15, 20, 34, 16, 15, 14, 30])
    header_row(ws, 4, ["النوع", "التاريخ", "المبلغ", "الطرف", "السؤال المطلوب حسمه", "المسؤول", "موعد الحسم", "الحالة", "الحل الموثق أو الخطوة التالية"])
    open_items = [
        ("مستند ناقص", "2026-12-18", 600, "منصة إعلان SAMPLE", "أين إيصال الإعلان الممول؟", "أحمد", "2026-12-28", "مفتوح", "طلب صورة الإيصال من المنصة"),
        ("دفعة في الطريق", "2026-12-22", 1200, "منصة بيع SAMPLE", "هل وصلت الدفعة المعلقة إلى البنك؟", "أحمد", "2027-01-05", "مفتوح", "مطابقة كشف البنك أول يناير"),
        ("مالك دفع من جيبه", "2026-12-20", 350, "المالك SAMPLE", "هل يعوض المالك أم يعد إيداع رأس مال؟", "المالك", "2027-01-10", "مفتوح", "حسم المعاملة قبل أي قيد"),
        ("اشتباه تكرار", "2026-12-12", 850, "شركة مرافق SAMPLE", "هل سجلت فاتورة الكهرباء مرتين؟", "أحمد", "2026-12-20", "محسوم", "روجعت الفاتورة ووجد قيد واحد فقط"),
    ]
    for i, item in enumerate(open_items):
        r = 5 + i
        for c, v in enumerate(item, start=1):
            put(ws, r, c, v, fill=YELLOW, fmt=MONEY if c == 3 else None,
                align=CENTER if c in (1, 2, 3, 6, 7, 8) else RIGHT)
    dv = DataValidation(type="list", formula1='"مفتوح,محسوم"', allow_blank=True)
    ws.add_data_validation(dv); dv.add("H5:H8")
    summary = [
        ("عدد البنود المفتوحة", '=COUNTIF(H5:H8,"مفتوح")', "0"),
        ("مبلغ البنود المفتوحة", '=SUMIF(H5:H8,"مفتوح",C5:C8)', MONEY),
        ("عدد البنود التي فات موعد حسمها", '=SUMPRODUCT((H5:H8="مفتوح")*(G5:G8<TODAY()))', "0"),
        ("فحص صفر: الإجمالي ناقص المفتوح والمحسوم", '=SUM(C5:C8)-SUMIF(H5:H8,"مفتوح",C5:C8)-SUMIF(H5:H8,"محسوم",C5:C8)', MONEY),
    ]
    for i, (label, formula, fmt) in enumerate(summary):
        r = 10 + i
        put(ws, r, 1, label, font=BOLD)
        ws.merge_cells(f"A{r}:B{r}")
        put(ws, r, 3, formula, fill=BLUE, font=BOLD, fmt=fmt, align=CENTER)
    put(ws, 15, 1, "قواعد تصنيف اقتراحية، تقترح فقط ولا ترحل أي قيد", font=BOLD)
    header_row(ws, 16, ["الكلمة المفتاحية", "نوع العملية المقترح", "الحساب المقترح", "اسم الحساب", "نشطة", "مطابقة للنص التجريبي", "", "", ""])
    rules = [("كهرباء", "مصروف", "5300", "مرافق واتصالات"), ("إيجار", "مصروف", "5100", "إيجار"),
             ("إعلان", "مصروف", "5400", "تسويق وإعلان"), ("بيع", "بيع نقدي / بنكي", "4000", "إيرادات المبيعات")]
    for i, (kw, typ, code, name) in enumerate(rules):
        r = 17 + i
        put(ws, r, 1, kw, fill=YELLOW, align=CENTER); put(ws, r, 2, typ, fill=YELLOW, align=CENTER)
        put(ws, r, 3, code, fill=YELLOW, align=CENTER); put(ws, r, 4, name)
        put(ws, r, 5, "نعم", fill=YELLOW, align=CENTER)
        put(ws, r, 6, f'=IF($B$22="","",IF(ISNUMBER(SEARCH(A{r},$B$22)),"مطابقة",""))', fill=BLUE, align=CENTER)
    put(ws, 22, 1, "نص تجريبي لاختبار القواعد", font=BOLD)
    put(ws, 22, 2, "فاتورة كهرباء المحل", fill=YELLOW)
    ws.merge_cells("B22:E22")
    put(ws, 24, 1, "مقارنة ديسمبر 2026 بنوفمبر 2026 من حركة القيود، بيانات تجريبية (SAMPLE)", font=BOLD)
    header_row(ws, 25, ["الحساب", "الكود", "النوع", "الشهر الحالي", "الشهر السابق", "الفرق", "نسبة التغير", "", ""])
    cmp_codes = ["4000", "4100", "5000", "5100", "5200", "5300", "5400", "5500"]
    for i, code in enumerate(cmp_codes):
        r = 26 + i; ar = ACC_ROW[code]
        name, typ = acc_names[code], ("إيراد" if code.startswith("4") else "مصروف")
        put(ws, r, 1, name); put(ws, r, 2, code, align=CENTER); put(ws, r, 3, typ, align=CENTER)
        cur = f"='دليل الحسابات'!G{ar}-'دليل الحسابات'!F{ar}" if typ == "إيراد" else f"='دليل الحسابات'!F{ar}-'دليل الحسابات'!G{ar}"
        put(ws, r, 4, cur, fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 5, 0, fill=YELLOW, fmt=MONEY, align=CENTER)
        put(ws, r, 6, f"=D{r}-E{r}", fill=BLUE, fmt=MONEY, align=CENTER)
        put(ws, r, 7, f'=IF(E{r}=0,"غير متاحة",F{r}/ABS(E{r}))', fill=BLUE, fmt="0.0%", align=CENTER)
    put(ws, 34, 1, "صافي النتيجة", font=BOLD)
    put(ws, 34, 4, "=SUM(D26:D27)-SUM(D28:D33)", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, 34, 5, "=SUM(E26:E27)-SUM(E28:E33)", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, 34, 6, "=D34-E34", fill=TOTAL_FILL, font=BOLD, fmt=MONEY, align=CENTER)
    put(ws, 35, 1, "فحص صفر: مجموع فروق الحسابات ناقص فرق الإجماليات", font=BOLD)
    ws.merge_cells("A35:E35")
    put(ws, 35, 6, "=SUM(F26:F33)-((SUM(D26:D33))-(SUM(E26:E33)))", fill=BLUE, font=BOLD, fmt=MONEY, align=CENTER)
    ws.sheet_properties.tabColor = GOLD

    # ---------- 7) قائمة الشهر ----------
    ws = wb.create_sheet("قائمة الشهر")
    setup(ws, "قائمة مراجعة الشهر وحدود الأداة",
          "علم على «تم» في العمود الأصفر عند إنجاز كل خطوة. نسبة الإنجاز تحسب تلقائيًا.",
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
        "حدود هذه الأداة بوضوح: دفاتر بداية للتعلم والتنظيم اليومي ومراجعة التوازن.",
        "ليست إقفالًا محاسبيًا كاملًا لنهاية الشهر، ولا إعدادًا أو تقديمًا لأي إقرار ضريبي، ولا تدقيقًا أو مراجعة خارجية.",
        "كل الأسماء والمبالغ خيالية SAMPLE. استبدل الأرصدة الافتتاحية والقيود ببيانات مشروعك الحقيقية في نسختك الخاصة.",
        "قبل أي قرار رسمي راجع محاسبك ومتطلبات جهة التسجيل والضرائب المختصة.",
        "الإصدار 4: بنود مفتوحة وقواعد تصنيف اقتراحية ومقارنة شهر بشهر، مع قوالب متكررة وتوقع نقدية وموازنة ومطابقة وحالة الدفاتر وبداية فارغة ومسودات وترحيل وقيود عكسية وقفل فترة ونسخة احتياطية (JSON). إعداد: أحمد عزت أحمد، محاسب.",
    ]
    for i, note in enumerate(notes):
        rr = r + 2 + i
        ws.merge_cells(f"A{rr}:D{rr}")
        put(ws, rr, 1, note, font=SMALL)
    ws.sheet_properties.tabColor = GOLD


    # ---------- دليل الاستخدام (اخر شيت) ----------
    ws = wb.create_sheet("دليل الاستخدام")
    setup(ws, "دليل الاستخدام",
          "ابدأ من ورقة الرئيسية، وارجع إليها من الرابط في أعلى كل ورقة. الأصفر للإدخال والأزرق للمعادلات.",
          [8, 86, 24])
    header_row(ws, 4, ["#", "الخطوة", "الشيت"])
    guide_rows = [
        ("راجع دليل الحسابات وأدخل الأرصدة الافتتاحية حتى يصبح الفرق صفرًا", "دليل الحسابات"),
        ("جرب عملية في الإدخال السريع وافهم المدين والدائن قبل نسخ سطري القيد", "الإدخال السريع"),
        ("سجل القيود في قيود اليومية وراقب فرق كل مرجع وميزان المراجعة", "قيود اليومية"),
        ("راجع الأرباح والخسائر والمركز المالي والعملاء والموردين", "التقارير الملخصة"),
        ("أنشئ قوالب متكررة في التطبيق وأنشئ المسودات المستحقة ثم راجعها قبل الترحيل", "التخطيط والمطابقة"),
        ("حدث توقع النقدية لثمانية أسابيع، وراجع الحد الأدنى الآمن للنقدية والمبالغ المتوقعة أسبوعيًا", "التخطيط والمطابقة"),
        ("قارن الموازنة الشهرية بالمبلغ الفعلي قبل تجاوز حد الموازنة", "التخطيط والمطابقة"),
        ("طابق النقدية أو البنك بالتعليم على الحركات التي ظهرت، ولا تغلق المطابقة إلا إذا كان الفرق صفرًا", "التخطيط والمطابقة"),
        ("اكتب مرجع المستند لكل قيد مهم وراجع القيود ذات المستندات المفقودة في التطبيق", "قيود اليومية"),
        ("سجل البنود المفتوحة بسؤال ومسؤول وموعد ووثق الحل بدل حذف البند", "البنود المفتوحة والقواعد"),
        ("قواعد التصنيف تقترح فقط، فراجع الاقتراح قبل تطبيقه ولا ترحل أي قيد وحده", "البنود المفتوحة والقواعد"),
        ("قارن الشهر بالشهر السابق وراجع الحسابات التي تغيرت كثيرا", "البنود المفتوحة والقواعد"),
        ("في نهاية الشهر أكمل قائمة مراجعة الشهر، واحفظ نسخة احتياطية، واقفل الشهر في التطبيق", "قائمة الشهر"),
        ("حدود الأداة: تنظيم وتعلم ومراجعة توازن القيود، وليست إقفالًا كاملًا ولا تقديمًا لأي ضريبة ولا تدقيقًا", "قائمة الشهر"),
    ]
    for i, (step, sheet) in enumerate(guide_rows):
        r = 5 + i
        put(ws, r, 1, i + 1, align=CENTER); put(ws, r, 2, step)
        c = put(ws, r, 3, sheet, align=CENTER)
        c.hyperlink = f"#'{sheet}'!A1"
        c.font = Font(name="Calibri", size=11, bold=True, color="1D5FAE", underline="single")
    ws.sheet_properties.tabColor = DEEP2

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "دفاتر بداية المشروع الإصدار 4 — Small Business Starter Books"
    wb.properties.description = "Starter books learning tool: chart of accounts, journal, trial balance, P&L and balance-sheet summary. Fictional SAMPLE data."
    wb.active = wb["الرئيسية"]
    wb.save(OUT)
    print(f"Wrote {OUT} with {len(wb.sheetnames)} sheets: {wb.sheetnames}")


if __name__ == "__main__":
    build()
