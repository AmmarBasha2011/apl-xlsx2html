"""مولّد تلقائياً — مكتبة xlsx2html لـ APL.

مكتبة xlsx2html للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية xlsx2html، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

XLSX2HTML_FUNCS = {
    "كسلسكس_2_هتمل_فورمات_دت_فورمات_تاريخ": "xlsx2html.format.dt.format_date",
    "كسلسكس_2_هتمل_فورمات_دت_فورمات_تاريخ_ووقت": "xlsx2html.format.dt.format_datetime",
    "كسلسكس_2_هتمل_فورمات_دت_فورمات_فرق_زمني": "xlsx2html.format.dt.format_timedelta",
    "كسلسكس_2_هتمل_فورمات_دت_فورمات_وقت": "xlsx2html.format.dt.format_time",
    "كسلسكس_2_هتمل_فورمات_دت_نورماليز_تاريخ_ووقت_فورمات": "xlsx2html.format.dt.normalize_datetime_format",
    "كسلسكس_2_هتمل_فورمات_رقم_باتيرن_بارسير": "xlsx2html.format.number.PatternParser",
    "كسلسكس_2_هتمل_فورمات_رقم_باتيرن_بارسير_ابلي": "xlsx2html.format.number.PatternParser.apply",
    "كسلسكس_2_هتمل_فورمات_رقم_فورمات_ديسيمال": "xlsx2html.format.number.format_decimal",
    "كسلسكس_2_هتمل_فورمات_رقم_كولور_رقم_باتيرن": "xlsx2html.format.number.ColorNumberPattern",
    "كسلسكس_2_هتمل_فورمات_رقم_كولور_رقم_باتيرن_ابلي": "xlsx2html.format.number.ColorNumberPattern.apply",
    "كسلسكس_2_هتمل_فورمات_رقم_كولور_رقم_باتيرن_ابلي_كولور": "xlsx2html.format.number.ColorNumberPattern.apply_color",
    "كسلسكس_2_هتمل_فورمات_فورمات_سيل": "xlsx2html.format.format_cell",
    "كسلسكس_2_هتمل_فورمات_لغة_بارس_لغة_كود": "xlsx2html.format.locale.parse_locale_code",
    "كسلسكس_2_هتمل_فورمات_لغة_يكستراكت_لغة_فروم_فورمات": "xlsx2html.format.locale.extract_locale_from_format",
    "كسلسكس_2_هتمل_فورمات_هيبيرلينك_ريسولف_سيل": "xlsx2html.format.hyperlink.resolve_cell",
    "كسلسكس_2_هتمل_فورمات_هيبيرلينك_ريسولف_هيبيرلينك_فورمولا": "xlsx2html.format.hyperlink.resolve_hyperlink_formula",
    "كسلسكس_2_هتمل_فورمات_هيبيرلينك_فورمات_هيبيرلينك": "xlsx2html.format.hyperlink.format_hyperlink",
    "كسلسكس_2_هتمل_فورمات_هيبيرلينك_هيبيرلينك_نوع": "xlsx2html.format.hyperlink.HyperlinkType",
    "كسلسكس_2_هتمل_كسلس_2_هتمل": "xlsx2html.xls2html",
    "كسلسكس_2_هتمل_كور_جلب_بوردير_ستيل_فروم_سيل": "xlsx2html.core.get_border_style_from_cell",
    "كسلسكس_2_هتمل_كور_جلب_ستيليس_فروم_سيل": "xlsx2html.core.get_styles_from_cell",
    "كسلسكس_2_هتمل_كور_جلب_سيل_يد": "xlsx2html.core.get_cell_id",
    "كسلسكس_2_هتمل_كور_جلب_شيت": "xlsx2html.core.get_sheet",
    "كسلسكس_2_هتمل_كور_ريندير_اترس": "xlsx2html.core.render_attrs",
    "كسلسكس_2_هتمل_كور_ريندير_بيانات_إلى_هتمل": "xlsx2html.core.render_data_to_html",
    "كسلسكس_2_هتمل_كور_ريندير_تابل": "xlsx2html.core.render_table",
    "كسلسكس_2_هتمل_كور_ريندير_ينلين_ستيليس": "xlsx2html.core.render_inline_styles",
    "كسلسكس_2_هتمل_كور_كسلسكس_2_هتمل": "xlsx2html.core.xlsx2html",
    "كسلسكس_2_هتمل_كور_نورماليز_كولور": "xlsx2html.core.normalize_color",
    "كسلسكس_2_هتمل_كور_وركشيت_إلى_بيانات": "xlsx2html.core.worksheet_to_data",
    "كسلسكس_2_هتمل_كور_يماج_إلى_بيانات": "xlsx2html.core.image_to_data",
    "كسلسكس_2_هتمل_كور_يماجيس_إلى_بيانات": "xlsx2html.core.images_to_data",
    "كسلسكس_2_هتمل_وتيلس_سيل_بارس_سيل_لوكاتيون": "xlsx2html.utils.cell.parse_cell_location",
    "كسلسكس_2_هتمل_وتيلس_يماج_بايتات_إلى_داتاوري": "xlsx2html.utils.image.bytes_to_datauri",
    "كسلسكس_2_هتمل_وتيلس_يماج_ملف_نوت_فاوند_خطأ": "xlsx2html.utils.image.FileNotFoundError",
}

XLSX2HTML_CONSTS = {
    "كسلسكس_2_هتمل_فورمات_LC_TIME": "xlsx2html.format.LC_TIME",
    "كسلسكس_2_هتمل_فورمات_LC_نوميريك": "xlsx2html.format.LC_NUMERIC",
    "كسلسكس_2_هتمل_فورمات_دت_LC_TIME": "xlsx2html.format.dt.LC_TIME",
    "كسلسكس_2_هتمل_فورمات_رقم_LC_نوميريك": "xlsx2html.format.number.LC_NUMERIC",
    "كسلسكس_2_هتمل_كور_HTML_تيمبلات": "xlsx2html.core.HTML_TEMPLATE",
    "كسلسكس_2_هتمل_كور_وبينبيكسل_24": "xlsx2html.core.OPENPYXL_24",
    "كسلسكس_2_هتمل_كومبات_وبينبيكسل_24": "xlsx2html.compat.OPENPYXL_24",
}

IMPORT_MODULES = ['xlsx2html', 'xlsx2html.compat', 'xlsx2html.core', 'xlsx2html.format', 'xlsx2html.format.dt', 'xlsx2html.format.hyperlink', 'xlsx2html.format.locale', 'xlsx2html.format.number', 'xlsx2html.utils.cell', 'xlsx2html.utils.image']
IMPORT_CHECK = r"(?<![\w.])(?:xlsx2html)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

XLSX2HTML_HELP = [
    "# xlsx2html - مكتبة xlsx2html للغة APL",
]

_XLSX2HTML_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _xlsx2html_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in XLSX2HTML_CONSTS:
        return XLSX2HTML_CONSTS[word]
    if word in XLSX2HTML_FUNCS:
        return XLSX2HTML_FUNCS[word] + (open_paren or "")
    return match.group(0)


def XLSX2HTML_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _XLSX2HTML_TOKEN.sub(_xlsx2html_replace, text)
