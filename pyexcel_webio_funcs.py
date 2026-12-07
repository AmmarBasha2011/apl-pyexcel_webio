"""مولّد تلقائياً — مكتبة pyexcel_webio لـ APL.

مكتبة pyexcel_webio للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية pyexcel_webio، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

PYEXCEL_WEBIO_FUNCS = {
    "بيكسيل_ويبيو_دومي_فونك": "pyexcel_webio.dummy_func",
    "بيكسيل_ويبيو_ماك_ريسبونس": "pyexcel_webio.make_response",
    "بيكسيل_ويبيو_ماك_ريسبونس_فروم_ا_تابل": "pyexcel_webio.make_response_from_a_table",
    "بيكسيل_ويبيو_ماك_ريسبونس_فروم_اري": "pyexcel_webio.make_response_from_array",
    "بيكسيل_ويبيو_ماك_ريسبونس_فروم_بوك_قاموس": "pyexcel_webio.make_response_from_book_dict",
    "بيكسيل_ويبيو_ماك_ريسبونس_فروم_تابليس": "pyexcel_webio.make_response_from_tables",
    "بيكسيل_ويبيو_ماك_ريسبونس_فروم_ريكوردس": "pyexcel_webio.make_response_from_records",
    "بيكسيل_ويبيو_ماك_ريسبونس_فروم_قاموس": "pyexcel_webio.make_response_from_dict",
    "بيكسيل_ويبيو_ماك_ريسبونس_فروم_كويري_سيتس": "pyexcel_webio.make_response_from_query_sets",
    "بيكسيل_ويبيو_يكسيل_ينبوت": "pyexcel_webio.ExcelInput",
    "بيكسيل_ويبيو_يكسيل_ينبوت_جلب_اري": "pyexcel_webio.ExcelInput.get_array",
    "بيكسيل_ويبيو_يكسيل_ينبوت_جلب_بارامس": "pyexcel_webio.ExcelInput.get_params",
    "بيكسيل_ويبيو_يكسيل_ينبوت_جلب_بوك": "pyexcel_webio.ExcelInput.get_book",
    "بيكسيل_ويبيو_يكسيل_ينبوت_جلب_بوك_قاموس": "pyexcel_webio.ExcelInput.get_book_dict",
    "بيكسيل_ويبيو_يكسيل_ينبوت_جلب_ريكوردس": "pyexcel_webio.ExcelInput.get_records",
    "بيكسيل_ويبيو_يكسيل_ينبوت_جلب_شيت": "pyexcel_webio.ExcelInput.get_sheet",
    "بيكسيل_ويبيو_يكسيل_ينبوت_جلب_قاموس": "pyexcel_webio.ExcelInput.get_dict",
    "بيكسيل_ويبيو_يكسيل_ينبوت_ساف_إلى_داتاباس": "pyexcel_webio.ExcelInput.save_to_database",
    "بيكسيل_ويبيو_يكسيل_ينبوت_ساف_بوك_إلى_داتاباس": "pyexcel_webio.ExcelInput.save_book_to_database",
    "بيكسيل_ويبيو_يكسيل_ينبوت_فري_ريساورسيس": "pyexcel_webio.ExcelInput.free_resources",
    "بيكسيل_ويبيو_يكسيل_ينبوت_يجيت_اري": "pyexcel_webio.ExcelInput.iget_array",
    "بيكسيل_ويبيو_يكسيل_ينبوت_يجيت_ريكوردس": "pyexcel_webio.ExcelInput.iget_records",
    "بيكسيل_ويبيو_يكسيل_ينبوت_يساف_إلى_داتاباس": "pyexcel_webio.ExcelInput.isave_to_database",
    "بيكسيل_ويبيو_يكسيل_ينبوت_يساف_بوك_إلى_داتاباس": "pyexcel_webio.ExcelInput.isave_book_to_database",
    "بيكسيل_ويبيو_يكسيل_ينبوت_ين_مولتي_قاموس": "pyexcel_webio.ExcelInputInMultiDict",
    "بيكسيل_ويبيو_يكسيل_ينبوت_ين_مولتي_قاموس_جلب_بارامس": "pyexcel_webio.ExcelInputInMultiDict.get_params",
    "بيكسيل_ويبيو_يكسيل_ينبوت_ين_مولتي_قاموس_جلب_ملف_صف": "pyexcel_webio.ExcelInputInMultiDict.get_file_tuple",
    "بيكسيل_ويبيو_ينيت_ويبيو": "pyexcel_webio.init_webio",
}

PYEXCEL_WEBIO_CONSTS = {
}

IMPORT_MODULES = ['pyexcel_webio']
IMPORT_CHECK = r"(?<![\w.])(?:pyexcel_webio)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

PYEXCEL_WEBIO_HELP = [
    "# pyexcel_webio - مكتبة pyexcel_webio للغة APL",
]

_PYEXCEL_WEBIO_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _pyexcel_webio_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in PYEXCEL_WEBIO_CONSTS:
        return PYEXCEL_WEBIO_CONSTS[word]
    if word in PYEXCEL_WEBIO_FUNCS:
        return PYEXCEL_WEBIO_FUNCS[word] + (open_paren or "")
    return match.group(0)


def PYEXCEL_WEBIO_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _PYEXCEL_WEBIO_TOKEN.sub(_pyexcel_webio_replace, text)
