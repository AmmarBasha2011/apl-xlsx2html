# مكتبة xlsx2html للغة APL

مكتبة xlsx2html للغة APL. كلمات عربية للغة APL تلف حزمة Python الحقيقية `xlsx2html`.

## التثبيت

```
عمار مكتبة تحميل xlsx2html
```

أو من داخل مشروعك:

```apl
استورد xlsx2html
```

## الاستخدام

المكتبة بتلف حزمة Python اسمها `xlsx2html`، فلازم تكون متسطبة:

```
pip install xlsx2html
```

## الكلمات اللي بتضيفها

**42 عنصراً عربياً** (الدوال: 35، الثوابت: 7).

| الكلمة | تقابل في Python | النوع |
|---|---|---|
| `كسلسكس_2_هتمل_فورمات_دت_فورمات_تاريخ` | `xlsx2html.format.dt.format_date` | دالة |
| `كسلسكس_2_هتمل_فورمات_دت_فورمات_تاريخ_ووقت` | `xlsx2html.format.dt.format_datetime` | دالة |
| `كسلسكس_2_هتمل_فورمات_دت_فورمات_فرق_زمني` | `xlsx2html.format.dt.format_timedelta` | دالة |
| `كسلسكس_2_هتمل_فورمات_دت_فورمات_وقت` | `xlsx2html.format.dt.format_time` | دالة |
| `كسلسكس_2_هتمل_فورمات_دت_نورماليز_تاريخ_ووقت_فورمات` | `xlsx2html.format.dt.normalize_datetime_format` | دالة |
| `كسلسكس_2_هتمل_فورمات_رقم_باتيرن_بارسير` | `xlsx2html.format.number.PatternParser` | دالة |
| `كسلسكس_2_هتمل_فورمات_رقم_باتيرن_بارسير_ابلي` | `xlsx2html.format.number.PatternParser.apply` | دالة |
| `كسلسكس_2_هتمل_فورمات_رقم_فورمات_ديسيمال` | `xlsx2html.format.number.format_decimal` | دالة |
| `كسلسكس_2_هتمل_فورمات_رقم_كولور_رقم_باتيرن` | `xlsx2html.format.number.ColorNumberPattern` | دالة |
| `كسلسكس_2_هتمل_فورمات_رقم_كولور_رقم_باتيرن_ابلي` | `xlsx2html.format.number.ColorNumberPattern.apply` | دالة |
| `كسلسكس_2_هتمل_فورمات_رقم_كولور_رقم_باتيرن_ابلي_كولور` | `xlsx2html.format.number.ColorNumberPattern.apply_color` | دالة |
| `كسلسكس_2_هتمل_فورمات_فورمات_سيل` | `xlsx2html.format.format_cell` | دالة |
| `كسلسكس_2_هتمل_فورمات_لغة_بارس_لغة_كود` | `xlsx2html.format.locale.parse_locale_code` | دالة |
| `كسلسكس_2_هتمل_فورمات_لغة_يكستراكت_لغة_فروم_فورمات` | `xlsx2html.format.locale.extract_locale_from_format` | دالة |
| `كسلسكس_2_هتمل_فورمات_هيبيرلينك_ريسولف_سيل` | `xlsx2html.format.hyperlink.resolve_cell` | دالة |
| `كسلسكس_2_هتمل_فورمات_هيبيرلينك_ريسولف_هيبيرلينك_فورمولا` | `xlsx2html.format.hyperlink.resolve_hyperlink_formula` | دالة |
| `كسلسكس_2_هتمل_فورمات_هيبيرلينك_فورمات_هيبيرلينك` | `xlsx2html.format.hyperlink.format_hyperlink` | دالة |
| `كسلسكس_2_هتمل_فورمات_هيبيرلينك_هيبيرلينك_نوع` | `xlsx2html.format.hyperlink.HyperlinkType` | دالة |
| `كسلسكس_2_هتمل_كسلس_2_هتمل` | `xlsx2html.xls2html` | دالة |
| `كسلسكس_2_هتمل_كور_جلب_بوردير_ستيل_فروم_سيل` | `xlsx2html.core.get_border_style_from_cell` | دالة |
| `كسلسكس_2_هتمل_كور_جلب_ستيليس_فروم_سيل` | `xlsx2html.core.get_styles_from_cell` | دالة |
| `كسلسكس_2_هتمل_كور_جلب_سيل_يد` | `xlsx2html.core.get_cell_id` | دالة |
| `كسلسكس_2_هتمل_كور_جلب_شيت` | `xlsx2html.core.get_sheet` | دالة |
| `كسلسكس_2_هتمل_كور_ريندير_اترس` | `xlsx2html.core.render_attrs` | دالة |
| `كسلسكس_2_هتمل_كور_ريندير_بيانات_إلى_هتمل` | `xlsx2html.core.render_data_to_html` | دالة |
| `كسلسكس_2_هتمل_كور_ريندير_تابل` | `xlsx2html.core.render_table` | دالة |
| `كسلسكس_2_هتمل_كور_ريندير_ينلين_ستيليس` | `xlsx2html.core.render_inline_styles` | دالة |
| `كسلسكس_2_هتمل_كور_كسلسكس_2_هتمل` | `xlsx2html.core.xlsx2html` | دالة |
| `كسلسكس_2_هتمل_كور_نورماليز_كولور` | `xlsx2html.core.normalize_color` | دالة |
| `كسلسكس_2_هتمل_كور_وركشيت_إلى_بيانات` | `xlsx2html.core.worksheet_to_data` | دالة |
| `كسلسكس_2_هتمل_كور_يماج_إلى_بيانات` | `xlsx2html.core.image_to_data` | دالة |
| `كسلسكس_2_هتمل_كور_يماجيس_إلى_بيانات` | `xlsx2html.core.images_to_data` | دالة |
| `كسلسكس_2_هتمل_وتيلس_سيل_بارس_سيل_لوكاتيون` | `xlsx2html.utils.cell.parse_cell_location` | دالة |
| `كسلسكس_2_هتمل_وتيلس_يماج_بايتات_إلى_داتاوري` | `xlsx2html.utils.image.bytes_to_datauri` | دالة |
| `كسلسكس_2_هتمل_وتيلس_يماج_ملف_نوت_فاوند_خطأ` | `xlsx2html.utils.image.FileNotFoundError` | دالة |
| `كسلسكس_2_هتمل_فورمات_LC_TIME` | `xlsx2html.format.LC_TIME` | ثابت |
| `كسلسكس_2_هتمل_فورمات_LC_نوميريك` | `xlsx2html.format.LC_NUMERIC` | ثابت |
| `كسلسكس_2_هتمل_فورمات_دت_LC_TIME` | `xlsx2html.format.dt.LC_TIME` | ثابت |
| `كسلسكس_2_هتمل_فورمات_رقم_LC_نوميريك` | `xlsx2html.format.number.LC_NUMERIC` | ثابت |
| `كسلسكس_2_هتمل_كور_HTML_تيمبلات` | `xlsx2html.core.HTML_TEMPLATE` | ثابت |
| `كسلسكس_2_هتمل_كور_وبينبيكسل_24` | `xlsx2html.core.OPENPYXL_24` | ثابت |
| `كسلسكس_2_هتمل_كومبات_وبينبيكسل_24` | `xlsx2html.compat.OPENPYXL_24` | ثابت |
