"""
Интерактивный дашборд в бюджет.xlsx (вкладка «Дашборд»).

Строит нативные Excel-графики (кликабельные, с подписями) по чекам:
  - затраты по дням (линейный график);
  - пирог по категориям — доля затрат (Еда / Не еда / Алкоголь);
  - пирог «Что внутри „Еда“» — подкатегории еды (овощи, сыры, мясо и т.п.);
  - топ-продуктов по сумме (горизонтальные столбцы);
  - KPI-блок: итого, категории, число чеков, любимый продукт периода.

Все числа — живые формулы и ссылки на листы «Сводка», «Чеки» и «Позиции»
(=SUMIF / =COUNTIF / ссылки на ячейки сводки). Жёстко пишутся только сырые
данные парсера: даты дней, названия продуктов, подкатегории еды и тексты.
«Любимый продукт» — текст, посчитанный на этапе сборки из сырых данных чеков.
"""

from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .receipt_parser import classify_food

THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEADER_FILL = PatternFill('solid', fgColor='1F4E79')
HEADER_FONT = Font(bold=True, color='FFFFFF', size=11)
TITLE_FONT = Font(bold=True, size=15)
SUB_FONT = Font(color='595959', size=10)
KPI_FONT = Font(bold=True, size=14)
KPI_LABEL = Font(bold=True, size=10, color='595959')
SECTION_FONT = Font(bold=True, size=12)
TOTAL_FONT = Font(bold=True)
RIGHT = Alignment(horizontal='right', vertical='center')
CENTER = Alignment(horizontal='center', vertical='center')
MONEY = '# ##0.00'
KPI_FILLS = {
    'food': PatternFill('solid', fgColor='E2EFDA'),
    'non-food': PatternFill('solid', fgColor='FFF2CC'),
    'alcohol': PatternFill('solid', fgColor='FCE4D6'),
}

# (столбец «Сводка» → позиция KPI) — сводка: строка 2 = итого, 3–5 = категории
CAT_ROW = {'food': 3, 'non-food': 4, 'alcohol': 5}

# Позиции: колонки A=Дата, D=Товар, I=Сумма, ₽, K=Подкатегория (еда)
P_DATE = 1
P_NAME = 4
P_AMOUNT = 9
P_SUBCAT = 11

# Зазор между секциями дашборда (строк): высота графика ~17 строк в 100% масштабе
CHART_GAP = 22


def _aggregate(checks):
    """Сырые данные парсера, нужные дашборду: даты, топ-продуктов, фаворит."""
    days = set()
    item_sum = defaultdict(float)
    item_count = defaultdict(int)
    food_cats = defaultdict(float)

    for c in checks:
        days.add(c.get('date') or '—')
        for it in c['items']:
            name = (it.get('name') or '—').strip() or '—'
            if name == 'Доставка':
                continue
            item_count[name] += 1
            item_sum[name] += it.get('amount') or 0.0
            if it.get('category') == 'food':
                food_cats[classify_food(name)] += it.get('amount') or 0.0

    products = sorted(item_sum.items(), key=lambda kv: -kv[1])
    fav = max(item_count.items(), key=lambda kv: kv[1]) if item_count else None
    return {
        'days': sorted(days),
        'products': [(name, item_count[name], val) for name, val in products[:10]],
        'fav': fav,
        'n_checks': len(checks),
        'food_cats': sorted(food_cats.items(), key=lambda kv: -kv[1]),
    }


def _style_header(ws, row, values, ncols):
    for i, v in enumerate(values, start=1):
        c = ws.cell(row=row, column=i, value=v)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = CENTER
        c.border = BORDER


def _kpi_block(ws, agg, last):
    ws.cell(row=4, column=1, value='Итого, ₽').font = KPI_LABEL
    c = ws.cell(row=5, column=1, value="='Сводка'!B2")
    c.font = KPI_FONT
    c.number_format = MONEY
    ws.cell(row=4, column=1).alignment = CENTER
    c.alignment = CENTER

    col = 2
    for key, label in (('food', 'Еда, ₽'), ('non-food', 'Не еда, ₽'), ('alcohol', 'Алкоголь, ₽')):
        ws.cell(row=4, column=col, value=label).font = KPI_LABEL
        c = ws.cell(row=5, column=col, value=f"='Сводка'!B{CAT_ROW[key]}")
        c.font = KPI_FONT
        c.number_format = MONEY
        c.fill = KPI_FILLS[key]
        c.border = BORDER
        ws.cell(row=4, column=col).alignment = CENTER
        c.alignment = CENTER
        col += 1

    ws.cell(row=4, column=5, value='Чеков').font = KPI_LABEL
    c = ws.cell(row=5, column=5, value=f"=COUNT('Чеки'!$A$2:$A${last})")
    c.font = KPI_FONT
    ws.cell(row=4, column=5).alignment = CENTER
    c.alignment = CENTER

    ws.cell(row=4, column=6, value='Любимый продукт').font = KPI_LABEL
    if agg['fav']:
        name, cnt = agg['fav']
        fav_val = f'{name} · {cnt} раз'
    else:
        fav_val = '—'
    c = ws.cell(row=5, column=6, value=fav_val)
    c.font = Font(bold=True, size=12, color='1F4E79')
    ws.cell(row=4, column=6).alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


def _day_chart(ws, agg, start_row, n_items):
    ws.cell(row=start_row, column=1, value='Затраты по дням').font = SECTION_FONT
    hdr = start_row + 1
    _style_header(ws, hdr, ['Дата', 'Сумма, ₽'], 2)
    r = hdr + 1
    p = n_items
    for day in agg['days']:
        ws.cell(row=r, column=1, value=day)
        c = ws.cell(row=r, column=2,
                    value=f"=SUMIF('Позиции'!${get_column_letter(P_DATE)}$2:${get_column_letter(P_DATE)}${p},"
                          f"$A{r},'Позиции'!${get_column_letter(P_AMOUNT)}$2:${get_column_letter(P_AMOUNT)}${p})")
        c.number_format = MONEY
        _border(ws, r, 2)
        r += 1

    chart = LineChart()
    chart.title = 'Затраты по дням'
    chart.style = 10
    chart.width = 22
    chart.height = 9
    chart.y_axis.title = 'Сумма, ₽'
    chart.y_axis.numFmt = '# ##0" ₽"'
    chart.x_axis.title = 'Дата'
    data = Reference(ws, min_col=2, min_row=hdr, max_row=r - 1)
    cats = Reference(ws, min_col=1, min_row=hdr + 1, max_row=r - 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    ws.add_chart(chart, f'D{hdr - 1}')
    return r + 1


def _cat_chart(ws, agg, start_row):
    ws.cell(row=start_row, column=1, value='Доли по категориям').font = SECTION_FONT
    hdr = start_row + 1
    _style_header(ws, hdr, ['Категория', 'Сумма, ₽', 'Доля'], 3)
    r = hdr + 1
    for i, label in enumerate(('Еда', 'Не еда', 'Алкоголь'), start=3):
        ws.cell(row=r, column=1, value=label)
        c = ws.cell(row=r, column=2, value=f"='Сводка'!B{i}")
        c.number_format = MONEY
        c.alignment = RIGHT
        d = ws.cell(row=r, column=3, value=f"=IF('Сводка'!$B$2=0,0,B{r}/'Сводка'!$B$2)")
        d.number_format = '0.0%'
        d.alignment = RIGHT
        _border(ws, r, 3)
        r += 1

    pie = PieChart()
    pie.title = 'Доля затрат по категориям'
    pie.width = 13
    pie.height = 8
    data = Reference(ws, min_col=2, min_row=hdr, max_row=r - 1)
    cats = Reference(ws, min_col=1, min_row=hdr + 1, max_row=r - 1)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(cats)
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    ws.add_chart(pie, f'D{hdr - 1}')
    return r + 1


def _food_chart(ws, agg, start_row, n_items):
    ws.cell(row=start_row, column=1, value='Что внутри «Еда»').font = SECTION_FONT
    hdr = start_row + 1
    _style_header(ws, hdr, ['Подкатегория', 'Сумма, ₽', 'Доля'], 3)
    r = hdr + 1
    p = n_items
    k_col = get_column_letter(P_SUBCAT)
    a_col = get_column_letter(P_AMOUNT)

    labels = agg['food_cats'] or [('—', 0.0)]
    for label, _amt in labels:
        ws.cell(row=r, column=1, value=label)
        c = ws.cell(row=r, column=2,
                    value=f"=SUMIF('Позиции'!${k_col}$2:${k_col}${p},$A{r},"
                          f"'Позиции'!${a_col}$2:${a_col}${p})")
        c.number_format = MONEY
        c.alignment = RIGHT
        _border(ws, r, 3)
        r += 1

    # Итог по еде — сумма подкатегорий выше
    ws.cell(row=r, column=1, value='Всего «Еда»').font = TOTAL_FONT
    tc = ws.cell(row=r, column=2, value=f'=SUM(B{hdr + 1}:B{r - 1})')
    tc.number_format = MONEY
    tc.font = TOTAL_FONT
    tc.alignment = RIGHT
    _border(ws, r, 3)
    total_row = r

    for rr in range(hdr + 1, total_row):
        d = ws.cell(row=rr, column=3,
                    value=f'=IF($B${total_row}=0,0,B{rr}/$B${total_row})')
        d.number_format = '0.0%'
        d.alignment = RIGHT

    pie = PieChart()
    pie.title = 'Из чего состоит «Еда»'
    pie.width = 13
    pie.height = 8
    data = Reference(ws, min_col=2, min_row=hdr, max_row=total_row - 1)
    cats = Reference(ws, min_col=1, min_row=hdr + 1, max_row=total_row - 1)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(cats)
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    ws.add_chart(pie, f'D{hdr - 1}')
    return total_row + 1


def _product_chart(ws, agg, start_row, n_items):
    ws.cell(row=start_row, column=1, value='Топ-продуктов по сумме').font = SECTION_FONT
    hdr = start_row + 1
    _style_header(ws, hdr, ['Продукт', 'Покупок', 'Сумма, ₽'], 3)
    r = hdr + 1
    p = n_items
    n_col = get_column_letter(P_NAME)
    a_col = get_column_letter(P_AMOUNT)
    for name, _cnt, _val in agg['products']:
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=2, value=f"=COUNTIF('Позиции'!${n_col}$2:${n_col}${p},$A{r})")
        c = ws.cell(row=r, column=3,
                    value=f"=SUMIF('Позиции'!${n_col}$2:${n_col}${p},$A{r},'Позиции'!${a_col}$2:${a_col}${p})")
        c.number_format = MONEY
        c.alignment = RIGHT
        _border(ws, r, 3)
        r += 1

    chart = BarChart()
    chart.type = 'bar'
    chart.title = 'Топ-продуктов по сумме'
    chart.width = 20
    chart.height = 9
    chart.y_axis.title = 'Сумма, ₽'
    chart.y_axis.numFmt = '# ##0" ₽"'
    data = Reference(ws, min_col=3, min_row=hdr, max_row=r - 1)
    cats = Reference(ws, min_col=1, min_row=hdr + 1, max_row=r - 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    ws.add_chart(chart, f'E{hdr - 1}')
    return r + 1


def _border(ws, row, ncols):
    for i in range(1, ncols + 1):
        ws.cell(row=row, column=i).border = BORDER


def add_dashboard(out_path, checks, period_label=''):
    """Добавляет/обновляет вкладку «Дашборд» в файле out_path."""
    path = Path(out_path)
    wb = load_workbook(path)
    if 'Дашборд' in wb.sheetnames:
        del wb['Дашборд']
    ws = wb.create_sheet('Дашборд')
    ws.sheet_view.showGridLines = False

    for col, w in enumerate([30, 12, 12, 12, 10, 34], start=1):
        ws.column_dimensions[get_column_letter(col)].width = w

    agg = _aggregate(checks)
    n_items = sum(len(c.get('items') or []) for c in checks)
    last = len(checks) + 1  # последняя строка данных листа «Чеки»

    # Заголовок
    ws.merge_cells('A1:F1')
    ws['A1'] = 'Дашборд по чекам Х5'
    ws['A1'].font = TITLE_FONT
    period = f' · период: {period_label}' if period_label else ''
    ws.merge_cells('A2:F2')
    ws['A2'] = f'Выгружено {datetime.now().strftime("%d.%m.%Y %H:%M")}{period}'
    ws['A2'].font = SUB_FONT

    _kpi_block(ws, agg, last)

    row = _day_chart(ws, agg, 8, n_items)
    row = _cat_chart(ws, agg, max(row, 30) + CHART_GAP)
    row = _food_chart(ws, agg, max(row, 44) + CHART_GAP, n_items)
    _product_chart(ws, agg, max(row, 60) + CHART_GAP, n_items)

    wb.calculation.fullCalcOnLoad = True
    wb.save(path)
    return agg
