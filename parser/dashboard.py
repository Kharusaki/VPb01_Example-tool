"""
Интерактивный дашборд в бюджет.xlsx (вкладка «Дашборд»).

Строит нативные Excel-графики (кликабельные, с подписями) по чекам:
  - затраты по дням (столбчатый график);
  - пирог по категориям — доля затрат (Еда / Не еда / Алкоголь);
  - топ-продуктов по сумме (горизонтальные столбцы);
  - KPI-блок: итого, категории, число чеков, любимый продукт периода.

Данные для графиков лежат рядом на этом же листе (колонки A-C), графики
создаются через openpyxl.chart и обновляются при каждом запуске парсера.
"""

from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEADER_FILL = PatternFill('solid', fgColor='1F4E79')
HEADER_FONT = Font(bold=True, color='FFFFFF', size=11)
TITLE_FONT = Font(bold=True, size=15)
SUB_FONT = Font(color='595959', size=10)
KPI_FONT = Font(bold=True, size=14)
KPI_LABEL = Font(bold=True, size=10, color='595959')
SECTION_FONT = Font(bold=True, size=12)
RIGHT = Alignment(horizontal='right', vertical='center')
CENTER = Alignment(horizontal='center', vertical='center')
KPI_FILLS = {
    'food': PatternFill('solid', fgColor='E2EFDA'),
    'non-food': PatternFill('solid', fgColor='FFF2CC'),
    'alcohol': PatternFill('solid', fgColor='FCE4D6'),
}

CAT_LABELS = {'food': 'Еда', 'non-food': 'Не еда', 'alcohol': 'Алкоголь'}


def _aggregate(checks):
    """Считает агрегаты по чекам для дашборда."""
    by_day = defaultdict(float)
    by_cat = {'food': 0.0, 'non-food': 0.0, 'alcohol': 0.0}
    total = 0.0
    item_count = defaultdict(int)
    item_sum = defaultdict(float)

    for c in checks:
        d = c.get('date') or '—'
        s = c['summary']
        by_day[d] += s['total']
        by_cat['food'] += s['foodTotal']
        by_cat['non-food'] += s['nonFoodTotal']
        by_cat['alcohol'] += s['alcoholTotal']
        total += s['total']
        for it in c['items']:
            name = (it.get('name') or '—').strip() or '—'
            if name == 'Доставка':
                continue
            item_count[name] += 1
            item_sum[name] += it.get('amount') or 0.0

    days = sorted(by_day.items())
    cats = [(CAT_LABELS[k], by_cat[k]) for k in ('food', 'non-food', 'alcohol')]
    products = sorted(item_sum.items(), key=lambda kv: -kv[1])
    fav = max(item_count.items(), key=lambda kv: kv[1]) if item_count else None
    return {
        'total': total,
        'by_cat': by_cat,
        'days': days,
        'cats': cats,
        'products': [(name, item_count[name], val) for name, val in products[:10]],
        'fav': fav,
        'n_checks': len(checks),
    }


def _style_header(ws, row, values, ncols):
    for i, v in enumerate(values, start=1):
        c = ws.cell(row=row, column=i, value=v)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = CENTER
        c.border = BORDER


def _kpi_block(ws, agg):
    ws.cell(row=4, column=1, value='Итого, ₽').font = KPI_LABEL
    ws.cell(row=5, column=1, value=round(agg['total'], 2)).font = KPI_FONT
    ws.cell(row=5, column=1).number_format = '# ##0.00'
    ws.cell(row=4, column=1).alignment = CENTER
    ws.cell(row=5, column=1).alignment = CENTER

    col = 2
    for key, label in (('food', 'Еда, ₽'), ('non-food', 'Не еда, ₽'), ('alcohol', 'Алкоголь, ₽')):
        ws.cell(row=4, column=col, value=label).font = KPI_LABEL
        c = ws.cell(row=5, column=col, value=round(agg['by_cat'][key], 2))
        c.font = KPI_FONT
        c.number_format = '# ##0.00'
        c.fill = KPI_FILLS[key]
        c.border = BORDER
        ws.cell(row=4, column=col).alignment = CENTER
        c.alignment = CENTER
        col += 1

    ws.cell(row=4, column=5, value='Чеков').font = KPI_LABEL
    c = ws.cell(row=5, column=5, value=agg['n_checks'])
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


def _day_chart(ws, agg, start_row):
    ws.cell(row=start_row, column=1, value='Затраты по дням').font = SECTION_FONT
    hdr = start_row + 1
    _style_header(ws, hdr, ['Дата', 'Сумма, ₽'], 2)
    r = hdr + 1
    for day, val in agg['days']:
        ws.cell(row=r, column=1, value=day)
        ws.cell(row=r, column=2, value=round(val, 2)).number_format = '# ##0.00'
        _border(ws, r, 2)
        r += 1

    chart = BarChart()
    chart.type = 'col'
    chart.title = 'Затраты по дням'
    chart.style = 10
    chart.width = 22
    chart.height = 9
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
    for label, val in agg['cats']:
        ws.cell(row=r, column=1, value=label)
        c = ws.cell(row=r, column=2, value=round(val, 2))
        c.number_format = '# ##0.00'
        c.alignment = RIGHT
        share = (round(val / agg['total'] * 100, 1) if agg['total'] else 0)
        d = ws.cell(row=r, column=3, value=share)
        d.number_format = '0.0"%"'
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


def _product_chart(ws, agg, start_row):
    ws.cell(row=start_row, column=1, value='Топ-продуктов по сумме').font = SECTION_FONT
    hdr = start_row + 1
    _style_header(ws, hdr, ['Продукт', 'Покупок', 'Сумма, ₽'], 3)
    r = hdr + 1
    for name, cnt, val in agg['products']:
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=2, value=cnt)
        c = ws.cell(row=r, column=3, value=round(val, 2))
        c.number_format = '# ##0.00'
        c.alignment = RIGHT
        _border(ws, r, 3)
        r += 1

    chart = BarChart()
    chart.type = 'bar'
    chart.title = 'Топ-продуктов по сумме'
    chart.width = 20
    chart.height = 9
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

    # Заголовок
    ws.merge_cells('A1:F1')
    ws['A1'] = 'Дашборд по чекам Х5'
    ws['A1'].font = TITLE_FONT
    period = f' · период: {period_label}' if period_label else ''
    ws.merge_cells('A2:F2')
    ws['A2'] = f'Выгружено {datetime.now().strftime("%d.%m.%Y %H:%M")}{period}'
    ws['A2'].font = SUB_FONT

    _kpi_block(ws, agg)

    row = _day_chart(ws, agg, 8)
    row = _cat_chart(ws, agg, max(row, 40))
    _product_chart(ws, agg, max(row, 46))

    wb.save(path)
    return agg
