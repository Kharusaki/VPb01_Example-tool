"""
Выгрузка чеков в Excel (листы внутри бюджет.xlsx).

Всё пишется в один файл — бюджет.xlsx:
  «Меню»      — стартовая страница (создаёт budget.create_budget);
  «Чеки»      — один чек на строку: дата, время, магазин, категория итога,
                сумма, количество позиций;
  «Позиции»   — каждая позиция чека отдельной строкой: дата, чек, товар,
                категория, цена, кол-во, ед., сумма, артикул/PLU;
  «Сводка»    — итоги по категориям (еда/не еда/алкоголь) и по магазинам;
  «Дашборд»   — графики (добавляет dashboard.add_dashboard).
"""

from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# --- Стили ---
HEADER_FILL = PatternFill('solid', fgColor='1F4E79')
HEADER_FONT = Font(bold=True, color='FFFFFF', size=11)
HEADER_ALIGN = Alignment(horizontal='center', vertical='center', wrap_text=True)

CAT_FILL = {
    'food': PatternFill('solid', fgColor='E2EFDA'),
    'non-food': PatternFill('solid', fgColor='FFF2CC'),
    'alcohol': PatternFill('solid', fgColor='FCE4D6'),
}
TOTAL_FONT = Font(bold=True)
THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(vertical='center')
RIGHT = Alignment(horizontal='right', vertical='center')

CAT_LABELS = {'food': 'Еда', 'non-food': 'Не еда', 'alcohol': 'Алкоголь'}


def _style_table(ws, headers, widths, start_row=1):
    """Заголовок + ширины колонок + фильтр по строкам данных."""
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=col, value=header)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = HEADER_ALIGN
        cell.border = BORDER
    for col, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[start_row].height = 24
    if ws.max_row > start_row:
        ws.auto_filter.ref = f'A{start_row}:{get_column_letter(len(headers))}{ws.max_row}'


def _border_row(ws, row, ncols):
    for col in range(1, ncols + 1):
        c = ws.cell(row=row, column=col)
        c.border = BORDER
        if c.alignment is None or not c.alignment.horizontal:
            c.alignment = WRAP


def write_checks(checks, out_path):
    """Записывает листы «Чеки», «Позиции», «Сводка» в файл out_path.

    Файл не пересоздаётся: существующие вкладки (напр. «Меню», «Дашборд»)
    сохраняются, а одноимённые листы данных заменяются свежими.
    """
    path = out_path if hasattr(out_path, 'save') else Path(out_path)
    if hasattr(out_path, 'save'):
        wb = out_path
        path = None
    else:
        wb = load_workbook(out_path) if Path(out_path).exists() else Workbook()

    for sheet in ('Чеки', 'Позиции', 'Сводка'):
        if sheet in wb.sheetnames:
            del wb[sheet]

    # === Лист «Чеки» ===
    ws = wb.create_sheet('Чеки')
    headers = ['№', 'Дата', 'Время', 'Магазин', '№ заказа', 'Позиций', 'Еда, ₽', 'Не еда, ₽', 'Алкоголь, ₽', 'Итого, ₽']
    widths = [5, 11, 8, 26, 24, 8, 11, 11, 11, 12]
    _style_table(ws, headers, widths)
    ws.freeze_panes = 'A2'

    checks_sorted = sorted(checks, key=lambda c: (c.get('date') or '', c.get('time') or ''), reverse=True)
    total_food = total_non = total_alc = total_all = 0
    for idx, c in enumerate(checks_sorted, start=1):
        row = idx + 1
        s = c['summary']
        ws.cell(row=row, column=1, value=idx)
        ws.cell(row=row, column=2, value=c.get('date') or '')
        ws.cell(row=row, column=3, value=c.get('time') or '')
        ws.cell(row=row, column=4, value=c.get('store') or '')
        ws.cell(row=row, column=5, value=c.get('sourceId') or '')
        ws.cell(row=row, column=6, value=len(c['items']))
        ws.cell(row=row, column=7, value=s['foodTotal'])
        ws.cell(row=row, column=8, value=s['nonFoodTotal'])
        ws.cell(row=row, column=9, value=s['alcoholTotal'])
        ws.cell(row=row, column=10, value=s['total'])
        for col in range(7, 11):
            ws.cell(row=row, column=col).number_format = '# ##0.00 ₽'
            ws.cell(row=row, column=col).alignment = RIGHT
        _border_row(ws, row, len(headers))
        total_food += s['foodTotal']
        total_non += s['nonFoodTotal']
        total_alc += s['alcoholTotal']
        total_all += s['total']

    total_row = len(checks_sorted) + 2
    ws.cell(row=total_row, column=4, value='ИТОГО')
    ws.cell(row=total_row, column=7, value=round2(total_food))
    ws.cell(row=total_row, column=8, value=round2(total_non))
    ws.cell(row=total_row, column=9, value=round2(total_alc))
    ws.cell(row=total_row, column=10, value=round2(total_all))
    for col in range(4, 11):
        cell = ws.cell(row=total_row, column=col)
        cell.font = TOTAL_FONT
        if col >= 7:
            cell.number_format = '# ##0.00 ₽'
            cell.alignment = RIGHT
    _border_row(ws, total_row, len(headers))

    # === Лист «Позиции» ===
    ws2 = wb.create_sheet('Позиции')
    headers2 = ['Дата', 'Магазин', '№ заказа', 'Товар', 'Категория', 'Цена, ₽', 'Кол-во', 'Ед.', 'Сумма, ₽', 'PLU']
    widths2 = [11, 24, 22, 42, 10, 11, 9, 7, 12, 14]
    _style_table(ws2, headers2, widths2)
    ws2.freeze_panes = 'A2'

    r = 2
    for c in checks_sorted:
        for item in c['items']:
            cat = item.get('category') or 'food'
            ws2.cell(row=r, column=1, value=c.get('date') or '')
            ws2.cell(row=r, column=2, value=c.get('store') or '')
            ws2.cell(row=r, column=3, value=c.get('sourceId') or '')
            ws2.cell(row=r, column=4, value=item['name'])
            ws2.cell(row=r, column=5, value=CAT_LABELS.get(cat, cat))
            ws2.cell(row=r, column=6, value=item.get('price'))
            ws2.cell(row=r, column=7, value=item.get('quantity'))
            ws2.cell(row=r, column=8, value=item.get('unit'))
            ws2.cell(row=r, column=9, value=item.get('amount'))
            ws2.cell(row=r, column=10, value=item.get('pluId') or '')
            for col in (6, 7, 9):
                ws2.cell(row=r, column=col).number_format = '# ##0.00'
                ws2.cell(row=r, column=col).alignment = RIGHT
            ws2.cell(row=r, column=5).fill = CAT_FILL.get(cat, CAT_FILL['food'])
            _border_row(ws2, r, len(headers2))
            r += 1

    # === Лист «Сводка» ===
    ws3 = wb.create_sheet('Сводка')
    headers3 = ['Показатель', 'Сумма, ₽', 'Доля']
    widths3 = [34, 14, 10]
    _style_table(ws3, headers3, widths3)

    cat_totals = {'food': total_food, 'non-food': total_non, 'alcohol': total_alc}
    rows = [('Всего потрачено', total_all), *[(CAT_LABELS[k], v) for k, v in cat_totals.items()]]
    for i, (label, val) in enumerate(rows, start=2):
        ws3.cell(row=i, column=1, value=label)
        ws3.cell(row=i, column=2, value=round2(val))
        ws3.cell(row=i, column=2).number_format = '# ##0.00 ₽'
        ws3.cell(row=i, column=2).alignment = RIGHT
        if total_all:
            ws3.cell(row=i, column=3, value=round(val / total_all * 100, 1))
            ws3.cell(row=i, column=3).number_format = '0.0"%"'
        ws3.cell(row=i, column=1).font = TOTAL_FONT if label == 'Всего потрачено' else Font()

    # По магазинам
    by_store = defaultdict(float)
    for c in checks_sorted:
        by_store[c.get('store') or '—'] += c['summary']['total']
    if by_store:
        start = len(rows) + 3
        ws3.cell(row=start, column=1, value='По магазинам').font = TOTAL_FONT
        for i, (store, val) in enumerate(sorted(by_store.items(), key=lambda kv: -kv[1]), start=start + 1):
            ws3.cell(row=i, column=1, value=store)
            ws3.cell(row=i, column=2, value=round2(val))
            ws3.cell(row=i, column=2).number_format = '# ##0.00 ₽'
            ws3.cell(row=i, column=2).alignment = RIGHT

    if path is not None:
        wb.save(path)
    return wb


def round2(x):
    return round(x * 100) / 100
