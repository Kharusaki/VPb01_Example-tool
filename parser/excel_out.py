"""
Выгрузка чеков в Excel: только сырые данные парсера пишутся жёстко,
всё остальное — живыми формулами и ссылками между листами.

Схема файла бюджет.xlsx:
  «Меню»     — стартовая страница (budget.create_budget);
  «Позиции»  — сырые данные: каждая позиция чека строкой (жёстко);
  «Чеки»     — сырые поля чека (жёстко) + «Позиций»/итоги по категориям
               формулами COUNTIF/SUMIFS по листу «Позиции»;
  «Сводка»   — итоги формулами (=SUM по «Чеки»), доли и по магазинам
               (=SUMIF);
  «Дашборд»  — KPI и графики, все числа — формулы и ссылки
               (добавляет dashboard.add_dashboard).
"""

from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .receipt_parser import classify_food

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
MONEY = '# ##0.00 ₽'
NUM = '# ##0.00'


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


def _formula(cell, text, fmt=None):
    cell.value = text if text.startswith('=') else '=' + text
    if fmt:
        cell.number_format = fmt


# ============================================================
# «Позиции» — сырые данные (жёстко)
# ============================================================

def _write_позиции(wb, checks):
    ws = wb.create_sheet('Позиции')
    headers = ['Дата', 'Магазин', '№ заказа', 'Товар', 'Категория',
               'Цена, ₽', 'Кол-во', 'Ед.', 'Сумма, ₽', 'PLU', 'Подкатегория']
    widths = [11, 24, 22, 42, 10, 11, 9, 7, 12, 14, 20]
    _style_table(ws, headers, widths)
    ws.freeze_panes = 'A2'

    r = 2
    for c in checks:
        for item in c['items']:
            cat = item.get('category') or 'food'
            ws.cell(row=r, column=1, value=c.get('date') or '')
            ws.cell(row=r, column=2, value=c.get('store') or '')
            ws.cell(row=r, column=3, value=c.get('sourceId') or '')
            ws.cell(row=r, column=4, value=item['name'])
            ws.cell(row=r, column=5, value=CAT_LABELS.get(cat, cat))
            ws.cell(row=r, column=6, value=item.get('price'))
            ws.cell(row=r, column=7, value=item.get('quantity'))
            ws.cell(row=r, column=8, value=item.get('unit'))
            ws.cell(row=r, column=9, value=item.get('amount'))
            ws.cell(row=r, column=10, value=item.get('pluId') or '')
            sub = classify_food(item['name']) if cat == 'food' else ''
            ws.cell(row=r, column=11, value=sub)
            for col in (6, 7, 9):
                ws.cell(row=r, column=col).number_format = NUM
                ws.cell(row=r, column=col).alignment = RIGHT
            ws.cell(row=r, column=5).fill = CAT_FILL.get(cat, CAT_FILL['food'])
            _border_row(ws, r, len(headers))
            r += 1
    return r - 1  # последняя строка данных


# ============================================================
# «Чеки» — сырые поля (жёстко) + итоги формулами
# ============================================================

def _write_чеки(wb, checks, n_items):
    ws = wb.create_sheet('Чеки')
    headers = ['№', 'Дата', 'Время', 'Магазин', '№ заказа', 'Позиций',
               'Еда, ₽', 'Не еда, ₽', 'Алкоголь, ₽', 'Итого, ₽']
    widths = [5, 11, 8, 26, 24, 8, 11, 11, 11, 12]
    _style_table(ws, headers, widths)
    ws.freeze_panes = 'A2'

    checks_sorted = sorted(checks, key=lambda c: (c.get('date') or '', c.get('time') or ''), reverse=True)
    last = 1 + len(checks_sorted)  # последняя строка данных

    if n_items > 0:
        p_last = max(n_items, 2)  # при одной позиции диапазон C2:C2
        for idx, c in enumerate(checks_sorted, start=1):
            row = idx + 1
            ws.cell(row=row, column=1, value=idx)
            ws.cell(row=row, column=2, value=c.get('date') or '')
            ws.cell(row=row, column=3, value=c.get('time') or '')
            ws.cell(row=row, column=4, value=c.get('store') or '')
            ws.cell(row=row, column=5, value=c.get('sourceId') or '')
            e = f'$E{row}'
            _formula(ws.cell(row=row, column=6),
                     f"COUNTIF('Позиции'!$C$2:$C${p_last},{e})", '0')
            _formula(ws.cell(row=row, column=7),
                     f"SUMIFS('Позиции'!$I$2:$I${p_last},'Позиции'!$C$2:$C${p_last},{e},'Позиции'!$E$2:$E${p_last},\"Еда\")", MONEY)
            _formula(ws.cell(row=row, column=8),
                     f"SUMIFS('Позиции'!$I$2:$I${p_last},'Позиции'!$C$2:$C${p_last},{e},'Позиции'!$E$2:$E${p_last},\"Не еда\")", MONEY)
            _formula(ws.cell(row=row, column=9),
                     f"SUMIFS('Позиции'!$I$2:$I${p_last},'Позиции'!$C$2:$C${p_last},{e},'Позиции'!$E$2:$E${p_last},\"Алкоголь\")", MONEY)
            _formula(ws.cell(row=row, column=10), f'SUM(G{row}:I{row})', MONEY)
            for col in (7, 8, 9, 10):
                ws.cell(row=row, column=col).alignment = RIGHT
            _border_row(ws, row, len(headers))

        total_row = last + 1
        ws.cell(row=total_row, column=4, value='ИТОГО').font = TOTAL_FONT
        for col, letter in ((6, 'F'), (7, 'G'), (8, 'H'), (9, 'I'), (10, 'J')):
            cell = ws.cell(row=total_row, column=col)
            _formula(cell, f'SUM({letter}2:{letter}{last})', '0' if col == 6 else MONEY)
            cell.font = TOTAL_FONT
            if col >= 7:
                cell.alignment = RIGHT
        _border_row(ws, total_row, len(headers))
    return last


# ============================================================
# «Сводка» — всё формулами
# ============================================================

def _write_сводка(wb, checks, last):
    ws = wb.create_sheet('Сводка')
    headers = ['Показатель', 'Сумма, ₽', 'Доля']
    widths = [34, 14, 10]
    _style_table(ws, headers, widths)

    if last < 2:
        return

    _formula(ws.cell(row=2, column=2), f"SUM('Чеки'!J2:J{last})", MONEY)
    ws.cell(row=2, column=1, value='Всего потрачено').font = TOTAL_FONT
    _formula(ws.cell(row=2, column=3), 'IF($B$2=0,0,B2/$B$2)', '0.0%')

    for i, (label, col) in enumerate([('Еда', 'G'), ('Не еда', 'H'), ('Алкоголь', 'I')], start=3):
        ws.cell(row=i, column=1, value=label)
        _formula(ws.cell(row=i, column=2), f"SUM('Чеки'!{col}2:{col}{last})", MONEY)
        _formula(ws.cell(row=i, column=3), f'IF($B$2=0,0,B{i}/$B$2)', '0.0%')
    for r in range(2, 6):
        ws.cell(row=r, column=2).alignment = RIGHT
        ws.cell(row=r, column=3).alignment = RIGHT

    # По магазинам — названия жёстко (сырые), суммы формулой =SUMIF
    by_store = defaultdict(float)
    for c in checks:
        by_store[c.get('store') or '—'] += 1.0
    if by_store:
        start = 7
        ws.cell(row=start, column=1, value='По магазинам').font = TOTAL_FONT
        for i, store in enumerate(sorted(by_store, key=lambda s: -by_store[s]), start=start + 1):
            ws.cell(row=i, column=1, value=store)
            _formula(ws.cell(row=i, column=2),
                     f"SUMIF('Чеки'!$D$2:$D${last},$A{i},'Чеки'!$J$2:$J${last})", MONEY)
            ws.cell(row=i, column=2).alignment = RIGHT


# ============================================================

def write_checks(checks, out_path):
    """Записывает листы «Позиции», «Чеки», «Сводка» в файл out_path.

    Жёстко пишутся только сырые данные (Позиции, поля чеков); «Позиций»,
    суммы по категориям, сводка и доли — формулами.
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

    n_items = _write_позиции(wb, checks)
    last = _write_чеки(wb, checks, n_items)
    _write_сводка(wb, checks, last)

    # Порядок вкладок: Меню, Чеки, Позиции, Сводка (+ Дашборд от dashboard.py)
    if 'Позиции' in wb.sheetnames and 'Чеки' in wb.sheetnames:
        wb.move_sheet('Чеки', offset=-1)

    wb.calculation.fullCalcOnLoad = True
    if path is not None:
        wb.save(path)
    return wb
