"""
Создание/обновление бюджет.xlsx — стартовая страница-меню парсера.

Лист «Меню» содержит:
  - заголовок и подсказки;
  - настраиваемые ячейки (жёлтые): папка с JSON-заказами Х5, выходной файл,
    даты периода (пусто = все заказы);
  - кнопка «Выгрузить чеки» (гиперссылка на выгрузить_чеки.bat);
  - статус последнего запуска (пишет сам парсер после работы).

Кнопка без макросов: гиперссылка на .bat-файл. Excel спросит подтверждение
«Открыть файл?» — это безопасный способ запуска офлайн-парсера.
"""

from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

THIN = Side(style='thin', color='BFBFBF')
INPUT_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

HEADER_FILL = PatternFill('solid', fgColor='1F4E79')
HEADER_FONT = Font(bold=True, color='FFFFFF', size=14)
LABEL_FONT = Font(bold=True, size=11)
INPUT_FILL = PatternFill('solid', fgColor='FFF2CC')
BUTTON_FILL = PatternFill('solid', fgColor='2E7D32')
BUTTON_FONT = Font(bold=True, color='FFFFFF', size=13)
HINT_FONT = Font(color='595959', size=10)
OK_FONT = Font(color='2E7D32', size=11)
ERR_FONT = Font(color='C00000', size=11)

# Параметры: ключ → (метка, подсказка, значение по умолчанию)
PARAMS = [
    ('data_dir', 'Папка с заказами Х5 (JSON)',
     'Сюда кладите файлы x5club-orders-*.json или .json с массивом заказов',
     'data'),
    ('out_file', 'Файл результата (Чеки.xlsx)',
     'Сюда будут выгружены чеки в формализованном виде',
     'Чеки.xlsx'),
    ('date_from', 'Дата с (ГГГГ-ММ-ДД, пусто = все)',
     'Например 2026-07-01. Пусто — без ограничения снизу',
     ''),
    ('date_to', 'Дата по (ГГГГ-ММ-ДД, пусто = все)',
     'Например 2026-08-05. Пусто — без ограничения сверху',
     ''),
]


def _write_header(ws):
    ws.merge_cells('A1:E1')
    c = ws['A1']
    c.value = 'Парсер чеков Х5 Клуб'
    c.fill = HEADER_FILL
    c.font = HEADER_FONT
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 34

    ws.merge_cells('A2:E2')
    c2 = ws['A2']
    c2.value = 'Заказы Х5 Клуба (Пятёрочка, Перекрёсток и др.) → Чеки.xlsx'
    c2.font = HINT_FONT
    c2.alignment = Alignment(horizontal='center')


def _input_cells(ws, row, label, hint, value):
    ws.cell(row=row, column=1, value=label).font = LABEL_FONT
    ws.cell(row=row, column=1).alignment = Alignment(vertical='center')
    vc = ws.cell(row=row, column=2, value=value)
    vc.fill = INPUT_FILL
    vc.border = INPUT_BORDER
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
    ws.cell(row=row, column=1).alignment = Alignment(vertical='center', wrap_text=True)
    ws.cell(row=row, column=2).alignment = Alignment(vertical='center')
    ws.row_dimensions[row].height = 20

    hr = ws.cell(row=row + 1, column=1, value=hint)
    hr.font = HINT_FONT
    ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=5)
    ws.row_dimensions[row + 1].height = 14


def create_budget(path, status=None, params=None):
    """Создаёт бюджет.xlsx. Возвращает словарь параметров.

    Если файл уже существует — сохраняет текущие значения жёлтых ячеек меню.
    status — строка для блока «Последний запуск», params — значения по умолчанию.
    """
    path = Path(path)
    prev = read_menu(path) if path.exists() else {}
    merged = dict(prev)
    for k, _, _, _ in PARAMS:
        if params and params.get(k) is not None and params.get(k) != '':
            merged[k] = params[k]
    params = merged

    wb = Workbook()
    ws = wb.active
    ws.title = 'Меню'
    for col, w in enumerate([38, 40, 18, 18, 18], start=1):
        ws.column_dimensions[get_column_letter(col)].width = w

    _write_header(ws)

    row = 4
    ws.cell(row=row, column=1, value='Настройки').font = Font(bold=True, size=12)
    row += 2
    for key, label, hint, default in PARAMS:
        _input_cells(ws, row, label, hint, params.get(key) if params.get(key) is not None else default)
        row += 3

    # Кнопка «Выгрузить чеки» — гиперссылка на .bat
    row += 1
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    btn = ws.cell(row=row, column=1, value='▶ Выгрузить чеки')
    btn.fill = BUTTON_FILL
    btn.font = BUTTON_FONT
    btn.alignment = Alignment(horizontal='center', vertical='center')
    bat_path = path.parent / 'выгрузить_чеки.bat'
    btn.hyperlink = str(bat_path).replace('/', '\\')
    btn.style = 'Hyperlink'
    ws.row_dimensions[row].height = 34

    hint = ws.cell(row=row + 1, column=1,
                   value='После запуска обновите данные: вкладка «Данные» → «Обновить всё», '
                         'или закройте и откройте Чеки.xlsx.')
    hint.font = HINT_FONT
    ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=5)

    # Статус последнего запуска
    row += 3
    ws.cell(row=row, column=1, value='Последний запуск').font = Font(bold=True, size=12)
    row += 1
    st = status or 'Ещё не запускался'
    sc = ws.cell(row=row, column=1, value=st)
    sc.font = ERR_FONT if 'ошибк' in st.lower() else OK_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    ws.row_dimensions[row].height = 18

    wb.save(path)
    return params


def read_menu(path):
    """Читает настройки меню в структурированном виде: {key: value}.

    Ключ определяется по метке (колонка A), значение — жёлтая ячейка (B).
    """
    path = Path(path)
    if not path.exists():
        return {}
    try:
        wb = load_workbook(path, data_only=False)
    except Exception:
        return {}
    if 'Меню' not in wb.sheetnames:
        return {}
    ws = wb['Меню']
    label_by_row = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.column == 1 and cell.value:
                label_by_row[cell.row] = str(cell.value).strip()

    key_by_label = {label: key for key, label, _, _ in PARAMS}
    values = {}
    for row in ws.iter_rows(min_col=2, max_col=2):
        for cell in row:
            if cell.value is None:
                continue
            fg = cell.fill.fgColor.rgb if cell.fill and cell.fill.fgColor else ''
            if 'FFF2CC' not in (fg or ''):
                continue
            label = label_by_row.get(cell.row, '')
            key = key_by_label.get(label)
            if key:
                values[key] = cell.value
    return values
