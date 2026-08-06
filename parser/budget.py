"""
Создание/обновление бюджет.xlsx — стартовая страница-меню парсера.

Лист «Меню» содержит:
  - заголовок и подсказки;
   - выпадающий список периода загрузки (12 мес / 6 мес / 3 мес / 1 мес /
     30 дн / 7 дн / «Свои даты»); при выборе «Свои даты» — поля дат
     ДД.ММ.ГГГГ (дата с / дата по). Пока «Свои даты» не выбраны, поля дат
     серые и заблокированы (кастомная валидация); при выборе «Свои даты»
     условное форматирование подсвечивает их зелёным, как остальные
     редактируемые поля;
  - кнопки (гиперссылки на .bat без макросов):
      «Выгрузить чеки»  → выгрузить_чеки.bat (запуск парсера);
      «Обнулить данные» → сбросить_данные.bat (сброс к пустому шаблону);
  - статус последнего запуска (пишет сам парсер после работы).

Результат пишется в тот же файл: вкладки «Чеки», «Позиции», «Сводка»
и «Дашборд» с графиками.
"""

from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

THIN = Side(style='thin', color='BFBFBF')
INPUT_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

HEADER_FILL = PatternFill('solid', fgColor='1F4E79')
HEADER_FONT = Font(bold=True, color='FFFFFF', size=14)
LABEL_FONT = Font(bold=True, size=11)
INPUT_FILL = PatternFill('solid', fgColor='C6EFCE')
GREY_FILL = PatternFill('solid', fgColor='D9D9D9')
BUTTON_FILL = PatternFill('solid', fgColor='2E7D32')
RESET_FILL = PatternFill('solid', fgColor='C00000')
BUTTON_FONT = Font(bold=True, color='FFFFFF', size=13)
HINT_FONT = Font(color='595959', size=10)
OK_FONT = Font(color='2E7D32', size=11)
ERR_FONT = Font(color='C00000', size=11)

# Варианты выпадающего списка периода. «Свои даты» включает поля дат ниже.
PERIOD_OPTIONS = ['12 мес', '6 мес', '3 мес', '1 мес', '30 дн', '7 дн', 'Свои даты']
CUSTOM_PERIOD = 'Свои даты'

# Параметры: ключ → (метка, подсказка, значение по умолчанию)
PARAMS = [
    ('period', 'Период загрузки',
     'Выберите период из списка. «Свои даты» — укажите даты в полях ниже (ДД.ММ.ГГГГ).',
     '12 мес'),
    ('date_from', 'Дата с (ДД.ММ.ГГГГ)',
     'Например: 01.08.2026. Используется только при выборе «Свои даты».',
     ''),
    ('date_to', 'Дата по (ДД.ММ.ГГГГ)',
     'Например: 31.08.2026. Используется только при выборе «Свои даты».',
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
    c2.value = 'Заказы Х5 Клуба (Пятёрочка, Перекрёсток и др.) → бюджет.xlsx'
    c2.font = HINT_FONT
    c2.alignment = Alignment(horizontal='center')


def _input_cells(ws, row, label, hint, value):
    ws.cell(row=row, column=1, value=label).font = LABEL_FONT
    ws.cell(row=row, column=1).alignment = Alignment(vertical='center', wrap_text=True)
    vc = ws.cell(row=row, column=2, value=value)
    vc.fill = INPUT_FILL
    vc.border = INPUT_BORDER
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
    ws.cell(row=row, column=2).alignment = Alignment(vertical='center')
    ws.row_dimensions[row].height = 20

    hr = ws.cell(row=row + 1, column=1, value=hint)
    hr.font = HINT_FONT
    ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=5)
    ws.row_dimensions[row + 1].height = 14


def _add_period_validation(ws, row):
    """Выпадающий список на зелёной ячейке периода."""
    dv = DataValidation(
        type='list',
        formula1='"' + ','.join(PERIOD_OPTIONS) + '"',
        allow_blank=True,
        showErrorMessage=True,
        errorTitle='Недопустимый период',
        error='Выберите период из списка.',
        promptTitle='Период загрузки',
        prompt='Выберите период из списка или «Свои даты», чтобы указать даты ниже.',
        showInputMessage=True,
    )
    ws.add_data_validation(dv)
    dv.add(ws.cell(row=row, column=2))


def _lock_date_cells(ws, row, period_row):
    """Поля дат доступны только при выборе периода «Свои даты».

    Без макросов: кастомная валидация блокирует ввод, пока в выпадающем
    списке периода не выбран «Свои даты». Статично поля серые (не выглядят
    редактируемыми), условное форматирование делает их зелёными — как у
    остальных редактируемых полей — только при выборе «Свои даты».
    """
    ref = f'$B${period_row}'
    dv = DataValidation(
        type='custom',
        formula1=f'{ref}="{CUSTOM_PERIOD}"',
        allow_blank=True,
        showErrorMessage=True,
        errorTitle='Сначала выберите «Свои даты»',
        error='Поля дат доступны только при выборе периода «Свои даты».',
        promptTitle='Даты периода',
        prompt='Выберите «Свои даты» в выпадающем списке выше, чтобы ввести даты.',
        showInputMessage=True,
    )
    ws.add_data_validation(dv)
    dv.add(ws.cell(row=row, column=2))

    ws.cell(row=row, column=2).fill = GREY_FILL
    ws.conditional_formatting.add(
        f'B{row}:E{row}',
        FormulaRule(formula=[f'{ref}="{CUSTOM_PERIOD}"'], fill=INPUT_FILL),
    )


def _button(ws, row, text, fill, bat_name, path):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    btn = ws.cell(row=row, column=1, value=text)
    btn.fill = fill
    btn.font = BUTTON_FONT
    btn.alignment = Alignment(horizontal='center', vertical='center')
    btn.hyperlink = str((path.parent / bat_name)).replace('/', '\\')
    btn.style = 'Hyperlink'
    ws.row_dimensions[row].height = 34


def create_budget(path, status=None, params=None):
    """Создаёт бюджет.xlsx. Возвращает словарь параметров.

    Если файл уже существует — сохраняет текущие значения зелёных ячеек меню.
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
    row += 1
    leg = ws.cell(row=row, column=1,
                  value='Зелёные поля — можно редактировать; серые — недоступны на текущем шаге.')
    leg.font = HINT_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    ws.row_dimensions[row].height = 14
    row += 1
    period_row = None
    for key, label, hint, default in PARAMS:
        value = params.get(key) if params.get(key) is not None else default
        _input_cells(ws, row, label, hint, value)
        if key == 'period':
            _add_period_validation(ws, row)
            period_row = row
        elif key in ('date_from', 'date_to'):
            # Даты вводятся текстом в формате ДД.ММ.ГГГГ и заблокированы,
            # пока в списке периода не выбран «Свои даты»
            ws.cell(row=row, column=2).number_format = '@'
            if period_row:
                _lock_date_cells(ws, row, period_row)
        row += 2

    # Кнопка «Выгрузить чеки» — гиперссылка на .bat
    row += 1
    _button(ws, row, '▶ Выгрузить чеки', BUTTON_FILL, 'выгрузить_чеки.bat', path)
    hint = ws.cell(row=row + 1, column=1,
                   value='Файл сохранится и закроется автоматически, парсер запишет данные '
                         'и снова откроет Excel. Результат появится во вкладках «Чеки», '
                         '«Позиции», «Сводка» и «Дашборд».')
    hint.font = HINT_FONT
    ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=5)

    # Кнопка «Обнулить данные» — сброс к пустому шаблону
    row += 3
    _button(ws, row, '🗑 Обнулить данные', RESET_FILL, 'сбросить_данные.bat', path)
    hint = ws.cell(row=row + 1, column=1,
                   value='Сброс файла до пустого шаблона: чеки, позиции, сводка и дашборд '
                         'удаляются, настройки периода возвращаются к стандартным.')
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

    Ключ определяется по метке в колонке A, значение берётся из колонки B
    на той же строке (надёжно, независимо от цвета заливки).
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
    key_by_label = {label: key for key, label, _, _ in PARAMS}
    values = {}
    for row in ws.iter_rows(min_col=1, max_col=2):
        a, b = row[0], row[1]
        if a.value is None:
            continue
        key = key_by_label.get(str(a.value).strip())
        if key and b.value is not None:
            values[key] = b.value
    return values
