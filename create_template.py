"""
Создание бюджет.xlsx с нуля — пустой шаблон с меню (лист «Меню»).

Вызывается из «создать_шаблон.bat» (двойной клик по батнику) и кнопкой
«Обнулить данные» через «сбросить_данные.bat» (обёртка reset_data.py).

Парсер при этом не запускается: сначала пользователь выбирает период
в выпадающем списке, и только потом нажимает «Выгрузить чеки».
"""

from pathlib import Path

from parser.budget import create_budget

BUDGET = Path(__file__).resolve().parent / 'бюджет.xlsx'

DEFAULT_STATUS = ('Шаблон создан: выберите период в выпадающем списке '
                  'и нажмите «Выгрузить чеки».')


def _open_template():
    import os
    try:
        os.startfile(str(BUDGET))
    except Exception:
        pass


def make_template(status=DEFAULT_STATUS):
    """Пересоздаёт бюджет.xlsx с нуля. Возвращает код возврата (0 = ок)."""
    try:
        BUDGET.unlink()
    except PermissionError:
        print('Не удалось: закройте бюджет.xlsx в Excel и попробуйте ещё раз.')
        return 1
    except FileNotFoundError:
        pass
    create_budget(BUDGET, status=status)
    print(f'Готово: создан {BUDGET.name} (пустой шаблон).')
    _open_template()
    return 0


if __name__ == '__main__':
    import sys
    sys.exit(make_template())
