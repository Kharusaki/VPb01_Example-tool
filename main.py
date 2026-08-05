"""
Парсер чеков Х5 Клуб → Чеки.xlsx.

Точка входа из командной строки и из кнопки «Выгрузить чеки» в бюджет.xlsx.

Работает так:
  1. Читает настройки из бюджет.xlsx (лист «Меню»): папку с JSON-заказами,
     выходной файл, диапазон дат.
  2. Загружает все .json из папки (архивы x5club-orders-*.json или сырые
     массивы заказов), объединяет и дедуплицирует по номеру заказа.
  3. Превращает заказы в чеки (суммы, категории, доставка, возвраты).
  4. Фильтрует по датам, если задан диапазон.
  5. Выгружает в Чеки.xlsx (листы «Чеки», «Позиции», «Сводка»).
  6. Пишет статус в бюджет.xlsx («Последний запуск»).

Использование:
  python main.py                 — использует настройки из бюджет.xlsx
  python main.py --help          — параметры командной строки
"""

import argparse
import sys
from datetime import datetime
from pathlib import Path

from parser import x5_orders
from parser.budget import create_budget, read_menu
from parser.excel_out import write_checks

ROOT = Path(__file__).resolve().parent
DEFAULT_BUDGET = ROOT / 'бюджет.xlsx'


def _status_ok(text):
    print(text)
    return text


def _status_err(text):
    print(text, file=sys.stderr)
    return text


def collect_orders(data_dir):
    """Собирает все сырые заказы из .json файлов папки, дедуплицируя по rtlTxnId."""
    data_dir = Path(data_dir)
    if not data_dir.is_dir():
        raise FileNotFoundError(f'Папка не найдена: {data_dir}')

    files = sorted(data_dir.glob('*.json'))
    if not files:
        raise FileNotFoundError(f'В папке нет .json файлов: {data_dir}')

    seen = set()
    orders = []
    for f in files:
        batch = x5_orders.load_orders(str(f))
        for o in batch:
            oid = o.get('rtlTxnId') or o.get('id') or ''
            if oid:
                if oid in seen:
                    continue
                seen.add(oid)
            orders.append(o)
    return orders


def filter_by_dates(orders, date_from, date_to):
    """Оставляет заказы, у которых дата (created → YYMMDD из номера) в диапазоне."""
    if not date_from and not date_to:
        return orders
    out = []
    for o in orders:
        d = x5_orders.parse_receipt(o)['orderDate'] or ''
        if date_from and d < date_from:
            continue
        if date_to and d > date_to:
            continue
        out.append(o)
    return out


def run(budget_file=None, data_dir=None, out_file=None, date_from=None, date_to=None):
    """Запускает парсер. Возвращает статус (str) для записи в бюджет.xlsx."""
    budget_file = Path(budget_file or DEFAULT_BUDGET)

    try:
        menu = read_menu(budget_file) if budget_file.exists() else {}
    except Exception as e:
        return _status_err(f'Ошибка чтения меню: {e}')

    data_dir = data_dir or menu.get('data_dir') or str(ROOT / 'data')
    out_file = out_file or menu.get('out_file') or 'Чеки.xlsx'
    date_from = date_from or menu.get('date_from') or ''
    date_to = date_to or menu.get('date_to') or ''

    out_path = Path(out_file)
    if not out_path.is_absolute():
        out_path = ROOT / out_path

    try:
        orders = collect_orders(data_dir)
        if not orders:
            return _status_err(f'В {data_dir} нет заказов (пустые .json)')
        print(f'Загружено заказов: {len(orders)}')

        orders = filter_by_dates(orders, date_from, date_to)
        print(f'После фильтра по датам: {len(orders)}')

        checks = x5_orders.orders_to_receipts(orders)
        write_checks(checks, out_path)

        total = sum(c['summary']['total'] for c in checks)
        stamp = datetime.now().strftime('%d.%m.%Y %H:%M')
        msg = f'OK {stamp}: {len(checks)} чеков, итого {round(total, 2)} ₽ → {out_path.name}'
        print(msg)

        # Пишем статус в бюджет.xlsx, сохраняя настройки
        try:
            create_budget(budget_file, status=msg, params=menu)
        except Exception as e:
            print(f'Не удалось обновить статус в бюджет.xlsx: {e}')
        return msg
    except Exception as e:
        msg = f'Ошибка: {e}'
        print(msg, file=sys.stderr)
        try:
            create_budget(budget_file, status=msg, params=menu)
        except Exception:
            pass
        return msg


def main():
    # Консоль Windows: выводим в UTF-8 (в выгрузить_чеки.bat стоит chcp 65001)
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        sys.stderr.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

    parser = argparse.ArgumentParser(description='Парсер чеков Х5 Клуб → Чеки.xlsx')
    parser.add_argument('--budget', help='путь к бюджет.xlsx (по умолчанию рядом со скриптом)')
    parser.add_argument('--data-dir', help='папка с JSON-заказами Х5')
    parser.add_argument('--out-file', help='выходной файл Чеки.xlsx')
    parser.add_argument('--date-from', help='дата с (ГГГГ-ММ-ДД)')
    parser.add_argument('--date-to', help='дата по (ГГГГ-ММ-ДД)')
    args = parser.parse_args()

    status = run(budget_file=args.budget, data_dir=args.data_dir, out_file=args.out_file,
                 date_from=args.date_from, date_to=args.date_to)
    sys.exit(0 if status.startswith('OK') else 1)


if __name__ == '__main__':
    main()
