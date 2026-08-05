"""
Парсер чеков Х5 Клуб → Чеки.xlsx.

Точка входа из командной строки и из кнопки «Выгрузить чеки» в бюджет.xlsx.

Работает так:
  1. Читает настройки из бюджет.xlsx (лист «Меню»): период загрузки,
     выходной файл.
  2. Открывает Edge (отдельный профиль) со страницей истории заказов.
  3. Пользователь входит вручную (телефон + SMS) — сессия сохраняется.
  4. Парсер сам выбирает период в календаре и выгружает все чеки.
  5. Превращает заказы в чеки (суммы, категории, доставка, возвраты)
     и пишет в Чеки.xlsx (листы «Чеки», «Позиции», «Сводка»).
  6. Пишет статус в бюджет.xlsx («Последний запуск»).

Использование:
  python main.py                 — использует настройки из бюджет.xlsx
  python main.py --help          — параметры командной строки
"""

import argparse
import re
import sys
from datetime import datetime
from pathlib import Path

from parser import x5_orders
from parser.budget import create_budget, read_menu
from parser.excel_out import write_checks
from parser.x5_automation import connect, ensure_page, fetch_orders, get_status, is_cdp_alive, log

ROOT = Path(__file__).resolve().parent
DEFAULT_BUDGET = ROOT / 'бюджет.xlsx'


def _status_ok(text):
    print(text)
    return text


def _status_err(text):
    print(text, file=sys.stderr)
    return text


def parse_period(value):
    """Разбирает строку периода меню → параметры для fetch_orders.

    Поддерживает:
      - '12 мес', '3 мес', '1 мес'  → monthsBack
      - '7 дн', '30 дн', 'неделя'   → daysBack
      - 'ГГГГ-ММ-ДД ГГГГ-ММ-ДД'     → dateFrom/dateTo (точные даты)
      - пусто                       → весь архив (12 месяцев)
    """
    value = (value or '').strip().lower()
    if not value:
        return {}

    m = re.match(r'^(\d{1,2})\s*мес', value)
    if m:
        return {'months_back': int(m.group(1))}

    m = re.match(r'^(\d{1,3})\s*дн', value)
    if m:
        return {'days_back': int(m.group(1))}
    if value in ('неделя', 'неделю', '7д'):
        return {'days_back': 7}

    m = re.search(r'(\d{4}-\d{2}-\d{2})\s*(\d{4}-\d{2}-\d{2})', value)
    if m:
        return {'date_from': m.group(1), 'date_to': m.group(2)}

    return {}


def run(budget_file=None, out_file=None, period=None, max_orders=200):
    """Запускает парсер. Возвращает статус (str) для записи в бюджет.xlsx."""
    budget_file = Path(budget_file or DEFAULT_BUDGET)

    try:
        menu = read_menu(budget_file) if budget_file.exists() else {}
    except Exception as e:
        return _status_err(f'Ошибка чтения меню: {e}')

    out_file = out_file or menu.get('out_file') or 'Чеки.xlsx'
    period = period or menu.get('period') or '12 мес'

    out_path = Path(out_file)
    if not out_path.is_absolute():
        out_path = ROOT / out_path

    try:
        params = parse_period(period)
        log_period = period if str(period).strip() else 'весь архив'

        # Браузер уже запущен? Если нет — открываем Edge и страницу истории.
        if not is_cdp_alive():
            st = connect()
            log(f'Состояние после открытия: {st.get("state")}')
        else:
            log('Edge уже открыт — подключаюсь к существующему браузеру.')

        if get_status().get('state') != 'ready':
            return _status_err(
                'Нужна авторизация в окне Edge. Введите телефон и код из SMS, '
                'потом снова нажмите «Выгрузить чеки».'
            )

        result = fetch_orders(
            ensure_page(),
            months_back=params.get('months_back', 12),
            days_back=params.get('days_back'),
            date_from=params.get('date_from'),
            date_to=params.get('date_to'),
            max_orders=max_orders,
        )
        if result['status'] != 'ok':
            return _status_err(f'Ошибка загрузки: {result.get("status")}')

        orders = result['orders']
        if not orders:
            msg = 'OK: за выбранный период чеков не найдено'
            print(msg)
            try:
                create_budget(budget_file, status=msg, params=menu)
            except Exception as e:
                print(f'Не удалось обновить статус в бюджет.xlsx: {e}')
            return msg

        checks = x5_orders.orders_to_receipts(orders)
        write_checks(checks, out_path)

        total = sum(c['summary']['total'] for c in checks)
        stamp = datetime.now().strftime('%d.%m.%Y %H:%M')
        msg = f'OK {stamp}: {len(checks)} чеков ({log_period}), итого {round(total, 2)} ₽ → {out_path.name}'
        print(msg)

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
    parser.add_argument('--out-file', help='выходной файл Чеки.xlsx')
    parser.add_argument('--period', help='период: 12 мес / 3 мес / 1 мес / 7 дн / ГГГГ-ММ-ДД ГГГГ-ММ-ДД')
    parser.add_argument('--max-orders', type=int, default=200,
                        help='максимум чеков за загрузку (по умолчанию 200)')
    args = parser.parse_args()

    status = run(budget_file=args.budget, out_file=args.out_file,
                 period=args.period, max_orders=args.max_orders)
    sys.exit(0 if status.startswith('OK') else 1)


if __name__ == '__main__':
    main()
