"""
Парсер чеков Х5 Клуб → бюджет.xlsx (вкладки «Чеки», «Позиции», «Сводка», «Дашборд»).

Точка входа из командной строки и из кнопки «Выгрузить чеки» в бюджет.xlsx.

Работает так:
  1. Читает настройки из бюджет.xlsx (лист «Меню»): период загрузки.
  2. Открывает Edge (отдельный профиль) со страницей истории заказов.
  3. Ждёт, пока пользователь войдёт вручную (телефон + код из SMS) — дальше
     ничего запускать не нужно, парсер продолжает сам.
  4. Выбирает период в календаре и выгружает все чеки.
  5. Превращает заказы в чеки (суммы, категории, доставка, возвраты) и пишет
     их во вкладки «Чеки», «Позиции», «Сводка» + «Дашборд» (графики) этого же
     файла бюджет.xlsx.
  6. Пишет статус в лист «Меню» («Последний запуск»).

Использование:
  python main.py                 — использует настройки из бюджет.xlsx
  python main.py --fresh         — сбросить сессию Edge и войти заново
  python main.py --help          — параметры командной строки
"""

import argparse
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

from parser import x5_orders
from parser.budget import create_budget, read_menu
from parser.dashboard import add_dashboard
from parser.excel_out import write_checks
from parser.x5_automation import (PROFILE_DIR, close, connect, ensure_page,
                                  fetch_orders, get_status, is_cdp_alive,
                                  kill_edge, log, wait_for_login)

ROOT = Path(__file__).resolve().parent
DEFAULT_BUDGET = ROOT / 'бюджет.xlsx'


def _status_err(text):
    print(text, file=sys.stderr)
    return text


def parse_period(value):
    """Разбирает строку периода меню → параметры для fetch_orders.

    Поддерживает:
      - '12 мес', '3 мес', '1 мес'  → monthsBack
      - '7 дн', '30 дн', 'неделя'   → daysBack
      - 'ДД.ММ.ГГГГ ДД.ММ.ГГГГ'     → dateFrom/dateTo (формат меню)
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

    # Свои даты в формате ДД.ММ.ГГГГ
    m = re.search(r'(\d{2})\.(\d{2})\.(\d{4})\s+(\d{2})\.(\d{2})\.(\d{4})', value)
    if m:
        return {'date_from': f'{m.group(3)}-{m.group(2)}-{m.group(1)}',
                'date_to': f'{m.group(6)}-{m.group(5)}-{m.group(4)}'}

    m = re.search(r'(\d{4}-\d{2}-\d{2})\s*(\d{4}-\d{2}-\d{2})', value)
    if m:
        return {'date_from': m.group(1), 'date_to': m.group(2)}

    return {}


def reset_profile():
    """Закрывает Edge парсера и удаляет профиль — вход с нуля."""
    log('Сброс сессии: закрываю Edge и удаляю профиль…')
    kill_edge()
    shutil.rmtree(PROFILE_DIR, ignore_errors=True)
    log('Профиль очищен.')


def build_report(budget_file, checks, menu, msg, period_label):
    """Собирает бюджет.xlsx: Меню + данные чеков + дашборд."""
    create_budget(budget_file, status=msg, params=menu)
    write_checks(checks, budget_file)
    if checks:
        add_dashboard(budget_file, checks, period_label)
    _open_result(budget_file)


def _open_result(budget_file):
    """Открывает готовый файл в Excel (пользователю не нужно закрывать его самому)."""
    try:
        os.startfile(str(budget_file))
    except Exception:
        pass


def run(budget_file=None, period=None, max_orders=200, login_timeout=600, fresh=False):
    """Запускает парсер. Возвращает статус (str) для записи в бюджет.xlsx."""
    budget_file = Path(budget_file or DEFAULT_BUDGET)

    try:
        menu = read_menu(budget_file) if budget_file.exists() else {}
    except Exception as e:
        return _status_err(f'Ошибка чтения меню: {e}')

    period = (period or menu.get('period') or '').strip()

    # Не запускаем парсер с неопределённым периодом.
    if not period:
        if not budget_file.exists():
            msg = ('Ошибка: файл бюджет.xlsx не найден. Создайте шаблон — '
                   'запустите «создать_шаблон.bat» в папке парсера.')
        else:
            msg = ('Ошибка: не указан период. Откройте вкладку «Меню», выберите '
                   'период в выпадающем списке и нажмите «Выгрузить чеки».')
        _status_err(msg)
        try:
            if budget_file.exists():
                create_budget(budget_file, status=msg, params=menu)
        except Exception:
            pass
        return msg

    # «Свои даты» из выпадающего списка меню → строки дат из полей ДД.ММ.ГГГГ
    is_custom = str(period).strip().lower() in ('свои даты', 'свои')
    if is_custom:
        date_from = str(menu.get('date_from') or '').strip()
        date_to = str(menu.get('date_to') or '').strip()
        if not date_from or not date_to:
            msg = 'Ошибка: для «Своих дат» укажите обе даты (ДД.ММ.ГГГГ) на вкладке «Меню»'
            _status_err(msg)
            try:
                create_budget(budget_file, status=msg, params=menu)
            except Exception:
                pass
            return msg
        period = f'{date_from} {date_to}'
    log_period = period if str(period).strip() else 'весь архив'

    try:
        params = parse_period(period)

        if fresh:
            reset_profile()

        # Браузер уже запущен? Если нет — открываем Edge и страницу истории.
        if not is_cdp_alive():
            print('Откроется окно Edge: введите телефон и код из SMS — дальше всё автоматически.')
            st = connect()
            log(f'Состояние после открытия: {st.get("state")}')
        else:
            log('Edge уже открыт — подключаюсь к существующему браузеру.')

        # Ждём авторизацию — пользователю остаётся только ввести код из SMS.
        if get_status().get('state') != 'ready':
            if not wait_for_login(timeout_sec=login_timeout):
                msg = 'Ошибка: не дождались входа (введите телефон и код из SMS в окне Edge)'
                _status_err(msg)
                try:
                    create_budget(budget_file, status=msg, params=menu)
                except Exception:
                    pass
                return msg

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
                build_report(budget_file, [], menu, msg, log_period)
            except PermissionError:
                return _status_err('Не удалось записать бюджет.xlsx: файл открыт в Excel. '
                                   'Закройте его и запустите ещё раз.')
            return msg

        checks = x5_orders.orders_to_receipts(orders)

        total = sum(c['summary']['total'] for c in checks)
        stamp = datetime.now().strftime('%d.%m.%Y %H:%M')
        msg = f'OK {stamp}: {len(checks)} чеков ({log_period}), итого {round(total, 2)} ₽'
        print(msg)

        try:
            build_report(budget_file, checks, menu, msg, log_period)
        except PermissionError:
            return _status_err('Не удалось записать бюджет.xlsx: файл открыт в Excel. '
                               'Закройте его и запустите ещё раз.')
        print(f'Записано: {budget_file.name} (Чеки, Позиции, Сводка, Дашборд)')
        return msg
    except Exception as e:
        msg = f'Ошибка: {e}'
        print(msg, file=sys.stderr)
        try:
            create_budget(budget_file, status=msg, params=menu)
        except Exception:
            pass
        return msg
    finally:
        # Чисто отключаем драйвер Playwright (Edge и сессия остаются открытыми).
        close()


def main():
    # Консоль Windows: кодировку выбирает сам Python, непечатаемые символы не роняют вывод.
    try:
        sys.stdout.reconfigure(errors='replace')
        sys.stderr.reconfigure(errors='replace')
    except Exception:
        pass

    parser = argparse.ArgumentParser(description='Парсер чеков Х5 Клуб → бюджет.xlsx')
    parser.add_argument('--budget', help='путь к бюджет.xlsx (по умолчанию рядом со скриптом)')
    parser.add_argument('--period', help='период: 12 мес / 3 мес / 1 мес / 7 дн / ГГГГ-ММ-ДД ГГГГ-ММ-ДД')
    parser.add_argument('--max-orders', type=int, default=200,
                        help='максимум чеков за загрузку (по умолчанию 200)')
    parser.add_argument('--login-timeout', type=int, default=600,
                        help='сколько секунд ждать вход по SMS (по умолчанию 600)')
    parser.add_argument('--fresh', action='store_true',
                        help='сбросить сессию Edge и войти заново (с нуля)')
    args = parser.parse_args()

    status = run(budget_file=args.budget, period=args.period,
                 max_orders=args.max_orders, login_timeout=args.login_timeout,
                 fresh=args.fresh)
    sys.exit(0 if status.startswith('OK') else 1)


if __name__ == '__main__':
    main()
