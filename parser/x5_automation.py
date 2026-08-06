"""
Автоматизация браузера для парсера чеков Х5 Клуб.

Порт server/x5clubSync.mjs из family-nutrition на Python (Playwright).

Подход:
  - запускаем обычный Edge на отдельном профиле (.data/x5club-edge-profile)
    с отладочным CDP-портом; подключаемся через connectOverCDP — системные
    браузеры (chromium и т.п.) скачивать не нужно;
  - вход выполняет пользователь вручную (телефон + SMS), сессия сохраняется
    в профиле между запусками;
  - период выбираем через календарь (select_period), чеки ловим из POST-ответов
    /lk/history.data при кликах «Показать ещё»;
  - компактный JSON SPA (Remix) разворачиваем через parse_compact_json.

Функции:
  - is_cdp_alive()      — жив ли Edge с CDP-портом;
  - connect()           — запускает/подключает Edge и открывает страницу истории;
  - get_status()        — состояние: offline | login | captcha | ready;
  - fetch_orders()      — собирает сырые заказы Х5 (список dict) за период.
"""

import json
import re
import subprocess
import time
import urllib.request
from datetime import date, datetime, timedelta
from pathlib import Path

from playwright.sync_api import sync_playwright

from . import x5_orders

ROOT = Path(__file__).resolve().parent.parent
PROFILE_DIR = ROOT / '.data' / 'x5club-edge-profile'
HOME_URL = 'https://x5club.ru/'
ORDERS_URL = 'https://x5club.ru/lk/history'
CDP_PORT = 9334
CDP_URL = f'http://127.0.0.1:{CDP_PORT}'
EDGE_CANDIDATES = [
    r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe',
    r'C:\Program Files\Microsoft\Edge\Application\msedge.exe',
]
CAPTCHA_HINTS = ['капч', 'убедить', 'не робот', 'провер', 'картинк',
                 'горизонтально', 'подтвердите', 'защита']

_pw = None
_browser = None
_page = None

# --- Словари месяцев (соответствуют UI календаря x5club.ru) ---
MONTH_ABBR = {'ЯНВ': 0, 'ФЕВ': 1, 'МАРТ': 2, 'АПР': 3, 'МАЙ': 4, 'ИЮНЬ': 5,
              'ИЮЛЬ': 6, 'АВГ': 7, 'СЕНТ': 8, 'ОКТЯ': 9, 'НОЯБ': 10, 'ДЕКА': 11}
MONTH_ABBR_REV = {v: k for k, v in MONTH_ABBR.items()}
MONTH_SHORT = {0: 'Янв', 1: 'Фев', 2: 'Мар', 3: 'Апр', 4: 'Май', 5: 'Июн',
               6: 'Июл', 7: 'Авг', 8: 'Сен', 9: 'Окт', 10: 'Ноя', 11: 'Дек'}
MONTH_FULL = {0: 'Январь', 1: 'Февраль', 2: 'Март', 3: 'Апрель', 4: 'Май',
              5: 'Июнь', 6: 'Июль', 7: 'Август', 8: 'Сентябрь', 9: 'Октябрь',
              10: 'Ноябрь', 11: 'Декабрь'}

# JS: нормализация ё/е (кнопка может быть «Показать ещё», а ищем «еще»)
_NORM_JS = "s => s.toLowerCase().replaceAll('\\u0451', '\\u0435')"


def log(msg):
    print(f'[x5club] {datetime.now().strftime("%H:%M:%S")} {msg}')


def edge_path():
    for p in EDGE_CANDIDATES:
        if Path(p).exists():
            return p
    return None


def is_cdp_alive():
    try:
        with urllib.request.urlopen(f'{CDP_URL}/json/version', timeout=2) as r:
            return r.status == 200
    except Exception:
        return False


def close():
    """Чисто отключает Playwright от Edge.

    Окно Edge и профиль (сессия) остаются живыми — при следующем запуске
    подключимся заново. Останавливаем только node-драйвер, чтобы при выходе
    из Python не было мусорного EPIPE в консоли.
    """
    global _pw, _browser, _page
    _browser = None
    _page = None
    if _pw is not None:
        try:
            _pw.stop()
        except Exception:
            pass
    _pw = None


def kill_edge():
    """Закрывает Edge-процессы на профиле парсера (для полного сброса сессии)."""
    close()
    script = (
        "Get-CimInstance Win32_Process | "
        "Where-Object { $_.Name -like 'msedge.exe' -and $_.CommandLine -match 'x5club-edge-profile' } | "
        "ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"
    )
    subprocess.run(['powershell', '-NoProfile', '-Command', script],
                   capture_output=True, text=True)
    time.sleep(1)


def launch_edge():
    exe = edge_path()
    if not exe:
        raise RuntimeError('Edge не найден на этом компьютере')
    PROFILE_DIR.mkdir(parents=True, exist_ok=True)

    if is_cdp_alive():
        log('CDP уже активен — подключаюсь к существующему Edge.')
        return

    log(f'Запускаю Edge на профиле {PROFILE_DIR}…')
    args = [
        exe,
        f'--remote-debugging-port={CDP_PORT}',
        '--remote-debugging-address=127.0.0.1',
        f'--user-data-dir={PROFILE_DIR}',
        '--profile-directory=Default',
        '--no-first-run',
        '--no-default-browser-check',
        HOME_URL,
    ]
    subprocess.Popen(args, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

    for _ in range(60):
        if is_cdp_alive():
            return
        time.sleep(1)
    raise RuntimeError('Edge не открыл CDP-порт за 60 c')


def ensure_page():
    global _pw, _browser, _page
    if _browser is None or not _browser.is_connected():
        if _pw is None:
            _pw = sync_playwright().start()
        _browser = _pw.chromium.connect_over_cdp(CDP_URL)
        _page = None
    if _page is None or not _page.is_closed():
        context = _browser.contexts[0]
        _page = next((p for p in context.pages if 'x5club.ru' in (p.url or '')), None)
    if _page is None:
        context = _browser.contexts[0]
        _page = context.new_page()
    return _page


# ============================================================
# Состояние интеграции (порт getStatus)
# ============================================================

def _page_text(p):
    try:
        return p.evaluate("() => document.body ? document.body.innerText : ''")
    except Exception:
        return ''


def _has_phone_input(p):
    try:
        return bool(p.evaluate(
            "() => !!document.querySelector('input[type=\"tel\"], input[autocomplete=\"tel\"], input[inputmode=\"tel\"]')"
        ))
    except Exception:
        return False


def detect_state(text):
    if not text:
        return 'unknown'
    if any(h in text.lower() for h in CAPTCHA_HINTS):
        return 'captcha'
    has_date = re.search(r'\d{1,2}\.\d{1,2}\.\d{4}', text) is not None
    has_rub = '₽' in text
    if has_date or has_rub:
        return 'ready'
    return 'login'


def get_status():
    if not is_cdp_alive():
        return {'running': False, 'state': 'offline'}
    try:
        p = ensure_page()
        text = _page_text(p)
        state = 'login' if _has_phone_input(p) else detect_state(text)
        return {'running': True, 'state': state}
    except Exception as e:
        return {'running': True, 'state': 'unknown', 'error': str(e)}


def wait_for_login(timeout_sec=600, poll=3):
    """Ждёт, пока пользователь войдёт в X5 Клуб в открытом окне Edge.

    Возвращает True, когда статус стал 'ready' (авторизация выполнена).
    """
    log('Ожидаю вход в X5 Клуб: введите телефон и код из SMS в окне Edge…')
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        st = get_status()
        state = st.get('state')
        if state == 'ready':
            log('Вход выполнен — продолжаю.')
            return True
        time.sleep(poll)
    log('Не дождался входа. Запустите ещё раз после входа.')
    return False


def connect():
    """Запускает/подключает Edge и открывает страницу истории (прогрев)."""
    launch_edge()
    p = ensure_page()

    log(f'Открываю {HOME_URL} (прогрев)…')
    p.goto(HOME_URL, wait_until='domcontentloaded', timeout=60000)
    p.wait_for_timeout(5000)

    log(f'Перехожу на {ORDERS_URL}…')
    p.goto(ORDERS_URL, wait_until='domcontentloaded', timeout=60000)
    p.wait_for_timeout(4000)

    return get_status()


# ============================================================
# Разбор компактного JSON SPA (порт parseCompactJson, findReceipts)
# ============================================================

def parse_compact_json(raw_text):
    """Разворачивает компактный JSON от x5club.ru в обычную структуру."""
    text = (raw_text or '').strip()
    if not text.startswith('['):
        try:
            data = json.loads(text)
        except Exception:
            return []
        return data if isinstance(data, list) else []

    depth = 0
    in_str = False
    esc = False
    end_idx = -1
    for i, ch in enumerate(text):
        if esc:
            esc = False
            continue
        if ch == '\\':
            esc = True
            continue
        if ch == '"':
            in_str = not in_str
            continue
        if in_str:
            continue
        if ch == '[':
            depth += 1
        elif ch == ']':
            depth -= 1
            if depth == 0:
                end_idx = i + 1
                break
    if end_idx == -1:
        return []
    try:
        data = json.loads(text[:end_idx])
    except Exception:
        return []
    if not isinstance(data, list):
        return []

    n = len(data)
    resolved = {}
    resolving = set()

    def is_ref(v):
        return isinstance(v, int) and not isinstance(v, bool) and 0 <= v < n

    def resolve(idx):
        if idx in resolved:
            return resolved[idx]
        if idx in resolving:
            return '[Circular]'
        if not 0 <= idx < n:
            return None
        resolving.add(idx)
        val = data[idx]
        if val is None or isinstance(val, (str, int, float, bool)):
            result = val
        elif isinstance(val, list):
            if val and all(is_ref(x) for x in val):
                result = [resolve(x) for x in val]
            else:
                result = [resolve(x) if is_ref(x) else x for x in val]
        elif isinstance(val, dict):
            result = {}
            for k, v in val.items():
                if k.startswith('_'):
                    try:
                        ki = int(k[1:])
                    except ValueError:
                        continue
                    key_name = data[ki] if 0 <= ki < n and isinstance(data[ki], str) else None
                    if key_name is None:
                        continue
                    if isinstance(v, int) and not isinstance(v, bool):
                        if v < 0:
                            result[key_name] = None
                        elif 0 <= v < n:
                            result[key_name] = resolve(v)
                        else:
                            result[key_name] = v
                    else:
                        result[key_name] = v
                else:
                    result[k] = resolve(v) if is_ref(v) else v
        else:
            result = val
        resolving.discard(idx)
        resolved[idx] = result
        return result

    return [resolve(i) for i in range(n)]


def find_receipts(table):
    """Ищет чеки в распарсенном ответе: receiptsResponse / additionalReceiptsResponse."""
    receipts = []
    seen = set()

    def add(r):
        if not r or not isinstance(r, dict):
            return
        rid = r.get('rtlTxnId') or r.get('id') or ''
        if rid:
            if rid in seen:
                return
            seen.add(rid)
        receipts.append(r)

    for item in table:
        if not isinstance(item, dict):
            continue
        if 'receiptsResponse' in item:
            rr = item['receiptsResponse']
            if isinstance(rr, list):
                for r in rr:
                    add(r)
            elif isinstance(rr, dict):
                if isinstance(rr.get('data'), list):
                    for r in rr['data']:
                        add(r)
                elif isinstance(rr.get('data'), dict):
                    add(rr['data'])
                if rr.get('rtlTxnId') or rr.get('id'):
                    add(rr)
        if isinstance(item.get('additionalReceiptsResponse'), list):
            for r in item['additionalReceiptsResponse']:
                add(r)
    for item in table:
        if (isinstance(item, dict) and item.get('rtlTxnId') and item.get('title')
                and isinstance(item.get('items'), list)):
            add(item)
    return receipts


def api_get(p, url):
    js = """
    (fetchUrl) => new Promise((resolve) => {
      fetch(fetchUrl, {
        credentials: 'include',
        headers: { accept: 'application/json, text/plain, */*' },
      })
        .then(r => r.ok ? r.text().then(t => resolve({ ok: true, text: t }))
                          : resolve({ ok: false, status: r.status }))
        .catch(e => resolve({ ok: false, error: String(e) }));
    })
    """
    return p.evaluate(js, url)


# ============================================================
# UI-автоматизация: календарь периода (порт selectPeriod)
# ============================================================

def _click_by_text(p, selector, text, exact=True, includes=False,
                   min_top=0, max_left=99999, wait_ms=0):
    js = f"""
    (args) => {{
      const norm = {_NORM_JS};
      const els = document.querySelectorAll(args.selector);
      for (const e of els) {{
        const t = (e.innerText || '').trim();
        const r = e.getBoundingClientRect();
        let match;
        if (args.includes) match = norm(t).includes(norm(args.text));
        else if (args.exact) match = t === args.text;
        else match = norm(t) === norm(args.text);
        if (!match) continue;
        if (args.minTop && r.top < args.minTop) continue;
        if (args.maxLeft && r.left > args.maxLeft) continue;
        e.click();
        return true;
      }}
      return false;
    }}
    """
    clicked = bool(p.evaluate(js, {
        'selector': selector, 'text': text,
        'exact': exact, 'includes': includes,
        'minTop': min_top, 'maxLeft': max_left,
    }))
    if wait_ms:
        p.wait_for_timeout(wait_ms)
    return clicked


def _header_top_of(p, label):
    js = f"""
    (want) => {{
      const norm = {_NORM_JS};
      for (const e of document.querySelectorAll('button')) {{
        const t = (e.innerText || '').trim();
        if (norm(t) === norm(want)) return e.getBoundingClientRect().top;
      }}
      return null;
    }}
    """
    return p.evaluate(js, label)


def _click_day(p, day, min_top):
    """Кликает на день в календаре (точное совпадение текста кнопки)."""
    js = """
    (args) => {
      for (const e of document.querySelectorAll('button')) {
        const r = e.getBoundingClientRect();
        if (e.innerText.trim() === String(args.day) && r.top > args.minTop) {
          e.click();
          return true;
        }
      }
      return false;
    }
    """
    for _ in range(3):
        if p.evaluate(js, {'day': day, 'minTop': min_top}):
            return True
        p.wait_for_timeout(500)
    return False


def _open_calendar(p, month_abbr):
    """Открывает календарь — клик на div с текстом текущего месяца."""
    js = f"""
    (target) => {{
      const lower = target.toLowerCase();
      const els = document.querySelectorAll('div');
      for (const e of els) {{
        if (e.innerText.trim().toLowerCase() === lower && getComputedStyle(e).cursor === 'pointer') {{
          e.click();
          return true;
        }}
      }}
      return false;
    }}
    """
    if p.evaluate(js, month_abbr):
        return True
    log('Не удалось открыть календарь — перезагружаю /lk/history...')
    p.goto(ORDERS_URL, wait_until='domcontentloaded', timeout=30000)
    p.wait_for_timeout(5000)
    return bool(p.evaluate(js, month_abbr))


def select_period(p, months_back=12, days_back=None, date_from=None, date_to=None):
    """Открывает календарь и выбирает период (порт selectPeriod из JS)."""
    now = datetime.now()
    to_date = _parse_date_str(date_to) if date_to else now
    cur_month = to_date.month - 1
    cur_year = to_date.year
    cur_day = to_date.day

    if date_from:
        start_date = _parse_date_str(date_from)
    elif days_back:
        start_date = to_date - timedelta(days=days_back - 1)
    else:
        start_date = _shift_months(to_date, months_back - 1)
    start_month = start_date.month - 1
    start_year = start_date.year

    if date_from and date_to:
        label = f'{date_from} — {date_to}'
    elif days_back:
        label = f'{days_back} дн.'
    else:
        label = f'{months_back} мес'
    log(f'Выбор периода: {label}')

    # 1. Открываем календарь
    month_abbr = MONTH_SHORT[cur_month]
    log(f'Ищу кнопку периода: "{month_abbr}"')
    if not _open_calendar(p, month_abbr):
        log('Кнопка периода не найдена после перезагрузки')
        return False
    p.wait_for_timeout(1500)

    # 2. Переходим в выбор месяца
    cur_month_full = MONTH_FULL[cur_month]
    step2 = _click_by_text(p, 'button', f'{cur_month_full} {cur_year}', wait_ms=1000)
    log(f'Шаг 2 (клик "{cur_month_full} {cur_year}"): {step2}')

    # 3. Стартовый год отличается — переключаем
    if start_year != cur_year:
        step3 = _click_by_text(p, 'button', str(start_year), wait_ms=800)
        log(f'Шаг 3 (клик "{start_year}"): {step3}')

    # 4. Стартовый месяц
    step4 = _click_by_text(p, 'button', MONTH_ABBR_REV[start_month], includes=True, wait_ms=1000)
    log(f'Шаг 4 (клик "{MONTH_ABBR_REV[start_month]}"): {step4}')

    # 5. Стартовый день
    p.wait_for_timeout(500)
    start_header_top = _header_top_of(p, f'{MONTH_FULL[start_month]} {start_year}')
    start_day_top = (start_header_top or 400) + 100
    step5 = _click_day(p, start_date.day, start_day_top)
    log(f'Шаг 5 (клик день {start_date.day}): {step5}')

    # 6. Возвращаемся к выбору месяца
    step6 = _click_by_text(p, 'button', f'{MONTH_FULL[start_month]} {start_year}', wait_ms=800)
    log(f'Шаг 6 (клик "{MONTH_FULL[start_month]} {start_year}"): {step6}')

    # 7. Возврат к текущему году
    if start_year != cur_year:
        step7 = _click_by_text(p, 'button', str(cur_year), wait_ms=800)
        log(f'Шаг 7 (клик "{cur_year}"): {step7}')

    # 8. Конечный месяц
    step8 = _click_by_text(p, 'button', MONTH_ABBR_REV[cur_month], includes=True, wait_ms=800)
    log(f'Шаг 8 (клик "{MONTH_ABBR_REV[cur_month]}"): {step8}')

    # 9. Конечный день
    p.wait_for_timeout(500)
    end_header_top = _header_top_of(p, f'{MONTH_FULL[cur_month]} {cur_year}')
    end_day_top = (end_header_top or 400) + 100
    step9 = _click_day(p, cur_day, end_day_top)
    log(f'Шаг 9 (клик день {cur_day}): {step9}')

    # 10. «Выбрать»
    step10 = _click_by_text(p, 'button', 'Выбрать', wait_ms=5000)
    log(f'Шаг 10 (клик "Выбрать"): {step10}')

    return True


def period_applied(p):
    """Проверяет, что кнопка периода показывает диапазон, а не один месяц."""
    js = f"""
    () => {{
      const norm = {_NORM_JS};
      for (const e of document.querySelectorAll('div, button')) {{
        const t = (e.innerText || '').trim();
        const s = getComputedStyle(e);
        const r = e.getBoundingClientRect();
        if (s.cursor === 'pointer' && t.length > 0 && t.length < 30 && r.top > 150 && r.top < 350) {{
          const nt = norm(t);
          if (/[\\u2013\\u2014]/.test(nt)) return true;
          if (/\\d{{4}}/.test(nt)) return true;
        }}
      }}
      return false;
    }}
    """
    try:
        return bool(p.evaluate(js))
    except Exception:
        return False


def _parse_date_str(s):
    m = re.match(r'^(\d{4})-(\d{2})-(\d{2})', s or '')
    if not m:
        return datetime.now()
    return datetime(int(m[1]), int(m[2]), int(m[3]))


def _shift_months(dt, n):
    """Возвращает datetime за n месяцев до dt (1-е число месяца)."""
    m = dt.month - n
    y = dt.year + (m - 1) // 12
    m = (m - 1) % 12 + 1
    return datetime(y, m, 1)


# ============================================================
# Сбор заказов (порт fetchOrders)
# ============================================================

def fetch_orders(p, months_back=12, days_back=None, date_from=None, date_to=None,
                 max_orders=200):
    """Собирает сырые заказы Х5 за период через UI-автоматизацию.

    Возвращает список сырых заказов (совместим с x5_orders.parse_receipt).
    """
    if get_status().get('state') != 'ready':
        return {'status': 'login-required', 'orders': []}

    data_bodies = []

    def response_handler(res):
        if 'history.data' in res.url and res.request.method == 'POST':
            try:
                data_bodies.append(res.body().decode('utf-8', errors='replace'))
            except Exception:
                pass

    p.on('response', response_handler)

    try:
        log('Переход на /lk/history (чистая страница)...')
        p.goto(ORDERS_URL, wait_until='domcontentloaded', timeout=60000)
        p.wait_for_timeout(3000)

        # 1. Период
        period_set = False
        try:
            period_set = select_period(p, months_back=months_back, days_back=days_back,
                                       date_from=date_from, date_to=date_to)
        except Exception as e:
            log(f'Ошибка выбора периода: {e}')
        if period_set:
            try:
                period_set = period_applied(p)
            except Exception:
                period_set = False
            if not period_set:
                log('Период не применился, повторяю попытку...')
                try:
                    p.goto(ORDERS_URL, wait_until='domcontentloaded', timeout=60000)
                    p.wait_for_timeout(3000)
                    select_period(p, months_back=months_back, days_back=days_back,
                                  date_from=date_from, date_to=date_to)
                    period_set = period_applied(p)
                except Exception as e:
                    log(f'Повторная попытка выбора периода не удалась: {e}')
        if not period_set:
            log('Не удалось установить период, продолжаю с периодом по умолчанию')

        # 2. «Показать ещё» до загрузки всех чеков
        more_text = 'Показать ещё'
        max_iterations = 40
        for i in range(max_iterations):
            p.wait_for_timeout(1000 + int(__import__('random').random() * 1000))
            p.evaluate(f"""
            (target) => {{
              const norm = {_NORM_JS};
              const lower = norm(target);
              for (const e of document.querySelectorAll('button, a, div')) {{
                const t = norm((e.innerText || '').trim());
                if (t.includes(lower) && getComputedStyle(e).cursor === 'pointer') {{
                  e.scrollIntoView({{ block: 'center', behavior: 'smooth' }});
                  return true;
                }}
              }}
              window.scrollTo(0, document.body.scrollHeight);
              return false;
            }}
            """, more_text)
            p.wait_for_timeout(500)
            clicked = p.evaluate(f"""
            (target) => {{
              const norm = {_NORM_JS};
              for (const e of document.querySelectorAll('button, a, div')) {{
                const t = norm((e.innerText || '').trim());
                if (t.includes(norm(target)) && getComputedStyle(e).cursor === 'pointer') {{
                  e.click();
                  return true;
                }}
              }}
              return false;
            }}
            """, more_text)
            if not clicked:
                log(f'Кнопка "ещё" не найдена — загружено всё (итерация {i})')
                break
            p.wait_for_timeout(2000)
            count = p.evaluate("() => document.querySelectorAll('[class*=_title_i3iq8]').length")
            log(f'Статус загрузки: шаг {i + 1}/{max_iterations}, чеков на странице — {count}')
            if count >= max_orders:
                log(f'Набрано достаточно чеков ({count} >= {max_orders}), останавливаюсь')
                break

        log(f'Перехвачено POST-ответов: {len(data_bodies)}')

        # 3. Парсим ответы
        seen_ids = set()
        all_receipts = []
        for i, body in enumerate(data_bodies):
            table = parse_compact_json(body)
            receipts = find_receipts(table)
            new_count = 0
            for r in receipts:
                rid = r.get('rtlTxnId') or r.get('id') or ''
                if rid:
                    if rid in seen_ids:
                        continue
                    seen_ids.add(rid)
                all_receipts.append(r)
                new_count += 1
            if new_count:
                log(f'Статус загрузки: разобрано {i + 1}/{len(data_bodies)} ответов, '
                    f'+{new_count} чеков (всего {len(all_receipts)})')

        # 4. Fallback — GET /lk/history.data
        if not all_receipts:
            log('POST-ответов нет, пробую GET /lk/history.data...')
            res = api_get(p, 'https://x5club.ru/lk/history.data')
            if res.get('ok'):
                receipts = find_receipts(parse_compact_json(res['text']))
                for r in receipts:
                    rid = r.get('rtlTxnId') or r.get('id') or ''
                    if rid:
                        if rid in seen_ids:
                            continue
                        seen_ids.add(rid)
                    all_receipts.append(r)
                log(f'GET .data: найдено {len(all_receipts)} чеков')

        orders = all_receipts

        # Жёсткая фильтрация по датам (календарь X5 может выбрать весь месяц).
        if date_from or date_to:
            frm = date_from or '0000-01-01'
            to = date_to or '9999-12-31'
            before = len(orders)
            orders = [o for o in orders
                      if frm <= (x5_orders.parse_receipt(o)['orderDate'] or '') <= to]
            if len(orders) != before:
                log(f'Фильтр по датам {frm} — {to}: чеков {before} → {len(orders)}')

        orders = orders[:max_orders]
        log(f'Статус загрузки: ГОТОВО — заказов {len(orders)}')
        return {'status': 'ok', 'orders': orders}
    finally:
        p.remove_listener('response', response_handler)
