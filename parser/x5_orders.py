"""
Разбор заказов Х5 Клуб (JSON из /lk/history.data или архивов) в чеки приложения.

Порт server/x5clubSync.mjs parseReceipt + src/utils/x5clubSync.js ordersToReceipts.

Входной формат одного заказа (пример реального ответа API):
{
  "rtlTxnId": "260804G85200100000100000000005890362",
  "created": "2026-08-04T21:22:31",
  "amountPromo": 816.55,
  "amountRegular": 908.54,
  "delivery": "49.00",
  "nameTc": "D",
  "title": "Заказ в Пятёрочке",
  "storeId": "G852",
  "items": [
    { "pluId": "...", "name": "Кукуруза Global Village сахарная 340г",
      "quantity": "1.000", "weightUomCode": "шт",
      "priceRegular": "86.99", "pricePromo": "77.68", "priceItem": "77.68",
      "categoryCode": "FD0205004", ... }
  ]
}

Чек приложения (выход):
{
  "store": str, "source": "x5club", "sourceId": rtlTxnId,
  "date": "YYYY-MM-DD", "time": "HH:MM", "ts": полный timestamp,
  "items": [ {name, price, quantity, unit, amount, category, retailCode, pluId} ],
  "totals": {"total": float},
  "summary": {"foodTotal", "nonFoodTotal", "alcoholTotal", "total"}
}
"""

import re
from datetime import datetime

from .receipt_parser import classify_item, item_amount, round2, to_float

# Тип покупки не хранится отдельно — категория «Доставка» определяется по имени.
DELIVERY_NAME = 'Доставка'


def format_datetime(iso):
    """'2026-08-04T21:22:31' → (date 'YYYY-MM-DD', time 'HH:MM')."""
    if not iso:
        return ('', '')
    try:
        d = datetime.fromisoformat(str(iso).replace('Z', '+00:00'))
        if d.tzinfo is not None:
            d = d.replace(tzinfo=None)
        return (d.strftime('%Y-%m-%d'), d.strftime('%H:%M'))
    except ValueError:
        return ('', '')


def date_from_txn_id(txn_id):
    """Первые 6 цифр rtlTxnId — YYMMDD (напр. «260801…» → 2026-08-01)."""
    m = re.match(r'^(\d{2})(\d{2})(\d{2})', txn_id or '')
    if not m:
        return ''
    yy, mm, dd = int(m[1]), int(m[2]), int(m[3])
    if mm < 1 or mm > 12 or dd < 1 or dd > 31:
        return ''
    return f'{2000 + yy}-{mm:02d}-{dd:02d}'


def parse_receipt(order):
    """Сырой объект заказа из API Х5 → чек приложения."""
    r = order or {}
    txn_date = date_from_txn_id(r.get('rtlTxnId') or r.get('id'))
    date, time = format_datetime(
        r.get('created') or txn_date or r.get('dataflowDttm')
        or r.get('orderDate') or r.get('date') or ''
    )

    items = []
    for i in r.get('items') or []:
        quantity = to_float(i.get('quantity'), 1.0)
        amount = item_amount(quantity, i.get('priceItem'))
        items.append({
            'name': i.get('name') or '',
            'price': to_float(i.get('priceRegular')),
            'quantity': quantity,
            'unit': i.get('weightUomCode') or 'шт',
            'amount': amount,
            'category': classify_item(i.get('name'), i.get('categoryCode') or ''),
            'retailCode': i.get('retailCode') or '',
            'pluId': i.get('pluId') or '',
        })

    # Доставка идёт отдельной позицией: в API это поле delivery, а не строка
    # чека. Без неё сумма позиций не сходится с итогом чека.
    delivery = to_float(r.get('delivery'))
    if delivery > 0:
        items.append({
            'name': DELIVERY_NAME,
            'price': delivery,
            'quantity': 1,
            'unit': 'шт',
            'amount': delivery,
            'category': classify_item(DELIVERY_NAME, 'Услуга'),
            'retailCode': '',
            'pluId': '',
        })

    return {
        'orderNumber': r.get('rtlTxnId') or r.get('id') or '',
        'orderDate': date,
        'orderTime': time,
        'orderTs': r.get('created') or r.get('dataflowDttm') or '',
        'totalPrice': to_float(r.get('amountPromo') or r.get('amountRegular')),
        'storeName': (r.get('nameTc') or '').strip() if len((r.get('nameTc') or '').strip()) > 1 else (r.get('title') or ''),
        'storeId': r.get('storeId') or '',
        'items': items,
    }


def _sum_by_category(items, cat):
    return round2(sum(i.get('amount') or 0 for i in items if i.get('category') == cat))


def orders_to_receipts(orders):
    """Список сырых заказов Х5 → список чеков приложения."""
    receipts = []
    for order in orders:
        o = parse_receipt(order)
        items = [i for i in o['items'] if i['name']]

        summary = {
            'foodTotal': _sum_by_category(items, 'food'),
            'nonFoodTotal': _sum_by_category(items, 'non-food'),
            'alcoholTotal': _sum_by_category(items, 'alcohol'),
        }
        summary['total'] = round2(summary['foodTotal'] + summary['nonFoodTotal'] + summary['alcoholTotal'])

        receipts.append({
            'store': o['storeName'] or 'Х5 Клуб (онлайн)',
            'source': 'x5club',
            'sourceId': o['orderNumber'],
            'date': o['orderDate'],
            'time': o['orderTime'],
            'ts': o['orderTs'],
            'items': items,
            'totals': {'total': o['totalPrice']},
            'summary': summary,
        })
    return receipts


def load_orders(path_or_obj):
    """Принимает либо уже распарсенный объект/список, либо JSON-файл/текст.

    Возвращает список сырых заказов. Поддерживает:
      - список заказов [...]
      - объект {"orders": [...]} (формат архивов x5club-orders-*.json)
      - путь к .json файлу с любым из этих форматов
      - строку JSON
    """
    import json

    if isinstance(path_or_obj, (list, dict)):
        obj = path_or_obj
    elif isinstance(path_or_obj, str):
        text = path_or_obj
        if text.lstrip().startswith('{') or text.lstrip().startswith('['):
            obj = json.loads(text)
        else:
            with open(path_or_obj, 'r', encoding='utf-8-sig') as f:
                obj = json.load(f)
    else:
        raise ValueError('Неизвестный источник данных')

    if isinstance(obj, list):
        return obj
    if isinstance(obj, dict):
        if isinstance(obj.get('orders'), list):
            return obj['orders']
        # Одиночный заказ
        if obj.get('rtlTxnId') or obj.get('items'):
            return [obj]
        raise ValueError('В объекте нет списка "orders" или полей заказа')
    raise ValueError('Не удалось распознать структуру данных')
