"""Сбор данных из WB API (только чтение) → data/wb_api/ (магазин 1, WB Коротич).

Второй магазин ВБ (WB2, «WB Крона») — тот же скрипт со своим токеном и папкой:
  WB_TOKEN=<WB2_TOKEN> python tools/wb_api/fetch_data.py --out data/wb_api/wb2
Папку вывода можно задать и переменной окружения WB_OUT_DIR (аргумент --out важнее).

Из GitHub Actions резолвятся:
  - statistics-api.wildberries.ru      (продажи, заказы)
  - finance-api.wildberries.ru         (детализация отчёта реализации)
  - seller-analytics-api.wildberries.ru (остатки по складам — отчёт warehouse_remains)
  - supplies-api.wildberries.ru        (поставки FBW — замена старых incomes)
  - advert-api.wildberries.ru          (рекламные кампании, ставки, статистика)
suppliers-api.wildberries.ru не резолвится из облачных runners GitHub.

Токену WB нужны категории: Статистика, Аналитика, Поставки, Продвижение,
Финансы (только чтение). Без «Аналитики» не будет остатков, без «Поставок» —
поставок, без «Финансов» — финотчёта.

Пустой ответ API (None, [], {}) никогда не затирает прошлый файл: файл
остаётся как был, а в fetch_meta.json пишется ошибка «пустой ответ».
"""
import os, json, time, datetime, argparse, requests
from pathlib import Path

WB_TOKEN = os.getenv('WB_TOKEN', '')

BASE_STAT  = 'https://statistics-api.wildberries.ru'
BASE_FINANCE = 'https://finance-api.wildberries.ru'
BASE_ANALYTICS = 'https://seller-analytics-api.wildberries.ru'
BASE_SUPPLIES  = 'https://supplies-api.wildberries.ru'
BASE_ADV   = 'https://advert-api.wildberries.ru'

# Ошибки под-запросов (реклама, запасные эндпоинты) — пишем в fetch_meta.json,
# чтобы ежедневная сводка видела частичные сбои, а не только упавшие задачи.
SUB_ERRORS = []

ROOT = Path(__file__).parent.parent.parent
DEFAULT_OUT = ROOT / 'data' / 'wb_api'
# Папка вывода. По умолчанию — data/wb_api (магазин 1); переопределяется
# переменной окружения WB_OUT_DIR или аргументом --out. Создаётся в main.
OUT = Path(os.getenv('WB_OUT_DIR') or DEFAULT_OUT)


def headers():
    if not WB_TOKEN:
        raise ValueError('WB_TOKEN не задан')
    return {'Authorization': WB_TOKEN, 'Content-Type': 'application/json'}


def get(base, path, params=None, retries=3):
    url = base.rstrip('/') + '/' + path.lstrip('/')
    for attempt in range(retries):
        try:
            r = requests.get(url, headers=headers(), params=params, timeout=60)
            if r.status_code == 429:
                time.sleep(60)
                continue
            r.raise_for_status()
            if r.status_code == 204 or not r.content:
                return None  # 204 No Content — данных за период нет
            return r.json()
        except requests.exceptions.HTTPError as e:
            # 4xx (кроме 429) повторять бессмысленно — эндпоинт/параметры не те
            code = e.response.status_code if e.response is not None else 0
            if 400 <= code < 500 or attempt == retries - 1:
                raise
            time.sleep(2 ** attempt)
        except requests.exceptions.RequestException:
            if attempt == retries - 1:
                raise
            time.sleep(2 ** attempt)


def post(base, path, payload, params=None, retries=3):
    url = base.rstrip('/') + '/' + path.lstrip('/')
    for attempt in range(retries):
        try:
            r = requests.post(url, headers=headers(), params=params, json=payload, timeout=60)
            if r.status_code == 429:
                time.sleep(60)
                continue
            r.raise_for_status()
            if r.status_code == 204 or not r.content:
                return None
            return r.json()
        except requests.exceptions.HTTPError as e:
            # 4xx (кроме 429) повторять бессмысленно — эндпоинт/параметры не те
            code = e.response.status_code if e.response is not None else 0
            if 400 <= code < 500 or attempt == retries - 1:
                raise
            time.sleep(2 ** attempt)
        except requests.exceptions.RequestException:
            if attempt == retries - 1:
                raise
            time.sleep(2 ** attempt)


def is_empty(data):
    return data is None or (isinstance(data, (list, dict)) and not data)


BIG_FILE = 20 * 2**20   # больше — пишем компактно
MAX_FILE = 95 * 2**20   # лимит GitHub на файл — 100 МБ


def _compact(data):
    """Убрать пустые значения (None, '', 0 не трогаем) в списке словарей."""
    if isinstance(data, list):
        return [_compact(x) for x in data]
    if isinstance(data, dict):
        return {k: _compact(v) for k, v in data.items() if v is not None and v != ''}
    return data


def save(name, data):
    """Сохраняет ответ в data/wb_api/<name>.json.

    Пустой ответ не пишем: прошлый файл остаётся, ошибка уходит в
    fetch_meta.json (sub_errors), чтобы сводка видела, что данные несвежие.
    """
    path = OUT / f'{name}.json'
    if is_empty(data):
        msg = 'пустой ответ API — оставлен прошлый файл'
        SUB_ERRORS.append((name, msg))
        print(f'  skip {path.name} — {msg}')
        return
    tmp = path.with_suffix('.json.tmp')
    text = json.dumps(data, ensure_ascii=False, indent=2)
    if len(text.encode()) > BIG_FILE:
        # большие ответы (финотчёт) — компактно и без пустых полей, иначе GitHub не примет файл > 100 МБ
        text = json.dumps(_compact(data), ensure_ascii=False, separators=(',', ':'))
    if len(text.encode()) > MAX_FILE:
        msg = f'файл {len(text.encode()) // 2**20} МБ больше лимита GitHub — не сохранён'
        SUB_ERRORS.append((name, msg))
        print(f'  skip {path.name} — {msg}')
        return
    tmp.write_text(text)
    tmp.replace(path)
    size = len(data) if isinstance(data, list) else path.stat().st_size
    print(f'  ok {path.name} — {size}')


def days_ago(n):
    return (datetime.date.today() - datetime.timedelta(days=n)).isoformat()


def fetch_sales():
    """Продажи и возвраты за 60 дней (файл <50MB, хватает на недельные/месячные срезы)."""
    data = get(BASE_STAT, '/api/v1/supplier/sales',
               params={'dateFrom': days_ago(60), 'flag': 0})
    save('sales', data)


def fetch_stocks():
    """Остатки по складам.

    Старый /api/v1/supplier/stocks (statistics-api) отвечает 404 — WB его
    отключил. Основной путь — отчёт «Остатки на складах» из Analytics API:
    создать задание → дождаться status=done → скачать.
    Формат ответа: список по nmId/баркоду с вложенным списком warehouses
    [{warehouseName, quantity}]. Сохраняем как есть в stocks.json.
    """
    try:
        task = get(BASE_ANALYTICS, '/api/v1/warehouse_remains', params={
            'groupByNm': 'true', 'groupByBarcode': 'true', 'groupBySa': 'true',
            'groupByBrand': 'true', 'groupBySubject': 'true',
        })
        task_id = ((task or {}).get('data') or {}).get('taskId')
        if not task_id:
            raise RuntimeError(f'warehouse_remains: нет taskId в ответе {str(task)[:200]}')
        status = None
        for _ in range(24):  # до ~2 минут (лимит статуса — 1 запрос / 5 сек)
            time.sleep(5)
            st = get(BASE_ANALYTICS, f'/api/v1/warehouse_remains/tasks/{task_id}/status')
            status = ((st or {}).get('data') or {}).get('status')
            if status == 'done':
                break
            if status in ('canceled', 'purged'):
                raise RuntimeError(f'warehouse_remains: задание {status}')
        if status != 'done':
            raise RuntimeError(f'warehouse_remains: не дождались отчёта (status={status})')
        data = get(BASE_ANALYTICS, f'/api/v1/warehouse_remains/tasks/{task_id}/download')
        save('stocks', data)
        return
    except Exception as e:
        SUB_ERRORS.append(('stocks_analytics', str(e)))
        print(f'  warehouse_remains не сработал: {e} — пробую старый эндпоинт')
    # Запасной путь — старый метод статистики (на случай, если WB его вернёт)
    data = get(BASE_STAT, '/api/v1/supplier/stocks',
               params={'dateFrom': days_ago(3)})
    save('stocks', data)


def fetch_orders():
    """Заказы за 60 дней (Statistics API). Файл <50MB, покрывает недельные графики."""
    data = get(BASE_STAT, '/api/v1/supplier/orders',
               params={'dateFrom': days_ago(60), 'flag': 0})
    save('orders', data)


def fetch_report_detail():
    """Детализация отчётов реализации за 30 дней (Finance API).

    GET /api/v5/supplier/reportDetailByPeriod отключён (404). Замена —
    POST finance-api /api/finance/v1/sales-reports/detailed, токен категории
    «Финансы». Поля ответа в camelCase (rrdId, nmId, retailAmount…).
    Пагинация: rrdId последней строки, пока WB не ответит 204.
    Лимит — 1 запрос в минуту.
    """
    date_from, date_to = days_ago(30), datetime.date.today().isoformat()
    out, rrd_id = [], 0
    for page in range(20):
        part = post(BASE_FINANCE, '/api/finance/v1/sales-reports/detailed', {
            'dateFrom': date_from, 'dateTo': date_to,
            'rrdId': rrd_id, 'limit': 100000, 'period': 'daily',
        })
        if not part:
            break
        if isinstance(part, dict):  # на случай обёртки {"data": [...]}
            part = part.get('data') or part.get('items') or []
        out.extend(part)
        rrd_id = (part[-1].get('rrdId') if part else 0) or 0
        if len(part) < 100000 or not rrd_id:
            break
        time.sleep(61)
    save('report_detail', out)


def fetch_incomes():
    """Поставки FBW за 90 дней.

    Старый /api/v1/supplier/incomes отвечает 404. Замена — FBW Supplies API:
    POST /api/v1/supplies со списком поставок по датам создания.
    """
    payload = {'dates': [{'from': days_ago(90),
                          'till': datetime.date.today().isoformat(),
                          'type': 'createDate'}]}
    out, offset, limit = [], 0, 1000
    for _ in range(20):
        part = post(BASE_SUPPLIES, '/api/v1/supplies', payload,
                    params={'limit': limit, 'offset': offset})
        if not part:
            break
        out.extend(part if isinstance(part, list) else [part])
        if not isinstance(part, list) or len(part) < limit:
            break
        offset += limit
        time.sleep(1)
    save('incomes', out)


def fetch_adv_campaigns():
    """Список рекламных кампаний (id, тип, статус).
    GET /adv/v1/promotion/count → группы по типам и статусам.
    Сохраняем сырой ответ и плоский список id для дальнейших запросов.
    """
    data = get(BASE_ADV, '/adv/v1/promotion/count')
    save('adv_campaigns', data)

    # Для статистики берём только кампании со статусами, у которых есть
    # открутка: 9 — активна, 11 — пауза. Иначе 1700+ кампаний × лимит
    # 1 запрос/мин превращают прогон в десятки минут.
    # Возвращаем список словарей {id, type, status} — тип нужен, чтобы
    # выбрать правильный эндпоинт статистики по ключам.
    STAT_STATUSES = {9, 11}
    camps = []
    for grp in (data or {}).get('adverts', []) or []:
        if grp.get('status') not in STAT_STATUSES:
            continue
        for adv in grp.get('advert_list', []) or []:
            if 'advertId' in adv:
                camps.append({'id': adv['advertId'],
                              'type': grp.get('type'),
                              'status': grp.get('status')})
    return camps


def fetch_adv_details(ids):
    """Детали кампаний: ставки, тип оплаты, даты, артикулы (nms).

    /adv/v1/promotion/adverts удалён (404). Замена —
    GET /api/advert/v3/adverts?advertIds=1,2,… (до 50 id за запрос,
    5 запросов/сек). Параметр называется именно advertIds: с другим именем
    WB вернёт 50 произвольных кампаний.
    Возвращает список кампаний — нужен для пар кампания+артикул в кластерах.
    """
    if not ids:
        print('  пропуск adv_details — нет id кампаний')
        return []
    out = []
    for i in range(0, len(ids), 50):
        chunk = ids[i:i + 50]
        part = get(BASE_ADV, '/api/advert/v3/adverts',
                   params={'advertIds': ','.join(str(c) for c in chunk)})
        out.extend((part or {}).get('adverts') or [])
        time.sleep(0.3)
    save('adv_details', out)
    return out


def fetch_adv_fullstats(ids):
    """Статистика по кампаниям за 31 день (показы, клики, CTR, CPC, расход, заказы).

    GET /adv/v3/fullstats?ids=…&beginDate=…&endDate=…
    Максимум 50 id за запрос (100 давали 400), период ≤ 31 дня,
    лимит 3 запроса/мин — пауза 21 сек между пачками.
    """
    if not ids:
        print('  пропуск adv_fullstats — нет активных id кампаний')
        return
    params_dates = {'beginDate': days_ago(30),
                    'endDate': datetime.date.today().isoformat()}
    out = []
    for i in range(0, len(ids), 50):
        chunk = ids[i:i + 50]
        try:
            part = get(BASE_ADV, '/adv/v3/fullstats', params={
                'ids': ','.join(str(c) for c in chunk), **params_dates})
        except Exception as e:  # одна плохая пачка не должна ронять остальные
            SUB_ERRORS.append(('adv_fullstats', f'пачка {i // 50 + 1}: {e}'))
            part = None
        if isinstance(part, list):
            out.extend(part)
        elif part:
            out.append(part)
        if i + 50 < len(ids):
            time.sleep(21)
    save('adv_fullstats', out)


def fetch_adv_words(adverts, days=14):
    """Статистика поисковых кластеров по парам кампания + артикул.

    Старые /adv/v1/stat/words и /adv/v2/auto/stat-words удалены.
    Замена — POST /adv/v0/normquery/stats {from, to, items:[{advert_id, nm_id}]},
    до 100 пар за запрос, 10 запросов/мин. Ответ: stats[] → по каждой паре
    список кластеров (norm_query, views, clicks, atbs, orders, ctr, cpc,
    avg_pos, spend). Данные есть только с даты последнего запуска кампании,
    у кампаний «полки» кластерной статистики нет.
    """
    pairs = []
    for adv in adverts or []:
        if adv.get('status') not in (9, 11):
            continue
        for nm in adv.get('nms') or []:
            if nm.get('nmId'):
                pairs.append({'advert_id': adv['advertId'], 'nm_id': nm['nmId']})
    if not pairs:
        print('  пропуск adv_words — нет пар кампания+артикул')
        return
    date_from = days_ago(days)
    date_to = datetime.date.today().isoformat()
    out = []
    for i in range(0, len(pairs), 100):
        chunk = pairs[i:i + 100]
        try:
            part = post(BASE_ADV, '/adv/v0/normquery/stats',
                        {'from': date_from, 'to': date_to, 'items': chunk})
        except Exception as e:
            SUB_ERRORS.append(('adv_words', f'пачка {i // 100 + 1}: {e}'))
            part = None
        for row in (part or {}).get('stats') or []:
            if row.get('stats'):
                out.append({**row, 'from': date_from, 'to': date_to})
        if i + 100 < len(pairs):
            time.sleep(7)
    print(f'    кластеры: пар {len(pairs)}, со статистикой {len(out)}')
    save('adv_words', out)


def fetch_adv_balance():
    """Баланс рекламного счёта (баланс, бонусы, кошелёк)."""
    data = get(BASE_ADV, '/adv/v1/balance')
    save('adv_balance', data)


def fetch_adv_upd():
    """История списаний по рекламе за 30 дней."""
    data = get(BASE_ADV, '/adv/v1/upd',
               params={'from': days_ago(30), 'to': datetime.date.today().isoformat()})
    save('adv_upd', data)


def fetch_advertising():
    """Единая задача по рекламе: кампании → детали → статистика → баланс/списания.
    Под-запросы независимы: падение одного (напр. detail) не должно блокировать
    остальные, особенно fullstats со статистикой ДРР/CPC/расхода.
    """
    camps = fetch_adv_campaigns()
    ids = [c['id'] for c in camps]
    print(f'  активных кампаний: {len(ids)}')
    sub_errors = []
    details = {'adverts': []}

    def _details():
        details['adverts'] = fetch_adv_details(ids)

    sub_tasks = [
        ('adv_details',   _details),
        ('adv_balance',   fetch_adv_balance),
        ('adv_upd',       fetch_adv_upd),
        ('adv_words',     lambda: fetch_adv_words(details['adverts'])),  # кластеры
        ('adv_fullstats', lambda: fetch_adv_fullstats(ids)),  # последним — паузы по лимиту
    ]
    for label, fn in sub_tasks:
        try:
            fn()
        except Exception as e:
            print(f'  err {label}: {e}')
            sub_errors.append((label, str(e)))
            SUB_ERRORS.append((label, str(e)))
    if sub_errors:
        # Сигнализируем наверх, но только если упало вообще всё рекламное.
        if len(sub_errors) == len(sub_tasks):
            raise RuntimeError(f'все рекламные под-запросы упали: {sub_errors}')
        print(f'  реклама: частичные ошибки {[s[0] for s in sub_errors]}')


TASKS = [
    ('sales',         fetch_sales),
    ('stocks',        fetch_stocks),
    ('orders',        fetch_orders),
    ('report_detail', fetch_report_detail),
    ('incomes',       fetch_incomes),
    ('advertising',   fetch_advertising),
]


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description='Сбор данных WB API (только чтение)')
    ap.add_argument('--out', help='папка вывода (по умолчанию data/wb_api или WB_OUT_DIR); '
                                  'для WB2 — data/wb_api/wb2')
    args = ap.parse_args()
    if args.out:
        OUT = Path(args.out)
    if not OUT.is_absolute():
        OUT = Path.cwd() / OUT
    OUT.mkdir(parents=True, exist_ok=True)
    print(f'WB API fetch — {datetime.date.today()} → {OUT}')
    if not WB_TOKEN:
        raise SystemExit('WB_TOKEN не задан — выход')

    errors = []
    for name, fn in TASKS:
        print(f'-> {name}')
        try:
            fn()
        except Exception as e:
            print(f'  err {e}')
            errors.append((name, str(e)))

    meta = {
        'fetched_at': datetime.datetime.utcnow().isoformat() + 'Z',
        'errors': errors,
        'tasks_ok': [t[0] for t in TASKS if t[0] not in {e[0] for e in errors}],
        'sub_errors': SUB_ERRORS,
    }
    (OUT / 'fetch_meta.json').write_text(json.dumps(meta, ensure_ascii=False, indent=2))

    if errors:
        # Частичные ошибки не валят весь прогон: то, что скачалось, должно
        # закоммититься. Падаем только если не удалось вообще ничего.
        print(f'\n{len(errors)} ошибок: {[e[0] for e in errors]}')
        if len(errors) == len(TASKS):
            raise SystemExit('Все задачи упали — выход с ошибкой')
    print('Done.')
