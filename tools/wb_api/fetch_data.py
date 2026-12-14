"""Сбор данных из WB API (только чтение) → data/wb_api/.

Из GitHub Actions резолвятся:
  - statistics-api.wildberries.ru      (продажи, заказы)
  - finance-api.wildberries.ru         (фин.отчёт — детализация реализации)
  - seller-analytics-api.wildberries.ru (остатки по складам — отчёт warehouse_remains)
  - supplies-api.wildberries.ru        (поставки FBW — замена старых incomes)
  - advert-api.wildberries.ru          (рекламные кампании, ставки, статистика)
suppliers-api.wildberries.ru не резолвится из облачных runners GitHub.

Токену WB нужны категории: Статистика, Аналитика, Поставки, Продвижение,
Финансы (только чтение). Без «Аналитики» не будет остатков, без «Поставок» —
поставок, без «Финансов» — фин.отчёта.
"""
import os, json, time, datetime, requests
from pathlib import Path

WB_TOKEN = os.getenv('WB_TOKEN', '')

BASE_STAT  = 'https://statistics-api.wildberries.ru'
BASE_ANALYTICS = 'https://seller-analytics-api.wildberries.ru'
BASE_SUPPLIES  = 'https://supplies-api.wildberries.ru'
BASE_ADV   = 'https://advert-api.wildberries.ru'
BASE_FIN   = 'https://finance-api.wildberries.ru'

# Ошибки под-запросов (реклама, запасные эндпоинты) — пишем в fetch_meta.json,
# чтобы ежедневная сводка видела частичные сбои, а не только упавшие задачи.
SUB_ERRORS = []

OUT = Path(__file__).parent.parent.parent / 'data' / 'wb_api'
OUT.mkdir(parents=True, exist_ok=True)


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


def save(name, data):
    path = OUT / f'{name}.json'
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2))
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
    """Детализированный финансовый отчёт (реализация) за 30 дней.

    GET /api/v5/supplier/reportDetailByPeriod WB отключил (404). Замена —
    POST finance-api /api/finance/v1/sales-reports/detailed, токен категории
    «Финансы». Поля в ответе в camelCase, суммы — строки. Пагинация: rrdId =
    rrdId последней строки предыдущей страницы, пока WB не вернёт пусто (204).
    Лимит метода — 1 запрос в минуту.
    """
    date_from, date_to = days_ago(30), datetime.date.today().isoformat()
    out, rrd_id, limit = [], 0, 100000
    for page in range(20):
        part = post(BASE_FIN, '/api/finance/v1/sales-reports/detailed', {
            'dateFrom': date_from, 'dateTo': date_to,
            'rrdId': rrd_id, 'limit': limit, 'period': 'daily',
        })
        if isinstance(part, dict):  # на случай обёртки {data: [...]}
            part = part.get('data') or part.get('rows') or []
        if not part:
            break
        out.extend(part)
        last = part[-1].get('rrdId') or part[-1].get('rrd_id') or 0
        if len(part) < limit or not last or last == rrd_id:
            break
        rrd_id = last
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
    """Детали кампаний по id (ставки, бюджеты, товары).

    POST /adv/v1/promotion/adverts WB отключил (404). Замена —
    GET /api/advert/v3/adverts?advertIds=<id,id,...> (макс 50 за запрос,
    advertIds нельзя сочетать с другими параметрами). Ответ: {adverts: [...]},
    у кампании advertId, status, settings, nms[{nmId, bids}].
    """
    if not ids:
        print('  пропуск adv_details — нет id кампаний')
        return
    out = []
    for i in range(0, len(ids), 50):
        chunk = ids[i:i + 50]
        part = get(BASE_ADV, '/api/advert/v3/adverts',
                   params={'advertIds': ','.join(str(c) for c in chunk)})
        if isinstance(part, dict):
            out.extend(part.get('adverts') or [])
        elif isinstance(part, list):
            out.extend(part)
        time.sleep(1)  # лимит 5 запросов/сек
    save('adv_details', out)


def fetch_adv_fullstats(ids):
    """Статистика по кампаниям за 30 дней (показы, клики, CTR, CPC, заказы, расход).

    GET /adv/v3/fullstats?ids=..&beginDate=..&endDate=.. — максимум 50 id
    за запрос (при 100 WB отвечает 400), период до 31 дня, лимит 3 запроса
    в минуту (интервал 20 с). Если v3 отключат (404) — пробуем
    GET /api/advert/v4/fullstats?advertIds=.. (ответ {rows: [...]}).
    """
    if not ids:
        print('  пропуск adv_fullstats — нет активных id кампаний')
        return
    date_from = days_ago(30)
    date_to = datetime.date.today().isoformat()
    out, use_v4 = [], False
    for i in range(0, len(ids), 50):
        chunk = ','.join(str(c) for c in ids[i:i + 50])
        dates = {'beginDate': date_from, 'endDate': date_to}
        try:
            if not use_v4:
                try:
                    part = get(BASE_ADV, '/adv/v3/fullstats',
                               params={'ids': chunk, **dates})
                except requests.exceptions.HTTPError as e:
                    if e.response is None or e.response.status_code != 404:
                        raise
                    print('    fullstats v3 → 404, переходим на v4')
                    use_v4 = True
                    time.sleep(21)
            if use_v4:
                part = get(BASE_ADV, '/api/advert/v4/fullstats',
                           params={'advertIds': chunk, **dates})
                if isinstance(part, dict):
                    part = part.get('rows') or []
        except Exception as e:
            SUB_ERRORS.append(('adv_fullstats', str(e)[:500]))
            part = None
        if isinstance(part, list):
            out.extend(part)
        elif part:
            out.append(part)
        if i + 50 < len(ids):
            time.sleep(21)  # лимит 3 запроса/мин
    save('adv_fullstats', out)


def fetch_adv_words(camps):
    """Статистика по ключевым фразам активных кампаний.
    Поиск (type 6): GET /adv/v1/stat/words?id=<advertId>.
    Авто/АРК (type 8, 9): GET /adv/v2/auto/stat-words?id=<advertId>.
    Сохраняем по каждой кампании сырой ответ — там фразы/кластеры с показами,
    кликами, CTR, расходом, заказами для решения «отключить / ± ставка».
    """
    if not camps:
        print('  пропуск adv_words — нет активных кампаний')
        return
    # Маршрутизация по типу неоднозначна (тип 9 «Аукцион» != тип 8 «авто»),
    # поэтому по каждой кампании пробуем оба эндпоинта и берём тот, что ответил.
    endpoints = ['/adv/v1/stat/words', '/adv/v2/auto/stat-words']
    out = []
    ep_404 = {ep: 0 for ep in endpoints}
    for c in camps:
        cid, ctype = c['id'], c.get('type')
        # сначала пробуем эндпоинт, более подходящий типу, потом второй
        order = endpoints if ctype in (6, 9) else endpoints[::-1]
        for ep in order:
            try:
                data = get(BASE_ADV, ep, params={'id': cid})
                if data:
                    out.append({'advertId': cid, 'type': ctype,
                                'endpoint': ep, 'words': data})
                    break
            except Exception as e:
                if '404' in str(e):
                    ep_404[ep] += 1
                else:
                    print(f'    words err id={cid} type={ctype} {ep}: {e}')
        time.sleep(0.6)  # бережём лимиты stat-эндпоинтов
    print(f'    words: собрано {len(out)} кампаний, 404 по эндпоинтам {ep_404}')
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
    sub_tasks = [
        ('adv_details',   lambda: fetch_adv_details(ids)),
        ('adv_balance',   fetch_adv_balance),
        ('adv_upd',       fetch_adv_upd),
        ('adv_words',     lambda: fetch_adv_words(camps)),     # ключи по кампаниям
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
    print(f'WB API fetch — {datetime.date.today()}')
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
