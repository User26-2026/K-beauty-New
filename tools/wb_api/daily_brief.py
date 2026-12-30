"""Ежедневная сводка WB по данным из data/wb_api/ (без обращения к API).

Считает:
  - свежесть и ошибки сбора (fetch_meta.json);
  - заказы и сумму заказов за вчера против среднего за 7 дней;
  - SKU с просадкой/ростом заказов;
  - рекламу: расход вчера/7 дней по SKU (из adv_upd по названию кампании),
    ДРР_7д = расход / сумма заказов (цена до СПП), CPO_7д = расход / заказы;
    сравнение CPO с маржой/шт из data/raketa/raketa_unit_econ_by_sku.tsv;
  - баланс рекламного кабинета;
  - запас остатка в днях (если stocks.json собран).

Запуск:
  python3 tools/wb_api/daily_brief.py              # markdown в stdout + outputs/briefs/
  python3 tools/wb_api/daily_brief.py --date 2026-12-08
  # второй магазин ВБ (WB2, «WB Крона»): свои данные и папка, без маржи Ракеты
  python3 tools/wb_api/daily_brief.py --data data/wb_api/wb2 --out outputs/briefs/wb2

Ракета есть только у магазина 1 (WB Коротич). При --data, отличном от data/wb_api,
или с флагом --no-raketa маржа из Ракеты не подставляется (для WB2 маржа —
лист «WB2 Юнитка» + общая «Себестоимость»).
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import re
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
API = ROOT / 'data' / 'wb_api'
RAKETA_UNIT = ROOT / 'data' / 'raketa' / 'raketa_unit_econ_by_sku.tsv'
OUT = ROOT / 'outputs' / 'briefs'

DRR_TARGET = 10.0      # базовый ДРР магазина, %
DRR_STOP = 25.0        # стоп-порог зрелой карточки, %
COVER_MIN_DAYS = 14    # минимум запаса остатка, дней
NON_PROFILE = ['sBotW', 'dm7dm', 'Lamp_', 'Рация', 'Триммер', 'Скалер',
               'GAMEstick', 'Пистолет', 'Массажер', 'КРОНА']
# Для второго магазина (WB Крона) слово «КРОНА» — это сам магазин, а не непрофильный товар.
NON_PROFILE_WB2 = [k for k in NON_PROFILE if k != 'КРОНА']


def load(name):
    p = API / f'{name}.json'
    if not p.exists():
        return None
    try:
        return json.loads(p.read_text())
    except json.JSONDecodeError:
        return None


def day(s: str) -> dt.date:
    return dt.date.fromisoformat(s[:10])


def fmt(x, nd=0):
    if x is None:
        return '—'
    s = f'{x:,.{nd}f}'.replace(',', ' ')
    return s


def load_margin() -> dict[int, float]:
    """Маржа/шт ДО рекламы = Маржа_на_ед + Реклама_на_ед (Ракета даёт маржу после рекламы).
    Это верхняя граница для CPO по регламенту 01."""
    out = {}
    if not RAKETA_UNIT.exists():
        return out
    with RAKETA_UNIT.open(encoding='utf-8') as f:
        for r in csv.DictReader(f, delimiter='\t'):
            try:
                ads = float(r.get('Реклама_на_ед') or 0)
                out[int(r['Артикул_ВБ'])] = float(r['Маржа_на_ед']) + ads
            except (ValueError, KeyError, TypeError):
                pass
    return out


def stock_by_nm(stocks) -> dict[int, int]:
    """Поддерживает оба формата: warehouse_remains (Analytics) и старый stocks."""
    res = defaultdict(int)
    if not isinstance(stocks, list):
        return res
    for r in stocks:
        nm = r.get('nmId')
        if nm is None:
            continue
        if 'warehouses' in r:  # warehouse_remains
            for w in r.get('warehouses') or []:
                name = (w.get('warehouseName') or '').lower()
                if 'пути' in name or 'всего' in name:
                    continue  # служебные строки «В пути…», «Всего находится на складах»
                res[nm] += int(w.get('quantity') or 0)
        else:  # старый формат statistics stocks
            res[nm] += int(r.get('quantity') or 0)
    return res


def main():
    global API
    ap = argparse.ArgumentParser()
    ap.add_argument('--date', help='день сводки (по умолчанию — вчера)')
    ap.add_argument('--data', default=str(API),
                    help='папка данных (по умолчанию data/wb_api; WB2 — data/wb_api/wb2)')
    ap.add_argument('--out', default=None,
                    help='папка для сводки (по умолчанию outputs/briefs; WB2 — outputs/briefs/wb2)')
    ap.add_argument('--no-raketa', action='store_true',
                    help='не брать маржу из Ракеты (автоматически, если --data не data/wb_api)')
    args = ap.parse_args()

    data_dir = Path(args.data)
    if not data_dir.is_absolute():
        data_dir = ROOT / data_dir if not data_dir.exists() else data_dir.resolve()
    shop1 = data_dir.resolve() == API.resolve()
    # без --out сводка второго магазина не перезаписывает файл магазина 1: outputs/briefs/<папка данных>/
    out_dir = Path(args.out) if args.out else (OUT if shop1 else OUT / data_dir.name)
    if not out_dir.is_absolute():
        out_dir = ROOT / out_dir
    use_raketa = shop1 and not args.no_raketa
    non_profile = NON_PROFILE if shop1 else NON_PROFILE_WB2
    API = data_dir

    meta = load('fetch_meta') or {}
    orders = load('orders') or []
    upd = load('adv_upd') or []
    bal = load('adv_balance') or {}
    stocks = load('stocks')
    margin = load_margin() if use_raketa else {}

    fetched = meta.get('fetched_at', '')
    fetched_d = day(fetched) if fetched else None
    target = dt.date.fromisoformat(args.date) if args.date else (
        (fetched_d or dt.date.today()) - dt.timedelta(days=1))
    week = [target - dt.timedelta(days=i) for i in range(1, 8)]  # 7 дней до target
    week14 = {target - dt.timedelta(days=i) for i in range(0, 14)}

    names = {}
    cnt = defaultdict(lambda: defaultdict(int))   # nm -> date -> шт
    rev = defaultdict(lambda: defaultdict(float))  # nm -> date -> руб (до СПП)
    for o in orders:
        if o.get('isCancel'):
            continue
        name = f"{o.get('brand', '')} {o.get('subject', '')} {o.get('supplierArticle', '')}"
        if any(k.lower() in name.lower() for k in non_profile):
            continue
        nm = o.get('nmId')
        d = day(o['date'])
        names[nm] = f"{o.get('brand', '')} · {o.get('subject', '')} · {o.get('supplierArticle', '')}"
        cnt[nm][d] += 1
        rev[nm][d] += float(o.get('priceWithDisc') or 0)

    def tot(m, days):
        return sum(m[nm].get(d, 0) for nm in m for d in days)

    o_day, r_day = tot(cnt, [target]), tot(rev, [target])
    o_avg, r_avg = tot(cnt, week) / 7, tot(rev, week) / 7

    # реклама по SKU: nmId — первые цифры названия кампании
    spend = defaultdict(lambda: defaultdict(float))
    for u in upd:
        m = re.match(r'\s*(\d{6,})', u.get('campName') or '')
        nm = int(m.group(1)) if m else None
        spend[nm][day(u['updTime'])] += float(u.get('updSum') or 0)
    s_day = sum(spend[nm].get(target, 0) for nm in spend)
    last7 = [target - dt.timedelta(days=i) for i in range(0, 7)]
    s_7 = sum(spend[nm].get(d, 0) for nm in spend for d in last7)
    r_7 = tot(rev, last7)

    L = []
    L.append(f'# Сводка WB за {target.strftime("%d.%m.%Y")}' + ('' if shop1 else f' — {data_dir.name.upper()}'))
    L.append('')
    errs = meta.get('errors') or []
    sub = meta.get('sub_errors') or []
    stale = fetched_d is None or (dt.date.today() - fetched_d).days > 1
    L.append('## Сбор данных')
    L.append(f'- Последний сбор: {fetched[:16].replace("T", " ") or "нет данных"} UTC'
             + (' — **данные устарели**' if stale else ''))
    if errs:
        L.append(f'- Ошибки задач: {", ".join(e[0] for e in errs)}')
    if sub:
        L.append(f'- Частичные ошибки: {", ".join(e[0] for e in sub)}')
    if not errs and not sub:
        L.append('- Ошибок нет')
    L.append('')

    L.append('## Итог дня')
    dlt = (o_day / o_avg - 1) * 100 if o_avg else None
    L.append(f'- Заказы: **{fmt(o_day)} шт** (среднее 7 дн: {fmt(o_avg)}; '
             f'{"+" if (dlt or 0) >= 0 else ""}{fmt(dlt)}%)')
    L.append(f'- Сумма заказов (цена до СПП): {fmt(r_day)} ₽ (среднее 7 дн: {fmt(r_avg)} ₽)')
    L.append(f'- Реклама: расход {fmt(s_day)} ₽ за день, {fmt(s_7)} ₽ за 7 дн; '
             f'ДРР_7д по кабинету **{fmt(s_7 / r_7 * 100 if r_7 else None, 1)}%** (цель {DRR_TARGET:.0f}%)')
    b = (bal.get('balance') or 0) + (bal.get('net') or 0)
    L.append(f'- Баланс рекламы: {fmt(b)} ₽ (счёт {fmt(bal.get("balance"))}, '
             f'кошелёк {fmt(bal.get("net"))})'
             + (' — **хватит < 3 дней**' if s_7 and b < s_7 / 7 * 3 else ''))
    L.append('')

    # Движение SKU
    rows = []
    for nm in cnt:
        a = sum(cnt[nm].get(d, 0) for d in week) / 7
        t = cnt[nm].get(target, 0)
        if a >= 3 and t <= a * 0.5:
            rows.append(('просадка', nm, t, a))
        elif a >= 3 and t >= a * 1.8:
            rows.append(('рост', nm, t, a))
    if rows:
        L.append('## Заметные отклонения по SKU')
        L.append('| | Артикул | Товар | Заказы за день | Среднее 7 дн |')
        L.append('|---|---|---|---|---|')
        for kind, nm, t, a in sorted(rows, key=lambda r: -r[3])[:15]:
            L.append(f'| {kind} | {nm} | {names.get(nm, "")} | {t} | {fmt(a, 1)} |')
        L.append('')

    # Реклама по SKU
    ad_rows = []
    for nm in spend:
        if nm is None:
            continue
        sp = sum(spend[nm].get(d, 0) for d in last7)
        if sp < 500:
            continue
        o7 = sum(cnt[nm].get(d, 0) for d in last7)
        r7 = sum(rev[nm].get(d, 0) for d in last7)
        drr = sp / r7 * 100 if r7 else None
        cpo = sp / o7 if o7 else None
        mg = margin.get(nm)
        flags = []
        if drr is None or drr > DRR_STOP:
            flags.append('ДРР > 25%' if drr else 'расход без заказов')
        elif drr > DRR_TARGET * 1.5:
            flags.append('ДРР выше цели')
        if cpo and mg is not None and cpo > mg:
            flags.append('CPO > маржи/шт')
        ad_rows.append((nm, sp, o7, drr, cpo, mg, flags))
    bad = [r for r in ad_rows if r[6]]
    L.append('## Реклама: SKU с проблемами (7 дней)')
    if bad:
        L.append('| Артикул | Товар | Расход ₽ | Заказы шт | ДРР % | CPO ₽ | Маржа/шт до рекл. ₽ | Сигнал |')
        L.append('|---|---|---|---|---|---|---|---|')
        for nm, sp, o7, drr, cpo, mg, fl in sorted(bad, key=lambda r: -r[1])[:20]:
            L.append(f'| {nm} | {names.get(nm, "")} | {fmt(sp)} | {o7} | {fmt(drr, 1)} | '
                     f'{fmt(cpo)} | {fmt(mg)} | {", ".join(fl)} |')
    else:
        L.append('- Проблемных SKU нет')
    if use_raketa:
        L.append('- CPO здесь общий: расход / все заказы SKU (не только рекламные). '
                 'Маржа/шт — из Ракеты (raketa_unit_econ_by_sku.tsv), до рекламы; если данные старые — пересчитать юнитку.')
    else:
        L.append('- CPO здесь общий: расход / все заказы SKU (не только рекламные). '
                 'Маржа из Ракеты не подставлена (Ракета есть только у магазина 1); '
                 'для сравнения CPO с маржой — лист «WB2 Юнитка» + «Себестоимость».')
    L.append('')

    # Остатки
    L.append('## Остатки')
    sb = stock_by_nm(stocks)
    if not sb:
        L.append('- stocks.json пуст — запас по дням не посчитан (проверь сбор остатков).')
    else:
        low = []
        for nm, q in sb.items():
            a14 = sum(cnt[nm].get(d, 0) for d in week14) / 14
            if a14 >= 1:
                cover = q / a14
                if cover < COVER_MIN_DAYS:
                    low.append((nm, q, a14, cover))
        if low:
            L.append(f'| Артикул | Товар | Остаток шт | Заказов/день | Хватит дней |')
            L.append('|---|---|---|---|---|')
            for nm, q, a14, cv in sorted(low, key=lambda r: r[3])[:20]:
                L.append(f'| {nm} | {names.get(nm, "")} | {q} | {fmt(a14, 1)} | {fmt(cv, 1)} |')
        else:
            L.append(f'- Все ходовые SKU обеспечены минимум на {COVER_MIN_DAYS} дней')
    L.append('')

    text = '\n'.join(L)
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / f'brief_{target.isoformat()}.md').write_text(text, encoding='utf-8')
    print(text)


if __name__ == '__main__':
    main()
