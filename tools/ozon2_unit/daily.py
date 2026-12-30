"""Ежедневное обновление таблицы «Ozon2 — юнитка и конкуренты».

Подкоманды (вход — JSON-файлы, сохранённые из Google Sheets get_values):
  sales   <results.json> <ID> <YYYY-MM-DD>  → TSV строк для листа «Продажи по дням» (дата serial, SKU, шт, ...)
  prices  <results.json> <ID>               → JSON {product_id: {"price":..,"min_analog":..,"site": цена на сайте с Ozon-картой}}
  drr     <results.json> <PERF-ID> <AN-ID>  → JSON {sku: [расход ₽, сумма заказов ₽, шт]} за вчера
  compare <unit.json> <history.json> <DD.MM.YYYY> → JSON {"comments": [[текст, дата]...], "history": [[...]...]}
  stocks  <results.json> <STK-ID>         → JSON {product_id: остаток FBO, доступно к продаже}
  orders  <results.json> <AN-ID>          → JSON {sku: заказов шт} за период запроса (наши заказы за 7 дн)
  ads     <results.json> <PERF-IDs через запятую> <AN-IDs через запятую> <bids.json> → JSON строк для листа
          «Реклама по дням» (дата serial, SKU, товар, кампании, ставка, показы, клики, CTR, расход, CPC,
          заказы шт, сумма заказов, ДРР, CPO); bids.json — значения 'Ozon2 Реклама'!A2:L Журнала
results.json — значения листа «Результаты команд» (A ID, B часть, C текст), unit.json — 'Юнитка'!A4:AI,
history.json — 'История'!A2:M. unit.json — 'Юнитка'!A4:AO (с 30.12).
"""
import collections, datetime, json, sys

def parts(path, cid):
    v = json.load(open(path))["values"]
    ps = sorted((int(r[1]), r[2]) for r in v if len(r) >= 3 and r[0] == cid)
    if not ps:
        sys.exit(f"нет результата {cid}")
    return json.loads("".join(t for _, t in ps))

def m(x):
    return float((x or {}).get("amount") or 0)

def serial(day):  # дата → число Google Sheets
    return (datetime.date.fromisoformat(day) - datetime.date(1899, 12, 30)).days

def cmd_sales(path, cid, day):
    data = parts(path, cid)
    items = data["items"] if isinstance(data, dict) else data
    agg = collections.defaultdict(lambda: [0.0] * 7)
    for it in items:
        for pr in (it.get("posting") or {}).get("products") or []:
            c = pr.get("commission") or {}
            if not c:
                continue
            q = pr.get("quantity") or 1
            sa = m(c.get("sale_amount")); sg = 1 if sa >= 0 else -1
            a = agg[pr["sku"]]
            # в возвратах цены и баллы уже со знаком «минус» → берём модуль и ставим знак sg (исправлено 30.12.2026)
            a[0] += sg * q; a[1] += sg * abs(m(c.get("seller_price"))) * q; a[2] += sg * abs(m(c.get("sale_price"))) * q
            a[3] += sa; a[4] += sg * abs(m(c.get("bonus"))); a[5] += sg * abs(m(c.get("commission")))
            a[6] += -m((pr.get("delivery") or {}).get("total_accrued"))
    for sku, a in sorted(agg.items()):
        print("\t".join(map(str, [serial(day), sku] + [round(x, 2) for x in a])))

def site_price(x):
    """Цена на сайте с Ozon-картой. API её не отдаёт (marketing_price отключён 12.11.2025),
    восстанавливаем из индексов цен: индекс = f(наша цена на сайте, мин. цена аналога).
    индекс <= 1: цена = мин × индекс; индекс > 1: цена = мин / (2 − индекс).
    Сверка 17.12.2026: тонер 6399669263 — расчёт 1463 ₽, на сайте 1465 ₽.
    Индекс >= 1.9 (карточки-заглушки по 5–20 тыс ₽) и отсутствие индекса → None."""
    price = float((x.get("price") or {}).get("price") or 0)
    pi = x.get("price_indexes") or {}
    est = []
    for k in ("ozon_index_data", "external_index_data"):
        o = pi.get(k) or {}
        mp, iv = float(o.get("min_price") or 0), float(o.get("price_index_value") or 0)
        if mp > 0 and 0 < iv < 1.9:
            est.append(mp * iv if iv <= 1 else mp / (2 - iv))
    if not est:
        return None
    v = sum(est) / len(est)
    return round(v) if not price or v <= price else None

def cmd_prices(path, cid):
    out = {}
    for x in parts(path, cid):
        oi = (x.get("price_indexes") or {}).get("ozon_index_data") or {}
        out[x["product_id"]] = {"price": (x.get("price") or {}).get("price"), "min_analog": oi.get("min_price") or None,
                                "site": site_price(x)}
    print(json.dumps(out, ensure_ascii=False))

def num(s):
    if s in (None, ""):
        return None
    s = str(s).replace("\u00a0", "").replace(" ", "").replace("\u202f", "")
    pct = s.endswith("%")
    s = s.rstrip("%").replace(",", ".").replace("−", "-")
    try:
        v = float(s)
    except ValueError:
        return None
    return v / 100 if pct else v

# колонки 'Юнитка' (0 = A). С 21.12.2026 после AG вставлены AH «Наши заказы вчера», AI «7 дн» — индексы ниже не меняются.
# С 19.12.2026 после E вставлены F:H (цены К1–К3 с СПП), остальное сдвинуто на 3:
# СПП I, ДРР J, маржа K, ROI M, мин. аналог O, топ-3 P, наши заказы 28 дн AG.
# С 30.12.2026 после C вставлен D «Наш остаток» → всё с D и правее +1: цена кабинета E, цена с СПП F, СПП J, ДРР K,
# маржа L, ROI N, мин. аналог P, топ-3 Q, наши заказы 28 дн AH.
A, B, C = range(3)
D, E = 4, 5
F, G, H, J, L, M = 9, 10, 11, 13, 15, 16
AD = 33

def cmd_compare(unit_path, hist_path, today):
    unit = json.load(open(unit_path)).get("values", [])
    hist = json.load(open(hist_path)).get("values", [])
    last = {}
    for r in hist:
        if len(r) > 1 and r[0] != today:
            last[str(r[1])] = r
    comments, history = [], []
    for r in unit:
        r = r + [""] * (41 - len(r))
        sku = str(r[A]).replace(" ", "")
        if not sku:
            comments.append(["", today]); history.append(None); continue
        cur = {"price": num(r[D]), "k": num(r[E]), "spp": num(r[F]), "drr": num(r[G]), "margin": num(r[H]),
               "roi": num(r[J]), "minan": num(r[L]), "top3": num(r[M]), "status": r[C]}
        prev = last.get(sku)
        notes = []
        if prev:
            p = {"price": num(prev[3]), "k": num(prev[4]), "spp": num(prev[5]), "drr": num(prev[6]), "margin": num(prev[7]),
                 "minan": num(prev[9]), "top3": num(prev[10]), "status": prev[12] if len(prev) > 12 else ""}
            def rel(a, b):
                return (a - b) / b if a is not None and b else None
            if cur["price"] != p["price"] and cur["price"] and p["price"]:
                notes.append(f"наша цена {p['price']:.0f}→{cur['price']:.0f}")
            x = rel(cur["k"], p["k"])
            if x is not None and abs(x) >= 0.03:
                notes.append(f"цена с СПП {p['k']:.0f}→{cur['k']:.0f} ({x:+.0%})")
            if cur["spp"] is not None and p["spp"] is not None and abs(cur["spp"] - p["spp"]) >= 0.03:
                notes.append(f"СПП {p['spp']:.0%}→{cur['spp']:.0%}")
            if cur["drr"] is not None and p["drr"] is not None and abs(cur["drr"] - p["drr"]) >= 0.02:
                notes.append(f"ДРР {p['drr']:.1%}→{cur['drr']:.1%} ({'хуже' if cur['drr'] > p['drr'] else 'лучше'})")
            if cur["margin"] is not None and p["margin"] is not None and abs(cur["margin"] - p["margin"]) >= max(20, abs(p["margin"]) * 0.1):
                notes.append(f"маржа {p['margin']:.0f}→{cur['margin']:.0f} ₽ ({'лучше' if cur['margin'] > p['margin'] else 'хуже'})")
            x = rel(cur["minan"], p["minan"])
            if x is not None and abs(x) >= 0.03:
                notes.append(f"конкурент {'снизил' if x < 0 else 'поднял'} цену: мин. аналог {p['minan']:.0f}→{cur['minan']:.0f}")
            x = rel(cur["top3"], p["top3"])
            if x is not None and abs(x) >= 0.03:
                notes.append(f"топ-3 {'подешевели' if x < 0 else 'подорожали'} {p['top3']:.0f}→{cur['top3']:.0f}")
            if cur["status"] != p["status"] and p["status"]:
                notes.append(f"статус: {p['status']} → {cur['status']}")
            text = "; ".join(notes) if notes else "без изменений"
        else:
            text = "первый снимок"
        comments.append([text, today])
        history.append([today, sku, r[B], cur["price"], cur["k"], cur["spp"], cur["drr"], cur["margin"], cur["roi"],
                        cur["minan"], cur["top3"], num(r[AD]), cur["status"]])
    print(json.dumps({"comments": comments, "history": [h for h in history if h]}, ensure_ascii=False))

def cmd_drr(path, perf_id, an_id):
    """ДРР за вчера по SKU (правило владельца 17.12.2026): расход на рекламу по товару за день ÷ сумма
    всех заказов товара за день (по нашей цене, как в аналитике Ozon). Нет рекламы → ДРР 0.
    perf_id — GET api-performance /api/client/statistics/daily/json (dateFrom=dateTo=вчера), название
    кампании начинается с SKU; an_id — /v1/analytics/data (dimension sku, metrics revenue, ordered_units).
    Выход: {sku: [расход ₽, сумма заказов ₽, заказов шт]} — в 'Юнитка'!BV:BX (с 30.12)."""
    out = collections.defaultdict(lambda: [0.0, 0.0, 0])
    for r in parts(path, perf_id).get("rows", []):
        sku = (r.get("title") or "").split()[0] if r.get("title") else ""
        if sku.isdigit():
            out[sku][0] += float(str(r.get("moneySpent") or "0").replace(",", ".").replace(" ", ""))
    for x in (parts(path, an_id).get("result") or {}).get("data", []):
        sku = str(x["dimensions"][0]["id"])
        rev, units = (x.get("metrics") or [0, 0])[:2]
        out[sku][1] += float(rev or 0)
        out[sku][2] += int(units or 0)
    print(json.dumps({k: [round(v[0], 2), v[1], v[2]] for k, v in out.items()}, ensure_ascii=False))

def cmd_orders(path, an_id):
    """Наши заказы, шт, по SKU за период запроса /v1/analytics/data (dimension sku, metrics ordered_units)
    → 'Юнитка'!AI «Наши заказы 7 дн, шт» (просьба владельца 21.12.2026)."""
    out = collections.defaultdict(int)
    for x in (parts(path, an_id).get("result") or {}).get("data", []):
        out[str(x["dimensions"][0]["id"])] += int((x.get("metrics") or [0])[0] or 0)
    print(json.dumps(out, ensure_ascii=False))

def cmd_stocks(path, cid):
    """Наш остаток FBO, доступно к продаже = present − reserved по /v4/product/info/stocks (type fbo)
    → {product_id: шт} для 'Юнитка'!D (просьба владельца 30.12.2026)."""
    out = {}
    for x in parts(path, cid):
        out[str(x["product_id"])] = sum(int(s.get("present") or 0) - int(s.get("reserved") or 0)
                                        for s in x.get("stocks") or [] if s.get("type") == "fbo")
    print(json.dumps(out, ensure_ascii=False))

def num_ru(x):
    try:
        return float(str(x or "0").replace("\u00a0", "").replace(" ", "").replace(",", "."))
    except ValueError:
        return 0.0

def cmd_ads(path, perf_ids, an_ids, bids_path):
    """Реклама Ozon2 по товарам и дням (просьба владельца 18.12.2026): ставка, расход, заказы, ДРР.
    Расход/показы/клики — statistics/daily/json (кампания → SKU по первому слову названия; несколько
    кампаний на SKU складываются). Заказы — все заказы товара за день из /v1/analytics/data
    (dimension sku+day, по нашей цене), не заказы из рекламной статистики. ДРР = расход ÷ сумма заказов.
    Ставка — из листа «Ozon2 Реклама» Журнала (снимки сервера, столбец K «Ставка было»): последний
    снимок не позже этого дня; дней до первого снимка — пусто."""
    day = collections.defaultdict(lambda: {"camp": set(), "title": "", "views": 0, "clicks": 0, "spent": 0.0})
    for pid in perf_ids.split(","):
        for r in parts(path, pid).get("rows", []):
            t = (r.get("title") or "").strip()
            sku = t.split()[0] if t else ""
            if not sku.isdigit():
                continue
            d = day[(r["date"], sku)]
            d["camp"].add(str(r["id"])); d["title"] = d["title"] or t[len(sku):].strip()
            d["views"] += int(num_ru(r.get("views"))); d["clicks"] += int(num_ru(r.get("clicks")))
            d["spent"] += num_ru(r.get("moneySpent"))
    orders = collections.defaultdict(lambda: [0.0, 0])
    for aid in an_ids.split(","):
        for x in (parts(path, aid).get("result") or {}).get("data", []):
            dims = x["dimensions"]
            rev, units = (x.get("metrics") or [0, 0])[:2]
            o = orders[(dims[1]["id"], str(dims[0]["id"]))]
            o[0] += float(rev or 0); o[1] += int(units or 0)
    snaps = collections.defaultdict(list)  # кампания → [(дата, ставка)]
    for r in json.load(open(bids_path)).get("values", []):
        if len(r) > 10 and r[1] and r[10]:
            dt = datetime.datetime.strptime(r[0].strip(), "%d.%m.%Y %H:%M")
            snaps[str(r[1])].append((dt, num_ru(r[10])))
    def bid(camp, d):
        end = datetime.datetime.fromisoformat(d) + datetime.timedelta(days=1)
        s = [b for t, b in sorted(snaps.get(camp, [])) if t < end]
        return s[-1] if s else None
    rows = []
    for (d, sku), v in sorted(day.items(), key=lambda kv: (kv[0][1], kv[0][0])):
        if not v["views"] and not v["spent"]:
            continue
        rev, units = orders.get((d, sku), [0.0, 0])
        bs = [bid(c, d) for c in sorted(v["camp"])]
        bs = [b for b in bs if b is not None]
        sp = round(v["spent"], 2)
        rows.append([serial(d), int(sku), v["title"], ", ".join(sorted(v["camp"])),
                     (bs[0] if len(set(bs)) == 1 else " / ".join(f"{b:g}" for b in bs)) if bs else "",
                     v["views"], v["clicks"], round(v["clicks"] / v["views"], 4) if v["views"] else 0, sp,
                     round(sp / v["clicks"], 2) if v["clicks"] else "", units, rev,
                     (round(sp / rev, 4) if rev else ("нет заказов" if sp else 0)),
                     round(sp / units, 2) if units else ""])
    print(json.dumps(rows, ensure_ascii=False))

if __name__ == "__main__":
    c, *a = sys.argv[1:]
    {"sales": cmd_sales, "prices": cmd_prices, "compare": cmd_compare, "drr": cmd_drr, "ads": cmd_ads, "orders": cmd_orders, "stocks": cmd_stocks}[c](*a)
