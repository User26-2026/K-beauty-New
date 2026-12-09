---
name: ozon-marketplace
description: Работа с магазином на Ozon (кабинет KOREADOM) — карточки товаров по шаблону Ozon, юнит-экономика и P&L, комиссии/тарифы/логистика из Seller API, воронка, блокеры каталога. Используй для любых задач по Ozon.
---

# Ozon

## Данные и инструменты

- Тарифы/комиссии/логистика по нашим SKU: `data/ozon_api/*.json`, таблица `outputs/ozon/ozon_tariffs_<дата>.tsv` — собирает GitHub Actions `Ozon API — комиссии, тарифы, логистика` (пн 08:41 МСК), скрипт `tools/ozon_api/fetch_tariffs.py`. Ключи `OZON_CLIENT_ID`, `OZON_API_KEY` — только в GitHub Secrets.
- `tools/ozon/sales_pnl.py <отчёт_продаж.xls>` — P&L по SKU (маржа, ДРР, ROI).
- `tools/ozon/funnel.py <аналитика_по_товарам.xlsx>` — воронка и узкое место.
- `tools/ozon/catalog_health.py <каталог.csv>` — почему «не продаётся».
- Генераторы карточек — в ветке `claude/ozon-product-cards-mopyyl`, `workspace/ozon_product_cards/` (взять `git show origin/claude/ozon-product-cards-mopyyl:<путь>`).

## Юнитка и P&L

- «Комиссия ~50%» в отчётах — механика баллов/соинвеста, не чистая комиссия. Ориентир — строка **«Маржа, руб»** отчёта. Если отчёт с маржой есть, не пересчитываем вручную.
- ДРР цель ≤ 15%. ДРР по SKU выше маржи/шт — резать.
- Налог: УСН + НДС 5%. Выкуп ~85% (пенки/гели ~96%).
- **Фулфилмент 60 ₽/шт** прибавляется к себестоимости.

## Карточки Ozon

- Заводим только товары с остатком > 0.
- **Состав на английском (INCI)** — исключение из общего правила, по указанию владельца. Способ применения — на русском.
- Производитель = изготовитель (юрлицо/OEM), не бренд. Реестр: FARMSTAY → Myungin Cosmetics; Manyo Bifida → Cosmax, прочие Manyo → Manyo Co.; Elizavecca → Miz Trade; SKIN1004 → Craver Corporation; Celimax → Absolvlab (пэды/тонеры — Cosmecca Korea); ROUND LAB → COSMOCOS / Cosmax (Dokdo Toner); VT PDRN Essence → Hanacos, прочие VT → VT Cosmetics; The Ordinary → DECIEM; Petitfee → Barunson; JMSolution → GP Club; Jigott → Skinine Cosmetic; COSRX → COSRX Inc.; Etude House → Amorepacific; DEOPROCE → Greencos; Heimish → Daleaf.
- Фиксированные поля: Рассрочка = Нет, Ускоренный сбор отзывов = Нет, Срок годности 1095 дней, Заводских упаковок 1, НДС 7% (или из выгрузки), Страна Южная Корея, Код маркировки = Нет, Класс опасности = Не опасен, Аудитория Взрослая, Возраст «Для любого возраста».
- Цена пустая до утверждённого правила ценообразования.
- Название = наименование ВБ + бренд + объём. Штрихкод из выгрузки ВБ; 0/пусто — пусто, EAN не выдумывать.
- Габариты мм = см × 10, вес г = кг × 1000. Мультиселекты — только значения из листа `validation`, без несуществующих ингредиентов.

## Открытые вопросы к владельцу

Правило цены, целевой ДРР и потолок, схема FBO/FBS.

Результаты — в `outputs/ozon_*/` или `outputs/ozon/`.
