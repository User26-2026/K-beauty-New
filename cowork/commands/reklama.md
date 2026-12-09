---
description: Недельный разбор рекламы WB — что усилить, снизить, поставить на паузу
argument-hint: [артикул или период]
---
Используй скил wb-ads-analysis.

1. Если доступен git — `git pull`.
2. Разбери рекламу за последние 7 дней по data/wb_api/ (adv_upd, adv_fullstats, adv_words, orders) и маржу/шт по SKU.
3. Таблица по SKU: расход, заказы, ДРР, CPO, маржа/шт, решение и причина. Отдельно — топ-5 действий на неделю.
4. Сохрани таблицу в outputs/wb_ads/ads_week_<дата>.tsv.

$ARGUMENTS
