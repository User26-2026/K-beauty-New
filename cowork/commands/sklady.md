---
description: Склады WB — локальность, остатки по регионам, что и куда довезти
argument-hint: [артикулы или приоритет]
---
Используй скил wb-warehouse-distribution.

1. Если доступен git — `git pull`.
2. По data/wb_api/orders.json (60 дней) и stocks.json посчитай спрос по округам, текущие остатки и что довезти.
3. Выдай итог: локальность сейчас против цели 60/70%, топ-20 SKU к поставке, раскладку по складам.
4. Сохрани в outputs/wb_kbeauty_launch/supply_plan_<дата>.tsv.

$ARGUMENTS
