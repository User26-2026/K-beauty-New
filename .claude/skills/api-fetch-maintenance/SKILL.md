---
name: api-fetch-maintenance
description: Обслуживание серверного сбора данных — GitHub Actions и Python-скрипты, которые качают WB API и Ozon API в репозиторий. Используй, когда сбор упал, данные устарели, эндпоинт WB/Ozon отвечает 404/401/429, нужно добавить новый отчёт в сбор или поменять расписание.
---

# Сбор данных (сервер / GitHub Actions)

## Как устроено

| Что | Workflow | Скрипт | Расписание | Куда пишет |
|---|---|---|---|---|
| WB: продажи, заказы, остатки, фин.отчёт, поставки, реклама | `.github/workflows/wb_api_fetch.yml` | `tools/wb_api/fetch_data.py` | ежедневно 21:37 UTC (00:37 МСК) + страховочный 01:07 UTC (04:07 МСК) | `data/wb_api/*.json` |
| Ozon: комиссии, тарифы, логистика | `.github/workflows/ozon_api_fetch.yml` | `tools/ozon_api/fetch_tariffs.py` | пн 05:41 UTC | `data/ozon_api/`, `outputs/ozon/` |

Workflow коммитит результат в ветку, на которой запущен (по расписанию — ветка по умолчанию репозитория). Ключи — только GitHub Secrets: `WB_TOKEN`, `OZON_CLIENT_ID`, `OZON_API_KEY`. Токен в чат не просить и в репозиторий не коммитить.

## Диагностика

1. `data/wb_api/fetch_meta.json`: `errors` — упавшие задачи, `sub_errors` — частичные (реклама, запасные эндпоинты), `fetched_at` — время сбора.
2. Логи прогонов: `gh api repos/{owner}/{repo}/actions/runs?per_page=5`, затем `.../actions/jobs/<job_id>/logs`.
3. Из облачного контейнера Claude хосты WB закрыты прокси — проверять запросы к WB только через прогон Actions (`workflow_dispatch`) или локально с `.env`.

## Частые причины

- **404** — WB отключил версию метода. Актуальные: фин.отчёт `statistics-api /api/v5/supplier/reportDetailByPeriod`; остатки — `seller-analytics-api /api/v1/warehouse_remains` (задание → status → download); поставки — `supplies-api POST /api/v1/supplies`. Сверять с dev.wildberries.ru.
- **401/403** — у токена нет категории (Статистика, Аналитика, Поставки, Продвижение, Финансы — фин.отчёт с finance-api) или токен истёк — пользователь перевыпускает токен и обновляет секрет.
- **429** — лимит; не уменьшать паузы в скрипте (fullstats — 1 запрос/мин, reportDetail — 1 запрос/мин).
- Ozon «ключи не заданы» — нет секрета `OZON_CLIENT_ID` или `OZON_API_KEY`.

## Правила правок

- Только чтение API. Никаких методов записи (ставки, цены, карточки) без прямой просьбы владельца.
- Падение одной задачи не должно валить остальные; ошибки — в `fetch_meta.json`.
- Новый отчёт: функция `fetch_<имя>()` + строка в `TASKS`, файл `data/wb_api/<имя>.json`, описание — в `CLAUDE.md`.
- После правки: запустить workflow вручную на своей ветке и проверить `fetch_meta.json`.
