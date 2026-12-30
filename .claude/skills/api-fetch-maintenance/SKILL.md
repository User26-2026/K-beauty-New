---
name: api-fetch-maintenance
description: Обслуживание серверного сбора данных — GitHub Actions и Python-скрипты, которые качают WB API и Ozon API в репозиторий. Используй, когда сбор упал, данные устарели, эндпоинт WB/Ozon отвечает 404/401/429, нужно добавить новый отчёт в сбор или поменять расписание.
---

# Сбор данных (сервер / GitHub Actions)

## Магазины ВБ: WB Коротич (WB) и WB Крона (WB2)

- Магазин 1 — «WB Коротич» (код и кабинет `WB`): данные `data/wb_api/`, листы Журнала без префикса, маржа — Ракета.
- Магазин 2 — «WB Крона» (код и кабинет `WB2`): данные `data/wb_api/wb2/` (те же файлы, что у магазина 1),
  листы «WB2 …» в «Журнале агента ВБ» (`16ZhIG3RdXFerfMw9Gu7Zpd1MAMcJyHaCJIK9SO2nq4w`).
- Ракеты по WB2 нет: маржа/шт — лист «WB2 Юнитка» + общая «Себестоимость» (склад общий с WB Коротич).
- Данные магазинов не смешивать: отдельные расчёты, строки и выводы WB2 помечать «[WB2]».
  Если данных/листов WB2 нет (`data/wb_api/wb2/fetch_meta.json` отсутствует) — WB2 пропустить и написать об этом.
- Сбор WB2 — отдельная параллельная job `fetch_wb2` в `wb_api_fetch.yml`: секрет `WB2_TOKEN`,
  `python tools/wb_api/fetch_data.py --out data/wb_api/wb2` (папку можно задать и `WB_OUT_DIR`). Пустой секрет —
  шаг пишет «пропускаю» и завершается без ошибки. Каждая job коммитит только свою папку; перед push —
  `git pull --rebase` с повтором.
- Диагностика WB2 — `data/wb_api/wb2/fetch_meta.json`. 401/403 по WB2 — перевыпустить токен магазина WB Крона и обновить секрет `WB2_TOKEN`.

## Как устроено

| Что | Workflow | Скрипт | Расписание | Куда пишет |
|---|---|---|---|---|
| WB: продажи, заказы, остатки, фин.отчёт, поставки, реклама | `.github/workflows/wb_api_fetch.yml` | `tools/wb_api/fetch_data.py` | ежедневно 21:37 и 01:07 UTC (00:37 и 04:07 МСК), две параллельные job | WB Коротич: `data/wb_api/*.json`; WB Крона (WB2): `data/wb_api/wb2/*.json` |
| Ozon: комиссии, тарифы, логистика | `.github/workflows/ozon_api_fetch.yml` | `tools/ozon_api/fetch_tariffs.py` | пн 05:41 UTC | магазин 1: `data/ozon_api/`, `outputs/ozon/`; Ozon2: `data/ozon_api/ozon2/`, `outputs/ozon/ozon2/` |

Workflow коммитит результат в ветку, на которой запущен (по расписанию — ветка по умолчанию репозитория). Ключи — только GitHub Secrets: `WB_TOKEN`, `WB2_TOKEN` (второй магазин ВБ; без него job WB2 пропускается), `OZON_CLIENT_ID`, `OZON_API_KEY`, для второго магазина Ozon — `OZON2_CLIENT_ID`, `OZON2_API_KEY` (без них шаг Ozon2 пропускается без ошибки). Папки вывода скрипта Ozon — `--out-data` / `--out-xls` (или `OZON_OUT_DATA` / `OZON_OUT_XLS`), по умолчанию — магазин 1. Токен в чат не просить и в репозиторий не коммитить.

## Диагностика

1. `data/wb_api/fetch_meta.json`: `errors` — упавшие задачи, `sub_errors` — частичные (реклама, запасные эндпоинты), `fetched_at` — время сбора.
2. Логи прогонов: `gh api repos/{owner}/{repo}/actions/runs?per_page=5`, затем `.../actions/jobs/<job_id>/logs`.
3. Из облачного контейнера Claude хосты WB закрыты прокси — проверять запросы к WB только через прогон Actions (`workflow_dispatch`) или локально с `.env`.

## Частые причины

- **404** — WB отключил версию метода. Актуальные (сверено 16.12.2026): фин.отчёт `finance-api POST /api/finance/v1/sales-reports/detailed` (токен «Финансы», поля camelCase, пагинация `rrdId`); реклама — `GET /api/advert/v3/adverts?advertIds=` (≤50), `GET /adv/v3/fullstats` (≤50 id, ≤31 дня), кластеры `POST /adv/v0/normquery/stats` (≤100 пар advert_id+nm_id); остатки — `seller-analytics-api /api/v1/warehouse_remains` (задание → status → download); поставки — `supplies-api POST /api/v1/supplies`. Сверять с dev.wildberries.ru.
- **401/403** — у токена нет категории (Статистика, Аналитика, Поставки, Продвижение, Финансы) или токен истёк — пользователь перевыпускает токен и обновляет секрет.
- **429** — лимит; не уменьшать паузы в скрипте (fullstats — 3 запроса/мин, финотчёт — 1 запрос/мин, normquery — 10/мин). Спека WB качается без авторизации: `https://dev.wildberries.ru/api/swagger/yaml/ru/08-promotion.yaml` (также 12-reports, 13-finances, 07-orders-fbw).
- Ozon «ключи не заданы» — нет секрета `OZON_CLIENT_ID` или `OZON_API_KEY`. Ozon2 «секреты не заданы — пропускаю» — нет `OZON2_CLIENT_ID` / `OZON2_API_KEY`.

## Правила правок

- Только чтение API. Никаких методов записи (ставки, цены, карточки) без прямой просьбы владельца.
- Падение одной задачи не должно валить остальные; ошибки — в `fetch_meta.json`.
- Новый отчёт: функция `fetch_<имя>()` + строка в `TASKS`, файл `data/wb_api/<имя>.json`, описание — в `CLAUDE.md`.
- После правки: запустить workflow вручную на своей ветке и проверить `fetch_meta.json`.
