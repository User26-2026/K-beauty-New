---
name: yandex-market-unit
description: Юнит-экономика и тарифы Яндекс Маркета (FBY/FBO и FBS) для корейской косметики. Используй, когда просят посчитать юнитку под Маркет, ставки по категориям, сравнить с Ozon/WB.
---

# Яндекс Маркет

## Данные

- Ставки за услуги с 01.07.2026: `data/yandex_market/marketplace_services_rates_01072026.xlsx`, срез по красоте — `outputs/yandex_market/ym_rates_beauty_01072026.tsv`.
- Модель клиента: `data/unit_economics/ym_unit_model_11.08.26.xlsx` (листы `Юнитка FBO`, `Юнитка FBS`), исходник `data/unit_economics/unit_source_110826.xlsx`.
- Отчёт с решениями: `workspace/ym_unit_economics/report_ym_unit_2026-08-17.md`.

## Скрипты

```bash
python3 tools/parse_ym_rates.py      # разбор файла тарифов
python3 tools/build_ym_unit.py data/unit_economics/unit_source_110826.xlsx outputs/yandex_market/unit_yandex_market_FBO_FBS.xlsx
python3 workspace/ym_unit_economics/calc_ym_unit.py
```

## Правила

- Ставка — по подкатегории товара, не единая (кремы/сыворотки FBY 40% / FBS 47%, маски, патчи, пенки 41/48 и т.д.).
- Цены в выходной книге — живыми формулами, целевой ROI FBS 20% (как в Ozon), если не сказано иначе.
- Себестоимость — из `ОСТАТКИ_КОРЕЯ_03.06.xlsx` (жёлтая колонка), иначе прайс × курс × 1.4.
- Тонеры и тонер-пэды — проверить, в какую категорию их относит Маркет в кабинете.

Явно указывай цену, себестоимость, ДРР и ROI. Файлы — в `outputs/yandex_market/` или `outputs/ym/`.
