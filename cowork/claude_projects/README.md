# Как настроить Claude (обычные чаты) и Cowork для K-beauty

## Что в пакете
- `instructions/1_WB.md`, `2_Ozon.md`, `3_Server.md`, `4_Dorabotki.md`, `5_Ozon2.md`, `6_WB2.md` — готовые инструкции для 6 проектов.
- `skills/*.zip` — 13 скилов, каждый отдельным архивом.
- `kbeauty-agent-plugin.zip` — плагин для Cowork (все скилы + слэш-команды).

## Шаг 1. Коннекторы (один раз на аккаунт)
claude.ai → Settings → Connectors: Google Drive, Google Sheets, Google Docs — подключены и включены.

## Шаг 2. Скилы (один раз на аккаунт)
claude.ai → Settings → Capabilities → Skills → Upload skill → по очереди загрузить каждый zip из папки `skills/`.
Скилы срабатывают сами по смыслу запроса во всех чатах и проектах.

## Шаг 3. Шесть проектов (claude.ai или Claude Desktop → Projects → New project)
| Проект | Инструкция (вставить в Instructions целиком) |
|---|---|
| WB — магазин K-beauty (WB Коротич) | `instructions/1_WB.md` |
| Ozon — магазин KOREADOM | `instructions/2_Ozon.md` |
| Сервер wb-agent | `instructions/3_Server.md` |
| Доработки агента | `instructions/4_Dorabotki.md` |
| Ozon — второй магазин (Ozon2) | `instructions/5_Ozon2.md` |
| WB — магазин WB Крона (WB2) | `instructions/6_WB2.md` |

В каждом проекте:
1. Instructions → вставить текст файла целиком.
2. Files → Add from Google Drive → папка «K-Beauty агент» → «Данные» (юнит-модель, приоритеты, Ракета). Для WB дополнительно можно загрузить с компьютера ОСТАТКИ_КОРЕЯ_03.06.xlsx и нужные прайсы (они большие, в Drive их нет).
3. В чате включить коннекторы Google Sheets / Drive / Docs (значок коннекторов под полем ввода).
4. Для «Доработки агента» и «Сервер wb-agent» — подключить GitHub (Add from GitHub → User26-2026/K-beauty-New или User26-2026/wb-agent), если коннектор GitHub есть.

Первое сообщение для проверки в каждом проекте: «Проверь доступ: открой Журнал агента ВБ и лист „Claude — Источники данных“, скажи, чего не хватает». В проекте Ozon2 — дополнительно: «Есть ли листы „Ozon2 …“ и строки „Ozon2 …“ в „Лог сервера“?» В проекте WB2 — «Есть ли листы „WB2 …“, строки „WB2 …“ в „Лог сервера“ и „WB2: Режим“ в „Параметрах“?»

## Шаг 4. Cowork (Claude Desktop)
1. Скачать репозиторий: github.com/User26-2026/K-beauty-New → ветка claude/influencer-analysis → Code → Download ZIP → распаковать (или git clone).
2. Cowork → Plugins → Upload → `kbeauty-agent-plugin.zip`.
3. Cowork → новый проект/задача → выбрать распакованную папку K-beauty-New.
4. Проверить, что включены коннекторы Google Sheets / Drive / Docs.
5. Команды: /svodka, /svodka-dnya, /unitka, /seo, /reklama, /sklady, /ozon (второй магазин — `/ozon ozon2`), /nelikvid, /otvety, /kontrol. Второй магазин ВБ — аргумент `wb2`: `/svodka wb2`, `/reklama wb2`, `/sklady wb2`, `/nelikvid wb2`, `/unitka wb2 …`.

## Что уже работает без вас
Запланированные задачи в облачном Claude Code (основные 8 плюс задачи WB/WB2 по бюджетам, прибыли и ценам конкурентов) пишут в Журнал (листы «Claude — …», «Сводки», очереди ответов). Дублировать их в Cowork не нужно. Но каждой задаче надо один раз включить коннекторы: claude.ai → Code → Scheduled → задача → Connectors → Google Sheets, Docs, Drive.
