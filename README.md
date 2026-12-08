# Тендерный бот (bi.trestb.ru/tender)

Веб-сервисы авторасценки входящих коммерческих предложений (КП, xlsx).
Специалист загружает КП, а бот проставляет исторические цены со ссылками на источники
и возвращает размеченный xlsx. Код перенесён с сервера `5.23.54.74` 08.12.2026.
На сервере git не было, поэтому история начинается с этого импорта.

## Состав репозитория

| Папка | Сервис | Что это |
|---|---|---|
| `tender-bot/` | `tender-bot.service`, порт **8300** | Тендер-бот v1: веб-чат расценки КП по базе исторических КП (`tender.db`). Подробности — в [tender-bot/README.md](tender-bot/README.md) |
| `tender-v2/` | `tender-bot-v2.service`, порт **8302** | Тендер-бот v2 (бета): только согласованный каталог (`tender2.db`), разделы и виды работ, строгая политика, каталог расценок, режим проверки (.xlsm) |
| `warranty-bot/` | `warranty-bot.service`, порт **8301** | Гарантийный бот: расценка смет по фиксированному прайсу (`price_list.json`) |
| `deploy/` | — | systemd-юниты в том виде, в каком они стоят на сервере, и `requirements.lock.txt` (pip freeze) |

## Стек

- Python 3.12, FastAPI + uvicorn (uvloop, httptools), Starlette;
- openpyxl для чтения и записи xlsx/xlsm, RapidFuzz для нечёткого поиска;
- SQLite с FTS5 для базы исторических и согласованных расценок и статистики использования (`usage.db`);
- DeepSeek API как необязательный LLM-арбитр матчинга. В LLM уходят только наименования, без цен;
- фронтенд — статические одностраничные HTML (`index.html`, `index2.html`, `catalog.html`, `warranty.html`);
- аутентификация — HTTP Basic, пароль задаётся в переменной окружения.

## Развёртывание на сервере

Сервер `5.23.54.74` (hostname `tenderbot`), Ubuntu 24.04.

| Сервис | Каталог | Запуск | Порт |
|---|---|---|---|
| `tender-bot.service` | `/opt/tender-bot` | `/opt/tender-bot/venv/bin/uvicorn app:app --host 0.0.0.0 --port 8300` | 8300 |
| `tender-bot-v2.service` | `/opt/tender-v2` | `/opt/tender-bot/venv/bin/uvicorn app2:app --host 0.0.0.0 --port 8302` | 8302 |
| `warranty-bot.service` | `/opt/warranty-bot` | `/opt/tender-bot/venv/bin/uvicorn warranty_app:app --host 0.0.0.0 --port 8301` | 8301 |

- Все три сервиса работают на **одном venv** `/opt/tender-bot/venv`.
- Юниты лежат в `/etc/systemd/system/*.service`, их копии — в `deploy/systemd/`. Они работают от root с `Restart=always`.
- Управление: `systemctl restart tender-bot` / `tender-bot-v2` / `warranty-bot`, логи — `journalctl -u tender-bot -f`.
- **nginx на этом сервере не установлен.** Сайт `https://bi.trestb.ru/tender/` проксируется на порты 8300/8302 (и 8301) с другого хоста, где живёт `bi.trestb.ru`. Конфиг того прокси в репозиторий не входит.
- cron, docker и pm2 для ботов не используются.

### Данные на сервере (в git не хранятся)

| Путь | Что это |
|---|---|
| `/opt/tender-bot/tender.db` (~700 МБ) | база исторических КП v1 (собирается `etl.py` локально и заливается на сервер) |
| `/opt/tender-v2/tender2.db` (~690 МБ) | база согласованного каталога v2 (`etl2.py` / `build2.py`) |
| `/opt/*/usage.db` | статистика использования |
| `/opt/*/uploads/`, `/opt/*/results/`, `/opt/tender-v2/web_reviews/` | загруженные пользователями КП и результаты расценки |

### Где секреты

Значений в репозитории нет, имена переменных перечислены в [.env.example](.env.example).

- `/opt/tender-bot/.env` содержит `DEEPSEEK_API_KEY`, `DEEPSEEK_MODEL`, `DEEPSEEK_URL`, `TENDER_PASS` и `STATS_PASS`. Его используют `tender-bot` и `tender-v2` (через `EnvironmentFile`), а также `tender-v2/llm2.py`, который читает файл напрямую.
- `/opt/tender-bot/.env.bak.20260714_newkey` — старая копия того же файла.
- `/opt/warranty-bot/.env` содержит `DEEPSEEK_API_KEY`, `DEEPSEEK_URL` и `WARRANTY_PASS`.

## Локальный запуск

```bash
python -m venv venv
venv/bin/pip install -r deploy/requirements.lock.txt   # Windows: venv\Scripts\pip

cp .env.example .env   # заполнить значения, затем экспортировать переменные в окружение

# v1: нужна tender.db рядом с кодом (или TENDER_DB=путь)
cd tender-bot && ../venv/bin/uvicorn app:app --port 8300

# v2: нужна tender2.db (в tender-v2/ или tender-v2/data/, либо TENDER_DB=путь)
cd tender-v2 && ../venv/bin/uvicorn app2:app --port 8302

# warranty
cd warranty-bot && ../venv/bin/uvicorn warranty_app:app --port 8301
```

Без `DEEPSEEK_API_KEY` боты работают на чисто алгоритмическом матчинге. Без `*_PASS` доступ открыт без пароля.

## Деплой изменений

Автодеплоя нет. Изменённые файлы нужно скопировать в соответствующий каталог `/opt/...` и перезапустить сервис:

```bash
scp tender-v2/app2.py root@5.23.54.74:/opt/tender-v2/
ssh root@5.23.54.74 systemctl restart tender-bot-v2
```

## Что не вошло в репозиторий при импорте

- `.env`-файлы, базы `*.db` (в том числе `tender.db` и `tender2.db` по ~700 МБ) и venv;
- `uploads/`, `results/` и `web_reviews/` — файлы клиентов;
- логи, резервные копии `*.bak*` и промежуточные данные v2: `class_tasks*.jsonl`, результаты бэктестов `bt_*.json`.

Всё это осталось на сервере.
