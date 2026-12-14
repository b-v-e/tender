# Тендерный бот (bi.trestb.ru/tender)

Веб-сервисы авторасценки входящих коммерческих предложений (КП, xlsx).
Специалист загружает КП, а бот проставляет исторические цены со ссылками на источники
и возвращает размеченный xlsx. Код перенесён с сервера `5.23.54.74` 08.12.2026.
На сервере git не было, поэтому история начинается с этого импорта.

## Состав репозитория

| Папка | Сервис | Что это |
|---|---|---|
| `tender-v2/` | `tender-bot-v2.service`, порт **8302** | Тендер-бот v2: только согласованный каталог (`tender2.db`), разделы и виды работ, строгая политика, каталог расценок; цена подрядчика — верхний предел; режим «сравнить с загруженными КП» (`compare_db.py`): вместе с проверяемым КП можно загрузить одно или несколько ранее согласованных, и цены берутся только из них |
| `warranty-bot/` | `warranty-bot.service`, порт **8301** | Гарантийный бот: расценка смет по фиксированному прайсу (`price_list.json`) |
| `common/` | — | Общий код обоих сервисов (`etl.py` — разбор xlsx и нормализация, `webutil.py` — загрузка файлов и HTTP Basic). При деплое копируется в каталог каждого сервиса |
| `deploy/` | — | systemd-юниты, скрипты деплоя и ночного бэкапа, `requirements.lock.txt` |

Тендер-бот v1 (`tender-bot`, порт 8300) удалён 11.12.2026: живого трафика не было с 09.10. Его код есть в истории git,
база `tender.db` и статистика — в архиве `/opt/backups/v1-archive-20261211/` на сервере.

## Стек

- Python 3.12, FastAPI + uvicorn, Starlette;
- openpyxl для чтения и записи xlsx/xlsm, RapidFuzz для нечёткого поиска;
- SQLite с FTS5 для каталога согласованных расценок и статистики использования (`usage.db`);
- DeepSeek API как необязательный LLM-арбитр матчинга. В LLM уходят только наименования, без цен;
- фронтенд — статические одностраничные HTML (`index2.html`, `catalog.html`, `warranty.html`);
- аутентификация — HTTP Basic, пароль задаётся в переменной окружения.

## Сервер

`5.23.54.74` (hostname `tenderbot`), Ubuntu 24.04, 1 ГБ RAM.

| Сервис | Каталог | Порт | Секреты |
|---|---|---|---|
| `tender-bot-v2.service` | `/opt/tender-v2` | 8302 | `/etc/tender/tender-v2.env` |
| `warranty-bot.service` | `/opt/warranty-bot` | 8301 | `/etc/tender/warranty.env` |

- Оба сервиса работают от пользователя `tender` (не root) на общем venv `/opt/venv`, с ограничениями systemd
  (`ProtectSystem=strict`, писать можно только в свой каталог). У v2 лимит памяти 850 МБ.
- Порты 8301/8302 открыты в ufw только для прокси `bi.trestb.ru` (201.51.3.234), который и публикует `https://bi.trestb.ru/tender/`.
  Конфиг прокси в репозиторий не входит.
- Логи: `journalctl -u tender-bot-v2 -f`.
- Загрузки: только `.xlsx`/`.xlsm`, не больше `MAX_UPLOAD_MB` (по умолчанию 50 МБ); имя файла очищается от путей.

### Данные на сервере (в git не хранятся)

| Путь | Что это |
|---|---|
| `/opt/tender-v2/tender2.db` (~660 МБ) | каталог согласованных расценок v2 (`etl2.py` / `build2.py`) |
| `/opt/*/usage.db` | статистика использования |
| `/opt/*/uploads/`, `/opt/*/results/`, `/opt/tender-v2/web_reviews/` | загруженные КП и результаты расценки |
| `/opt/backups/daily/` | ночные бэкапы баз |

### Бэкапы

`tender-backup.timer` каждую ночь в 03:30 снимает консистентные копии (SQLite online backup) `tender2.db` и всех `usage.db`
в `/opt/backups/daily/`, сжимает и проверяет gzip. Хранятся 3 последние копии `tender2.db` и 14 копий `usage.db`.
Ручной запуск: `systemctl start tender-backup`. Восстановление: остановить сервис, `gunzip -c копия.db.gz > /opt/tender-v2/tender2.db`,
`chown tender:tender`, запустить сервис.

## Деплой

На сервере лежит клон репозитория `/opt/tender-src`. Деплой одной командой:

```bash
ssh root@5.23.54.74 /opt/tender-src/deploy/scripts/deploy.sh            # origin/main
ssh root@5.23.54.74 /opt/tender-src/deploy/scripts/deploy.sh <ветка|коммит>
```

Скрипт подтягивает код, копирует `tender-v2/`, `warranty-bot/` и `common/` в `/opt/...` (базы, загрузки и результаты не трогает),
ставит зависимости из `requirements.lock.txt`, обновляет юниты, перезапускает сервисы и проверяет, что они отвечают.
Ручной `scp` больше не нужен: всё, что на сервере, должно быть в git.

## Локальный запуск

```bash
python -m venv venv
venv/bin/pip install -r deploy/requirements.lock.txt   # Windows: venv\Scripts\pip
cp common/*.py tender-v2/ && cp common/*.py warranty-bot/   # копии в .gitignore

# v2: нужна tender2.db (в tender-v2/ или tender-v2/data/, либо TENDER_DB=путь)
cd tender-v2 && ../venv/bin/uvicorn app2:app --port 8302

# warranty
cd warranty-bot && ../venv/bin/uvicorn warranty_app:app --port 8301
```

Без `DEEPSEEK_API_KEY` боты работают на чисто алгоритмическом матчинге. Без `*_PASS` доступ открыт без пароля.
