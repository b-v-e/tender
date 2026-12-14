#!/usr/bin/env bash
# Деплой из git на сервере.  Запуск:  /opt/tender-src/deploy/scripts/deploy.sh [ref]   (по умолчанию origin/main)
# Код копируется в /opt/<сервис>, данные (базы, uploads, results, web_reviews) не трогаются.
set -euo pipefail
SRC=/opt/tender-src
REF=${1:-origin/main}

git -C "$SRC" fetch --quiet origin
git -C "$SRC" checkout --quiet --detach "$REF"
echo "Код: $(git -C "$SRC" log -1 --format='%h %s')"

sync_service() {   # $1 — папка в репо, $2 — каталог на сервере
  rsync -a --chown=tender:tender \
    --exclude '*.db' --exclude 'uploads/' --exclude 'results/' --exclude 'web_reviews/' \
    --exclude '__pycache__/' "$SRC/$1/" "$2/"
  rsync -a --chown=tender:tender "$SRC/common/" "$2/"
}

sync_service tender-v2 /opt/tender-v2
sync_service warranty-bot /opt/warranty-bot

/opt/venv/bin/pip install --quiet -r "$SRC/deploy/requirements.lock.txt"
install -m 644 "$SRC"/deploy/systemd/*.service /etc/systemd/system/
install -m 755 "$SRC/deploy/scripts/backup.sh" /usr/local/sbin/tender-backup
install -m 644 "$SRC/deploy/systemd/tender-backup.service" "$SRC/deploy/systemd/tender-backup.timer" /etc/systemd/system/
systemctl daemon-reload
systemctl restart tender-bot-v2 warranty-bot

# проверка: сервис поднялся и отвечает (401 без пароля — тоже ответ)
for port in 8302 8301; do
  for i in $(seq 1 30); do
    code=$(curl -s -o /dev/null -w '%{http_code}' "http://127.0.0.1:$port/api/stats" || true)
    [[ "$code" =~ ^(200|401)$ ]] && { echo "порт $port: HTTP $code"; break; }
    sleep 2
    [[ $i -eq 30 ]] && { echo "порт $port не отвечает"; journalctl -u tender-bot-v2 -u warranty-bot -n 40 --no-pager; exit 1; }
  done
done
echo "Деплой завершён."
