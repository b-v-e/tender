#!/usr/bin/env bash
# Ночной бэкап баз: консистентная копия SQLite (online backup API) + gzip + ротация.
set -euo pipefail
DST=/opt/backups/daily
KEEP_BIG=${KEEP_BIG:-3}      # tender2.db — крупная (сотни МБ), храним 3 последние копии
KEEP_SMALL=${KEEP_SMALL:-14} # usage.db — маленькие, храним 2 недели
STAMP=$(date +%Y%m%d)
mkdir -p "$DST"

backup() {   # $1 — база, $2 — имя копии, $3 — сколько хранить
  [[ -f "$1" ]] || return 0
  local out="$DST/$2.$STAMP.db"
  /opt/venv/bin/python - "$1" "$out" <<'PY'
import sqlite3, sys
src = sqlite3.connect(f"file:{sys.argv[1]}?mode=ro", uri=True)
dst = sqlite3.connect(sys.argv[2])
src.backup(dst)
dst.close(); src.close()
PY
  gzip -f "$out"
  gzip -t "$out.gz"
  ls -1t "$DST/$2".*.db.gz | tail -n +$(($3 + 1)) | xargs -r rm -f
}

backup /opt/tender-v2/tender2.db     tender2       "$KEEP_BIG"
backup /opt/tender-v2/usage.db       usage-v2      "$KEEP_SMALL"
backup /opt/warranty-bot/usage.db    usage-warranty "$KEEP_SMALL"
echo "$(date '+%F %T') бэкап готов: $(du -sh "$DST" | cut -f1)"
