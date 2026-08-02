#!/bin/sh
set -eu
umask 077

PORT_VALUE="${PORT:-8080}"
DATA_DIR="${DATA_DIR:-/data}"
UPLOAD_PATH="${UPLOAD_DIR:-${DATA_DIR}/uploads}"
UPLOAD_SESSION_PATH="${UPLOAD_SESSION_DIR:-${DATA_DIR}/upload-sessions}"
BACKUP_PATH="${BACKUP_DIR:-${DATA_DIR}/backups}"
DB_URL="${DATABASE_URL:-sqlite:////data/barsan.db}"
case "$DATA_DIR" in
  ''|'/')
    echo "BARSAN_CONFIG_ERROR: DATA_DIR cannot be empty or the filesystem root." >&2
    exit 78
    ;;
esac
for managed_path in "$UPLOAD_PATH" "$UPLOAD_SESSION_PATH" "$BACKUP_PATH"; do
  case "$managed_path" in
    "$DATA_DIR"/*) ;;
    *)
      echo "BARSAN_CONFIG_ERROR: managed storage paths must be inside DATA_DIR (${DATA_DIR})." >&2
      exit 78
      ;;
  esac
done
case "$PORT_VALUE" in
  ''|*[!0-9]*)
    echo "BARSAN_CONFIG_ERROR: PORT must be an integer; received a non-numeric value." >&2
    exit 78
    ;;
esac

case "$DB_URL" in
  sqlite:///*) DB_FILE="${DB_URL#sqlite:///}" ;;
  *)
    echo "BARSAN_CONFIG_ERROR: DATABASE_URL must use sqlite:/// (recommended: sqlite:////data/barsan.db)." >&2
    exit 78
    ;;
esac
case "$DB_FILE" in
  "$DATA_DIR"/*) ;;
  *)
    echo "BARSAN_CONFIG_ERROR: SQLite file must be inside DATA_DIR (${DATA_DIR})." >&2
    exit 78
    ;;
esac
DB_PARENT="$(dirname "$DB_FILE")"

if [ "$(id -u)" = "0" ]; then
  mkdir -p "$DATA_DIR" "$UPLOAD_PATH" "$UPLOAD_SESSION_PATH" "$BACKUP_PATH" "$DB_PARENT"
  chown barsan:barsan "$DATA_DIR" "$UPLOAD_PATH" "$UPLOAD_SESSION_PATH" "$BACKUP_PATH" "$DB_PARENT"
  if [ -e "$DB_FILE" ]; then
    chown barsan:barsan "$DB_FILE"
  fi
  for sidecar in "${DB_FILE}-wal" "${DB_FILE}-shm"; do
    if [ -e "$sidecar" ]; then
      chown barsan:barsan "$sidecar"
    fi
  done
fi

if [ "${1:-serve}" = "serve" ]; then
  echo "BARSAN_START: uvicorn main:app on 0.0.0.0:${PORT_VALUE}"
  set -- python -m uvicorn main:app \
    --host 0.0.0.0 \
    --port "$PORT_VALUE" \
    --proxy-headers \
    --forwarded-allow-ips '*'
fi

if [ "$(id -u)" = "0" ]; then
  exec gosu barsan "$@"
fi
exec "$@"
