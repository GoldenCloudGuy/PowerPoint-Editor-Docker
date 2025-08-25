#!/bin/bash

set -e

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(dirname "$SCRIPT_DIR")"

cd "$PROJECT_ROOT"

echo "🚀 Starting Power-Point-Basics"

# pick a free port (5000-5099)
pick_port() {
  for p in $(seq 5000 5099); do
    if ! netstat -tuln 2>/dev/null | grep -q ":$p "; then
      echo $p
      return 0
    fi
  done
  return 1
}

PORT=${PORT:-}
DATA_DIR="data"
if [ -f .env ]; then
  [ -z "$PORT" ] && PORT=$(grep '^PORT=' .env | cut -d'=' -f2)
  EXISTING_DATA_DIR=$(grep '^DATA_DIR=' .env | cut -d'=' -f2)
  [ -n "$EXISTING_DATA_DIR" ] && DATA_DIR="$EXISTING_DATA_DIR"
fi

if [ -z "$PORT" ]; then
  PORT=$(pick_port)
  echo "   Using dynamic port: $PORT"
else
  echo "   Using existing port: $PORT"
fi

# Ensure data directories exist robustly
ensure_dir() {
  local d="$1"
  if [ -d "$d" ]; then
    return 0
  fi
  if [ -e "$d" ] && [ ! -d "$d" ]; then
    local ts=$(date +%s)
    echo "   Detected non-directory at '$d'"
    if mv "$d" "${d}.bak-${ts}" 2>/dev/null; then
      echo "   Backed up to ${d}.bak-${ts}"
    else
      echo "   Backup failed, force removing '$d'"
      chmod -R u+w "$d" 2>/dev/null || true
      rm -rf "$d" 2>/dev/null || true
      if [ -e "$d" ]; then
        echo "   Could not remove conflicting path '$d'"
        return 1
      fi
    fi
  fi
  mkdir -p "$d" 2>/dev/null || {
    echo "   Failed to create directory '$d'"
    return 1
  }
}

# Attempt to use DATA_DIR; if it fails, pick a unique working directory
if ! ensure_dir "$DATA_DIR"; then
  echo "   Could not use '$DATA_DIR', picking a unique working directory..."
fi

if [ ! -d "$DATA_DIR" ]; then
  for attempt in $(seq 1 20); do
    ts=$(date +%s)
    candidate="data_working_${ts}_${attempt}"
    if mkdir -p "$candidate" 2>/dev/null; then
      DATA_DIR="$candidate"
      echo "   Using working directory: $DATA_DIR"
      break
    fi
    sleep 1
  done
fi

ensure_dir "$DATA_DIR/uploads"
ensure_dir "$DATA_DIR/results"
ensure_dir "$DATA_DIR/templates"

# Normalize DATA_DIR for Compose (ensure bind path, not named volume)
NORM_DATA_DIR="$DATA_DIR"
case "$NORM_DATA_DIR" in
  /*|./*|../*|~/*|[A-Za-z]:*|\\*) ;;
  *) NORM_DATA_DIR="./$NORM_DATA_DIR" ;;
esac

# Write .env with resolved values
{
  echo "PORT=$PORT"
  echo "DATA_DIR=$NORM_DATA_DIR"
} > .env

docker compose up -d --build | cat

echo "⏳ Waiting for health..."
for i in {1..30}; do
  if curl -sf "http://localhost:${PORT}/health" >/dev/null 2>&1; then
    echo "✅ Service healthy on http://localhost:${PORT}"
    exit 0
  fi
  sleep 2
done

echo "❌ Service did not become healthy. Check logs: docker logs power-point-basics-app"
exit 1

