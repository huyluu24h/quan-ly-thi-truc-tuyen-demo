#!/bin/sh
set -eu

echo "Starting Online Exam System - FREE TEST..."
echo "APP_ENV=${APP_ENV:-production}"

exec gunicorn \
  --bind "0.0.0.0:${PORT:-10000}" \
  --workers 1 \
  --threads 8 \
  --timeout 300 \
  --graceful-timeout 30 \
  --access-logfile - \
  --error-logfile - \
  app:app
