#!/bin/sh
cd "$(dirname "$0")" || exit 1
if [ ! -x .venv/bin/python ]; then
  echo "Primeiro rode ./instalar.sh"
  exit 1
fi
exec .venv/bin/python app.py "$@"
