#!/bin/sh
cd "$(dirname "$0")" || exit 1
PY=""
for c in python3 python; do
  if command -v "$c" >/dev/null 2>&1 && "$c" -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" 2>/dev/null; then
    PY="$c"; break
  fi
done
if [ -z "$PY" ]; then
  echo "Precisa do Python 3.10 ou mais novo: https://www.python.org/downloads/"
  exit 1
fi
echo "Preparando o programa..."
[ -x .venv/bin/python ] || "$PY" -m venv .venv || { echo "A instalação parou. Rode ./instalar.sh de novo."; exit 1; }
.venv/bin/python -c "from openpyxl import load_workbook" 2>/dev/null || .venv/bin/python -m pip install -q --disable-pip-version-check --timeout 15 --retries 1 --force-reinstall -r requirements.txt || {
  echo "Não deu para baixar o openpyxl (pypi.org). Se a rede bloqueia, peça para liberar pypi.org e files.pythonhosted.org, ou rode ./instalar.sh uma vez em outra rede."; exit 1; }
.venv/bin/python app.py --verificar || exit 1
.venv/bin/python baixar_base.py --perguntar
echo
echo "Pronto. Para abrir: ./abrir.sh"
