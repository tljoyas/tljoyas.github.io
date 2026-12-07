#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"
PORT="${1:-8000}"

echo "=========================================="
echo "  Catálogo de Joyas — Servidor Local"
echo "=========================================="
echo "Abre en tu navegador: http://localhost:${PORT}"
echo "Edita catalogo.xlsx, guarda y recarga (F5) para ver los cambios."
echo "Presiona Ctrl+C para detener."
echo ""

python3 -m http.server "$PORT"
