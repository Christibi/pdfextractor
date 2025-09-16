#!/usr/bin/env bash
# Usage: bash ./setup_linux.sh
set -euo pipefail

echo "[1/5] Création de l'environnement virtuel (.venv)"
if [ ! -d .venv ]; then
  python3 -m venv .venv
else
  echo "  .venv existe déjà, on continue..."
fi

echo "[2/5] Activation de l'environnement"
# shellcheck disable=SC1091
source .venv/bin/activate

echo "[3/5] Mise à jour de pip"
python -m pip install --upgrade pip

echo "[4/5] Installation des dépendances (requirements.txt)"
if [ ! -f requirements.txt ]; then
  echo "requirements.txt introuvable" >&2
  exit 1
fi
pip install -r requirements.txt

echo "[5/5] Vérifications"
python -V
pip -V

echo "Terminé. Pour activer manuellement: source .venv/bin/activate"
