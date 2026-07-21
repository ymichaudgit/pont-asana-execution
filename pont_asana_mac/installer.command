#!/bin/zsh
set -e
cd "$(dirname "$0")"
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
printf '\nInstallation terminée. Consultez LISEZ_MOI.md.\n'
read -k 1 "?Appuyez sur une touche pour fermer."
