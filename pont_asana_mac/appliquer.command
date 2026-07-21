#!/bin/zsh
set -e
cd "$(dirname "$0")"
if [[ ! -d .venv ]]; then
  echo "Exécutez d'abord installer.command"
  exit 1
fi
if [[ -z "$ASANA_TOKEN" ]]; then
  echo "ASANA_TOKEN n'est pas défini. Consultez LISEZ_MOI.md."
  exit 1
fi
FILE="${1:-}"
if [[ -z "$FILE" ]]; then
  echo "Glissez le fichier Excel sur appliquer.command."
  exit 1
fi
read "REPLY?ATTENTION: écriture réelle dans Asana. Tapez APPLIQUER : "
if [[ "$REPLY" != "APPLIQUER" ]]; then
  echo "Annulé."
  exit 0
fi
source .venv/bin/activate
python pont_asana.py "$FILE" --apply
