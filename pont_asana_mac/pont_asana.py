#!/usr/bin/env python3
"""Pont Excel -> Asana pour macOS.

Mode par défaut: simulation uniquement. Utiliser --apply pour écrire dans Asana.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import sys
import time
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional

import requests
from openpyxl import load_workbook

API_BASE = "https://app.asana.com/api/1.0"
VIEW_SHEET = "01_Vue_Projet"
BASE_SHEET = "00_Export_Asana"
LIST_SHEET = "02_Listes"
REPORT_SHEET = "03_Rapport_Synchro"
HEADER_ROW = 7
DATA_START_ROW = 8


def norm(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.isoformat()
    if isinstance(v, date):
        return v.isoformat()
    return str(v).strip()


def iso_date(v: Any) -> Optional[str]:
    if v in (None, ""):
        return None
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    text = str(v).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            pass
    raise ValueError(f"Date invalide: {v!r}")


def parse_asana_dt(v: Any) -> Optional[datetime]:
    if not v:
        return None
    if isinstance(v, datetime):
        return v.replace(tzinfo=None)
    text = str(v).replace("Z", "+00:00")
    try:
        return datetime.fromisoformat(text).replace(tzinfo=None)
    except ValueError:
        return None


def headers(ws, row: int) -> dict[str, int]:
    return {str(c.value).strip(): c.column for c in ws[row] if c.value is not None}


class AsanaError(RuntimeError):
    pass


class AsanaClient:
    def __init__(self, token: str):
        self.session = requests.Session()
        self.session.headers.update({
            "Authorization": f"Bearer {token}",
            "Accept": "application/json",
            "Content-Type": "application/json",
            "User-Agent": "Pont-Asana-Excel-Mac/0.1",
        })

    def request(self, method: str, path: str, *, params=None, data=None) -> Any:
        url = API_BASE + path
        for attempt in range(5):
            response = self.session.request(method, url, params=params, json={"data": data} if data is not None else None, timeout=30)
            if response.status_code == 429:
                wait = int(response.headers.get("Retry-After", "2"))
                time.sleep(min(wait, 30))
                continue
            if response.status_code >= 400:
                try:
                    detail = response.json()
                except Exception:
                    detail = response.text
                raise AsanaError(f"HTTP {response.status_code}: {detail}")
            payload = response.json()
            return payload.get("data")
        raise AsanaError("Trop de réponses 429 (limite API). Réessayez plus tard.")

    def get_task(self, gid: str) -> dict[str, Any]:
        fields = (
            "gid,name,notes,assignee.gid,assignee.name,assignee.email,"
            "start_on,due_on,completed,modified_at,workspace.gid,"
            "custom_fields.gid,custom_fields.name,custom_fields.resource_subtype,"
            "custom_fields.display_value,custom_fields.enum_value.gid,custom_fields.enum_value.name,"
            "custom_fields.enum_options.gid,custom_fields.enum_options.name,custom_fields.enum_options.enabled,"
            "custom_fields.number_value,custom_fields.text_value"
        )
        return self.request("GET", f"/tasks/{gid}", params={"opt_fields": fields})

    def update_task(self, gid: str, changes: dict[str, Any]) -> dict[str, Any]:
        return self.request("PUT", f"/tasks/{gid}", data=changes)

    def add_comment(self, gid: str, text: str) -> dict[str, Any]:
        return self.request("POST", f"/tasks/{gid}/stories", data={"text": text})

    def users_in_workspace(self, workspace_gid: str) -> list[dict[str, Any]]:
        users: list[dict[str, Any]] = []
        offset = None
        while True:
            params = {"limit": 100, "opt_fields": "gid,name,email"}
            if offset:
                params["offset"] = offset
            url = API_BASE + f"/workspaces/{workspace_gid}/users"
            r = self.session.get(url, params=params, timeout=30)
            if r.status_code >= 400:
                raise AsanaError(f"Impossible de lire les utilisateurs: HTTP {r.status_code} {r.text}")
            payload = r.json()
            users.extend(payload.get("data", []))
            offset = (payload.get("next_page") or {}).get("offset")
            if not offset:
                break
        return users


@dataclass
class ReportItem:
    task_id: str
    task_name: str
    field: str
    requested: str
    result: str
    message: str


class Bridge:
    def __init__(self, workbook_path: Path, output_path: Path, client: AsanaClient, apply: bool, force_conflicts: bool):
        self.workbook_path = workbook_path
        self.output_path = output_path
        self.client = client
        self.apply = apply
        self.force_conflicts = force_conflicts
        self.wb = load_workbook(workbook_path)
        self.view = self.wb[VIEW_SHEET]
        self.base = self.wb[BASE_SHEET]
        self.report = self.wb[REPORT_SHEET]
        self.vh = headers(self.view, HEADER_ROW)
        self.bh = headers(self.base, 1)
        self.base_by_task = self._build_base_index()
        self.email_by_name = self._build_user_reference()
        self.asana_users_by_email: dict[str, dict[str, Any]] = {}
        self.items: list[ReportItem] = []

    def _build_base_index(self) -> dict[str, dict[str, Any]]:
        result = {}
        for row in range(2, self.base.max_row + 1):
            gid = norm(self.base.cell(row, self.bh["Task ID"]).value)
            if not gid:
                continue
            result[gid] = {name: self.base.cell(row, col).value for name, col in self.bh.items()}
        return result

    def _build_user_reference(self) -> dict[str, str]:
        ws = self.wb[LIST_SHEET]
        result = {}
        for row in range(2, ws.max_row + 1):
            name = norm(ws.cell(row, 1).value)
            email = norm(ws.cell(row, 2).value).lower()
            if name and email:
                result[name.casefold()] = email
        return result

    def log(self, gid: str, name: str, field: str, requested: Any, result: str, message: str):
        self.items.append(ReportItem(gid, name, field, norm(requested), result, message))

    def _marker(self, gid: str, field: str, text: str) -> str:
        digest = hashlib.sha256(f"{gid}|{field}|{text.strip()}".encode("utf-8")).hexdigest()[:16]
        return f"[PONT-ASANA:{digest}]"

    def _custom_change(self, task: dict[str, Any], field_name: str, requested: str) -> tuple[Optional[str], Any, str]:
        for cf in task.get("custom_fields", []) or []:
            if norm(cf.get("name")).casefold() != field_name.casefold():
                continue
            subtype = cf.get("resource_subtype")
            if subtype == "enum":
                for option in cf.get("enum_options", []) or []:
                    if option.get("enabled", True) and norm(option.get("name")).casefold() == requested.casefold():
                        return cf["gid"], option["gid"], ""
                return None, None, f"Valeur '{requested}' absente des options Asana du champ {field_name}."
            if subtype == "number":
                try:
                    return cf["gid"], float(requested.replace("%", "").replace(",", ".")), ""
                except ValueError:
                    return None, None, f"Valeur numérique invalide pour {field_name}: {requested}."
            if subtype == "text":
                return cf["gid"], requested, ""
            return None, None, f"Type de champ personnalisé non pris en charge: {subtype}."
        return None, None, f"Champ personnalisé '{field_name}' introuvable sur cette tâche."

    def run(self):
        first_gid = next(iter(self.base_by_task), None)
        if not first_gid:
            raise RuntimeError("Aucun Task ID dans l'export de référence.")
        first_task = self.client.get_task(first_gid)
        workspace_gid = first_task.get("workspace", {}).get("gid")
        if not workspace_gid:
            raise RuntimeError("Impossible de déterminer le workspace Asana.")
        self.asana_users_by_email = {
            norm(u.get("email")).lower(): u for u in self.client.users_in_workspace(workspace_gid) if u.get("email")
        }

        required = ["Task ID", "Tâche", "Responsable", "Début", "Échéance", "Progression", "Ajout aux Notes", "Commentaire Asana", "Priorité", "Dernière modification"]
        missing = [x for x in required if x not in self.vh]
        if missing:
            raise RuntimeError(f"Colonnes absentes de {VIEW_SHEET}: {', '.join(missing)}")

        for row in range(DATA_START_ROW, self.view.max_row + 1):
            gid = norm(self.view.cell(row, self.vh["Task ID"]).value)
            if not gid:
                continue
            task_name = norm(self.view.cell(row, self.vh["Tâche"]).value)
            base = self.base_by_task.get(gid)
            if base is None:
                self.log(gid, task_name, "Task ID", gid, "ERREUR", "Task ID absent de l'export Asana de référence.")
                continue
            try:
                live = self.client.get_task(gid)
            except Exception as exc:
                self.log(gid, task_name, "Tâche", "", "ERREUR", str(exc))
                continue

            baseline_modified = parse_asana_dt(base.get("Last Modified"))
            live_modified = parse_asana_dt(live.get("modified_at"))
            conflict = bool(baseline_modified and live_modified and live_modified > baseline_modified)

            updates: dict[str, Any] = {}
            custom_updates: dict[str, Any] = {}

            # Responsable: nom visible, courriel tiré de la liste protégée.
            req_name = norm(self.view.cell(row, self.vh["Responsable"]).value)
            old_name = norm(base.get("Assignee"))
            if req_name != old_name:
                if not req_name:
                    updates["assignee"] = None
                    self.log(gid, task_name, "Responsable", "(aucun)", "PRÊT" if not self.apply else "À APPLIQUER", "Désassignation demandée.")
                else:
                    email = self.email_by_name.get(req_name.casefold())
                    if not email:
                        self.log(gid, task_name, "Responsable", req_name, "REJETÉ", "Nom absent de 02_Listes; responsable non modifié.")
                    elif email not in self.asana_users_by_email:
                        self.log(gid, task_name, "Responsable", req_name, "REJETÉ", f"{email} n'est pas un utilisateur accessible dans ce workspace Asana.")
                    else:
                        updates["assignee"] = self.asana_users_by_email[email]["gid"]
                        self.log(gid, task_name, "Responsable", req_name, "PRÊT" if not self.apply else "À APPLIQUER", f"Utilisateur reconnu par courriel: {email}.")

            # Dates
            for view_col, base_col, api_field in (("Début", "Start Date", "start_on"), ("Échéance", "Due Date", "due_on")):
                try:
                    req = iso_date(self.view.cell(row, self.vh[view_col]).value)
                    old = iso_date(base.get(base_col))
                except ValueError as exc:
                    self.log(gid, task_name, view_col, self.view.cell(row, self.vh[view_col]).value, "REJETÉ", str(exc))
                    continue
                if req != old:
                    updates[api_field] = req
                    self.log(gid, task_name, view_col, req or "(vide)", "PRÊT" if not self.apply else "À APPLIQUER", "Date modifiée.")

            # Champs personnalisés configurés dans le prototype
            for view_col, base_col, asana_name in (("Progression", "Progression", "Progression"), ("Priorité", "Priorité", "Priorité")):
                req = norm(self.view.cell(row, self.vh[view_col]).value)
                old = norm(base.get(base_col))
                if req != old:
                    if not req:
                        # Trouver le GID du champ pour l'effacer.
                        cf_gid = next((cf.get("gid") for cf in live.get("custom_fields", []) or [] if norm(cf.get("name")).casefold() == asana_name.casefold()), None)
                        if cf_gid:
                            custom_updates[cf_gid] = None
                            self.log(gid, task_name, view_col, "(vide)", "PRÊT" if not self.apply else "À APPLIQUER", "Champ personnalisé effacé.")
                        else:
                            self.log(gid, task_name, view_col, "(vide)", "REJETÉ", f"Champ personnalisé '{asana_name}' introuvable.")
                    else:
                        cf_gid, value, err = self._custom_change(live, asana_name, req)
                        if err:
                            self.log(gid, task_name, view_col, req, "REJETÉ", err)
                        else:
                            custom_updates[cf_gid] = value
                            self.log(gid, task_name, view_col, req, "PRÊT" if not self.apply else "À APPLIQUER", "Valeur Asana reconnue.")

            if custom_updates:
                updates["custom_fields"] = custom_updates

            note_add = norm(self.view.cell(row, self.vh["Ajout aux Notes"]).value)
            comment = norm(self.view.cell(row, self.vh["Commentaire Asana"]).value)

            if conflict and updates and not self.force_conflicts:
                self.log(gid, task_name, "Conflit", live.get("modified_at"), "REJETÉ", "La tâche a changé dans Asana depuis l'export; champs structurés ignorés. Utiliser --force-conflicts seulement après vérification.")
                updates = {}

            if updates:
                if self.apply:
                    try:
                        self.client.update_task(gid, updates)
                        self.log(gid, task_name, "Mise à jour tâche", json.dumps(updates, ensure_ascii=False), "RÉUSSI", "Champs appliqués dans Asana.")
                    except Exception as exc:
                        self.log(gid, task_name, "Mise à jour tâche", json.dumps(updates, ensure_ascii=False), "ERREUR", str(exc))
                else:
                    self.log(gid, task_name, "Mise à jour tâche", json.dumps(updates, ensure_ascii=False), "SIMULATION", "Aucune écriture dans Asana.")

            if note_add:
                marker = self._marker(gid, "notes", note_add)
                current_notes = norm(live.get("notes"))
                if marker in current_notes:
                    self.log(gid, task_name, "Ajout aux Notes", note_add, "IGNORÉ", "Ajout déjà présent (idempotence).")
                else:
                    stamp = datetime.now().strftime("%Y-%m-%d %H:%M")
                    block = f"\n\n---\nMise à jour via pont Excel — {stamp}\n{note_add}\n{marker}"
                    if self.apply:
                        try:
                            self.client.update_task(gid, {"notes": current_notes + block})
                            self.log(gid, task_name, "Ajout aux Notes", note_add, "RÉUSSI", "Texte ajouté à la suite des Notes.")
                        except Exception as exc:
                            self.log(gid, task_name, "Ajout aux Notes", note_add, "ERREUR", str(exc))
                    else:
                        self.log(gid, task_name, "Ajout aux Notes", note_add, "SIMULATION", "Le texte serait ajouté à la suite des Notes.")

            if comment:
                marker = self._marker(gid, "comment", comment)
                text = f"Mise à jour via pont Excel\n\n{comment}\n\n{marker}"
                if self.apply:
                    try:
                        self.client.add_comment(gid, text)
                        self.log(gid, task_name, "Commentaire Asana", comment, "RÉUSSI", "Commentaire ajouté à l'activité de la tâche.")
                    except Exception as exc:
                        self.log(gid, task_name, "Commentaire Asana", comment, "ERREUR", str(exc))
                else:
                    self.log(gid, task_name, "Commentaire Asana", comment, "SIMULATION", "Le commentaire serait ajouté à la tâche.")

        self.write_report()

    def write_report(self):
        # Effacer l'ancien contenu sous l'en-tête.
        if self.report.max_row > 1:
            self.report.delete_rows(2, self.report.max_row - 1)
        now = datetime.now()
        for item in self.items:
            self.report.append([now, item.task_id, item.task_name, item.field, item.requested, item.result, item.message])
        self.report.freeze_panes = "A2"
        self.report.auto_filter.ref = f"A1:G{max(1, self.report.max_row)}"
        self.wb.save(self.output_path)


def main() -> int:
    parser = argparse.ArgumentParser(description="Synchroniser le classeur Pont Asana vers Asana.")
    parser.add_argument("workbook", type=Path, help="Chemin du classeur .xlsx")
    parser.add_argument("--output", type=Path, help="Classeur de sortie avec rapport", default=None)
    parser.add_argument("--apply", action="store_true", help="ÉCRIT réellement dans Asana. Sans cette option: simulation.")
    parser.add_argument("--force-conflicts", action="store_true", help="Appliquer malgré une modification Asana postérieure à l'export.")
    args = parser.parse_args()

    token = os.environ.get("ASANA_TOKEN", "").strip()
    if not token:
        print("ERREUR: variable ASANA_TOKEN absente. Consultez LISEZ_MOI.md.", file=sys.stderr)
        return 2
    if not args.workbook.exists():
        print(f"ERREUR: fichier introuvable: {args.workbook}", file=sys.stderr)
        return 2
    output = args.output or args.workbook.with_name(args.workbook.stem + ("_APPLIQUE" if args.apply else "_SIMULATION") + ".xlsx")

    try:
        Bridge(args.workbook, output, AsanaClient(token), args.apply, args.force_conflicts).run()
    except Exception as exc:
        print(f"ERREUR: {exc}", file=sys.stderr)
        return 1

    mode = "RÉEL" if args.apply else "SIMULATION"
    print(f"Pont terminé — mode {mode}. Rapport: {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
