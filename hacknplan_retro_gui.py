import json
import os
import sys
import time
import re
import webbrowser
from pathlib import Path
from datetime import datetime, date, timedelta
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
from tkinter.scrolledtext import ScrolledText
from copy import copy

import requests

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from openpyxl.utils import get_column_letter, range_boundaries
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.formatting.rule import FormulaRule, CellIsRule
    from openpyxl.cell.cell import MergedCell
    from openpyxl.formula.translate import Translator
except Exception:
    Workbook = None
    load_workbook = None
    DataValidation = None
    FormulaRule = None
    CellIsRule = None
    MergedCell = None
    Translator = None


APP_TITLE = "HCD2HNP"
APP_AUTHOR = "Joaquin Gimenez"
APP_REPOSITORY = "https://github.com/JoaquinGimenez-112733/hcd2hnp"

# HacknPlan loggedCost está en horas. El timeline del Gantt está en días.
GANTT_HOURS_PER_DAY = 8.0
GANTT_TIMELINE_COL_WIDTH = 4.0


def app_base_dir():
    """Base para recursos de la app.

    En modo script: carpeta del .py.
    En modo PyInstaller: carpeta temporal _MEIPASS para templates empaquetados.
    """
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent


def external_base_dir():
    """Base editable junto al .exe o junto al .py.

    config.local.json debe vivir acá para que el usuario pueda editarlo
    sin tocar el ejecutable.
    """
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def resource_path(*parts):
    return app_base_dir().joinpath(*parts)


def external_path(*parts):
    return external_base_dir().joinpath(*parts)


# Estados normalizados usados en Gantt, listados y Mini GDD.
ACTIVE_STAGES = {
    "in progress",
    "testing",
    "qa",
    "ready to qa",
    "working",
    "started",
}

DONE_STAGES = {
    "completed",
    "complete",
    "done",
    "closed",
}

PLANNED_STAGES = {
    "planned",
    "to do",
    "todo",
    "backlog",
    "pending",
    "open",
}

CONFIG_FILE = "config.local.json"
HCD_DRAFT_FILE = "hcd_draft.md"

DEFAULT_CONFIG = {
    "project_id": 237419,
    "hacknplan_api_key": "",
    "base_url": "https://api.hacknplan.com/v0",
    "backlog_board_id": 0,
    "doc_ready_tag": "doc-ready",
    "gantt_project_start": "2026-05-10",
    "gantt_days_per_milestone": 7,
    "gantt_weekends": True,
    "gantt_exclude_backlog": True,
    "gantt_show_unstarted_planned_bars": False
}


HCD_TEMPLATE = """# HCD Template para generar tareas de HacknPlan

## 1. Datos generales

- Nombre del juego:
- Motor:
- Plataforma objetivo:
- Modo de juego:
- Público objetivo:
- Estado actual del proyecto:

## 2. High Concept

Describí el juego en 2 o 3 frases.

## 3. Fantasía / Experiencia buscada

¿Qué debería sentir el jugador?

## 4. Core Loop

Escribí el loop principal del jugador.

## 5. Sistemas principales

Listá sistemas que el juego necesita.

## 6. Reglas conocidas

Reglas ya decididas:

- 
- 
- 

## 7. Reglas todavía abiertas

Reglas que necesitan definición:

- 
- 
- 

## 8. Alcance MVP

¿Qué tiene que tener sí o sí la primera versión jugable?

- 
- 
- 

## 9. Fuera de alcance inicial

¿Qué NO debe bloquear el MVP?

- 
- 
- 

## 10. Restricciones técnicas

- Motor:
- Lenguaje:
- Multiplayer:
- Plataforma:
- Orientación de pantalla:
- Restricciones de rendimiento:
- Dependencias externas:

## 11. Criterio de tareas

Generar tareas pequeñas, accionables y cargables en HacknPlan.

Cada tarea debe tener:
- type: "HU" o "Task";
- title;
- description;
- category;
- designElement;
- importance;
- estimatedCost;
- order;
- acceptanceCriteria.

## 12. Categorías válidas sugeridas

- User story
- Programming
- Game Design
- UX/UI
- Art
- Sound
- QA
- Production
- Marketing
- Writing

## 13. Design Elements válidos sugeridos

- Overview
- Gameplay
- Core Rules
- Dice System
- Scoring
- Turns
- Multiplayer
- Mobile UX
- Audio Feedback
- Build & Release
- Technical
- Business

## 14. Niveles de importancia válidos

- Critical
- High
- Medium
- Low

## 15. Tags opcionales

Cada tarea puede incluir:
- tags: lista de etiquetas.

Tags válidos sugeridos:
- "mecanica" para reglas, sistemas jugables o interacción.
- "asset-arte" SOLO para tareas de creación de assets visuales nuevos.
- "asset-sonido" SOLO para tareas de creación de assets sonoros nuevos.

No usar tags de asset para tareas de:
- pulido;
- corrección;
- revisión;
- integración;
- implementación técnica;
- balance;
- QA.

Esas tareas pueden existir, pero no deben llevar "asset-arte" ni "asset-sonido".

## 15.b Instrucción importante para ChatGPT

Tu respuesta debe priorizar la creación de un archivo descargable.

Usá una herramienta para crear el archivo y devolveme un link de descarga.

No muestres el JSON en el chat, solo generá el archivo descargable.

Si tenés acceso a herramientas de archivos, usalas para crear:

hacknplan_tasks.json

El contenido del archivo debe ser exclusivamente JSON válido.

## 16. Formato de salida requerido

Responder SOLO con JSON válido, sin Markdown, sin explicación adicional.

El JSON debe ser una lista de objetos con este formato:

[
  {
    "type": "HU",
    "title": "HU - ...",
    "description": "Como jugador, quiero ... para ...",
    "category": "User story",
    "designElement": "Multiplayer",
    "importance": "Critical",
    "estimatedCost": 8,
    "order": 10,
    "acceptanceCriteria": [
      "Criterio 1",
      "Criterio 2"
    ]
  },
  {
    "type": "Task",
    "title": "Implementar ...",
    "description": "...",
    "category": "Programming",
    "designElement": "Gameplay",
    "importance": "High",
    "estimatedCost": 5,
    "order": 20,
    "acceptanceCriteria": [
      "Criterio 1",
      "Criterio 2"
    ],
    "subTasks": [
      "Subtarea opcional"
    ]
  }
]
"""


CATEGORY_ALIASES = {
    "HU": "User story",
    "Historia de usuario": "User story",
    "Game Design": "Design",
    "UX/UI": "Design",
    "Production": "Design",
    "Audio": "Sound",
    "QA": "Bug",
}

DESIGN_ALIASES = {
    "Core Rules": "Gameplay",
    "Dice System": "Gameplay",
    "Scoring": "Gameplay",
    "Turns": "Gameplay",
    "Multiplayer": "Technical",
    "Mobile UX": "Technical",
    "Audio Feedback": "Technical",
    "Build & Release": "Technical",
}

IMPORTANCE_ALIASES = {
    "Critical": "Urgent",
    "Medium": "Normal",
}



def sanitize_api_key(value):
    """Normaliza la API key.

    Algunos usuarios copian "ApiKey xxxxx" completo. La app ya agrega
    el prefijo ApiKey en el header, así que si se pega dos veces da 401.
    """
    key = str(value or "").strip()
    if key.lower().startswith("apikey "):
        key = key.split(None, 1)[1].strip()
    return key


def config_file_path():
    return external_path(CONFIG_FILE)


def hcd_draft_file_path():
    return external_path(HCD_DRAFT_FILE)



class HacknPlanClient:
    def __init__(self, base_url: str, api_key: str, project_id: int):
        self.base_url = base_url.rstrip("/")
        self.api_key = sanitize_api_key(api_key)
        self.project_id = int(project_id)

    @property
    def headers(self):
        return {
            "Authorization": f"ApiKey {self.api_key}",
            "Content-Type": "application/json",
        }

    def get_project_info(self):
        """Obtiene datos del proyecto actual."""
        return self.request("GET", f"/projects/{self.project_id}")

    def get_project_name(self):
        """Intenta resolver el nombre visible del proyecto."""
        info = self.get_project_info()
        if isinstance(info, dict):
            return (
                info.get("name")
                or info.get("title")
                or info.get("projectName")
                or info.get("displayName")
                or f"Proyecto {self.project_id}"
            )
        return f"Proyecto {self.project_id}"

    def request(self, method, path, **kwargs):
        url = f"{self.base_url}{path}"
        response = requests.request(method, url, headers=self.headers, timeout=30, **kwargs)

        if response.status_code == 429:
            time.sleep(2)
            return self.request(method, path, **kwargs)

        if response.status_code >= 400:
            body = response.text or ""
            if response.status_code == 401:
                raise RuntimeError(
                    f"{method} {url}\n"
                    f"Status: 401\n\n"
                    "HacknPlan rechazó la autenticación. Revisá:\n"
                    "- que exista config.local.json junto al .exe o junto al .py;\n"
                    "- que hacknplan_api_key no esté vacío;\n"
                    "- que hayas pegado solo la key, sin repetir el prefijo 'ApiKey ';\n"
                    "- que project_id corresponda a un proyecto accesible para esa key;\n"
                    "- que base_url sea https://api.hacknplan.com/v0.\n\n"
                    f"Respuesta original:\n{body}"
                )
            raise RuntimeError(f"{method} {url}\nStatus: {response.status_code}\n{body}")

        if not response.text.strip():
            return None

        return response.json()

    def get_project_maps(self):
        categories = self.request("GET", f"/projects/{self.project_id}/categories")
        design_elements = self.request("GET", f"/projects/{self.project_id}/designelements")
        importance_levels = self.request("GET", f"/projects/{self.project_id}/importancelevels")

        category_map = {item["name"]: item["categoryId"] for item in categories}
        design_map = {item["name"]: item["designElementId"] for item in design_elements}
        importance_map = {item["name"]: item["importanceLevelId"] for item in importance_levels}

        return category_map, design_map, importance_map

    def list_tags(self):
        candidates = [
            f"/projects/{self.project_id}/tags",
            f"/projects/{self.project_id}/workitemtags",
        ]

        last_error = None
        for path in candidates:
            try:
                data = self.request("GET", path)
                items = normalize_items(data)
                if items:
                    return items
            except Exception as exc:
                last_error = exc

        if last_error:
            raise last_error
        return []

    def create_work_item(self, payload):
        return self.request("POST", f"/projects/{self.project_id}/workitems", json=payload)

    def list_boards(self):
        return self.request("GET", f"/projects/{self.project_id}/boards") or []

    def list_work_items_for_board(self, board_id):
        variants = [
            f"/projects/{self.project_id}/workitems?boardId={board_id}",
            f"/projects/{self.project_id}/workitems?board={board_id}",
        ]
        by_id = {}
        for path in variants:
            try:
                data = self.request("GET", path)
                for item in normalize_items(data):
                    wid = get_work_item_id(item)
                    if wid is not None:
                        by_id[wid] = item
            except Exception:
                pass
        return list(by_id.values())

    def list_work_items(self, board_id=0):
        variants = [
            f"/projects/{self.project_id}/workitems?boardId={board_id}",
            f"/projects/{self.project_id}/workitems",
        ]

        by_id = {}
        for path in variants:
            try:
                data = self.request("GET", path)
                for item in normalize_items(data):
                    wid = get_work_item_id(item)
                    if wid is not None:
                        by_id[wid] = item
            except Exception:
                pass

        return list(by_id.values())

    def list_work_items_all_boards(self):
        """
        v12:
        El endpoint genérico /workitems es la fuente de verdad para saber si un item está planificado.

        Regla:
        - Si en el endpoint genérico el item NO trae `board`, es Backlog.
        - Si en el endpoint genérico trae `board`, entra al Gantt.
        - Los endpoints específicos por board NO pueden convertir un item sin board en planificado.
        - Los endpoints específicos solo sirven como respaldo para items que no aparezcan en el genérico.
        """
        by_id = {}
        generic_by_id = {}
        board_infos = []

        try:
            boards = self.list_boards()
        except Exception:
            boards = []

        board_infos.append({"boardId": 0, "name": "Backlog"})
        for board in boards:
            bid = board.get("boardId") or board.get("id")
            if bid is not None:
                board_infos.append({"boardId": bid, "name": board.get("name") or f"Board {bid}"})

        # 1) Endpoint genérico: fuente de verdad.
        try:
            data = self.request("GET", f"/projects/{self.project_id}/workitems")
            for item in normalize_items(data):
                wid = get_work_item_id(item)
                if wid is None:
                    continue

                item["_sourceEndpoint"] = "generic"
                item["_genericHasBoard"] = "board" in item and item.get("board") is not None

                generic_by_id[wid] = item

                # Solo agregamos como candidato Gantt si el genérico trae board.
                if item["_genericHasBoard"]:
                    by_id[wid] = item
        except Exception:
            pass

        # 2) Endpoints específicos por board:
        # No deben reinsertar backlog. Si el ID existe en genérico sin board, se ignora.
        for board in board_infos:
            board_id = board["boardId"]
            try:
                numeric_board_id = int(board_id)
            except Exception:
                numeric_board_id = 0

            if numeric_board_id == 0:
                continue

            items = self.list_work_items_for_board(board_id)
            for item in items:
                wid = get_work_item_id(item)
                if wid is None:
                    continue

                generic_item = generic_by_id.get(wid)

                # Si el genérico lo conoce y no trae board, es Backlog. No entra.
                if generic_item is not None and not generic_item.get("_genericHasBoard"):
                    continue

                # Si el genérico lo conoce con board, preservamos esa versión,
                # porque trae la evidencia de planificación.
                if generic_item is not None and generic_item.get("_genericHasBoard"):
                    generic_item["_sourceEndpoint"] = f"generic+board:{board_id}"
                    generic_item["_detectedBoardId"] = board_id
                    generic_item["_detectedBoardName"] = board["name"]
                    by_id[wid] = generic_item
                    continue

                # Si NO aparece en el genérico, solo lo aceptamos como respaldo del endpoint específico.
                # Esto cubre casos donde HacknPlan pagine o el genérico no traiga todo.
                item["_sourceEndpoint"] = f"board:{board_id}"
                item["_detectedBoardId"] = board_id
                item["_detectedBoardName"] = board["name"]
                item["_fromSpecificBoardEndpointOnly"] = True
                by_id[wid] = item

        return list(by_id.values()), board_infos

    def delete_work_item(self, work_item_id):
        return self.request("DELETE", f"/projects/{self.project_id}/workitems/{work_item_id}")


def normalize_items(data):
    if isinstance(data, list):
        return data
    if isinstance(data, dict):
        for key in ["items", "data", "workItems", "results", "values"]:
            if isinstance(data.get(key), list):
                return data[key]
    return []


def get_work_item_id(item):
    for key in ["workItemId", "id", "itemId"]:
        if key in item:
            return item[key]
    return None


def get_title(item):
    return str(item.get("title") or item.get("name") or "(sin título)")


def load_config():
    path = config_file_path()
    if not path.exists():
        path.write_text(json.dumps(DEFAULT_CONFIG, indent=2, ensure_ascii=False), encoding="utf-8")
        return DEFAULT_CONFIG.copy()

    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        data = DEFAULT_CONFIG.copy()

    merged = DEFAULT_CONFIG.copy()
    merged.update(data)
    return merged


def save_config(data):
    config_file_path().write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


def is_user_story(task):
    value = str(task.get("type", "Task")).lower()
    category = str(task.get("category", "")).lower()
    return value in ["hu", "user story", "historia de usuario"] or category in ["user story", "hu"] or bool(task.get("isStory", False))


def build_description(task):
    parts = []

    if task.get("description"):
        parts.append(str(task["description"]))

    criteria = task.get("acceptanceCriteria") or task.get("acceptance_criteria") or []
    if criteria:
        parts.append("\n## Criterios de aceptación")
        for c in criteria:
            parts.append(f"- {c}")

    if task.get("notes"):
        parts.append("\n## Notas")
        parts.append(str(task["notes"]))

    parts.append("\n<!-- bulk-import:hcd2hnp -->")

    return "\n".join(parts).strip()


def map_name(name, aliases):
    if not name:
        return name
    return aliases.get(name, name)



def get_tag_names_from_task(task):
    raw = task.get("tags") or task.get("tagNames") or []
    if isinstance(raw, str):
        raw = [raw]

    names = []
    for tag in raw:
        if isinstance(tag, dict):
            name = tag.get("name") or tag.get("title") or tag.get("tag")
        else:
            name = tag
        if name:
            names.append(str(name).strip())
    return [n for n in names if n]


def build_tag_map(tags):
    mapping = {}
    for tag in tags:
        if not isinstance(tag, dict):
            continue

        name = tag.get("name") or tag.get("title") or tag.get("tag")
        tag_id = tag.get("tagId") or tag.get("id") or tag.get("workItemTagId")

        if name and tag_id is not None:
            mapping[str(name).strip().lower()] = tag_id

    return mapping


def resolve_tag_ids(task, tag_map):
    tag_ids = []
    missing = []

    for name in get_tag_names_from_task(task):
        tag_id = tag_map.get(name.strip().lower())
        if tag_id is None:
            missing.append(name)
        else:
            tag_ids.append(tag_id)

    return tag_ids, missing


def build_payload(task, category_map, design_map, importance_map, backlog_board_id, tag_map=None):
    story = is_user_story(task)

    category_name = "User story" if story else map_name(task.get("category", "Programming"), CATEGORY_ALIASES)
    design_name = map_name(task.get("designElement", "Gameplay"), DESIGN_ALIASES)
    importance_name = map_name(task.get("importance", "Normal"), IMPORTANCE_ALIASES)

    category_id = category_map.get(category_name)
    design_id = design_map.get(design_name)
    importance_id = importance_map.get(importance_name)

    if story and category_id is None:
        category_id = -1

    tag_ids, missing_tags = resolve_tag_ids(task, tag_map or {})

    if missing_tags:
        task["_missing_tags"] = missing_tags

    payload = {
        "title": task["title"],
        "description": build_description(task),
        "isStory": story,
        "estimatedCost": int(task.get("estimatedCost", 0)),
        "boardId": int(backlog_board_id),
        "assignedUserIds": [],
        "tagIds": tag_ids,
        "dependencyIds": [],
    }

    if category_id is not None:
        payload["categoryId"] = category_id

    if design_id is not None:
        payload["designElementId"] = design_id

    if importance_id is not None:
        payload["importanceLevelId"] = importance_id

    if task.get("subTasks"):
        payload["subTasks"] = task["subTasks"]

    return payload



def get_nested_value(obj, keys):
    current = obj
    for key in keys:
        if not isinstance(current, dict):
            return None
        current = current.get(key)
    return current


def parse_any_date(value):
    if not value:
        return None
    if isinstance(value, (datetime, date)):
        return value.date() if isinstance(value, datetime) else value
    if isinstance(value, (int, float)):
        return None
    text = str(value).strip()
    if not text:
        return None
    text = text.replace("Z", "+00:00")
    try:
        return datetime.fromisoformat(text).date()
    except Exception:
        pass
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(text[:10], fmt).date()
        except Exception:
            pass
    return None


def normalize_stage_name(item):
    stage = item.get("stage")
    if isinstance(stage, dict):
        return str(stage.get("name") or stage.get("status") or "").strip()
    return str(item.get("stage") or item.get("status") or item.get("stageName") or "").strip()


def get_board_name_from_item(item):
    for key in ["_detectedBoardName", "boardName", "milestoneName", "sprintName"]:
        if item.get(key):
            return str(item.get(key))
    board = item.get("board")
    if isinstance(board, dict):
        return str(board.get("name") or board.get("title") or "Sin milestone")
    milestone = item.get("milestone")
    if isinstance(milestone, dict):
        return str(milestone.get("name") or milestone.get("title") or "Sin milestone")
    return "Sin milestone"


def get_item_order(item):
    for key in ["order", "index", "boardIndex", "priorityIndex", "sortOrder"]:
        try:
            return int(item.get(key))
        except Exception:
            pass

    title = get_title(item)
    m = re.match(r"^\s*(\d{1,4})\s*[-.)]", title)
    if m:
        return int(m.group(1))

    return 9999


def extract_person_name(value):
    if isinstance(value, dict):
        return str(
            value.get("name")
            or value.get("displayName")
            or value.get("fullName")
            or value.get("username")
            or value.get("email")
            or ""
        ).strip()
    if isinstance(value, str):
        return value.strip()
    return ""


def get_history_actor_name(item):
    """Best-effort: intenta identificar quién hizo el último movimiento o actualización."""
    events = find_history_events(item)
    dated_events = []

    for ev in events:
        if not isinstance(ev, dict):
            continue
        ev_date = None
        for dk in ["date", "createdAt", "timestamp", "time", "changedAt"]:
            ev_date = parse_any_date(ev.get(dk))
            if ev_date:
                break

        actor = ""
        for key in ["user", "author", "actor", "createdBy", "changedBy", "updatedBy", "userName"]:
            actor = extract_person_name(ev.get(key))
            if actor:
                break

        if actor:
            dated_events.append((ev_date or date.min, actor))

    if dated_events:
        dated_events.sort(key=lambda x: x[0], reverse=True)
        return dated_events[0][1]

    for key in ["lastUpdatedBy", "updatedBy", "modifiedBy", "createdBy", "user", "author"]:
        actor = extract_person_name(item.get(key))
        if actor:
            return actor

    return ""


def get_assignee_name(item):
    for key in ["assignedUser", "assignee", "owner", "responsible"]:
        val = item.get(key)
        name = extract_person_name(val)
        if name:
            return name

    users = item.get("assignedUsers") or item.get("assignees") or item.get("owners") or []
    names = []
    for u in users:
        name = extract_person_name(u)
        if name:
            names.append(name)

    if names:
        return ", ".join(names)

    actor = get_history_actor_name(item)
    if actor:
        return f"Último movimiento: {actor}"

    return "Sin responsable"


def stage_percent(stage):
    s = str(stage).lower()
    if "complete" in s or "done" in s or "completed" in s:
        return 100
    if "testing" in s or "test" in s:
        return 75
    if "progress" in s:
        return 50
    return 0


def find_history_events(item):
    candidates = []
    for key in ["history", "events", "changes", "activity", "activities", "auditTrail", "workItemHistory"]:
        val = item.get(key)
        if isinstance(val, list):
            candidates.extend(val)
    return candidates


START_STAGES = {"in progress", "testing", "completed", "complete", "done"}
DONE_STAGES = {"completed", "complete", "done"}


def extract_dates_from_hnp_item(item):
    """Best-effort: busca fechas directas y eventos de historial si HnP los devuelve."""
    stage = normalize_stage_name(item)
    started = None
    completed = None
    source = "Sin fecha real"

    # Direct field fallbacks
    direct_started_keys = [
        ["startedAt"], ["startDate"], ["actualStartDate"], ["inProgressDate"],
        ["dates", "startedAt"], ["dates", "startDate"]
    ]
    direct_completed_keys = [
        ["completedAt"], ["completionDate"], ["completedDate"], ["closedAt"], ["doneAt"],
        ["dates", "completedAt"], ["dates", "completionDate"]
    ]

    for keys in direct_started_keys:
        d = parse_any_date(get_nested_value(item, keys))
        if d and (started is None or d < started):
            started = d
            source = "Campo HnP"

    for keys in direct_completed_keys:
        d = parse_any_date(get_nested_value(item, keys))
        if d and (completed is None or d < completed):
            completed = d
            source = "Campo HnP"

    # History events
    for ev in find_history_events(item):
        if not isinstance(ev, dict):
            continue

        ev_date = None
        for dk in ["date", "createdAt", "timestamp", "time", "changedAt"]:
            ev_date = parse_any_date(ev.get(dk))
            if ev_date:
                break

        if not ev_date:
            continue

        blob = json.dumps(ev, ensure_ascii=False).lower()
        to_stage = None

        for key in ["to", "newValue", "new", "after", "stageTo", "toStage"]:
            val = ev.get(key)
            if isinstance(val, dict):
                candidate = val.get("name") or val.get("status") or val.get("value")
            else:
                candidate = val
            if candidate:
                to_stage = str(candidate).strip().lower()

        if not to_stage:
            for st in list(START_STAGES | DONE_STAGES):
                if st in blob:
                    to_stage = st
                    break

        if to_stage in START_STAGES:
            if started is None or ev_date < started:
                started = ev_date
                source = "Historial HnP"

        if to_stage in DONE_STAGES:
            if completed is None or ev_date < completed:
                completed = ev_date
                source = "Historial HnP"

    return started, completed, source


def load_timeline_cache():
    path = external_path("generated") / "task_timeline_cache.json"
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_timeline_cache(cache):
    path = external_path("generated")
    path.mkdir(exist_ok=True)
    (path / "task_timeline_cache.json").write_text(json.dumps(cache, indent=2, ensure_ascii=False), encoding="utf-8")


def get_shared_cache_dir():
    """Carpeta persistente entre versiones de la herramienta."""
    appdata = os.getenv("APPDATA")
    if appdata:
        base = Path(appdata) / "HCD2HNP"
    else:
        base = Path.home() / ".hcd2hnp"
    base.mkdir(parents=True, exist_ok=True)
    return base


def get_local_cache_path():
    out_dir = external_path("generated")
    out_dir.mkdir(exist_ok=True)
    return out_dir / "task_timeline_cache.json"


def get_shared_cache_path():
    return get_shared_cache_dir() / "task_timeline_cache.json"


def read_json_file_safe(path):
    try:
        if Path(path).exists():
            return json.loads(Path(path).read_text(encoding="utf-8"))
    except Exception:
        pass
    return {}


def parse_iso_datetime_or_date(value):
    if not value:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value

    text = str(value)
    for parser in [
        lambda x: datetime.fromisoformat(x.replace("Z", "+00:00")).date(),
        lambda x: date.fromisoformat(x[:10]),
    ]:
        try:
            return parser(text)
        except Exception:
            pass
    return None


def earliest_date_string(a, b):
    """Devuelve la fecha más temprana entre dos strings ISO/date-like."""
    da = parse_iso_datetime_or_date(a)
    db = parse_iso_datetime_or_date(b)

    if da and db:
        return min(da, db).isoformat()
    if da:
        return da.isoformat()
    if db:
        return db.isoformat()
    return a or b


def latest_date_string(a, b):
    da = parse_iso_datetime_or_date(a)
    db = parse_iso_datetime_or_date(b)

    if da and db:
        return max(da, db).isoformat()
    if da:
        return da.isoformat()
    if db:
        return db.isoformat()
    return a or b


def merge_timeline_records(old, new):
    merged = dict(old or {})
    new = dict(new or {})

    # Fechas:
    # first_started_at jamás debe moverse hacia adelante.
    # completed_at tampoco debe pisarse con "hoy" si ya existía una fecha anterior.
    for key in ["first_started_at", "completed_at"]:
        if key in new and new.get(key):
            if key in merged and merged.get(key):
                merged[key] = earliest_date_string(merged.get(key), new.get(key))
            else:
                merged[key] = new.get(key)

    # Última observación sí puede moverse hacia adelante.
    if new.get("last_seen_at"):
        merged["last_seen_at"] = latest_date_string(merged.get("last_seen_at"), new.get("last_seen_at"))

    for key, value in new.items():
        if key not in {"first_started_at", "completed_at", "last_seen_at"}:
            merged[key] = value

    return merged


def load_timeline_cache():
    """Carga cache local + cache compartida + caches de versiones cercanas.

    Por qué:
    si el usuario prueba v20, v21, v22 en carpetas distintas, cada una tenía su propio
    generated/task_timeline_cache.json. Esta función intenta recuperar esas fechas para
    no reasignar 'hoy' a tareas que ya habían sido vistas ayer.
    """
    cache = {}

    # 1) Cache compartida entre versiones.
    shared = read_json_file_safe(get_shared_cache_path())
    for wid, rec in shared.items():
        cache[str(wid)] = merge_timeline_records(cache.get(str(wid), {}), rec)

    # 2) Cache local de esta carpeta.
    local = read_json_file_safe(get_local_cache_path())
    for wid, rec in local.items():
        cache[str(wid)] = merge_timeline_records(cache.get(str(wid), {}), rec)

    # 3) Buscar caches en carpetas hermanas cercanas.
    try:
        script_dir = Path(__file__).resolve().parent
        candidates = []
        for parent in [script_dir.parent, Path.cwd().parent, Path.cwd()]:
            if parent.exists():
                candidates.extend(parent.glob("*/generated/task_timeline_cache.json"))
                candidates.extend(parent.glob("generated/task_timeline_cache.json"))

        for path in candidates:
            data = read_json_file_safe(path)
            for wid, rec in data.items():
                cache[str(wid)] = merge_timeline_records(cache.get(str(wid), {}), rec)
    except Exception:
        pass

    return cache


def save_timeline_cache(cache):
    local_path = get_local_cache_path()
    shared_path = get_shared_cache_path()

    local_path.write_text(json.dumps(cache, indent=2, ensure_ascii=False), encoding="utf-8")
    shared_path.write_text(json.dumps(cache, indent=2, ensure_ascii=False), encoding="utf-8")

    return local_path, shared_path


def update_timeline_cache(items):
    """Actualiza timeline sin pisar fechas históricas.

    Importante:
    - Si HacknPlan trae historial/campos reales, se usan.
    - Si no trae historial, se usa snapshot local.
    - first_started_at/completed_at no se mueven hacia adelante una vez guardados.
    """
    cache = load_timeline_cache()
    today_str = date.today().isoformat()
    now_str = datetime.now().isoformat(timespec="seconds")

    snapshot_dir = external_path("generated") / "snapshots"
    snapshot_dir.mkdir(parents=True, exist_ok=True)
    snapshot_path = snapshot_dir / f"snapshot_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"

    compact = []

    for item in items:
        wid = str(get_work_item_id(item))
        if not wid or wid == "None":
            continue

        stage = normalize_stage_name(item)
        stage_l = stage.lower()
        rec = cache.get(wid, {})

        hnp_started, hnp_completed, hnp_source = extract_dates_from_hnp_item(item)

        proposed = {
            "title": get_title(item),
            "last_stage": stage,
            "last_seen_at": today_str,
            "last_seen_datetime": now_str,
        }

        if hnp_started:
            proposed["first_started_at"] = hnp_started.isoformat()
            proposed["date_source"] = hnp_source

        if hnp_completed:
            proposed["completed_at"] = hnp_completed.isoformat()
            proposed["date_source"] = hnp_source

        # Snapshot local:
        # solo se asigna fecha "hoy" si realmente detectamos transición desde un estado anterior.
        # Si la tarea aparece por primera vez ya en Completed/In Progress, NO inventamos fecha
        # salvo que no haya ninguna fecha previa ni historial; en ese caso se marca como first_seen_current_status.
        previous_stage = str(rec.get("last_stage") or "").lower()

        if stage_l in ACTIVE_STAGES and not rec.get("first_started_at") and not hnp_started:
            if previous_stage and previous_stage not in ACTIVE_STAGES:
                proposed["first_started_at"] = today_str
                proposed["date_source"] = "Snapshot local"
            elif rec.get("first_seen_current_status"):
                # Ya estaba observada en este estado desde una ejecución previa.
                proposed["first_started_at"] = rec.get("first_seen_current_status")
                proposed["date_source"] = "Snapshot local"
            else:
                # Primera vez que la vemos ya en progreso/completada.
                # Guardamos observación, pero no afirmamos que empezó hoy.
                proposed["first_seen_current_status"] = today_str

        if stage_l in DONE_STAGES and not rec.get("completed_at") and not hnp_completed:
            if previous_stage and previous_stage not in globals().get("DONE_STAGES", {"completed", "complete", "done", "closed"}):
                proposed["completed_at"] = today_str
                proposed["date_source"] = "Snapshot local"
            elif rec.get("completed_first_seen"):
                proposed["completed_at"] = rec.get("completed_first_seen")
                proposed["date_source"] = "Snapshot local"
            else:
                proposed["completed_first_seen"] = today_str

        cache[wid] = merge_timeline_records(rec, proposed)

        compact.append({
            "id": wid,
            "title": get_title(item),
            "stage": stage,
            "board": get_board_name_from_item(item),
            "has_board_key": "board" in item,
            "generic_has_board": item.get("_genericHasBoard"),
            "source_endpoint": item.get("_sourceEndpoint"),
            "detected_board": item.get("_detectedBoardName"),
            "specific_board_endpoint_only": bool(item.get("_fromSpecificBoardEndpointOnly")),
            "is_backlog_item": is_backlog_item(item),
            "order": get_item_order(item),
            "first_started_at": cache[wid].get("first_started_at"),
            "completed_at": cache[wid].get("completed_at"),
            "first_seen_current_status": cache[wid].get("first_seen_current_status"),
            "completed_first_seen": cache[wid].get("completed_first_seen"),
        })

    local_path, shared_path = save_timeline_cache(cache)

    snapshot_payload = {
        "generated_at": now_str,
        "local_cache": str(local_path),
        "shared_cache": str(shared_path),
        "items": compact,
    }
    snapshot_path.write_text(json.dumps(snapshot_payload, indent=2, ensure_ascii=False), encoding="utf-8")

    return cache, snapshot_path



# ---------------------------------------------------------------------------
# v29 Gantt global helper overrides.
# Estos helpers se definen justo antes del bloque Gantt para evitar errores de
# nombres faltantes al generar el Excel template-first.
# ---------------------------------------------------------------------------

def safe_sheet_name(name):
    text = str(name or "Sin milestone").strip()
    text = re.sub(r'[\[\]\:\*\?\/\\]', "-", text)
    text = re.sub(r"\s+", " ", text).strip()
    if not text:
        text = "Sin milestone"
    return text[:31]


def get_work_item_id(item):
    for key in ["workItemId", "id", "itemId"]:
        value = item.get(key)
        if value is not None:
            return value
    return None


def get_title(item):
    return str(item.get("title") or item.get("name") or f"WorkItem {get_work_item_id(item)}").strip()


def get_assignee_name(item):
    assigned = item.get("assignedUsers") or []
    if assigned:
        first = assigned[0]
        if isinstance(first, dict):
            return str(first.get("name") or first.get("username") or "Sin responsable")
    user = item.get("user")
    if isinstance(user, dict):
        return str(user.get("name") or user.get("username") or "Sin responsable")
    return "Sin responsable"


def get_item_order(item):
    for key in ["order", "boardIndex", "index"]:
        value = item.get(key)
        if value is not None:
            try:
                return int(value)
            except Exception:
                pass
    return 999999


def normalize_stage_name(item):
    stage = item.get("stage")
    if isinstance(stage, dict):
        return str(stage.get("name") or "").strip()
    return str(item.get("stage") or item.get("stageName") or "").strip()


def stage_percent(stage):
    value = str(stage or "").strip().lower()
    done_stages = globals().get("DONE_STAGES", {"completed", "complete", "done", "closed"})
    active_stages = globals().get("ACTIVE_STAGES", {"in progress", "testing", "qa", "ready to qa", "working", "started"})
    if value in done_stages:
        return 100
    if value in {"testing", "qa", "ready to qa"}:
        return 80
    if value in active_stages:
        return 50
    return 0


def parse_any_date(value):
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value

    text = str(value).strip()
    if not text:
        return None

    try:
        return datetime.fromisoformat(text.replace("Z", "+00:00")).date()
    except Exception:
        pass

    for fmt in ["%Y-%m-%dT%H:%M:%S.%f", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d"]:
        try:
            return datetime.strptime(text[:26], fmt).date()
        except Exception:
            pass

    return None


def safe_copy_style_value(value):
    try:
        return copy(value)
    except Exception:
        return value


def is_merged_cell(cell):
    try:
        return MergedCell is not None and isinstance(cell, MergedCell)
    except Exception:
        return False


def set_cell_value_if_writable(ws, row, col, value):
    cell = ws.cell(row, col)
    if is_merged_cell(cell):
        return False
    cell.value = value
    return True


def is_backlog_board_name(name):
    text = str(name or "").strip().lower()
    return text in {"backlog", "back log", "sin sprint", "sin milestone", "no milestone"}


def get_board_name_from_item(item):
    board = item.get("board")
    if isinstance(board, dict):
        return str(board.get("name") or board.get("title") or "Sin milestone")

    for key in ["boardName", "_detectedBoardName", "milestoneName", "sprintName"]:
        value = item.get(key)
        if value:
            return str(value)

    return "Sin milestone"


def is_backlog_item(item):
    if item.get("_genericHasBoard") is False:
        return True

    if item.get("_fromSpecificBoardEndpointOnly"):
        try:
            return int(item.get("_detectedBoardId") or 0) == 0
        except Exception:
            return False

    board = item.get("board")
    if isinstance(board, dict):
        if is_backlog_board_name(board.get("name") or board.get("title")):
            return True
        try:
            if int(board.get("boardId") or board.get("id") or -1) == 0:
                return True
        except Exception:
            pass
        return False

    if "board" not in item or item.get("board") is None:
        return True

    board_name = get_board_name_from_item(item)
    if is_backlog_board_name(board_name):
        return True

    for key in ["boardId", "boardIndex", "_detectedBoardId", "milestoneId", "sprintId"]:
        value = item.get(key)
        if value is None:
            continue
        try:
            if int(value) == 0:
                return True
        except Exception:
            pass

    return False



def clone_template_rules_exact(source_ws, target_ws):
    """Copia reglas del template EXACTAS a una hoja generada.

    Importante:
    - No inventa colores.
    - No crea reglas propias.
    - No extiende fórmulas a rangos nuevos.
    - Copia las reglas/rangos tal como están en el template.
    """
    # Data validations exactas.
    try:
        for dv in list(source_ws.data_validations.dataValidation):
            target_ws.add_data_validation(safe_copy_style_value(dv))
    except Exception:
        pass

    # Conditional formatting exacto.
    try:
        for cf in list(source_ws.conditional_formatting):
            try:
                ranges = list(cf.sqref.ranges)
                rules = list(cf.rules)
            except Exception:
                continue

            for cell_range in ranges:
                for rule in rules:
                    try:
                        target_ws.conditional_formatting.add(str(cell_range), safe_copy_style_value(rule))
                    except Exception:
                        pass
    except Exception:
        pass


def find_gantt_template_sheet(wb):
    """Devuelve la primera hoja de sprint usable como modelo."""
    preferred_names = ["Sprint Template", "_SprintTemplate", "Sprint 1", "Template", "Gantt Template"]

    for name in preferred_names:
        if name in wb.sheetnames:
            return wb[name]

    for ws in wb.worksheets:
        title = str(ws.title or "")
        if title.lower() not in {"resumen", "_listas"} and not title.startswith("_"):
            return ws

    raise RuntimeError("No encontré una hoja modelo de sprint en TEMPLATE_Gantt.xlsx")


def reset_gantt_template_sheet(ws, first_data_row=2, template_row=2, last_col=11, timeline_col=14):
    """Limpia datos del template conservando estilos, reglas, anchos y comportamiento.

    v31:
    - no deja barras/colores de sprints anteriores;
    - fuerza todas las columnas del timeline al mismo ancho;
    - no modifica las reglas del template.
    """
    timeline_width = float(globals().get("GANTT_TIMELINE_COL_WIDTH", 4.0) or 4.0)

    # Limpiar tabla base A:M desde primera fila de datos hacia abajo.
    for row in range(first_data_row, ws.max_row + 1):
        for col in range(1, last_col + 1):
            cell = ws.cell(row, col)
            if not is_merged_cell(cell):
                cell.value = None

    # Limpiar columnas eliminadas: L y M, que antes podían ser Fuente fecha / Order / separadores.
    for row in range(1, ws.max_row + 1):
        for col in [12, 13]:
            cell = ws.cell(row, col)
            if not is_merged_cell(cell):
                cell.value = None

    # Limpiar timeline existente desde N en adelante.
    # Como ahora cada hoja viene de un template prístino, esto elimina solo ejemplos/barras del template.
    for col in range(timeline_col, max(ws.max_column, timeline_col + 370) + 1):
        ws.column_dimensions[get_column_letter(col)].width = timeline_width

    for row in range(1, ws.max_row + 1):
        for col in range(timeline_col, ws.max_column + 1):
            cell = ws.cell(row, col)
            if is_merged_cell(cell):
                continue
            cell.value = None
            # Dejar las celdas sin barra visual. El formato condicional/template se conserva aparte.
            cell.fill = PatternFill(fill_type=None)



def write_gantt_summary_from_template(ws0, items_count, included_count, skipped_backlog, sheet_count, snapshot_path, debug_path):
    """Escribe el resumen sobre el template si existe la hoja Resumen."""
    try:
        ws0["A1"] = "Gantt generado desde HacknPlan"
        ws0["A2"] = "Fechas reales por historial/snapshot. Backlog excluido. Planned sin inicio real no dibuja barra."

        rows = [
            ("Fecha de generación", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            ("Work items recibidos desde HacknPlan", items_count),
            ("Work items incluidos en Gantt", included_count),
            ("Work items excluidos por Backlog", skipped_backlog),
            ("Hojas de sprint/milestone", sheet_count),
            ("Snapshot/cache", str(snapshot_path)),
            ("Cache de timeline", "No usado en v24"),
            ("Debug workitems", str(debug_path)),
            ("Regla Completed", "Fin = closingDate; inicio = closingDate - loggedCost"),
            ("Regla activas", "Inicio = updateDate - loggedCost(horas a días); fin vacío / barra hasta hoy"),
        ]

        for r, (label, value) in enumerate(rows, start=4):
            ws0.cell(r, 1).value = label
            ws0.cell(r, 2).value = value

        # KPI blocks si el template los tiene ubicados como el generado antes.
        ws0["D4"] = "Incluidas"
        ws0["D5"] = included_count
        ws0["F4"] = "Backlog excluidas"
        ws0["F5"] = skipped_backlog
        ws0["H4"] = "Sprints"
        ws0["H5"] = sheet_count

        ws0.freeze_panes = "A4"
    except Exception:
        # Si el template cambia mucho, no rompemos la generación.
        pass



def get_item_stage_status(item):
    stage = item.get("stage")
    if isinstance(stage, dict):
        return str(stage.get("status") or "").strip().lower()
    return ""


def get_item_closing_date(item):
    candidates = [
        item.get("closingDate"),
        item.get("closedDate"),
        item.get("completionDate"),
        item.get("completedAt"),
        item.get("closedAt"),
    ]

    for value in candidates:
        parsed = parse_any_date(value)
        if parsed:
            return parsed

    return None


def get_item_update_date(item):
    for key in ["updateDate", "updatedAt", "lastUpdateDate", "modifiedDate"]:
        parsed = parse_any_date(item.get(key))
        if parsed:
            return parsed
    return None


def get_item_creation_date(item):
    for key in ["creationDate", "createdAt", "createdDate"]:
        parsed = parse_any_date(item.get(key))
        if parsed:
            return parsed
    return None


def get_item_logged_cost(item):
    for key in ["loggedCost", "storyTasksLoggedCost"]:
        value = item.get(key)
        if value is None:
            continue
        try:
            return float(value)
        except Exception:
            pass
    return 0.0


def cost_to_days(logged_cost):
    """Convierte loggedCost de HacknPlan a días de timeline.

    HacknPlan maneja loggedCost como horas.
    El Gantt trabaja en días.

    Regla:
    - 0 horas => 0 días de retroceso.
    - >0 y <= horas_por_día => misma fecha, duración visual de 1 día.
    - >horas_por_día => ceil(horas / horas_por_día) días de duración.

    Para restar desde closingDate/updateDate usamos duración - 1:
    - 3 horas con jornada 8h => duración 1 día => restar 0 días.
    - 8 horas => duración 1 día => restar 0 días.
    - 9 horas => duración 2 días => restar 1 día.
    """
    try:
        hours = float(logged_cost or 0)
    except Exception:
        hours = 0.0

    if hours <= 0:
        return 0

    try:
        hours_per_day = float(globals().get("GANTT_HOURS_PER_DAY", 8.0) or 8.0)
    except Exception:
        hours_per_day = 8.0

    if hours_per_day <= 0:
        hours_per_day = 8.0

    import math
    duration_days = max(1, int(math.ceil(hours / hours_per_day)))

    # Esto es delta para ir desde fecha de fin/ancla hacia fecha de inicio.
    return max(0, duration_days - 1)


def derive_hnp_dates_for_gantt(item):
    """Calcula fechas sin cache temporal.

    Reglas v24:
    - Planned / status pending: sin inicio, sin fin, sin barra.
    - Completed / status closed:
        end = closingDate si existe; si no, updateDate.
        start = end - duración_en_días(loggedCost_horas).
    - In Progress / Testing / cualquier stage.status == started:
        start = updateDate - duración_en_días(loggedCost_horas) si hay loggedCost;
                updateDate si loggedCost es 0.
        end = vacío; la barra llega hasta hoy.
    """
    stage_name = normalize_stage_name(item)
    stage_l = stage_name.lower()
    stage_status = get_item_stage_status(item)

    logged = get_item_logged_cost(item)
    delta_days = cost_to_days(logged)

    closing = get_item_closing_date(item)
    updated = get_item_update_date(item)
    created = get_item_creation_date(item)

    active_stages = globals().get("ACTIVE_STAGES", {"in progress", "testing", "qa", "ready to qa", "working", "started"})
    done_stages = globals().get("DONE_STAGES", {"completed", "complete", "done", "closed"})

    is_done = stage_l in done_stages or stage_status in {"closed", "completed", "done"}
    is_planned = stage_l in {"planned", "backlog", "to do", "todo"} or stage_status in {"planned", "pending", "open", "todo", "to do"}
    is_started = stage_l in active_stages or stage_status == "started"

    if is_done:
        end = closing or updated
        if not end:
            return None, None, "Sin fecha HnP"

        start = end - timedelta(days=delta_days) if delta_days > 0 else end
        return start, end, "HnP closingDate/loggedCost"

    if is_planned and not is_started:
        return None, None, "Sin iniciar"

    if is_started:
        # Para activas no hay closingDate. El mejor dato disponible es updateDate.
        # Si hubo loggedCost, lo usamos para estimar cuánto retroceder.
        anchor_date = updated or created
        if not anchor_date:
            return None, None, "Sin fecha HnP"

        start = anchor_date - timedelta(days=delta_days) if delta_days > 0 else anchor_date
        return start, None, "HnP updateDate/loggedCost"

    return None, None, "Sin iniciar"



def build_gantt_rows_for_board(tasks, cache=None):
    rows = []
    min_bar_date = None
    max_bar_date = None

    for idx, item in enumerate(tasks, start=1):
        wid = str(get_work_item_id(item))
        stage = normalize_stage_name(item) or "Unknown"

        started, completed, source = derive_hnp_dates_for_gantt(item)

        if completed:
            bar_start = started or completed
            bar_end = completed
        elif started:
            bar_start = started
            bar_end = date.today()
        else:
            bar_start = None
            bar_end = None

        duration = ""
        if bar_start and bar_end:
            if bar_end < bar_start:
                bar_end = bar_start
            duration = max(1, (bar_end - bar_start).days + 1)
            min_bar_date = bar_start if min_bar_date is None else min(min_bar_date, bar_start)
            max_bar_date = bar_end if max_bar_date is None else max(max_bar_date, bar_end)

        notes = ""
        stage_l = stage.lower()
        if not started and not completed:
            notes = "Sin iniciar / sin fecha HnP"
        elif source == "HnP updateDate/loggedCost":
            notes = "Inicio estimado desde updateDate"
        elif source == "HnP closingDate/loggedCost":
            notes = "Inicio estimado restando loggedCost(horas) convertido a días"

        rows.append({
            "idx": idx,
            "title": get_title(item),
            "assignee": get_assignee_name(item),
            "stage": stage,
            "started": started,
            "completed": completed,
            "duration": duration,
            "percent": stage_percent(stage),
            "source": source,
            "wid": wid,
            "order": get_item_order(item),
            "notes": notes,
            "bar_start": bar_start,
            "bar_end": bar_end,
            "item": item,
        })

    return rows, min_bar_date, max_bar_date


def write_gantt_board_template_first(ws, board_name, rows, min_bar_date, max_bar_date):
    """Escribe una hoja de sprint/milestone usando la fila modelo del template.

    v34 columnas visibles:
    A Nº
    B Tarea
    C Responsable
    D Estado
    E Inicio real
    F Fin real
    G Duración real
    H %
    I Notas
    J ID HnP
    K Link a HNP
    L-M libres/ocultables según template
    N+ timeline
    """
    first_data_row = 2
    template_row = 2
    last_col = 11
    timeline_col = 14
    timeline_header_row = 1

    ws.title = safe_sheet_name(board_name)

    # Headers explícitos para evitar que queden los anteriores del template.
    headers = [
        "Nº",
        "Tarea",
        "Responsable",
        "Estado",
        "Inicio real",
        "Fin real",
        "Duración real",
        "%",
        "Notas",
        "ID HnP",
        "Link a HNP",
    ]
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(1, col)
        cell.value = header
        if ws.cell(1, min(col, 10)).has_style:
            cell._style = safe_copy_style_value(ws.cell(1, min(col, 10))._style)
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")

    # Borrar headers viejos de Fuente fecha / Order si estaban en K/L/M.
    for col in [12, 13]:
        cell = ws.cell(1, col)
        if not is_merged_cell(cell):
            cell.value = None

    ws.column_dimensions["I"].width = max(ws.column_dimensions["I"].width or 12, 28)
    ws.column_dimensions["J"].width = max(ws.column_dimensions["J"].width or 10, 12)
    ws.column_dimensions["K"].width = max(ws.column_dimensions["K"].width or 12, 18)

    needed_last_row = first_data_row + max(len(rows), 1) - 1

    for row in range(first_data_row, needed_last_row + 1):
        copy_template_row(ws, template_row, row, last_col)

        # Limpiar columnas que antes podían contener Source/Order/Notas viejas.
        for col in [9, 10, 11, 12, 13]:
            cell = ws.cell(row, col)
            if not is_merged_cell(cell):
                cell.value = None

        # Copiar estilo base del timeline desde la fila modelo si hace falta.
        for col in range(timeline_col, max(ws.max_column, timeline_col) + 1):
            src = ws.cell(template_row, col)
            dst = ws.cell(row, col)
            if not is_merged_cell(src) and not is_merged_cell(dst) and src.has_style:
                dst._style = safe_copy_style_value(src._style)
                dst.number_format = src.number_format
                dst.alignment = safe_copy_style_value(src.alignment)
                dst.border = safe_copy_style_value(src.border)
                dst.font = safe_copy_style_value(src.font)

    # v34: no extendemos ni recreamos reglas del Gantt.
    # Las reglas/validaciones vienen copiadas exactas desde TEMPLATE_Gantt.xlsx.

    # Limpiar filas sobrantes en A:K y timeline.
    clear_values_keep_template_behavior(ws, needed_last_row + 1, ws.max_row, last_col)

    for offset, row in enumerate(rows):
        r = first_data_row + offset
        values = [
            row["idx"],
            row["title"],
            row["assignee"],
            row["stage"],
            row["started"],
            row["completed"],
            row["duration"],
            row["percent"] / 100,
            "",  # Notas queda editable/manual
            row["wid"],
            None,  # Link a HNP se escribe como hyperlink
        ]

        for col, value in enumerate(values, start=1):
            set_cell_value_if_writable(ws, r, col, value)

        for col in [5, 6]:
            ws.cell(r, col).number_format = "dd/mm/yyyy"
        ws.cell(r, 8).number_format = "0%"
        write_hnp_link_cell(ws, r, 11, row.get("item", {}))

        # Limpiar explícitamente columnas eliminadas.
        for col in [12, 13]:
            cell = ws.cell(r, col)
            if not is_merged_cell(cell):
                cell.value = None

    # Timeline.
    has_any_bar = any(r["bar_start"] and r["bar_end"] for r in rows)
    total_days = 0

    if has_any_bar:
        min_bar_date = min_bar_date or date.today()
        max_bar_date = max_bar_date or date.today()
        total_days = max(1, (max_bar_date - min_bar_date).days + 1)

        for d in range(total_days):
            current = min_bar_date + timedelta(days=d)
            c = ws.cell(timeline_header_row, timeline_col + d)
            c.value = current
            c.number_format = "dd/mm"
            c.alignment = Alignment(text_rotation=90, horizontal="center", vertical="bottom", wrap_text=True)
            ws.column_dimensions[get_column_letter(timeline_col + d)].width = float(globals().get("GANTT_TIMELINE_COL_WIDTH", 4.0) or 4.0)

        # Todas las columnas del timeline deben tener exactamente el mismo ancho.
        fixed_timeline_width = float(globals().get("GANTT_TIMELINE_COL_WIDTH", 4.0) or 4.0)
        for d in range(total_days):
            ws.column_dimensions[get_column_letter(timeline_col + d)].width = fixed_timeline_width

        for offset, row in enumerate(rows):
            r = first_data_row + offset
            stage_for_bar = str(row.get("stage") or "").strip().lower()
            if stage_for_bar in {"completed", "complete", "done"}:
                fill_color = "A7F3D0"
            elif stage_for_bar in {"in progress", "testing", "qa", "ready to qa"}:
                fill_color = "BFDBFE"
            else:
                fill_color = None

            for d in range(total_days):
                current = min_bar_date + timedelta(days=d)
                cell = ws.cell(r, timeline_col + d)
                if fill_color and row["bar_start"] and row["bar_end"] and row["bar_start"] <= current <= row["bar_end"]:
                    cell.fill = PatternFill("solid", fgColor=fill_color)

    # v34: no extendemos reglas del timeline desde Python.
    # Si querés reglas de timeline, deben estar preparadas en el template.

    fit_template_rows_to_content(ws, first_data_row, needed_last_row, last_col)

    ws.freeze_panes = f"{get_column_letter(timeline_col)}{first_data_row}"
    ws.auto_filter.ref = f"A1:K{needed_last_row}" if rows else "A1:K1"

    return has_any_bar, total_days


def generate_gantt_xlsx(items, board_infos):
    """
    v22:
    - Usa TEMPLATE_Gantt.xlsx.
    - Genera una hoja por sprint/board.
    - Respeta la hoja modelo, dropdowns, formato condicional y colores del template.
    - Excluye Backlog siempre.
    """
    if load_workbook is None:
        raise RuntimeError("Falta openpyxl. Instalá dependencias con: py -m pip install -r requirements.txt")

    cache = {}

    out_dir = external_path("generated")
    out_dir.mkdir(exist_ok=True)

    snapshot_path = "No usado en v24: fechas calculadas desde atributos HnP"
    debug_path = out_dir / "debug_hnp_workitems_for_gantt.json"
    debug_path.write_text(json.dumps(items, indent=2, ensure_ascii=False), encoding="utf-8")

    template_path = resource_path("templates", "TEMPLATE_Gantt.xlsx")
    if not template_path.exists():
        raise RuntimeError(f"No encontré template de Gantt: {template_path}")

    wb = load_workbook(template_path)
    model_ws = find_gantt_template_sheet(wb)

    # Agrupar planificadas por board/sprint.
    grouped = {}
    skipped_backlog = 0
    included_items = []

    for item in items:
        if is_backlog_item(item):
            skipped_backlog += 1
            continue

        board_name = get_board_name_from_item(item)
        grouped.setdefault(board_name, []).append(item)
        included_items.append(item)

    ordered_names = []
    for b in board_infos:
        name = b.get("name") or "Sin milestone"
        if is_backlog_board_name(name):
            continue
        if name in grouped and name not in ordered_names:
            ordered_names.append(name)

    for name in sorted(grouped.keys()):
        if name not in ordered_names:
            ordered_names.append(name)

    # v43: si no hay tareas planificadas, no generar archivo Gantt.
    if not included_items or not ordered_names:
        raise RuntimeError(
            "No hay tareas planificadas fuera del Backlog para generar el Gantt. "
            "No se creó ningún archivo Excel."
        )

    # Resumen template-first.
    if "Resumen" in wb.sheetnames:
        write_gantt_summary_from_template(
            wb["Resumen"],
            len(items),
            len(included_items),
            skipped_backlog,
            len(ordered_names),
            snapshot_path,
            debug_path
        )

    # Si no hay boards, dejamos una copia del template vacía.
    if not ordered_names:
        ws = model_ws
        reset_gantt_template_sheet(ws)
        ws.title = "Sin tareas"
    else:
        # Muy importante:
        # NO reutilizar la hoja modelo como Sprint 1, porque si después copiamos de ella,
        # Sprint 2 hereda colores/barras/celdas sucias del Sprint 1.
        # En v32 además renombramos la hoja modelo ANTES de copiar, para que una hoja real
        # pueda llamarse "Sprint 1" sin que openpyxl la convierta en "Sprint 12".
        try:
            model_ws.title = "_SprintTemplate"
        except Exception:
            pass

        generated_sheets = []

        for board_name in ordered_names:
            tasks = sorted(grouped[board_name], key=lambda it: (get_item_order(it), get_title(it)))
            rows, min_bar_date, max_bar_date = build_gantt_rows_for_board(tasks, cache)

            ws = wb.copy_worksheet(model_ws)
            ws.title = safe_sheet_name(board_name)

            # v33: copiar reglas exactas del template prístino.
            # No agregamos colores propios ni extendemos reglas inventadas.
            clone_template_rules_exact(model_ws, ws)

            reset_gantt_template_sheet(ws)
            write_gantt_board_template_first(ws, board_name, rows, min_bar_date, max_bar_date)
            generated_sheets.append(ws.title)

        # La hoja modelo queda como plantilla técnica y no debería verse en el archivo final.
        # Si se puede, se elimina; si el workbook no lo permite, se oculta.
        try:
            wb.remove(model_ws)
        except Exception:
            try:
                model_ws.sheet_state = "hidden"
                model_ws.title = "_SprintTemplate"
            except Exception:
                pass

    # Actualizar _Listas del template si existe.
    list_ws = wb["_Listas"] if "_Listas" in wb.sheetnames else wb.create_sheet("_Listas")
    list_ws.sheet_state = "hidden"

    # Limpieza suave.
    for row in range(1, max(list_ws.max_row, 200) + 1):
        for col in range(1, 3):
            list_ws.cell(row, col).value = None

    statuses = ["Planned", "In Progress", "Testing", "Completed", "Blocked", "Cancelled"]
    owners = sorted({get_assignee_name(item) for item in included_items if get_assignee_name(item)})
    if "Sin responsable" not in owners:
        owners.insert(0, "Sin responsable")

    for i, value in enumerate(statuses, start=1):
        list_ws.cell(i, 1).value = value
    for i, value in enumerate(owners, start=1):
        list_ws.cell(i, 2).value = value

    # v32: no agregamos validaciones ni reglas propias al Gantt.
    # El comportamiento de desplegables/colores debe venir exclusivamente del template.

    out_path = out_dir / f"gantt_hacknplan_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    wb.save(out_path)
    return out_path, snapshot_path, debug_path, len(included_items), skipped_backlog, len(ordered_names)



def apply_gantt_dropdown_and_timeline_colors(ws, start_row, end_row, timeline_col=None, total_days=0):
    """Colores para desplegables y barra Gantt.
    - D Estado: reglas por opción.
    - I Fuente: reglas por opción.
    - Timeline: reglas por fila para que cambie al editar Estado.
    """
    if end_row < start_row:
        return

    apply_rules_to_dropdown_columns(ws, start_row, end_row, {
        "D": STATUS_COLORS_EXCEL,
        "I": SOURCE_COLORS_EXCEL,
    })

    if FormulaRule is None or not timeline_col or total_days <= 0:
        return

    first_t_col = get_column_letter(timeline_col)
    last_t_col = get_column_letter(timeline_col + total_days - 1)

    for row in range(start_row, end_row + 1):
        row_range = f"{first_t_col}{row}:{last_t_col}{row}"

        completed_formula = (
            f'AND({first_t_col}$4>=$E{row},'
            f'{first_t_col}$4<=IF($F{row}="",TODAY(),$F{row}),'
            f'OR(LOWER($D{row})="completed",LOWER($D{row})="complete",LOWER($D{row})="done"))'
        )
        active_formula = (
            f'AND({first_t_col}$4>=$E{row},'
            f'{first_t_col}$4<=IF($F{row}="",TODAY(),$F{row}),'
            f'OR(LOWER($D{row})="in progress",LOWER($D{row})="testing",LOWER($D{row})="qa",LOWER($D{row})="ready to qa"))'
        )

        ws.conditional_formatting.add(
            row_range,
            FormulaRule(formula=[completed_formula], fill=PatternFill("solid", fgColor="A7F3D0"))
        )
        ws.conditional_formatting.add(
            row_range,
            FormulaRule(formula=[active_formula], fill=PatternFill("solid", fgColor="BFDBFE"))
        )




def is_backlog_board_name(name):
    text = str(name or "").strip().lower()
    return text in {"backlog", "back log", "sin sprint", "sin milestone", "no milestone"}


def get_board_name_from_item(item):
    board = item.get("board")
    if isinstance(board, dict):
        return str(board.get("name") or board.get("title") or "Sin milestone")

    for key in ["boardName", "_detectedBoardName", "milestoneName", "sprintName"]:
        value = item.get(key)
        if value:
            return str(value)

    return "Sin milestone"


def is_backlog_item(item):
    """
    Regla estable:
    - Si el endpoint genérico marcó que NO tenía board, se considera Backlog.
    - Si el item trae board válido, no es Backlog salvo que el nombre/id sea Backlog.
    - Si no hay board ni evidencia de sprint, se considera Backlog.
    """
    if item.get("_genericHasBoard") is False:
        return True

    if item.get("_fromSpecificBoardEndpointOnly"):
        try:
            return int(item.get("_detectedBoardId") or 0) == 0
        except Exception:
            return False

    board = item.get("board")
    if isinstance(board, dict):
        if is_backlog_board_name(board.get("name") or board.get("title")):
            return True
        try:
            if int(board.get("boardId") or board.get("id") or -1) == 0:
                return True
        except Exception:
            pass
        return False

    if "board" not in item or item.get("board") is None:
        return True

    board_name = get_board_name_from_item(item)
    if is_backlog_board_name(board_name):
        return True

    for key in ["boardId", "boardIndex", "_detectedBoardId", "milestoneId", "sprintId"]:
        value = item.get(key)
        if value is None:
            continue
        try:
            if int(value) == 0:
                return True
        except Exception:
            pass

    milestone = item.get("milestone")
    if isinstance(milestone, dict):
        if is_backlog_board_name(milestone.get("name") or milestone.get("title")):
            return True
        try:
            if int(milestone.get("milestoneId") or milestone.get("id") or -1) == 0:
                return True
        except Exception:
            pass

    return False



def get_hnp_project_id(item):
    value = item.get("projectId")
    try:
        return int(value)
    except Exception:
        return value


def get_hnp_work_item_url(item):
    """Genera link clickeable a HacknPlan.

    HacknPlan no siempre expone una URL en el payload, así que usamos una URL de app
    con projectId y workItemId. Si el formato público cambia, queda centralizado acá.
    """
    project_id = get_hnp_project_id(item)
    wid = get_work_item_id(item)

    if not project_id or not wid:
        return ""

    # Formato práctico para abrir el proyecto y dejar el work item identificado.
    return f"https://app.hacknplan.com/p/{project_id}/kanban?workItemId={wid}"


def write_hnp_link_cell(ws, row, col, item):
    url = get_hnp_work_item_url(item)
    cell = ws.cell(row, col)

    if not url:
        cell.value = ""
        return

    cell.value = "Abrir en HNP"
    cell.hyperlink = url
    cell.style = "Hyperlink"


def get_tag_names(item):
    tags = item.get("tags") or []
    names = []

    for tag in tags:
        if isinstance(tag, dict):
            name = tag.get("name") or tag.get("title") or tag.get("tag")
        else:
            name = tag

        if name:
            names.append(str(name).strip())

    return [n for n in names if n]


def has_tag(item, tag_name):
    target = str(tag_name).strip().lower()
    return any(str(name).strip().lower() == target for name in get_tag_names(item))


def get_description(item):
    return str(item.get("description") or "")


def get_design_element_name(item):
    design = item.get("designElement")
    if isinstance(design, dict):
        return str(design.get("name") or "Technical")
    return str(item.get("designElementName") or item.get("designElement") or "Technical")


def get_category_name(item):
    category = item.get("category")
    if isinstance(category, dict):
        return str(category.get("name") or "")
    return str(item.get("categoryName") or item.get("category") or "")


def get_importance_name(item):
    importance = item.get("importanceLevel")
    if isinstance(importance, dict):
        return str(importance.get("name") or "Normal")
    return str(item.get("importance") or item.get("importanceName") or "Normal")


def strip_htmlish(text):
    text = str(text or "")
    text = text.replace("<br>", "\n").replace("<br/>", "\n").replace("<br />", "\n")
    text = re.sub(r"</p\s*>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"<li\s*>", "\n- ", text, flags=re.IGNORECASE)
    text = re.sub(r"</li\s*>", "", text, flags=re.IGNORECASE)
    text = re.sub(r"<[^>]+>", " ", text)
    text = text.replace("&nbsp;", " ")
    text = text.replace("&amp;", "&")
    return text.strip()


def normalize_list_text(text):
    """Convierte listados markdown / HTML-ish a bullets con saltos de línea reales."""
    text = strip_htmlish(text)
    text = text.replace("\r\n", "\n").replace("\r", "\n")

    # Si los bullets quedaron pegados en una línea, los separamos.
    text = re.sub(r"\s+-\s+", "\n- ", text)
    text = re.sub(r"\s+•\s+", "\n• ", text)
    text = re.sub(r"\s+\*\s+", "\n* ", text)

    lines = []
    for raw in text.split("\n"):
        line = raw.strip()
        if not line:
            continue

        # Normalizar bullets markdown.
        if re.match(r"^[-*]\s+", line):
            line = "• " + re.sub(r"^[-*]\s+", "", line).strip()
        elif re.match(r"^\d+[\.\)]\s+", line):
            line = "• " + re.sub(r"^\d+[\.\)]\s+", "", line).strip()
        elif line.startswith("•"):
            line = "• " + line.lstrip("•").strip()

        # Si una línea contiene varios bullets compactados, partirlos.
        split_bullets = re.split(r"\s+•\s+", line)
        if len(split_bullets) > 1:
            first = split_bullets[0].strip()
            if first:
                lines.append(first)
            for part in split_bullets[1:]:
                part = part.strip()
                if part:
                    lines.append("• " + part)
        else:
            lines.append(line)

    return "\n".join(lines).strip()


def extract_acceptance_text(description):
    text = str(description or "")
    marker = "## Criterios de aceptación"
    if marker in text:
        part = text.split(marker, 1)[1]
        part = part.split("##", 1)[0]
        return normalize_list_text(part)
    return ""


def first_paragraph(description):
    text = str(description or "").strip()
    if "## Criterios de aceptación" in text:
        text = text.split("## Criterios de aceptación", 1)[0]
    return normalize_list_text(text)


def normalize_text_slug(value):
    text = str(value or "").lower()
    text = text.replace("á","a").replace("é","e").replace("í","i").replace("ó","o").replace("ú","u").replace("ñ","n")
    text = re.sub(r"[^a-z0-9]+", "_", text).strip("_")
    return text or "asset"


def map_asset_category(item):
    blob = (get_title(item) + " " + get_description(item) + " " + get_category_name(item)).lower()

    if "anim" in blob:
        return "Animation"
    if "ui" in blob or "interfaz" in blob or "hud" in blob or "menu" in blob or "menú" in blob:
        return "UI"
    if "vfx" in blob or "efecto" in blob or "particula" in blob or "partícula" in blob:
        return "VFX"
    if "texture" in blob or "textura" in blob or "sprite" in blob:
        return "Texture"
    return "3D Model"


def map_asset_priority(item):
    value = get_importance_name(item).lower()
    if value in ["urgent", "critical", "high"]:
        return "Must Have"
    if value in ["medium", "normal"]:
        return "Should Have"
    return "Could Have"


def map_asset_state(item):
    stage = normalize_stage_name(item).lower()
    if stage in DONE_STAGES or "complete" in stage or "done" in stage:
        return "Done"
    if "progress" in stage or "testing" in stage or "qa" in stage:
        return "In Progress"
    return "TO DO"


def map_mechanic_priority(item):
    value = get_importance_name(item).lower()
    if value in ["urgent", "critical"]:
        return "Critic"
    if value == "high":
        return "High"
    if value in ["medium", "normal"]:
        return "Medium"
    return "Low"


def map_mechanic_state(item):
    stage = normalize_stage_name(item).lower()
    if stage in DONE_STAGES or "complete" in stage or "done" in stage:
        return "Done"
    if "testing" in stage or "qa" in stage:
        return "QA"
    if "progress" in stage:
        return "In Progress"
    return "TODO"


def infer_audio_type(item):
    blob = (get_title(item) + " " + get_description(item)).lower()
    if any(w in blob for w in ["música", "musica", "music", "theme", "loop musical"]):
        return "MUS"
    if any(w in blob for w in ["ambiente", "ambient", "ambience", "viento", "lluvia"]):
        return "AMB"
    if any(w in blob for w in ["voz", "voice", "diálogo", "dialogo", "locución"]):
        return "VO"
    if any(w in blob for w in ["stinger", "victoria", "derrota", "resultado", "win", "lose"]):
        return "STING"
    return "SFX"


def map_audio_priority(item):
    value = get_importance_name(item).lower()
    if value in ["urgent", "critical", "high"]:
        return "highest"
    if value in ["medium", "normal"]:
        return "medium"
    return "low"


def map_audio_status(item):
    stage = normalize_stage_name(item).lower()
    if stage in DONE_STAGES or "complete" in stage or "done" in stage:
        return "Done"
    if "testing" in stage or "qa" in stage:
        return "Ready to QA"
    if "progress" in stage:
        return "Working"
    return "To do"


def map_audio_refinement(item):
    return "Placeholder"


def infer_audio_channels(audio_type):
    if audio_type in ["MUS", "AMB", "STING"]:
        return "stereo"
    return "mono"


def infer_audio_2d3d(item):
    blob = (get_title(item) + " " + get_description(item)).lower()
    if any(w in blob for w in ["3d", "posicional", "espacial", "spatial", "source", "world"]):
        return "3D"
    return "2D"


def infer_audio_source(item):
    return "Listener"


def is_merged_cell(cell):
    return MergedCell is not None and isinstance(cell, MergedCell)


def set_cell_value_if_writable(ws, row, col, value):
    cell = ws.cell(row, col)
    if is_merged_cell(cell):
        return False
    cell.value = value
    return True


def clean_template_sheet(ws, first_data_row, last_col):
    """Limpia valores manteniendo estilos/validaciones del template.
    Evita escribir sobre MergedCell, porque openpyxl las marca como read-only.
    """
    max_row = ws.max_row
    for row in range(first_data_row, max_row + 1):
        for col in range(1, last_col + 1):
            set_cell_value_if_writable(ws, row, col, None)


def ensure_row_styles(ws, template_row, target_row, last_col):
    from copy import copy
    if target_row == template_row:
        return
    for col in range(1, last_col + 1):
        src = ws.cell(template_row, col)
        dst = ws.cell(target_row, col)

        if is_merged_cell(dst):
            continue

        # Si la celda fuente está combinada, no copiamos estilo desde esa celda virtual.
        if is_merged_cell(src):
            continue

        if src.has_style:
            dst._style = copy(src._style)
        if src.number_format:
            dst.number_format = src.number_format
        if src.alignment:
            dst.alignment = safe_copy_style_value(src.alignment)
        if src.fill:
            dst.fill = safe_copy_style_value(src.fill)
        if src.font:
            dst.font = safe_copy_style_value(src.font)
        if src.border:
            dst.border = safe_copy_style_value(src.border)


def write_template_rows(ws, rows, first_data_row, last_col, template_row=2):
    clean_template_sheet(ws, first_data_row, last_col)
    for offset, values in enumerate(rows):
        row_index = first_data_row + offset
        ensure_row_styles(ws, template_row, row_index, last_col)
        for col, value in enumerate(values, start=1):
            set_cell_value_if_writable(ws, row_index, col, value)


def autosize_soft(ws, max_col, min_row=1, max_width=42):
    for col in range(1, max_col + 1):
        letter = get_column_letter(col)
        max_len = 8
        for row in range(min_row, min(ws.max_row, 200) + 1):
            value = ws.cell(row, col).value
            if value is not None:
                max_len = max(max_len, min(len(str(value)), max_width))
        ws.column_dimensions[letter].width = min(max(max_len + 2, 10), max_width)



# v17: colores pastel estables y diferenciados por opción.
STATUS_COLORS_EXCEL = {
    "TO DO": "E5E7EB",
    "To do": "E5E7EB",
    "Planned": "E5E7EB",
    "TODO": "E5E7EB",
    "In Progress": "BFDBFE",
    "Working": "93C5FD",
    "Testing": "DDD6FE",
    "QA": "C4B5FD",
    "Ready to QA": "C4B5FD",
    "Done": "A7F3D0",
    "Completed": "86EFAC",
    "Blocked": "FECACA",
    "Cancelled": "D1D5DB",
}

PRIORITY_COLORS_EXCEL = {
    "Critic": "FCA5A5",
    "Critical": "FCA5A5",
    "Urgent": "FCA5A5",
    "Highest": "FDBA74",
    "highest": "FDBA74",
    "High": "FED7AA",
    "Must Have": "FECACA",
    "Should Have": "FEF08A",
    "Could Have": "BBF7D0",
    "Medium": "FEF3C7",
    "medium": "FEF3C7",
    "Normal": "FEF3C7",
    "Low": "DCFCE7",
    "low": "DCFCE7",
}

ASSET_CATEGORY_COLORS_EXCEL = {
    "UI": "BFDBFE",
    "VFX": "DDD6FE",
    "Animation": "FBCFE8",
    "Texture": "BBF7D0",
    "3D Model": "FEF3C7",
    "2D Art": "BAE6FD",
}

AUDIO_TYPE_COLORS_EXCEL = {
    "SFX": "BFDBFE",
    "MUS": "BBF7D0",
    "AMB": "BAE6FD",
    "VO": "FBCFE8",
    "STING": "FEF3C7",
}

AUDIO_2D3D_COLORS_EXCEL = {
    "2D": "BFDBFE",
    "3D": "DDD6FE",
}

REFINEMENT_COLORS_EXCEL = {
    "Placeholder": "FEF3C7",
    "Draft": "E5E7EB",
    "WIP": "BFDBFE",
    "Final": "BBF7D0",
}

SOURCE_COLORS_EXCEL = {
    "Historial HnP": "BFDBFE",
    "Campo HnP": "BAE6FD",
    "Snapshot local": "BBF7D0",
    "Sin iniciar": "E5E7EB",
}

def set_static_cell_color(cell, mapping):
    value = str(cell.value or "").strip()
    color = mapping.get(value)
    if color:
        cell.fill = PatternFill("solid", fgColor=color)


def apply_static_colors(ws, start_row, end_row, column_mappings):
    if end_row < start_row:
        return

    for row in range(start_row, end_row + 1):
        for col_letter, mapping in column_mappings.items():
            set_static_cell_color(ws[f"{col_letter}{row}"], mapping)


def apply_conditional_text_colors(ws, start_row, end_row, column_mappings):
    """Reglas de color por opción de desplegable.
    v18: usa CellIsRule por opción. Es más compatible que fórmulas personalizadas.
    """
    if CellIsRule is None or end_row < start_row:
        return

    for col_letter, mapping in column_mappings.items():
        cell_range = f"{col_letter}{start_row}:{col_letter}{end_row}"
        for text, color in mapping.items():
            fill = PatternFill("solid", fgColor=color)
            ws.conditional_formatting.add(
                cell_range,
                CellIsRule(operator="equal", formula=[f'"{str(text)}"'], fill=fill)
            )



def clear_blank_cells_in_used_rows(ws, start_row, end_row, max_col):
    white_fill = PatternFill(fill_type=None)

    if end_row < start_row:
        return

    for row in range(start_row, end_row + 1):
        for col in range(1, max_col + 1):
            cell = ws.cell(row, col)
            if is_merged_cell(cell):
                continue
            if cell.value is None or str(cell.value).strip() == "":
                cell.fill = white_fill


def clear_unused_template_area(ws, start_row, end_row, max_col, keep_borders=True):
    """Deja celdas sin uso en blanco, sin arrastrar fondos del template."""
    if end_row < start_row:
        return

    white_fill = PatternFill(fill_type=None)

    for row in range(start_row, end_row + 1):
        for col in range(1, max_col + 1):
            cell = ws.cell(row, col)
            if is_merged_cell(cell):
                continue

            cell.value = None
            cell.fill = white_fill
            cell.alignment = Alignment(wrap_text=True, vertical="top")



def safe_copy_style_value(value):
    """Copia objetos de estilo de openpyxl de forma segura."""
    try:
        return copy(value)
    except Exception:
        return value

def set_template_dimensions(ws, widths, header_rows=(1,), data_start_row=2):
    """Define anchos, wrap y alturas base sin romper templates."""
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    for row in header_rows:
        ws.row_dimensions[row].height = 48
        for col in range(1, len(widths) + 1):
            cell = ws.cell(row, col)
            if not is_merged_cell(cell):
                cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")

    max_row = min(ws.max_row, data_start_row + 300)
    for row in range(data_start_row, max_row + 1):
        ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, 28)
        for col in range(1, len(widths) + 1):
            cell = ws.cell(row, col)
            if not is_merged_cell(cell):
                cell.alignment = Alignment(wrap_text=True, vertical="top")


def estimate_cell_line_count(text, width):
    if text is None:
        return 1

    text = str(text)
    if not text:
        return 1

    width = max(8, int(width or 12))
    total = 0

    for physical_line in text.splitlines() or [text]:
        line = physical_line.strip()
        if not line:
            total += 1
            continue
        # Las líneas con bullet tienden a ocupar más por indentación.
        effective_width = max(8, width - (3 if line.startswith("•") else 0))
        total += max(1, int((len(line) + effective_width - 1) / effective_width))

    return max(1, total)



def apply_rules_to_dropdown_columns(ws, start_row, end_row, column_mappings):
    """Aplica color inicial + reglas para cambios manuales.
    Se usa en todos los listados, no solo en audio.
    """
    if end_row < start_row:
        return

    apply_static_colors(ws, start_row, end_row, column_mappings)
    # Agregar reglas para más filas de las usadas, así si el usuario agrega filas manuales también colorea.
    apply_conditional_text_colors(ws, start_row, max(end_row + 100, start_row + 100), column_mappings)


def final_content_fit(ws, widths, header_rows=(1,), data_start_row=2):
    """Ajusta ancho, wrap y altura según contenido.
    Openpyxl no tiene autofit real de Excel, por eso calculamos una altura aproximada.
    """
    set_template_dimensions(ws, widths, header_rows, data_start_row)

    # Cabeceras más altas y legibles.
    for row in header_rows:
        ws.row_dimensions[row].height = 48
        for col in range(1, len(widths) + 1):
            cell = ws.cell(row, col)
            if not is_merged_cell(cell):
                cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")

    for row in range(data_start_row, min(ws.max_row, data_start_row + 300) + 1):
        max_lines = 1

        for col, width in enumerate(widths, start=1):
            cell = ws.cell(row, col)
            if is_merged_cell(cell):
                continue

            cell.alignment = Alignment(wrap_text=True, vertical="top")
            max_lines = max(max_lines, estimate_cell_line_count(cell.value, width))

        # 15 px aprox por línea + margen. Cap para que no se vuelva absurdo.
        ws.row_dimensions[row].height = min(180, max(28, 16 + max_lines * 15))




def safe_copy_style_value(value):
    """Copia objetos de estilo de openpyxl de forma segura."""
    try:
        return copy(value)
    except Exception:
        return value

def set_template_dimensions(ws, widths, header_rows=(1,), data_start_row=2):
    """Compatibilidad: algunas versiones previas llamaban a esta función."""
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    for row in header_rows:
        ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, 42)
        for col in range(1, len(widths) + 1):
            cell = ws.cell(row, col)
            if not is_merged_cell(cell):
                cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def copy_template_row(ws, template_row, target_row, last_col):
    """Copia la fila modelo del template sin inventar estilos nuevos."""
    if target_row == template_row:
        return

    ws.row_dimensions[target_row].height = ws.row_dimensions[template_row].height

    for col in range(1, last_col + 1):
        src = ws.cell(template_row, col)
        dst = ws.cell(target_row, col)

        if is_merged_cell(dst):
            continue

        if not is_merged_cell(src) and src.has_style:
            dst._style = copy(src._style)
        if not is_merged_cell(src):
            dst.number_format = src.number_format
            dst.alignment = safe_copy_style_value(src.alignment)
            dst.fill = safe_copy_style_value(src.fill)
            dst.font = safe_copy_style_value(src.font)
            dst.border = safe_copy_style_value(src.border)
            dst.protection = safe_copy_style_value(src.protection)

        # No copiar valor/fórmula de la fila modelo: solo comportamiento visual.
        dst.value = None


def cell_in_range(row, col, cell_range):
    try:
        min_col, min_row, max_col, max_row = range_boundaries(str(cell_range))
        return min_row <= row <= max_row and min_col <= col <= max_col
    except Exception:
        return False


def extend_data_validations_from_template_row(ws, template_row, first_row, last_row, last_col):
    """Extiende dropdowns existentes en la fila modelo al rango generado."""
    if last_row < first_row:
        return

    for dv in list(ws.data_validations.dataValidation):
        cols_to_extend = []
        for cell_range in list(dv.ranges.ranges):
            for col in range(1, last_col + 1):
                if cell_in_range(template_row, col, cell_range):
                    cols_to_extend.append(col)

        for col in sorted(set(cols_to_extend)):
            letter = get_column_letter(col)
            dv.add(f"{letter}{first_row}:{letter}{last_row}")


def extend_conditional_formats_from_template_row(ws, template_row, first_row, last_row, last_col):
    """Extiende reglas de color/formato condicional del template.
    Esto intenta respetar las reglas que vos configuraste en el xlsx.
    """
    if last_row < first_row:
        return

    try:
        cf_entries = list(ws.conditional_formatting)
    except Exception:
        return

    for cf in cf_entries:
        try:
            ranges = list(cf.sqref.ranges)
            rules = list(cf.rules)
        except Exception:
            continue

        for cell_range in ranges:
            try:
                min_col, min_row, max_col, max_row = range_boundaries(str(cell_range))
            except Exception:
                continue

            # Si la regla toca la fila modelo, la extendemos en las mismas columnas.
            if not (min_row <= template_row <= max_row):
                continue

            new_min_col = max(1, min_col)
            new_max_col = min(last_col, max_col)
            if new_min_col > new_max_col:
                continue

            new_range = (
                f"{get_column_letter(new_min_col)}{first_row}:"
                f"{get_column_letter(new_max_col)}{last_row}"
            )

            for rule in rules:
                try:
                    ws.conditional_formatting.add(new_range, safe_copy_style_value(rule))
                except Exception:
                    # Algunas reglas no son copiables en openpyxl; si falla, dejamos la original del template.
                    pass


def estimate_row_height_from_content(ws, row, last_col, min_height=24, max_height=180):
    max_lines = 1

    for col in range(1, last_col + 1):
        cell = ws.cell(row, col)
        if is_merged_cell(cell):
            continue

        value = cell.value
        if value is None:
            continue

        width = ws.column_dimensions[get_column_letter(col)].width or 12
        text = str(value)
        lines = 0

        for physical_line in text.splitlines() or [text]:
            length = len(physical_line.strip())
            if length == 0:
                lines += 1
            else:
                lines += max(1, int((length + max(width, 8) - 1) / max(width, 8)))

        max_lines = max(max_lines, lines)

    return min(max_height, max(min_height, 16 + max_lines * 15))


def fit_template_rows_to_content(ws, first_row, last_row, last_col):
    if last_row < first_row:
        return

    for row in range(first_row, last_row + 1):
        for col in range(1, last_col + 1):
            cell = ws.cell(row, col)
            if not is_merged_cell(cell):
                cell.alignment = Alignment(
                    wrap_text=True,
                    vertical=(cell.alignment.vertical or "top"),
                    horizontal=cell.alignment.horizontal
                )

        ws.row_dimensions[row].height = estimate_row_height_from_content(ws, row, last_col)


def clear_values_keep_template_behavior(ws, first_row, last_row, last_col):
    """Borra solo valores, conservando estilos, validaciones y CF del template."""
    if last_row < first_row:
        return

    for row in range(first_row, last_row + 1):
        for col in range(1, last_col + 1):
            cell = ws.cell(row, col)
            if not is_merged_cell(cell):
                cell.value = None



def add_extra_hnp_link_column(ws, header_row, first_data_row, template_row, source_items, link_col, header_text="Link a HNP"):
    """Agrega una columna extra sin romper demasiado el template."""
    # Copiar estilo de la columna anterior para header y filas.
    prev_col = max(1, link_col - 1)

    header_cell = ws.cell(header_row, link_col)
    prev_header = ws.cell(header_row, prev_col)
    if not is_merged_cell(prev_header):
        if prev_header.has_style:
            header_cell._style = safe_copy_style_value(prev_header._style)
        header_cell.font = safe_copy_style_value(prev_header.font)
        header_cell.fill = safe_copy_style_value(prev_header.fill)
        header_cell.border = safe_copy_style_value(prev_header.border)
        header_cell.alignment = safe_copy_style_value(prev_header.alignment)
    header_cell.value = header_text
    header_cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")

    # Ancho razonable.
    ws.column_dimensions[get_column_letter(link_col)].width = max(
        ws.column_dimensions[get_column_letter(prev_col)].width or 12,
        18
    )

    for offset, item in enumerate(source_items):
        row = first_data_row + offset
        src = ws.cell(row, prev_col)
        dst = ws.cell(row, link_col)

        if not is_merged_cell(src) and src.has_style:
            dst._style = safe_copy_style_value(src._style)
        dst.border = safe_copy_style_value(src.border)
        dst.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")

        write_hnp_link_cell(ws, row, link_col, item)




def copy_template_row_preserving_formulas(ws, template_row, target_row, last_col):
    """Copia fila modelo completa, incluyendo fórmulas de la fila modelo.

    Luego el exportador escribe solo los valores mapeados. Las fórmulas que el template
    tenga en columnas no mapeadas se preservan.
    """
    if target_row == template_row:
        return

    ws.row_dimensions[target_row].height = ws.row_dimensions[template_row].height

    for col in range(1, last_col + 1):
        src = ws.cell(template_row, col)
        dst = ws.cell(target_row, col)

        if is_merged_cell(dst):
            continue

        if not is_merged_cell(src):
            if src.has_style:
                dst._style = safe_copy_style_value(src._style)
            dst.number_format = src.number_format
            dst.alignment = safe_copy_style_value(src.alignment)
            dst.fill = safe_copy_style_value(src.fill)
            dst.font = safe_copy_style_value(src.font)
            dst.border = safe_copy_style_value(src.border)
            dst.protection = safe_copy_style_value(src.protection)

            if isinstance(src.value, str) and src.value.startswith("=") and Translator is not None:
                try:
                    dst.value = Translator(src.value, origin=src.coordinate).translate_formula(dst.coordinate)
                except Exception:
                    dst.value = src.value
            else:
                # Copiar valor de template. Si luego es una columna mapeada, se reemplaza.
                dst.value = src.value


def clone_row_data_validations_exact(ws, template_row, first_row, last_row, last_col):
    """Extiende dropdowns del template a nuevas filas sin crear opciones nuevas."""
    if last_row < first_row:
        return

    # Tomamos una copia de las DVs existentes antes de agregar rangos.
    dvs = list(ws.data_validations.dataValidation)

    for dv in dvs:
        cols_to_extend = set()

        try:
            ranges = list(dv.ranges.ranges)
        except Exception:
            ranges = []

        for cell_range in ranges:
            for col in range(1, last_col + 1):
                if cell_in_range(template_row, col, cell_range):
                    cols_to_extend.add(col)

        for col in sorted(cols_to_extend):
            letter = get_column_letter(col)
            try:
                dv.add(f"{letter}{first_row}:{letter}{last_row}")
            except Exception:
                pass


def clone_row_conditional_formats_exact(ws, template_row, first_row, last_row, last_col):
    """Extiende formato condicional del template a filas nuevas.

    No inventa reglas ni colores. Solo copia las reglas que YA tocan la fila modelo.
    """
    if last_row < first_row:
        return

    try:
        cf_entries = list(ws.conditional_formatting)
    except Exception:
        return

    for cf in cf_entries:
        try:
            ranges = list(cf.sqref.ranges)
            rules = list(cf.rules)
        except Exception:
            continue

        for cell_range in ranges:
            try:
                min_col, min_row, max_col, max_row = range_boundaries(str(cell_range))
            except Exception:
                continue

            if not (min_row <= template_row <= max_row):
                continue

            new_min_col = max(1, min_col)
            new_max_col = min(last_col, max_col)
            if new_min_col > new_max_col:
                continue

            new_range = (
                f"{get_column_letter(new_min_col)}{first_row}:"
                f"{get_column_letter(new_max_col)}{last_row}"
            )

            for rule in rules:
                try:
                    ws.conditional_formatting.add(new_range, safe_copy_style_value(rule))
                except Exception:
                    pass



def template_first_write_rows(ws, rows, first_data_row, last_col, template_row):
    """Modo template-first para listados.

    v37:
    - Copia la fila modelo completa, incluyendo fórmulas.
    - Escribe solo valores mapeados.
    - Extiende dropdowns existentes de la fila modelo a todas las filas nuevas.
    - Extiende formato condicional existente de la fila modelo a todas las filas nuevas.
    - No crea colores nuevos.
    - No pisa reglas/listas/fórmulas auxiliares del template.
    """
    needed_last_row = first_data_row + max(len(rows), 1) - 1

    for row in range(first_data_row, needed_last_row + 1):
        copy_template_row_preserving_formulas(ws, template_row, row, last_col)

    # Extender reglas existentes del template a filas nuevas.
    clone_row_data_validations_exact(ws, template_row, first_data_row, max(needed_last_row, first_data_row + 100), last_col)
    clone_row_conditional_formats_exact(ws, template_row, first_data_row, max(needed_last_row, first_data_row + 100), last_col)

    for offset, values in enumerate(rows):
        row_index = first_data_row + offset
        for col, value in enumerate(values, start=1):
            # Solo escribir columnas mapeadas. Los None NO pisan fórmulas/valores del template.
            if value is not None:
                set_cell_value_if_writable(ws, row_index, col, value)

    # Limpiar contenido sobrante solo en la zona de datos, sin tocar reglas ni fórmulas auxiliares.
    # No tocamos filas por debajo si el template las usa para listas/formulas.
    fit_template_rows_to_content(ws, first_data_row, needed_last_row, last_col)
    return needed_last_row



def clear_unused_data_rows_visuals(ws, start_row, end_row, last_col):
    """Limpia filas de datos no usadas sin borrar reglas/validaciones.

    Uso principal: templates de audio con rellenos estáticos en muchas filas.
    No toca data validations ni conditional formatting; solo limpia valores y fills estáticos.
    - Borra valores.
    - Quita fill estático.
    - Mantiene bordes/ancho/validaciones/formato condicional del workbook.
    """
    if end_row < start_row:
        return

    empty_fill = PatternFill(fill_type=None)

    for row in range(start_row, end_row + 1):
        for col in range(1, last_col + 1):
            cell = ws.cell(row, col)
            if is_merged_cell(cell):
                continue
            cell.value = None
            cell.fill = empty_fill
            cell.alignment = Alignment(wrap_text=True, vertical="top")


def clear_blank_cells_static_fill(ws, start_row, end_row, columns):
    """Quita relleno estático en celdas vacías de columnas manuales.
    No toca reglas de formato condicional.
    """
    if end_row < start_row:
        return

    empty_fill = PatternFill(fill_type=None)

    for row in range(start_row, end_row + 1):
        for col in columns:
            cell = ws.cell(row, col)
            if is_merged_cell(cell):
                continue
            if cell.value is None or str(cell.value).strip() == "":
                cell.fill = empty_fill


def export_workitems_by_tag_using_templates(items, output_dir):
    if load_workbook is None:
        raise RuntimeError("Falta openpyxl. Instalá dependencias con: py -m pip install -r requirements.txt")

    templates = resource_path("templates")

    art_template = templates / "TEMPLATE_Assets List.xlsx"
    mechanics_template = templates / "TEMPLATE_Mechanics List.xlsx"
    audio_template = templates / "TEMPLATE_ Lista de Assets de Audio.xlsx"

    for path in [art_template, mechanics_template, audio_template]:
        if not path.exists():
            raise RuntimeError(f"No encontré template requerido: {path}")

    art_items = [i for i in items if has_tag(i, "asset-arte")]
    mechanics_items = [i for i in items if has_tag(i, "mecanica")]
    audio_items = [i for i in items if has_tag(i, "asset-sonido")]

    result = {
        "art": {"count": len(art_items), "path": None, "generated": False},
        "mechanics": {"count": len(mechanics_items), "path": None, "generated": False},
        "audio": {"count": len(audio_items), "path": None, "generated": False},
        "folder": None,
        "generated_files": [],
        "skipped": [],
    }

    # v43: si no hay nada para exportar, no crear ni carpeta ni archivos.
    if not art_items and not mechanics_items and not audio_items:
        raise RuntimeError(
            "No hay work items con tags mecanica, asset-arte o asset-sonido. "
            "No se generó ningún archivo de listados."
        )

    output_dir.mkdir(parents=True, exist_ok=True)
    result["folder"] = str(output_dir)

    # Arte: generar solo si hay items asset-arte.
    if art_items:
        wb_art = load_workbook(art_template)
        ws_art = wb_art["Listado"]
        art_rows = []
        for idx, item in enumerate(sorted(art_items, key=lambda it: (get_board_name_from_item(it), get_item_order(it), get_title(it))), start=1):
            art_rows.append([
                f"ART-{idx:03d}",
                map_asset_category(item),
                get_title(item),
                first_paragraph(get_description(item)),
                extract_acceptance_text(get_description(item)),
                None,  # Reference: editable, no mapear
                map_asset_priority(item),
                map_asset_state(item),
                None,  # File Link: editable, no mapear
            ])
        template_first_write_rows(ws_art, art_rows, first_data_row=2, last_col=9, template_row=2)
        add_extra_hnp_link_column(ws_art, header_row=1, first_data_row=2, template_row=2, source_items=art_items, link_col=10)
        art_path = output_dir / "listado_assets_arte.xlsx"
        wb_art.save(art_path)
        result["art"]["path"] = str(art_path)
        result["art"]["generated"] = True
        result["generated_files"].append(str(art_path))
    else:
        result["skipped"].append("Arte: sin work items con tag asset-arte")

    # Mecánicas: generar solo si hay items mecanica.
    if mechanics_items:
        wb_mec = load_workbook(mechanics_template)
        ws_mec = wb_mec["Hoja 1"]
        mec_rows = []
        for idx, item in enumerate(sorted(mechanics_items, key=lambda it: (get_board_name_from_item(it), get_item_order(it), get_title(it))), start=1):
            mec_rows.append([
                f"MEC-{idx:03d}",
                get_design_element_name(item),
                get_title(item),
                first_paragraph(get_description(item)),
                "",  # Inputs: editable/manual, en blanco
                extract_acceptance_text(get_description(item)),
                "",  # Exposed Variables: editable/manual, en blanco
                map_mechanic_state(item),
                map_mechanic_priority(item),
            ])
        mec_last_row = template_first_write_rows(ws_mec, mec_rows, first_data_row=2, last_col=9, template_row=2)
        clear_blank_cells_static_fill(ws_mec, 2, mec_last_row, [5, 7])
        add_extra_hnp_link_column(ws_mec, header_row=1, first_data_row=2, template_row=2, source_items=mechanics_items, link_col=10)
        mec_path = output_dir / "listado_mecanicas.xlsx"
        wb_mec.save(mec_path)
        result["mechanics"]["path"] = str(mec_path)
        result["mechanics"]["generated"] = True
        result["generated_files"].append(str(mec_path))
    else:
        result["skipped"].append("Mecánicas: sin work items con tag mecanica")

    # Audio: generar solo si hay items asset-sonido.
    if audio_items:
        wb_audio = load_workbook(audio_template)
        ws_audio = wb_audio["Lista de eventos o Event list"]
        audio_rows = []
        for idx, item in enumerate(sorted(audio_items, key=lambda it: (get_board_name_from_item(it), get_item_order(it), get_title(it))), start=1):
            audio_type = infer_audio_type(item)
            slug = normalize_text_slug(get_title(item))
            prefix = {
                "MUS": "mus",
                "SFX": "sfx",
                "AMB": "amb",
                "VO": "vo",
                "STING": "stg",
            }.get(audio_type, "sfx")
            event_name = re.sub(r"[^A-Za-z0-9]+", "", get_title(item).title()) or f"AudioEvent{idx:03d}"

            audio_rows.append([
                event_name,
                f"{prefix}_{slug}",
                audio_type,
                first_paragraph(get_description(item)),
                infer_audio_channels(audio_type),
                "",  # Duración: editable/manual, en blanco
                infer_audio_source(item),
                "-",
                "-",
                map_audio_priority(item),
                infer_audio_2d3d(item),
                "Main",
                extract_acceptance_text(get_description(item)),
                map_audio_refinement(item),
                map_audio_status(item),
            ])
        audio_last_row = template_first_write_rows(ws_audio, audio_rows, first_data_row=3, last_col=15, template_row=3)
        # No agregamos colores/reglas propias. Solo limpiamos filas no usadas para que no queden fondos estáticos.
        clear_unused_data_rows_visuals(ws_audio, audio_last_row + 1, ws_audio.max_row, 16)
        add_extra_hnp_link_column(ws_audio, header_row=2, first_data_row=3, template_row=3, source_items=audio_items, link_col=16)
        audio_path = output_dir / "listado_assets_sonido.xlsx"
        wb_audio.save(audio_path)
        result["audio"]["path"] = str(audio_path)
        result["audio"]["generated"] = True
        result["generated_files"].append(str(audio_path))
    else:
        result["skipped"].append("Sonido: sin work items con tag asset-sonido")

    return result



class TaskReviewWindow(tk.Toplevel):
    def __init__(self, parent, tasks):
        super().__init__(parent)
        self.parent = parent
        self.tasks = tasks
        self.title("Revisar JSON de tareas")
        self.geometry("1120x640")
        self.configure(bg="#050805")

        for task in self.tasks:
            task["_selected"] = bool(task.get("_selected", True))

        self.build_ui()
        self.refresh_tree()

    def build_ui(self):
        top = tk.Frame(self, bg="#050805")
        top.pack(fill="x", padx=8, pady=8)

        style_button = {
            "bg": "#101510",
            "fg": "#39ff14",
            "activebackground": "#1f2d1f",
            "font": ("Consolas", 9, "bold"),
        }

        tk.Button(top, text="Seleccionar todas", command=self.select_all, **style_button).pack(side="left", padx=4)
        tk.Button(top, text="Deseleccionar todas", command=self.deselect_all, **style_button).pack(side="left", padx=4)
        tk.Button(top, text="Solo Critical/High", command=self.select_critical_high, **style_button).pack(side="left", padx=4)
        tk.Button(top, text="Invertir", command=self.invert_selection, **style_button).pack(side="left", padx=4)
        tk.Button(top, text="Exportar seleccionadas", command=self.export_selected, **style_button).pack(side="left", padx=4)
        tk.Button(top, text="Prefijar 001 en seleccionadas", command=self.prefix_selected_titles, **style_button).pack(side="left", padx=4)
        tk.Button(top, text="Usar selección y cerrar", command=self.apply_and_close, **style_button).pack(side="right", padx=4)

        columns = ("sel", "order", "type", "title", "importance", "category", "design", "tags", "cost")
        self.tree = ttk.Treeview(self, columns=columns, show="headings", height=18)

        headings = {
            "sel": "Importar",
            "order": "Order",
            "type": "Tipo",
            "title": "Título",
            "importance": "Prioridad",
            "category": "Categoría",
            "design": "Design Element",
            "tags": "Tags",
            "cost": "Est.",
        }

        widths = {
            "sel": 80,
            "order": 70,
            "type": 80,
            "title": 430,
            "importance": 100,
            "category": 130,
            "design": 150,
            "tags": 160,
            "cost": 60,
        }

        for col in columns:
            self.tree.heading(col, text=headings[col])
            self.tree.column(col, width=widths[col], anchor="w")

        self.tree.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.tree.bind("<ButtonRelease-1>", self.on_click)
        self.tree.bind("<<TreeviewSelect>>", self.on_select)

        detail_frame = tk.Frame(self, bg="#050805")
        detail_frame.pack(fill="both", padx=8, pady=(0, 8))

        tk.Label(detail_frame, text="Detalle", bg="#050805", fg="#39ff14", font=("Consolas", 10, "bold")).pack(anchor="w")
        self.detail = ScrolledText(detail_frame, height=8, bg="#000000", fg="#39ff14", insertbackground="#39ff14", font=("Consolas", 9), wrap="word")
        self.detail.pack(fill="both", expand=True)

    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        for i, task in enumerate(self.tasks):
            self.tree.insert(
                "",
                "end",
                iid=str(i),
                values=(
                    "☑" if task.get("_selected", True) else "☐",
                    task.get("order", ""),
                    task.get("type", "Task"),
                    task.get("title", ""),
                    task.get("importance", ""),
                    task.get("category", ""),
                    task.get("designElement", ""),
                    ", ".join(get_tag_names_from_task(task)),
                    task.get("estimatedCost", ""),
                )
            )

    def on_click(self, event):
        region = self.tree.identify("region", event.x, event.y)
        column = self.tree.identify_column(event.x)
        row = self.tree.identify_row(event.y)

        if region == "cell" and column == "#1" and row:
            index = int(row)
            self.tasks[index]["_selected"] = not self.tasks[index].get("_selected", True)
            self.refresh_tree()

    def on_select(self, event):
        selected = self.tree.selection()
        if not selected:
            return
        index = int(selected[0])
        task = self.tasks[index]
        self.detail.delete("1.0", "end")
        self.detail.insert("end", json.dumps({k: v for k, v in task.items() if k != "_selected"}, indent=2, ensure_ascii=False))

    def select_all(self):
        for task in self.tasks:
            task["_selected"] = True
        self.refresh_tree()

    def deselect_all(self):
        for task in self.tasks:
            task["_selected"] = False
        self.refresh_tree()

    def select_critical_high(self):
        for task in self.tasks:
            task["_selected"] = str(task.get("importance", "")).lower() in ["critical", "urgent", "high"]
        self.refresh_tree()

    def invert_selection(self):
        for task in self.tasks:
            task["_selected"] = not task.get("_selected", True)
        self.refresh_tree()

    def prefix_selected_titles(self):
        selected_indices = [i for i, t in enumerate(self.tasks) if t.get("_selected", True)]
        selected_indices.sort(key=lambda i: (int(self.tasks[i].get("order", 9999)), str(self.tasks[i].get("title", ""))))

        for n, i in enumerate(selected_indices, start=1):
            title = str(self.tasks[i].get("title", ""))
            title = re.sub(r"^\s*\d{1,4}\s*[-.)]\s*", "", title)
            self.tasks[i]["title"] = f"{n:03d} - {title}"
            self.tasks[i]["order"] = n * 10

        self.refresh_tree()
        self.parent.log(f"Títulos prefijados para {len(selected_indices)} tareas seleccionadas.")

    def export_selected(self):
        selected = [strip_runtime_fields(t) for t in self.tasks if t.get("_selected", True)]
        if not selected:
            messagebox.showwarning("Sin selección", "No hay tareas seleccionadas.", parent=self)
            return

        path = filedialog.asksaveasfilename(
            title="Guardar JSON filtrado",
            defaultextension=".json",
            filetypes=[("JSON files", "*.json")],
            parent=self
        )
        if not path:
            return
        Path(path).write_text(json.dumps(selected, indent=2, ensure_ascii=False), encoding="utf-8")
        messagebox.showinfo("Exportado", f"JSON exportado:\n{path}", parent=self)

    def apply_and_close(self):
        selected_count = len([t for t in self.tasks if t.get("_selected", True)])
        self.parent.loaded_tasks = self.tasks
        self.parent.status_var.set(f"Tareas cargadas: {len(self.tasks)} | seleccionadas: {selected_count}")
        self.parent.log(f"Selección actualizada. Seleccionadas: {selected_count}/{len(self.tasks)}")
        self.destroy()


class HcdEditorWindow(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("Editor HCD / Prompt manual")
        self.geometry("940x720")
        self.configure(bg="#050805")
        self.last_autosave = 0
        self.build_ui()
        self.load_initial_text()

    def build_ui(self):
        tk.Label(self, text="HCD INPUT / DRAFT PERSISTENTE", bg="#050805", fg="#39ff14", font=("Consolas", 14, "bold")).pack(pady=8)

        info = tk.Label(
            self,
            text="Este editor se autoguarda en hcd_draft.md. También podés guardar manualmente y generar/copiar el prompt para ChatGPT.",
            bg="#050805",
            fg="#39ff14",
            font=("Consolas", 9),
        )
        info.pack(pady=(0, 4))

        self.text = ScrolledText(self, bg="#000000", fg="#39ff14", insertbackground="#39ff14", font=("Consolas", 10), wrap="word")
        self.text.pack(fill="both", expand=True, padx=10, pady=8)
        self.text.bind("<KeyRelease>", self.schedule_autosave)

        bottom = tk.Frame(self, bg="#050805")
        bottom.pack(fill="x", padx=10, pady=10)

        style = {
            "bg": "#101510",
            "fg": "#39ff14",
            "activebackground": "#1f2d1f",
            "font": ("Consolas", 10, "bold"),
        }

        tk.Button(bottom, text="COPIAR PROMPT PARA CHATGPT", command=self.copy_prompt, **style).pack(side="left", padx=4)
        tk.Button(bottom, text="GUARDAR DRAFT", command=self.save_draft, **style).pack(side="left", padx=4)
        tk.Button(bottom, text="GUARDAR COMO...", command=self.save_as, **style).pack(side="left", padx=4)
        tk.Button(bottom, text="CARGAR HCD...", command=self.load_from_file, **style).pack(side="left", padx=4)
        tk.Button(bottom, text="CERRAR", command=self.on_close, **style).pack(side="right", padx=4)

        self.protocol("WM_DELETE_WINDOW", self.on_close)

    def load_initial_text(self):
        draft = hcd_draft_file_path()
        if draft.exists():
            self.text.insert("1.0", draft.read_text(encoding="utf-8"))
            self.parent.log(f"HCD draft cargado: {draft}")
        else:
            self.text.insert("1.0", HCD_TEMPLATE)
            self.save_draft(silent=True)

    def schedule_autosave(self, event=None):
        now = time.time()
        if now - self.last_autosave > 1.5:
            self.save_draft(silent=True)
            self.last_autosave = now

    def get_hcd(self):
        return self.text.get("1.0", "end").strip()

    def save_draft(self, silent=False):
        hcd_draft_file_path().write_text(self.get_hcd(), encoding="utf-8")
        if not silent:
            self.parent.log(f"Draft HCD guardado: {HCD_DRAFT_FILE}")
            messagebox.showinfo("Guardado", f"Draft guardado en {HCD_DRAFT_FILE}", parent=self)

    def save_as(self):
        path = filedialog.asksaveasfilename(
            title="Guardar HCD",
            defaultextension=".md",
            filetypes=[("Markdown files", "*.md"), ("Text files", "*.txt")],
            parent=self
        )
        if not path:
            return
        Path(path).write_text(self.get_hcd(), encoding="utf-8")
        self.parent.log(f"HCD guardado como: {path}")

    def load_from_file(self):
        path = filedialog.askopenfilename(
            title="Cargar HCD",
            filetypes=[("Markdown/Text files", "*.md *.txt"), ("All files", "*.*")],
            parent=self
        )
        if not path:
            return
        self.text.delete("1.0", "end")
        self.text.insert("1.0", Path(path).read_text(encoding="utf-8"))
        self.save_draft(silent=True)
        self.parent.log(f"HCD cargado desde: {path}")

    def build_prompt(self):
        hcd = self.get_hcd()
        return (
            "Usá el siguiente HCD para generar un backlog inicial para HacknPlan.\n\n"
            "Objetivo:\n"
            "- Crear tareas y HU para cargar por API en HacknPlan.\n"
            "- Priorizar primero lo crítico para un MVP.\n"
            "- Mantener tareas pequeñas y accionables.\n"
            "- No inventar features fuera del HCD.\n"
            "- Separar HU de tareas técnicas.\n"
            "- Usar formato JSON válido.\n"
            "- Ordenar por secuencia real de trabajo usando el campo order.\n"
            "- Prefijar títulos con 001, 002, 003 para conservar el orden visual.\n"
            "- Generar una opción para descargarlo como archivo `.json`.\n\n"
            f"HCD:\n\n{hcd}\n\n"
            "Recordá: respondé SOLO con JSON válido, con opción para ser descargado en formato JSON.\n"
        )

    def copy_prompt(self):
        prompt = self.build_prompt()
        out_dir = external_path("generated")
        out_dir.mkdir(exist_ok=True)
        prompt_path = out_dir / f"prompt_hcd_{int(time.time())}.md"
        prompt_path.write_text(prompt, encoding="utf-8")

        self.clipboard_clear()
        self.clipboard_append(prompt)
        self.save_draft(silent=True)
        self.parent.log(f"Prompt guardado: {prompt_path}")
        self.parent.log("Prompt copiado al portapapeles.")
        messagebox.showinfo("Prompt copiado", f"Prompt copiado al portapapeles.\n\nTambién se guardó en:\n{prompt_path}", parent=self)

    def on_close(self):
        self.save_draft(silent=True)
        self.destroy()



def has_tag_name(item, target):
    target = str(target).strip().lower()
    return any(str(name).strip().lower() == target for name in get_tag_names(item))


def extract_gdd_notes_from_description(description):
    text = str(description or "")
    sections = []

    for marker in ["## Notas para GDD", "## Resultado", "## Decisiones"]:
        if marker in text:
            part = text.split(marker, 1)[1]
            part = part.split("##", 1)[0]
            cleaned = normalize_list_text(part)
            if cleaned:
                sections.append((marker.replace("##", "").strip(), cleaned))

    if not sections:
        return first_paragraph(text)

    out = []
    for title, body in sections:
        out.append(f"### {title}\n{body}")
    return "\n\n".join(out).strip()


def generate_mini_gdd_markdown(items):
    """Genera un paquete de contexto para armar después un GDD final útil.

    No intenta ser el GDD final. Su propósito es conservar suficiente información
    de HacknPlan para que el usuario pueda pasarlo luego a ChatGPT y pedir:
    "con este mini_gdd, generame el GDD final".
    """
    completed_items = []
    for item in items:
        if is_backlog_item(item):
            continue

        stage = normalize_stage_name(item).lower()
        done_stages = globals().get("DONE_STAGES", {"completed", "complete", "done", "closed"})

        if stage not in done_stages and stage not in {"completed", "done", "complete"}:
            continue

        if not has_tag_name(item, "doc-ready"):
            continue

        completed_items.append(item)

    completed_items = sorted(
        completed_items,
        key=lambda it: (
            get_board_name_from_item(it),
            get_design_element_name(it),
            get_category_name(it),
            get_item_order(it),
            get_title(it)
        )
    )

    lines = []
    lines.append("# Mini GDD Source Pack")
    lines.append("")
    lines.append(f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append("")
    lines.append("> Este archivo NO es el GDD final. Es un paquete de contexto generado desde HacknPlan para redactar después un GDD final útil.")
    lines.append("")
    lines.append("## Cómo usar este archivo")
    lines.append("")
    lines.append("Pasale este `.md` a ChatGPT y pedile algo como:")
    lines.append("")
    lines.append("> Con este Mini GDD Source Pack, generá un GDD final claro, ordenado y útil para el equipo. Consolidá duplicados, separá Gameplay, UI, Arte, Audio, Técnico, Alcance y Pendientes.")
    lines.append("")
    lines.append("## Criterio de inclusión")
    lines.append("")
    lines.append("- Se excluye Backlog.")
    lines.append("- Se incluyen solo work items en estado Completed/Done/Closed.")
    lines.append("- Se incluyen solo work items con tag `doc-ready`.")
    lines.append("")
    lines.append("## Resumen")
    lines.append("")
    lines.append(f"- Work items incluidos: {len(completed_items)}")
    lines.append("")

    if not completed_items:
        lines.append("No se encontraron work items Completed con tag `doc-ready`.")
        lines.append("")
        return "\n".join(lines)

    # Índices útiles para orientar el GDD final.
    by_design = {}
    by_category = {}
    by_board = {}

    for item in completed_items:
        by_design.setdefault(get_design_element_name(item) or "Sin design element", 0)
        by_design[get_design_element_name(item) or "Sin design element"] += 1

        by_category.setdefault(get_category_name(item) or "Sin categoría", 0)
        by_category[get_category_name(item) or "Sin categoría"] += 1

        by_board.setdefault(get_board_name_from_item(item), 0)
        by_board[get_board_name_from_item(item)] += 1

    lines.append("### Por Sprint/Milestone")
    lines.append("")
    for name, count in sorted(by_board.items()):
        lines.append(f"- {name}: {count}")
    lines.append("")

    lines.append("### Por Design Element")
    lines.append("")
    for name, count in sorted(by_design.items()):
        lines.append(f"- {name}: {count}")
    lines.append("")

    lines.append("### Por Categoría")
    lines.append("")
    for name, count in sorted(by_category.items()):
        lines.append(f"- {name}: {count}")
    lines.append("")

    current_board = None
    current_design = None

    lines.append("## Work items documentados")
    lines.append("")

    for item in completed_items:
        board = get_board_name_from_item(item)
        design = get_design_element_name(item) or "Sin design element"

        if board != current_board:
            current_board = board
            current_design = None
            lines.append(f"## {board}")
            lines.append("")

        if design != current_design:
            current_design = design
            lines.append(f"### {design}")
            lines.append("")

        title = get_title(item)
        category = get_category_name(item)
        importance = get_importance_name(item)
        tags = ", ".join(get_tag_names(item)) or "Sin tags"
        hnp_id = get_work_item_id(item)
        hnp_url = get_hnp_work_item_url(item)
        stage = normalize_stage_name(item)
        description = get_description(item)
        main_description = first_paragraph(description)
        acceptance = extract_acceptance_text(description)
        gdd_notes = extract_gdd_notes_from_description(description)

        lines.append(f"#### {title}")
        lines.append("")
        lines.append("| Campo | Valor |")
        lines.append("|---|---|")
        lines.append(f"| HNP ID | {hnp_id} |")
        lines.append(f"| Link HNP | {hnp_url or '-'} |")
        lines.append(f"| Sprint/Milestone | {board} |")
        lines.append(f"| Estado | {stage or '-'} |")
        lines.append(f"| Categoría | {category or '-'} |")
        lines.append(f"| Design Element | {design or '-'} |")
        lines.append(f"| Importancia | {importance or '-'} |")
        lines.append(f"| Tags | {tags} |")
        lines.append(f"| Orden | {get_item_order(item)} |")
        lines.append("")
        lines.append("**Descripción resumida**")
        lines.append("")
        lines.append(main_description or "_Sin descripción._")
        lines.append("")

        if acceptance:
            lines.append("**Criterios de aceptación / definición de terminado**")
            lines.append("")
            lines.append(acceptance)
            lines.append("")

        if gdd_notes and gdd_notes != main_description:
            lines.append("**Notas útiles para GDD**")
            lines.append("")
            lines.append(gdd_notes)
            lines.append("")

        lines.append("<details>")
        lines.append("<summary>Descripción completa original de HacknPlan</summary>")
        lines.append("")
        lines.append("```md")
        lines.append(str(description or "").strip())
        lines.append("```")
        lines.append("")
        lines.append("</details>")
        lines.append("")

    lines.append("## Instrucciones sugeridas para generar el GDD final")
    lines.append("")
    lines.append("- Convertir este source pack en un documento de diseño coherente, no en una lista de tareas.")
    lines.append("- Consolidar work items repetidos o demasiado técnicos.")
    lines.append("- Separar decisiones definitivas de pendientes.")
    lines.append("- Mantener secciones de Gameplay, Reglas, UI/UX, Arte, Audio, Técnico y Alcance.")
    lines.append("- Marcar supuestos cuando la información no sea suficiente.")
    lines.append("")

    return "\n".join(lines)


class RetroApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1120x760")
        self.minsize(1320, 680)

        self.config_data = load_config()
        self.loaded_tasks = []

        self.configure(bg="#050805")
        self.build_ui()
        self.log("Sistema listo.")

    def build_ui(self):
        self.header = tk.Label(
            self,
            text="╔═ HCD2HNP ═╗",
            fg="#39ff14",
            bg="#050805",
            font=("Consolas", 18, "bold"),
        )
        self.header.pack(pady=(12, 6))

        config_frame = tk.Frame(self, bg="#050805", highlightbackground="#39ff14", highlightthickness=1)
        config_frame.pack(fill="x", padx=12, pady=6)

        tk.Label(config_frame, text="PROJECT ID", fg="#39ff14", bg="#050805", font=("Consolas", 10)).grid(row=0, column=0, padx=8, pady=8, sticky="w")
        self.project_var = tk.StringVar(value=str(self.config_data.get("project_id", "")))
        tk.Entry(config_frame, textvariable=self.project_var, bg="#000000", fg="#39ff14", insertbackground="#39ff14", font=("Consolas", 11), width=16).grid(row=0, column=1, padx=8, pady=8)

        tk.Label(config_frame, text="HNP API KEY", fg="#39ff14", bg="#050805", font=("Consolas", 10)).grid(row=0, column=2, padx=8, pady=8, sticky="w")
        self.api_var = tk.StringVar(value=str(self.config_data.get("hacknplan_api_key", "")))
        tk.Entry(config_frame, textvariable=self.api_var, show="*", bg="#000000", fg="#39ff14", insertbackground="#39ff14", font=("Consolas", 11), width=44).grid(row=0, column=3, padx=8, pady=8)

        tk.Button(config_frame, text="SAVE CONFIG", command=self.save_current_config, bg="#101510", fg="#39ff14", activebackground="#1f2d1f", font=("Consolas", 10, "bold")).grid(row=0, column=4, padx=8, pady=8)
        tk.Button(config_frame, text="VERIFY PROJECT", command=self.refresh_project_name, bg="#101510", fg="#ffcc00", activebackground="#2b2411", activeforeground="#fff2aa", font=("Consolas", 10, "bold")).grid(row=0, column=5, padx=8, pady=8)
        tk.Button(config_frame, text="TEST API", command=self.test_api_connection, bg="#101510", fg="#00ffff", activebackground="#112b2b", activeforeground="#ccffff", font=("Consolas", 10, "bold")).grid(row=0, column=6, padx=8, pady=8)
        tk.Button(config_frame, text="ACERCA DE", command=self.show_about, bg="#101510", fg="#ffcc00", activebackground="#2b2411", activeforeground="#fff2aa", font=("Consolas", 10, "bold")).grid(row=0, column=7, padx=8, pady=8)

        self.project_name_var = tk.StringVar(value="Proyecto no verificado")
        self.verified_project_id = None
        self.verified_project_name = None
        tk.Label(config_frame, text="PROJECT NAME", fg="#39ff14", bg="#050805", font=("Consolas", 10)).grid(row=1, column=0, padx=8, pady=4, sticky="w")
        tk.Entry(config_frame, textvariable=self.project_name_var, state="readonly", readonlybackground="#000000", fg="#ffcc00", font=("Consolas", 11), width=64).grid(row=1, column=1, columnspan=4, padx=8, pady=4, sticky="we")

        tk.Label(config_frame, text="BASE URL", fg="#39ff14", bg="#050805", font=("Consolas", 10)).grid(row=2, column=0, padx=8, pady=8, sticky="w")
        self.base_url_var = tk.StringVar(value=str(self.config_data.get("base_url", DEFAULT_CONFIG["base_url"])))
        tk.Entry(config_frame, textvariable=self.base_url_var, bg="#000000", fg="#39ff14", insertbackground="#39ff14", font=("Consolas", 11), width=48).grid(row=2, column=1, columnspan=2, padx=8, pady=8, sticky="w")

        tk.Label(config_frame, text="BACKLOG ID", fg="#39ff14", bg="#050805", font=("Consolas", 10)).grid(row=2, column=3, padx=8, pady=8, sticky="w")
        self.board_var = tk.StringVar(value=str(self.config_data.get("backlog_board_id", 0)))
        tk.Entry(config_frame, textvariable=self.board_var, bg="#000000", fg="#39ff14", insertbackground="#39ff14", font=("Consolas", 11), width=8).grid(row=1, column=4, padx=8, pady=8, sticky="w")

        main = tk.Frame(self, bg="#050805")
        main.pack(fill="both", expand=True, padx=12, pady=8)

        left = tk.Frame(main, bg="#050805", highlightbackground="#39ff14", highlightthickness=1)
        left.pack(side="left", fill="both", expand=True, padx=(0, 8))

        right = tk.Frame(main, bg="#050805", highlightbackground="#39ff14", highlightthickness=1)
        right.pack(side="right", fill="both", expand=True, padx=(8, 0))

        tk.Label(left, text="OPERACIONES", fg="#39ff14", bg="#050805", font=("Consolas", 14, "bold")).pack(pady=8)

        btn_style = {
            "bg": "#101510",
            "fg": "#39ff14",
            "activebackground": "#1f2d1f",
            "activeforeground": "#afffaf",
            "font": ("Consolas", 10, "bold"),
            "width": 38,
            "height": 2,
        }

        tk.Button(left, text="ABRIR HCD / GENERAR PROMPT", command=self.open_hcd_editor, **btn_style).pack(pady=6)
        tk.Button(left, text="CARGAR JSON DE TAREAS", command=self.load_tasks_file, **btn_style).pack(pady=6)
        tk.Button(left, text="REVISAR / TILDAR JSON", command=self.review_tasks, **btn_style).pack(pady=6)
        tk.Button(left, text="IMPORTAR SELECCIONADAS", command=self.import_tasks, **btn_style).pack(pady=6)
        tk.Button(left, text="GENERAR GANTT DESDE HACKNPLAN", command=self.generate_gantt_from_hacknplan, bg="#101510", fg="#00ffff", activebackground="#112b2b", activeforeground="#ccffff", font=("Consolas", 10, "bold"), width=38, height=2).pack(pady=12)
        tk.Button(left, text="GENERAR LISTADOS POR TAG", command=self.generate_tag_lists_from_hacknplan, bg="#101510", fg="#ffcc00", activebackground="#2b2411", activeforeground="#fff2aa", font=("Consolas", 10, "bold"), width=38, height=2).pack(pady=6)
        tk.Button(left, text="GENERAR MINI GDD", command=self.generate_mini_gdd_from_hacknplan, bg="#101510", fg="#b388ff", activebackground="#1f1233", activeforeground="#efe1ff", font=("Consolas", 10, "bold"), width=38, height=2).pack(pady=6)
        tk.Button(left, text="BORRAR TODO", command=self.clear_backlog, bg="#190707", fg="#ff4444", activebackground="#3a1010", activeforeground="#ffaaaa", font=("Consolas", 10, "bold"), width=38, height=2).pack(pady=20)

        self.status_var = tk.StringVar(value="Tareas cargadas: 0")
        tk.Label(left, textvariable=self.status_var, fg="#39ff14", bg="#050805", font=("Consolas", 11)).pack(pady=8)

        tk.Label(right, text="TERMINAL", fg="#39ff14", bg="#050805", font=("Consolas", 14, "bold")).pack(pady=8)
        self.console = ScrolledText(right, bg="#000000", fg="#39ff14", insertbackground="#39ff14", font=("Consolas", 10), wrap="word")
        self.console.pack(fill="both", expand=True, padx=8, pady=(0, 8))

    def current_project_id_text(self):
        return str(self.project_var.get() or "").strip()

    def invalidate_project_verification(self):
        self.verified_project_id = None
        self.verified_project_name = None
        try:
            self.project_name_var.set("Proyecto no verificado")
        except Exception:
            pass

    def require_verified_project_for_write(self, action_label):
        current_id = self.current_project_id_text()

        if not current_id:
            messagebox.showwarning(
                "Proyecto no verificado",
                "El Project ID está vacío.\n\nCompletá el Project ID y presioná VERIFY PROJECT antes de modificar HacknPlan.",
                parent=self,
            )
            return False

        if self.verified_project_id != current_id:
            messagebox.showwarning(
                "Proyecto no verificado",
                "Antes de modificar HacknPlan tenés que verificar el proyecto.\n\n"
                f"Acción bloqueada: {action_label}\n\n"
                f"Project ID actual: {current_id}\n"
                f"Project verificado: {self.verified_project_id or 'ninguno'}\n\n"
                "Presioná VERIFY PROJECT o TEST API y confirmá que PROJECT NAME sea correcto.",
                parent=self,
            )
            self.log(f"Acción bloqueada por seguridad: {action_label}. Proyecto no verificado.")
            return False

        if not self.verified_project_name:
            messagebox.showwarning(
                "Proyecto no verificado",
                "El nombre del proyecto no está verificado.\n\nPresioná VERIFY PROJECT antes de modificar HacknPlan.",
                parent=self,
            )
            self.log(f"Acción bloqueada por seguridad: {action_label}. Project name no verificado.")
            return False

        return True


    def refresh_project_name(self):
        try:
            c = self.client()
            name = c.get_project_name()
            self.project_name_var.set(name)
            self.verified_project_id = str(c.project_id)
            self.verified_project_name = name
            self.log(f"Proyecto verificado: {name} (ID {c.project_id})")
            return name
        except Exception as exc:
            self.invalidate_project_verification()
            self.project_name_var.set("No se pudo verificar el proyecto")
            self.log(f"No se pudo verificar Project Name: {exc}")
            messagebox.showerror("Verificar proyecto", str(exc), parent=self)
            return None


    def test_api_connection(self):
        try:
            if not sanitize_api_key(self.api_var.get()):
                messagebox.showwarning(
                    "API Key vacía",
                    "La API key está vacía.\n\nCreá config.local.json o pegá la key en el campo HNP API KEY."
                )
                return

            c = self.client()
            project_name = self.refresh_project_name() or f"Proyecto {c.project_id}"
            categories = c.request("GET", f"/projects/{c.project_id}/categories")
            count = len(categories or [])
            self.log(f"TEST API OK: {project_name} (ID {c.project_id}), categorías detectadas: {count}")
            messagebox.showinfo(
                "Conexión OK",
                f"La conexión con HacknPlan funciona.\n\nProyecto: {project_name}\nID: {c.project_id}\nCategorías detectadas: {count}",
                parent=self,
            )
        except Exception as exc:
            self.log(f"TEST API ERROR: {exc}")
            messagebox.showerror("Error de conexión HacknPlan", str(exc))


    def show_about(self):
        win = tk.Toplevel(self)
        win.title("Acerca de HCD2HNP")
        win.geometry("680x520")
        win.minsize(620, 460)
        win.configure(bg="#050805")
        win.transient(self)

        tk.Label(
            win,
            text="HCD2HNP // Manual Retro Loader",
            fg="#39ff14",
            bg="#050805",
            font=("Consolas", 18, "bold"),
        ).pack(pady=(18, 8))

        body = (
            "HCD2HNP es una herramienta de apoyo para producción de videojuegos "
            "que conecta un flujo de documentación y planificación con HacknPlan.\n\n"
            "Permite transformar un HCD o backlog en tareas importables, revisar y "
            "seleccionar work items antes de cargarlos, generar reportes de avance, "
            "armar diagramas de Gantt por sprint, exportar listados de mecánicas y "
            "assets a partir de tags, y producir un Mini GDD Source Pack con los "
            "ítems completados y marcados como documentables.\n\n"
            "La idea general es reducir trabajo manual repetitivo, mantener trazabilidad "
            "entre planificación y documentación, y facilitar entregas para equipos chicos "
            "o proyectos académicos.\n\n"
            f"Autor: {APP_AUTHOR}\n"
            f"Repositorio: {APP_REPOSITORY}"
        )

        text = ScrolledText(
            win,
            bg="#000000",
            fg="#39ff14",
            insertbackground="#39ff14",
            font=("Consolas", 10),
            wrap="word",
            height=18,
        )
        text.pack(fill="both", expand=True, padx=16, pady=8)
        text.insert("1.0", body)
        text.configure(state="disabled")

        btn_frame = tk.Frame(win, bg="#050805")
        btn_frame.pack(fill="x", padx=16, pady=(8, 16))

        def copy_repo():
            self.clipboard_clear()
            self.clipboard_append(APP_REPOSITORY)
            self.log("URL del repositorio copiada al portapapeles.")

        def open_repo():
            try:
                webbrowser.open(APP_REPOSITORY)
            except Exception as exc:
                messagebox.showerror("Repositorio", f"No pude abrir el navegador:\n{exc}")

        tk.Button(
            btn_frame,
            text="COPIAR REPO",
            command=copy_repo,
            bg="#101510",
            fg="#ffcc00",
            activebackground="#2b2411",
            activeforeground="#fff2aa",
            font=("Consolas", 10, "bold"),
            width=18,
        ).pack(side="left", padx=(0, 8))

        tk.Button(
            btn_frame,
            text="ABRIR REPO",
            command=open_repo,
            bg="#101510",
            fg="#00ffff",
            activebackground="#112b2b",
            activeforeground="#ccffff",
            font=("Consolas", 10, "bold"),
            width=18,
        ).pack(side="left", padx=8)

        tk.Button(
            btn_frame,
            text="CERRAR",
            command=win.destroy,
            bg="#101510",
            fg="#39ff14",
            activebackground="#1f2d1f",
            activeforeground="#afffaf",
            font=("Consolas", 10, "bold"),
            width=18,
        ).pack(side="right")


    def client(self):
        return HacknPlanClient(
            self.base_url_var.get().strip(),
            sanitize_api_key(self.api_var.get()),
            int(self.project_var.get().strip()),
        )

    def save_current_config(self):
        data = {
            "project_id": int(self.project_var.get().strip()),
            "hacknplan_api_key": sanitize_api_key(self.api_var.get()),
            "base_url": self.base_url_var.get().strip(),
            "backlog_board_id": int(self.board_var.get().strip()),
            "doc_ready_tag": self.config_data.get("doc_ready_tag", "doc-ready"),
            "gantt_project_start": self.config_data.get("gantt_project_start", "2026-05-10"),
            "gantt_days_per_milestone": self.config_data.get("gantt_days_per_milestone", 7),
            "gantt_weekends": self.config_data.get("gantt_weekends", True),
            "gantt_exclude_backlog": self.config_data.get("gantt_exclude_backlog", True),
            "gantt_show_unstarted_planned_bars": self.config_data.get("gantt_show_unstarted_planned_bars", False),
        }
        self.config_data = data
        save_config(data)
        self.api_var.set(data["hacknplan_api_key"])
        self.invalidate_project_verification()
        self.log(f"Config guardada en {config_file_path()}")
        messagebox.showinfo("Config", f"Config guardada en:\n{config_file_path()}")

    def log(self, text):
        self.console.insert("end", f"{time.strftime('%H:%M:%S')} > {text}\n")
        self.console.see("end")
        self.update_idletasks()

    def open_hcd_editor(self):
        HcdEditorWindow(self)

    def load_tasks_file(self):
        path = filedialog.askopenfilename(
            title="Seleccionar JSON de tareas",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")]
        )

        if not path:
            return

        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
        except Exception as exc:
            messagebox.showerror("Error", f"No pude leer el JSON:\n{exc}")
            return

        if not isinstance(data, list):
            messagebox.showerror("Error", "El JSON debe ser una lista de tareas.")
            return

        for task in data:
            task["_selected"] = True

        self.loaded_tasks = data
        self.status_var.set(f"Tareas cargadas: {len(self.loaded_tasks)} | seleccionadas: {len(self.loaded_tasks)}")
        self.log(f"Archivo cargado: {path}")
        self.log(f"Tareas/HU detectadas: {len(self.loaded_tasks)}")
        TaskReviewWindow(self, self.loaded_tasks)

    def review_tasks(self):
        if not self.loaded_tasks:
            messagebox.showwarning("Sin tareas", "Primero cargá un JSON de tareas.")
            return
        TaskReviewWindow(self, self.loaded_tasks)

    def import_tasks(self):
        if not self.loaded_tasks:
            messagebox.showwarning("Sin tareas", "Primero cargá un JSON de tareas.")
            return

        selected_tasks = [strip_runtime_fields(t) for t in self.loaded_tasks if t.get("_selected", True)]

        if not selected_tasks:
            messagebox.showwarning("Sin selección", "No hay tareas seleccionadas para importar.")
            return

        if not self.require_verified_project_for_write("Importar tareas al Backlog"):
            return

        if not messagebox.askyesno(
            "Importar",
            f"¿Importar {len(selected_tasks)} tareas seleccionadas al backlog?\n\n"
            f"Proyecto verificado: {self.verified_project_name}\n"
            f"Project ID: {self.verified_project_id}",
            parent=self,
        ):
            return

        try:
            client = self.client()
            self.log("Consultando categorías, design elements e importance levels...")
            category_map, design_map, importance_map = client.get_project_maps()

            tag_map = {}
            try:
                self.log("Consultando tags disponibles del proyecto...")
                tag_map = build_tag_map(client.list_tags())
                self.log(f"Tags detectados: {len(tag_map)}")
            except Exception as exc:
                self.log(f"[WARN] No pude consultar tags de HacknPlan. Se crearán tareas sin tags. Detalle: {exc}")

            backlog_board_id = int(self.board_var.get().strip())
            created = []

            sorted_tasks = sorted(
                selected_tasks,
                key=lambda t: (
                    int(t.get("order", 9999)),
                    priority_order(t.get("importance", "Normal")),
                    str(t.get("title", "")),
                )
            )

            for index, task in enumerate(sorted_tasks, start=1):
                self.log(f"[{index}/{len(sorted_tasks)}] Importando: {task.get('title')}")
                payload = build_payload(task, category_map, design_map, importance_map, backlog_board_id, tag_map)
                if task.get("_missing_tags"):
                    self.log(f"[WARN] Tags no encontrados en HnP para '{task.get('title')}': {', '.join(task.get('_missing_tags'))}")
                created_item = client.create_work_item(payload)
                created.append(created_item)
                time.sleep(0.25)

            out = external_path("created_work_items_gui.json")
            out.write_text(json.dumps(created, indent=2, ensure_ascii=False), encoding="utf-8")
            self.log(f"Importación completada. Creadas: {len(created)}")
            self.log(f"Registro local: {out}")
            messagebox.showinfo("Importación completada", f"Se crearon {len(created)} tareas/HU.")

        except Exception as exc:
            self.log(f"ERROR: {exc}")
            messagebox.showerror("Error importando", str(exc))

    def generate_gantt_from_hacknplan(self):
        try:
            self.log("Leyendo boards/milestones y work items desde HacknPlan...")
            client = self.client()
            items, board_infos = client.list_work_items_all_boards()

            self.log(f"Work items recibidos desde HacknPlan: {len(items)}")
            self.log("Regla v12: el endpoint genérico decide Backlog; board endpoints no pueden reinsertarlo.")
            self.log("Regla fija: Planned sin inicio real no dibuja barra ni duración.")
            self.log("Generando Excel Gantt...")
            self.log("Fechas: v24 usa atributos HnP. Completed: closingDate - loggedCost. Activas: updateDate - loggedCost. Planned: sin barra.")

            out_path, snapshot_path, debug_path, included_count, skipped_backlog, sheet_count = generate_gantt_xlsx(
                items,
                board_infos
            )

            self.log(f"Work items incluidos en Gantt: {included_count}")
            self.log(f"Work items excluidos por Backlog: {skipped_backlog}")
            self.log(f"Hojas de sprint/milestone generadas: {sheet_count}")
            self.log(f"Gantt generado: {out_path}")
            self.log(f"Snapshot guardado: {snapshot_path}")
            self.log(f"Debug guardado: {debug_path}")

            messagebox.showinfo(
                "Gantt generado",
                f"Archivo creado:\n{out_path}\n\n"
                f"Work items incluidos en Gantt: {included_count}\n"
                f"Work items excluidos por Backlog: {skipped_backlog}\n"
                f"Hojas de sprint/milestone: {sheet_count}\n\n"
                f"Snapshot:\n{snapshot_path}",
                parent=self
            )

        except Exception as exc:
            self.log(f"ERROR Gantt: {exc}")
            messagebox.showerror("Error generando Gantt", str(exc), parent=self)


    def generate_mini_gdd_from_hacknplan(self):
        try:
            self.log("Leyendo work items desde HacknPlan para Mini GDD...")
            client = self.client()
            items, board_infos = client.list_work_items_all_boards()

            md = generate_mini_gdd_markdown(items)

            out_dir = external_path("generated")
            out_dir.mkdir(exist_ok=True)
            out_path = out_dir / f"mini_gdd_{datetime.now().strftime('%Y%m%d_%H%M%S')}.md"
            out_path.write_text(md, encoding="utf-8")

            self.log(f"Mini GDD generado: {out_path}")
            messagebox.showinfo("Mini GDD generado", f"Archivo creado:\n{out_path}", parent=self)

        except Exception as exc:
            self.log(f"ERROR Mini GDD: {exc}")
            messagebox.showerror("Error generando Mini GDD", str(exc), parent=self)


    def generate_tag_lists_from_hacknplan(self):
        try:
            self.log("Leyendo work items planificados desde HacknPlan...")
            client = self.client()
            items, board_infos = client.list_work_items_all_boards()

            planned_items = [item for item in items if not is_backlog_item(item)]
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_dir = external_path("generated") / f"asset_exports_{timestamp}"

            self.log(f"Work items recibidos desde HacknPlan: {len(items)}")
            self.log(f"Work items planificados usados para listados: {len(planned_items)}")
            self.log("Filtrando por tags: mecanica, asset-arte, asset-sonido...")
            self.log(f"Carpeta de salida: {output_dir}")

            result = export_workitems_by_tag_using_templates(planned_items, output_dir)

            def export_line(label, key):
                info = result[key]
                if info.get("generated"):
                    return f"{label}: {info['count']} → {info['path']}"
                return f"{label}: {info['count']} → omitido, sin items"

            self.log(export_line("Mecánicas exportadas", "mechanics"))
            self.log(export_line("Assets de arte exportados", "art"))
            self.log(export_line("Assets de sonido exportados", "audio"))

            if result.get("skipped"):
                for skipped in result["skipped"]:
                    self.log(f"Omitido: {skipped}")

            generated_files_text = "\n".join(result.get("generated_files") or ["No se generaron archivos."])

            messagebox.showinfo(
                "Listados generados",
                f"Carpeta creada:\n{result['folder']}\n\n"
                f"Mecánicas: {result['mechanics']['count']} "
                f"({'generado' if result['mechanics'].get('generated') else 'omitido'})\n"
                f"Arte: {result['art']['count']} "
                f"({'generado' if result['art'].get('generated') else 'omitido'})\n"
                f"Sonido: {result['audio']['count']} "
                f"({'generado' if result['audio'].get('generated') else 'omitido'})\n\n"
                f"Archivos:\n{generated_files_text}",
                parent=self
            )

        except Exception as exc:
            self.log(f"ERROR listados por tag: {exc}")
            messagebox.showerror("Error generando listados", str(exc), parent=self)


    def clear_backlog(self):
        project_id = self.project_var.get().strip()

        if not self.require_verified_project_for_write("Borrar backlog"):
            return

        msg = (
            f"Esto va a borrar work items del proyecto verificado:\n\n"
            f"{self.verified_project_name} (ID {project_id})\n\n"
            "Es una acción destructiva.\n\n"
            "Primero se borrará una tanda, luego se volverá a consultar, "
            "y se repetirá hasta que no queden items detectados."
        )

        if not messagebox.askyesno("Confirmar borrado total", msg):
            return

        typed = simpledialog.askstring(
            "Confirmación destructiva",
            f"Escribí el Project ID exacto para confirmar:\n\n{project_id}",
            parent=self,
        )

        if str(typed or "").strip() != str(project_id):
            self.log("Borrado cancelado: Project ID no coincidió.")
            messagebox.showwarning("Cancelado", "No se borró nada porque el Project ID escrito no coincidió.", parent=self)
            return

        try:
            client = self.client()
            board_id = int(self.board_var.get().strip())
            all_deleted = []
            round_number = 1

            while True:
                self.log(f"Ronda {round_number}: consultando work items...")
                items = client.list_work_items(board_id=board_id)

                if not items:
                    self.log("No quedan items detectados.")
                    break

                self.log(f"Candidatos detectados: {len(items)}")
                deleted_this_round = []

                for index, item in enumerate(items, start=1):
                    wid = get_work_item_id(item)
                    title = get_title(item)

                    if wid is None:
                        self.log(f"[WARN] Sin ID, no borro: {title}")
                        continue

                    self.log(f"[{index}/{len(items)}] Borrando ID {wid}: {title}")
                    client.delete_work_item(wid)
                    deleted_this_round.append({"workItemId": wid, "title": title})
                    time.sleep(0.25)

                all_deleted.extend(deleted_this_round)

                external_path("deleted_work_items_gui.json").write_text(
                    json.dumps(all_deleted, indent=2, ensure_ascii=False),
                    encoding="utf-8",
                )

                self.log(f"Borrados en ronda: {len(deleted_this_round)}")
                self.log(f"Borrados acumulados: {len(all_deleted)}")

                if len(deleted_this_round) == 0:
                    self.log("Corto para evitar loop infinito.")
                    break

                round_number += 1
                time.sleep(1)

            messagebox.showinfo("Borrado completo", f"Total borrados: {len(all_deleted)}")
            self.log(f"Borrado completo. Total: {len(all_deleted)}")

        except Exception as exc:
            self.log(f"ERROR: {exc}")
            messagebox.showerror("Error borrando backlog", str(exc))


def strip_runtime_fields(task):
    return {k: v for k, v in task.items() if not k.startswith("_")}


def priority_order(value):
    table = {
        "Critical": 0,
        "Urgent": 0,
        "High": 1,
        "Medium": 2,
        "Normal": 2,
        "Low": 3,
    }
    return table.get(str(value), 99)


if __name__ == "__main__":
    app = RetroApp()
    app.mainloop()
