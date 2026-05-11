# HCD2HNP // Manual Retro Loader

Versión manual estable, sin integración directa con proveedores de IA.

## Instalación

```bash
py -m pip install -r requirements.txt
```

## Ejecutar

```bash
py hacknplan_retro_gui.py
```

## Configuración

Copiar:

```bash
copy config.example.json config.local.json
```

Completar:

```json
{
  "project_id": TU_PROJECT_ID,
  "hacknplan_api_key": "TU_HACKNPLAN_API_KEY",
  "base_url": "https://api.hacknplan.com/v0",
  "backlog_board_id": 0,
  "doc_ready_tag": "doc-ready"
}
```

## Nota sobre los tags en HacknPlan

Para que se importen en los work items, los tags deben existir previamente en HacknPlan:

```text
mecanica
asset-arte
asset-sonido
```

Si no existen, la app avisa en el log y crea la tarea sin tag.
