
## Novedades v43

### No generar archivos vacíos

Se agregaron validaciones para evitar archivos inútiles:

```text
- Si no hay work items con tag asset-arte, no se genera listado_assets_arte.xlsx.
- Si no hay work items con tag mecanica, no se genera listado_mecanicas.xlsx.
- Si no hay work items con tag asset-sonido, no se genera listado_assets_sonido.xlsx.
- Si no hay ninguna tarea planificada fuera de Backlog, no se genera Gantt.
```

Esto evita que se exporten archivos con solo el contenido del template.


## Novedades v42

### Diagnóstico para errores 401

Se agregó:

```text
- Botón TEST API.
- Mensaje de error 401 más claro.
- Lectura/escritura de config.local.json junto al .exe o junto al .py.
- Limpieza automática del prefijo ApiKey si el usuario lo pegó junto con la key.
```

Si aparece:

```text
GET https://api.hacknplan.com/v0/projects/<id>/categories
Status: 401
```

revisar:

```text
1. Que exista config.local.json junto al ejecutable.
2. Que hacknplan_api_key tenga una key real.
3. Que no esté pegado dos veces el prefijo ApiKey.
4. Que project_id sea accesible para esa cuenta/key.
5. Que base_url sea https://api.hacknplan.com/v0.
```


## Novedades v41

### Prompt reforzado para JSON descargable

Se ajustó el HCD Template para pedir explícitamente:

```text
Crear un archivo adjunto descargable llamado hacknplan_tasks.json
```

También incluye fallback:

```text
Si tu entorno no permite adjuntar archivos, responder solo con JSON válido.
```

Esto mejora el comportamiento cuando se prueba el prompt en una conversación nueva de ChatGPT, aunque la descarga depende de que esa conversación tenga habilitada la creación de archivos.

# HCD2HNP — Manual Retro Loader

Herramienta de escritorio para convertir documentación y planificación de un proyecto de videojuego en tareas, reportes y documentos útiles para producción.

Autor: **Joaquin Gimenez**  
Repositorio: **https://github.com/JoaquinGimenez-112733/hcd2hnp**

---

## ¿Para qué sirve?

**HCD2HNP** ayuda a conectar un flujo de diseño/documentación con **HacknPlan**.

Permite:

- preparar un HCD o brief de proyecto;
- generar un prompt para convertir ese HCD en tareas;
- revisar un JSON de tareas antes de importarlo;
- importar tareas seleccionadas a HacknPlan;
- limpiar backlog cuando hace falta reiniciar pruebas;
- generar un Gantt por sprint/milestone;
- exportar listados de mecánicas, assets visuales y assets de sonido;
- generar un Mini GDD Source Pack a partir de tareas completadas.

La herramienta está pensada para equipos chicos, prototipos, proyectos académicos y flujos donde se necesita mantener trazabilidad entre diseño, planificación y documentación.

---

## Features principales

### 1. Editor HCD / Generador de prompt

Abre un editor con una plantilla HCD para describir el proyecto.

Desde ahí se puede preparar el texto que luego se usa para pedirle a una IA que genere un JSON de tareas compatible con la herramienta.

Incluye secciones como:

- datos generales;
- high concept;
- experiencia buscada;
- core loop;
- sistemas principales;
- reglas;
- alcance MVP;
- restricciones técnicas;
- criterios de tareas.

---

### 2. Cargar JSON de tareas

Permite cargar un archivo `.json` con tareas o historias de usuario generadas externamente.

El JSON esperado es una lista de objetos con campos como:

```json
{
  "type": "Task",
  "title": "Crear proyecto base",
  "description": "Crear la estructura inicial del proyecto.",
  "category": "Programming",
  "designElement": "Technical",
  "importance": "Urgent",
  "estimatedCost": 3,
  "order": 1,
  "acceptanceCriteria": [
    "El proyecto abre correctamente.",
    "Existe una escena principal."
  ],
  "tags": ["doc-ready"]
}
```

---

### 3. Revisar / tildar JSON

Antes de importar, la herramienta muestra una ventana de revisión.

Permite seleccionar qué tareas se van a importar y cuáles no.

Esto evita cargar automáticamente tareas que todavía necesitan corrección.

---

### 4. Importar seleccionadas a HacknPlan

Importa las tareas seleccionadas al backlog de HacknPlan.

La herramienta intenta mapear automáticamente:

- categoría;
- design element;
- importance;
- estimated cost;
- tags;
- orden lógico.

También incluye alias para nombres comunes, por ejemplo:

- `Game Design` → `Design`;
- `Audio` → `Sound`;
- `QA` → `Bug`;
- `Critical` → `Urgent`;
- `Medium` → `Normal`.

---

### 5. Borrar backlog

Permite borrar work items del backlog del proyecto.

Está pensado para limpiar pruebas o reiniciar una importación.

La operación pide confirmación antes de ejecutar.

---

### 6. Generar Gantt desde HacknPlan

Genera un archivo Excel de Gantt a partir de los work items del proyecto.

Características:

- una hoja por sprint/milestone;
- exclusión de backlog;
- timeline visual;
- barras para tareas completadas o activas;
- link directo a cada work item de HacknPlan;
- uso de template Excel;
- respeto de estilos, desplegables y reglas del template.

Regla general de fechas:

- `Completed`: usa `closingDate` si existe; si no, `updateDate`.
- `In Progress` / `Testing`: usa `updateDate` como aproximación.
- `Planned`: queda sin barra visual.

`loggedCost` se interpreta como horas y se convierte a días usando:

```text
8 horas = 1 día
```

---

### 7. Generar listados por tag

Exporta Excels separados según tags de HacknPlan.

Archivos generados:

```text
listado_mecanicas.xlsx
listado_assets_arte.xlsx
listado_assets_sonido.xlsx
```

Tags usados:

```text
mecanica
asset-arte
asset-sonido
```

Cada listado usa su propio template de Excel.

La herramienta respeta:

- estilos;
- fórmulas;
- desplegables;
- reglas de color;
- formato condicional;
- columnas manuales para completar a mano.

---

### 8. Generar Mini GDD Source Pack

Genera un `.md` con información documentable desde HacknPlan.

Incluye solamente work items que cumplan:

```text
Estado: Completed / Done / Closed
Tag: doc-ready
```

El archivo generado no pretende ser el GDD final. Es un paquete de contexto para luego redactar un GDD consolidado.

Incluye:

- sprint/milestone;
- estado;
- categoría;
- design element;
- importancia;
- tags;
- link a HacknPlan;
- descripción resumida;
- criterios de aceptación;
- descripción original completa.

---

### 9. Acerca de

La app incluye un botón **ACERCA DE** con:

- descripción general del programa;
- autor;
- link al repositorio;
- botón para copiar el repo;
- botón para abrir el repo en el navegador.

---

## Configuración

La configuración se guarda en:

```text
config.local.json
```

Si no existe, copiar:

```text
config.example.json
```

como:

```text
config.local.json
```

Ejemplo:

```json
{
  "project_id": 237419,
  "hacknplan_api_key": "TU_API_KEY",
  "base_url": "https://api.hacknplan.com/v0",
  "backlog_board_id": 0,
  "doc_ready_tag": "doc-ready",
  "gantt_project_start": "2026-05-10",
  "gantt_days_per_milestone": 7,
  "gantt_weekends": true,
  "gantt_exclude_backlog": true,
  "gantt_show_unstarted_planned_bars": false
}
```

Campos principales:

| Campo | Descripción |
|---|---|
| `project_id` | ID del proyecto en HacknPlan |
| `hacknplan_api_key` | API key personal de HacknPlan |
| `base_url` | URL base de la API |
| `backlog_board_id` | ID del backlog, normalmente `0` |
| `doc_ready_tag` | Tag usado para incluir tareas en el Mini GDD |
| `gantt_exclude_backlog` | Excluye backlog del Gantt |

---

## Templates

La herramienta usa templates Excel ubicados en:

```text
templates/
```

Templates esperados:

```text
TEMPLATE_Gantt.xlsx
TEMPLATE_Assets List.xlsx
TEMPLATE_Mechanics List.xlsx
TEMPLATE_ Lista de Assets de Audio.xlsx
```

La herramienta está pensada con enfoque **template-first**:

```text
El template define estilos, reglas, colores, desplegables y fórmulas.
La app solo copia la fila modelo y escribe datos.
```

---

## Instalación para desarrollo

Requisitos:

- Python 3.11+;
- pip;
- conexión a internet para instalar dependencias;
- API key de HacknPlan.

Instalar dependencias:

```bat
py -3 -m pip install -r requirements.txt
```

Ejecutar:

```bat
py -3 hacknplan_retro_gui.py
```

---

## Generar ejecutable en Windows

La herramienta incluye build con PyInstaller.

Ejecutar:

```bat
build_windows.bat
```

Esto crea:

```text
dist/HCD2HNP_RetroTool/
```

Para distribuir, comprimir y compartir la carpeta completa:

```text
dist/HCD2HNP_RetroTool/
```

No compartir únicamente el `.exe`, porque necesita la carpeta interna generada por PyInstaller.

---

## Primer uso del ejecutable

Dentro de:

```text
dist/HCD2HNP_RetroTool/
```

copiar:

```text
config.example.json
```

como:

```text
config.local.json
```

Completar la API key y ejecutar:

```text
HCD2HNP_RetroTool.exe
```

Los archivos generados se guardan en:

```text
generated/
```

---

## Estructura recomendada del proyecto

```text
hcd2hnp/
  hacknplan_retro_gui.py
  config.example.json
  config.local.json
  requirements.txt
  requirements-build.txt
  build_windows.bat
  HCD2HNP_RetroTool.spec
  templates/
    TEMPLATE_Gantt.xlsx
    TEMPLATE_Assets List.xlsx
    TEMPLATE_Mechanics List.xlsx
    TEMPLATE_ Lista de Assets de Audio.xlsx
  generated/
```

---

## Tags recomendados

```text
doc-ready
mecanica
asset-arte
asset-sonido
```

Uso sugerido:

| Tag | Uso |
|---|---|
| `doc-ready` | Work items que pueden alimentar el Mini GDD |
| `mecanica` | Sistemas o reglas jugables |
| `asset-arte` | Creación de assets visuales nuevos |
| `asset-sonido` | Creación de assets sonoros nuevos |

---

## Notas

- La app no reemplaza la revisión manual del equipo.
- El Mini GDD Source Pack no es el GDD final.
- Las fechas de tareas activas en HacknPlan pueden ser aproximadas, porque la API puede no exponer la fecha exacta de cambio de estado.
- Los templates de Excel deben mantenerse como fuente de verdad para colores, reglas y desplegables.
