# HCD2HNP // Manual Retro Loader v39 + Sound Template Update

Versión manual estable, sin integración directa con proveedores de IA.
























## Novedades v39

### Nuevo template de sonido

Se reemplaza el template interno de sonido por el archivo que pasaste:

```text
listado_assets_sonido.xlsx
```

La app lo usa como:

```text
templates/TEMPLATE_ Lista de Assets de Audio.xlsx
```

### Reglas del template respetadas

Para el listado de sonido:

```text
- No se agregan colores desde Python.
- No se crean reglas nuevas.
- Se extienden las validaciones/desplegables existentes de la fila modelo.
- Se extiende el formato condicional existente de la fila modelo.
- Se limpian filas no usadas para que no queden fondos de filas viejas.
```

### Campos manuales

`Duración / Length` queda en blanco real para completar a mano.

## Novedades v38

### Mecánicas

En `listado_mecanicas.xlsx` ahora quedan en blanco real para completar a mano:

```text
- Inputs
- Exposed Variables
```

### Sonido

En `listado_assets_sonido.xlsx`:

```text
- Se respetan las reglas/dropdowns del template.
- No se agregan colores desde Python.
- Las filas no usadas se limpian visualmente para que no queden fondos celestes estáticos.
```

Importante: no se borran validaciones ni formato condicional del template; solo se limpian valores y rellenos estáticos en filas no usadas.

## Novedades v37

### Build vuelve al enfoque de v35

Se revierte el enfoque de build estable v36. El build vuelve a usar:

```bat
py -3 -m venv .venv
pyinstaller --clean --noconfirm HCD2HNP_RetroTool.spec
```

### Listados de assets: reglas del template preservadas

Correcciones en los Excels de assets/listados:

```text
- No se inventan colores desde Python.
- No se pisan fórmulas del template.
- Se copia la fila modelo completa, incluyendo fórmulas.
- Se extienden dropdowns existentes de la fila modelo a todas las filas nuevas.
- Se extiende formato condicional existente de la fila modelo a todas las filas nuevas.
```

Esto corrige el caso donde solo la primera fila tenía reglas y las filas nuevas no.

## Novedades v35

### Preparado para generar `.exe`

Se agregan archivos de build:

```text
build_windows.bat
build_windows.ps1
requirements-build.txt
HCD2HNP_RetroTool.spec
README_BUILD.md
```

La app ahora distingue:

```text
Recursos empaquetados:
- templates/

Archivos editables externos:
- config.local.json
- generated/
- hcd_draft.md
```

Esto permite compilar con PyInstaller y distribuir una carpeta `dist/HCD2HNP_RetroTool/` sin pedirle al usuario final que instale dependencias.

## Novedades v34

### Gantt: columnas simplificadas

Se eliminan del Gantt:

```text
- Fuente fecha
- Order
```

La columna `Notas` queda vacía para edición manual.

Nueva estructura de columnas principales:

```text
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
N+ Timeline
```

Las columnas L y M quedan limpias para mantener el timeline empezando en N, como en el template.

## Novedades v33

### Gantt: no borrar ni recrear reglas del template

La herramienta ya no extiende ni recrea reglas de color del Gantt desde Python.

Ahora, para cada hoja de sprint/milestone:

```text
1. Copia la hoja modelo prístina.
2. Copia reglas de formato condicional EXACTAS desde el template.
3. Copia validaciones EXACTAS desde el template.
4. Escribe solo los valores.
```

No inventa colores para los desplegables. Si un color cambia, debe venir de `TEMPLATE_Gantt.xlsx`.

### Mini GDD mejorado

El Mini GDD ahora es un **Source Pack**, pensado para pasárselo después a ChatGPT y generar un GDD final útil.

Incluye por cada work item `Completed + doc-ready`:

```text
- Sprint/Milestone
- Design Element
- Categoría
- Estado
- Importancia
- Tags
- Link a HNP
- Descripción resumida
- Criterios de aceptación
- Notas para GDD si existen
- Descripción original completa de HacknPlan
```

## Novedades v32

### Gantt: colores de desplegables solo desde el template

La herramienta ya no agrega colores/reglas propias para los desplegables del Gantt.

Regla nueva:

```text
El color de Estado / Responsable / Fuente / etc. debe venir del template.
La app solo duplica la fila modelo y escribe valores.
```

Esto evita que todos los desplegables queden verdes por reglas agregadas desde Python.

### Nombre de hojas corregido

Antes, si el template tenía una hoja llamada `Sprint 1`, al crear la hoja real `Sprint 1` Excel/openpyxl podía renombrarla como:

```text
Sprint 12
```

Ahora la hoja modelo se renombra internamente a `_SprintTemplate` antes de crear las hojas reales, así `Sprint 1` puede conservar su nombre correcto.

## Novedades v31

### Gantt: template prístino por sprint

Corrección importante:

```text
Sprint 2 copiaba el formato desde la hoja ya modificada de Sprint 1.
```

Ahora cada sprint/milestone se crea copiando siempre desde la hoja modelo original del template, sin haberle escrito datos antes.

Esto evita que se arrastren:

```text
- colores de barras de otro sprint;
- fondos en celdas sin usar;
- reglas alteradas;
- formatos extendidos de una hoja ya generada.
```

### Timeline con ancho fijo

Todas las columnas del timeline tienen el mismo ancho:

```python
GANTT_TIMELINE_COL_WIDTH = 4.0
```

Si querés más ancho o más compacto, se cambia esa constante.

## Novedades v30

### Fix loggedCost en horas

HacknPlan guarda `loggedCost` en horas, mientras que el timeline y la duración del Gantt están en días.

Antes la herramienta hacía esto mal:

```text
loggedCost = 3
→ restaba 3 días
```

Ahora hace:

```text
loggedCost = 3 horas
GANTT_HOURS_PER_DAY = 8
→ duración visual = 1 día
→ resta 0 días desde closingDate/updateDate
```

Regla usada:

```text
duration_days = ceil(loggedCost_horas / GANTT_HOURS_PER_DAY)
start_date = anchor_date - (duration_days - 1)
```

Por defecto:

```python
GANTT_HOURS_PER_DAY = 8.0
```

Si querés considerar jornadas de 6h o 4h, se cambia esa constante en `hacknplan_retro_gui.py`.

## Novedades v29

Fix del error:

```text
ERROR Gantt: name 'safe_sheet_name' is not defined
```

Se insertó un bloque global de helpers justo antes del bloque Gantt para evitar nombres faltantes en la generación template-first.

Helpers restaurados:

```text
safe_sheet_name
get_work_item_id
get_title
get_assignee_name
get_item_order
normalize_stage_name
stage_percent
parse_any_date
safe_copy_style_value
is_merged_cell
set_cell_value_if_writable
is_backlog_item
```

## Novedades v28

Fix real del error persistente:

```text
ERROR Gantt: name 'ACTIVE_STAGES' is not defined
```

La v27 verificaba mal: encontraba el texto `ACTIVE_STAGES` en referencias del código y asumía que la constante estaba declarada.

La v28 verifica específicamente una asignación:

```python
ACTIVE_STAGES = {...}
DONE_STAGES = {...}
PLANNED_STAGES = {...}
```

Además `derive_hnp_dates_for_gantt` y `stage_percent` tienen fallback interno por si las constantes no estuvieran cargadas.

## Novedades v27

Fix directo del error:

```text
ERROR Gantt: name 'ACTIVE_STAGES' is not defined
```

Se restauraron como constantes globales:

```text
ACTIVE_STAGES
DONE_STAGES
PLANNED_STAGES
```

También se agregaron fallbacks de seguridad para funciones usadas por Gantt/Listados/Mini GDD.

## Novedades v26

Fix directo del error:

```text
ERROR Gantt: name 'is_backlog_item' is not defined
```

Se restauró `is_backlog_item` como helper global compartido por:

```text
- Gantt
- Listados por tag
- Mini GDD
```

La lógica vuelve a excluir Backlog usando la regla estable:

```text
Si el item no trae board desde el endpoint genérico → Backlog.
Si trae board válido → sprint/milestone.
```

## Novedades v25

### Link a HNP en todos los Excel

Se agrega columna extra:

```text
Link a HNP
```

en:

```text
- listado_assets_arte.xlsx
- listado_mecanicas.xlsx
- listado_assets_sonido.xlsx
- Gantt por sprint/milestone
```

Cada celda se escribe como hyperlink clickeable con texto:

```text
Abrir en HNP
```

La URL se genera desde:

```text
projectId + workItemId
```

y queda centralizada en la función `get_hnp_work_item_url`.

## Novedades v24

### Cambio de enfoque para fechas del Gantt

Se elimina el enfoque de cache temporal para calcular fechas.

La v24 calcula fechas desde atributos de HacknPlan:

```text
Completed:
- Fin = closingDate
- Inicio = closingDate - loggedCost
- Si no hay closingDate, usa updateDate como fallback.

Planned:
- Sin inicio.
- Sin fin.
- Sin barra.

In Progress / Testing / stages con status started:
- Inicio = updateDate - loggedCost
- Si loggedCost = 0, inicio = updateDate
- Fin vacío en la tabla.
- Barra visual hasta hoy.
```

### Limitación conocida

Para tareas activas, el item de HacknPlan no trae una fecha explícita de “pasó a In Progress/Testing”.
El mejor dato disponible en el objeto es `updateDate`, pero puede cambiar si se edita la tarea.

## Novedades v23

### Fechas del Gantt más seguras

Problema detectado:

```text
Una tarea movida ayer a In Progress / Completed podía aparecer hoy con fecha de inicio/fin de hoy.
```

Causa:

```text
Si HacknPlan no devuelve historial real y la herramienta pierde su cache local entre versiones,
la app interpreta la tarea como "vista por primera vez hoy".
```

Cambios v23:

```text
- first_started_at y completed_at ya no se pisan hacia adelante.
- Se guarda cache local en generated/task_timeline_cache.json.
- Se guarda cache compartida entre versiones en APPDATA/HCD2HNP/task_timeline_cache.json.
- Se intentan recuperar caches de carpetas hermanas de versiones anteriores.
- Si una tarea aparece por primera vez ya Completed/In Progress y no hay historial/cache,
  la app evita afirmar que empezó hoy como si fuera una transición real.
```

Importante:

```text
Si no existe historial en HacknPlan y tampoco existe cache anterior,
no se puede reconstruir con certeza una fecha pasada.
```

### Vuelve Mini GDD

Nuevo botón:

```text
GENERAR MINI GDD
```

Genera un `.md` desde work items:

```text
Completed + tag doc-ready
```

excluyendo Backlog.

## Novedades v22

### Gantt template-first

El Gantt ahora usa el archivo:

```text
templates/TEMPLATE_Gantt.xlsx
```

Ya no se genera totalmente desde cero por Python.

### Una hoja por sprint/milestone

La app:

```text
1. Abre TEMPLATE_Gantt.xlsx.
2. Toma la primera hoja de sprint como hoja modelo.
3. Duplica/reutiliza esa hoja para cada sprint o milestone.
4. Escribe solo las tareas de ese sprint.
5. Conserva estilos, validaciones y formato condicional del template.
6. Actualiza la hoja Resumen.
```

### Estructura esperada del template actual

```text
Hoja Resumen
Hoja Sprint 1 como modelo
Hoja _Listas
```

En la hoja de sprint:

```text
Fila 1: encabezados
Fila 2: fila modelo de tarea
Columna N: inicio del timeline
```

## Novedades v21

Fix directo del error:

```text
name 'copy' is not defined
```

La exportación template-first usa `copy(...)` para duplicar estilos y reglas del template. En v21 el import queda global y además se usa una función segura para copiar estilos/formato condicional.

## Novedades v20

Esta versión cambia el enfoque de los listados por tag a **template-first**.

### Qué significa

La app ahora:

```text
1. Abre tus templates corregidos.
2. Usa la fila modelo del template.
3. Duplica esa fila para cada work item.
4. Extiende dropdowns y formato condicional del template.
5. Escribe solo los valores.
6. Ajusta alto de filas según contenido.
```

### Lo que ya no intenta hacer

```text
- No inventa reglas de color propias para los listados.
- No reemplaza fondos manualmente.
- No intenta imitar el comportamiento del template desde cero.
```

### Filas modelo usadas

```text
Arte:
- hoja: Listado
- fila modelo: 2
- primera fila de datos: 2

Mecánicas:
- hoja: Hoja 1
- fila modelo: 2
- primera fila de datos: 2

Sonido:
- hoja: Lista de eventos o Event list
- fila modelo: 3
- primera fila de datos: 3
```

Los templates nuevos quedan incluidos en la carpeta:

```text
templates/
```

## Novedades v19

### Fix de exportación de listados

Corrige el error:

```text
name 'set_template_dimensions' is not defined
```

### Gantt con reglas de color reforzadas

El Gantt ahora aplica reglas explícitas para:

```text
Estado Planned / In Progress / Testing / Completed / Blocked / Cancelled
Fuente de fecha
Timeline por estado
```

La barra de timeline se pinta por estado:

```text
Completed / Done      → verde pastel
In Progress / Testing → azul pastel
```

Si se cambia manualmente el Estado del desplegable, Excel debería recalcular el color.

## Novedades v18

### Colores de desplegables corregidos

La v17 coloreaba bien principalmente el Excel de sonido. La v18 cambia la estrategia y usa reglas `CellIsRule` por opción, aplicadas también a:

- Arte;
- Mecánicas;
- Sonido;
- Gantt.

Además conserva un color inicial estático para los valores ya generados.

### Celdas vacías limpias

El template de sonido traía muchas filas/celdas con fondo celeste. La v18 limpia las filas no usadas y las celdas vacías para que queden blancas.

## Novedades v17

### Alto adaptativo de filas

Se mejoró el cálculo de altura de filas según el contenido real de cada celda. Si una descripción o listado ocupa varias líneas, la fila intenta crecer para mostrarlo.

### Listados con saltos de línea

Los campos que vienen como listas, por ejemplo criterios de aceptación, ahora se escriben así:

```text
• Item 1
• Item 2
• Item 3
```

en vez de quedar todo pegado en una sola línea.

### Colores por opción en desplegables

Cada opción de los desplegables tiene una regla de color propia. Si se cambia manualmente una opción, Excel debería recalcular el color.

Aplica a:
- Estado;
- Prioridad;
- Categoría de arte;
- Tipo de audio;
- 2D/3D;
- Refinement;
- Fuente de fecha en Gantt.

## Novedades v16

Esta versión revierte la estrategia visual agresiva de v15 y vuelve a una base estable.

### Estilo de los Excels

- Se preservan templates y estilos base.
- Se aplican colores pastel estáticos iniciales en desplegables.
- Se agrega formato condicional simple para que los colores cambien al editar valores en Excel.
- Las cabeceras tienen wrap y más altura.
- Las columnas tienen anchos definidos para que no se rompa la lectura.
- Las filas ajustan altura aproximada según contenido.

### Gantt

La línea de tiempo ahora colorea por estado:

```text
In Progress / Testing → azul pastel
Completed / Done      → verde pastel
```

También deja formato condicional para que el color cambie si editás manualmente el estado.

### Categoría de arte

La columna `Category` del listado de arte se infiere desde título, descripción y categoría de HacknPlan:

```text
UI, VFX, Animation, Texture, 3D Model
```

Si la inferencia no pega, se corrige manualmente desde el Excel.

## Novedades v14

### 1. Fix: templates con celdas combinadas

Se corrigió el error:

```text
'MergedCell' object attribute 'value' is read-only
```

La app ahora evita escribir sobre celdas combinadas internas del template y conserva los estilos/validaciones lo mejor posible.

### 2. Fix: borrado de backlog

Se restauró el método `list_work_items`, corrigiendo el error:

```text
'HacknPlanClient' object has no attribute 'list_work_items'
```

### 3. Tags al crear work items

El JSON puede traer:

```json
"tags": ["mecanica", "asset-arte"]
```

La app intenta consultar los tags existentes en HacknPlan y mapear:

```text
nombre del tag → tagId
```

Si el tag existe, se envía en:

```json
"tagIds": [...]
```

Si no existe, la tarea se crea igual y el log avisa qué tag faltó.

### 4. Regla estricta para tags de assets

```text
asset-arte   → SOLO tareas de creación de assets visuales nuevos.
asset-sonido → SOLO tareas de creación de assets sonoros nuevos.
mecanica     → reglas, sistemas jugables o interacción.
```

No usar tags de asset en:

```text
pulido
corrección
review
integración
implementación técnica
QA
balance
```

### 5. Exportar listados por tag usando templates

Nuevo botón:

```text
GENERAR LISTADOS POR TAG
```

Lee todos los work items planificados de HacknPlan, excluye Backlog y genera una carpeta con timestamp:

```text
generated/asset_exports_YYYYMMDD_HHMMSS/
```

Adentro crea:

```text
listado_mecanicas.xlsx
listado_assets_arte.xlsx
listado_assets_sonido.xlsx
```

### 6. Templates incluidos

La carpeta `templates/` incluye:

```text
TEMPLATE_Assets List.xlsx
TEMPLATE_Mechanics List.xlsx
TEMPLATE_ Lista de Assets de Audio.xlsx
```

La app carga esos templates, conserva estilos, validaciones/desplegables y formatos existentes.

Campos NO mapeados:

```text
Arte:
- Reference
- File link

Mecánicas:
- Exposed Variables

Sonido:
- Duración / Length
```

## Tags usados para filtrar

```text
mecanica
asset-arte
asset-sonido
```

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
  "project_id": 237419,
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
