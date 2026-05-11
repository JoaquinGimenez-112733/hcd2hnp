# Build de HCD2HNP Retro Tool

Esta versión está preparada para generar un `.exe` en Windows con PyInstaller.

## Opción recomendada: build one-folder

Genera una carpeta:

```text
dist/HCD2HNP_RetroTool/
```

Adentro queda:

```text
HCD2HNP_RetroTool.exe
_internal/
config.example.json
```

El usuario final no necesita instalar Python ni dependencias.

## Cómo compilar

Desde la carpeta del proyecto:

```bat
build_windows.bat
```

O con PowerShell:

```powershell
.\build_windows.ps1
```

Si PowerShell bloquea scripts:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\build_windows.ps1
```

## Cómo distribuir

Comprimir esta carpeta completa:

```text
dist/HCD2HNP_RetroTool/
```

y pasar ese `.zip`.

No pases solamente el `.exe`, porque en modo one-folder necesita sus archivos internos.

## Primer uso

Dentro de `dist/HCD2HNP_RetroTool/`:

1. Copiar:

```text
config.example.json
```

como:

```text
config.local.json
```

2. Completar:

```json
"hacknplan_api_key": "TU_API_KEY"
```

3. Ejecutar:

```text
HCD2HNP_RetroTool.exe
```

## Dónde guarda archivos

Los outputs se crean junto al `.exe`:

```text
generated/
```

Ahí salen:

```text
- Gantt
- listados por tag
- mini GDD
- debug JSON
```

## Templates

Los templates quedan empaquetados dentro de la app durante la build.

En desarrollo están en:

```text
templates/
```

En el ejecutable se incluyen mediante:

```text
HCD2HNP_RetroTool.spec
```

## Nota sobre config

`config.local.json` queda afuera del `.exe` intencionalmente.

Eso permite cambiar API key, project ID u otros valores sin recompilar.
