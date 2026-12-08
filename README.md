# CEMEX Agregados: generador de matrices de precios (CLI)

Herramienta de línea de comandos que cruza el libro fuente (VK13, TRAOPE, PESO_VOL, contratos)
y genera las matrices **Master** (interna) y **Cliente Final**, por CEDIS, con opción de publicarlas
y de producir la base Power BI. Reemplaza a la interfaz gráfica anterior.

## Estructura

```
src/cemex_matriz/   código (engine, cli, cache, catalogos, sync_snowflake, publicar_onedrive, powerbi)
data/               libro fuente .xlsm y catalogos_maestros.json  (no se versionan)
config/             config.json local (no se versiona) y config.example.json
output/             resultados (no se versiona)
scripts/            lanzadores (.bat / .ps1) y tarea programada
tests/              pruebas (pytest)
docs/  legacy/      documentación y GUI archivada
pyproject.toml, requirements*.txt
```

## Instalación

```
python -m venv .venv && .venv\Scripts\activate
pip install -r requirements.txt            # generar matrices
pip install -r requirements-windows-sync.txt   # solo si usará `sync` con Excel/Snowflake
```
**Un solo paso:** doble clic en `EJECUTAR.bat` (sincroniza Snowflake con macros habilitados, genera Master y Cliente Final de todos los CEDIS y publica a la carpeta de `config/config.json`).
Sin instalar nada más: `scripts\ejecutar_matriz.bat <comando>`. Instalado (`pip install .`) el comando es `cemex-matriz`.

## Uso

```
cemex-matriz verificar                       # comprueba fuente, catálogos y permisos
cemex-matriz cedis                           # lista los CEDIS del libro
cemex-matriz generar                         # todos los CEDIS, Master + Cliente Final, un archivo por CEDIS
cemex-matriz generar --cedis D836 DW75 --sin-master
cemex-matriz generar --sin-sync              # omite la actualización de Snowflake
cemex-matriz generar --sync-estricto         # falla (código 4) si Snowflake no se actualiza
cemex-matriz sync                            # solo actualiza Snowflake
cemex-matriz generar --publicar-en "C:\...\OneDrive\...\Carpeta" --json
cemex-matriz generar --formato consolidado --powerbi
cemex-matriz generar --publicar-champions \\servidor\carpeta
cemex-matriz catalogos --origen "Libro de catálogos.xlsx"
```

`generar` sincroniza Snowflake por defecto si hay Windows + Excel; si no hay Excel (p. ej. en Linux) lo omite y usa el libro tal cual. Si la sincronización falla, continúa con los datos locales (como la interfaz anterior) salvo que use `--sync-estricto`. El libro se abre **con macros habilitados**; `--bloquear-macros` los desactiva.

Opciones equivalentes a la interfaz anterior: `--filtro-traope {2024,2029,todos}`, `--formato
{archivos_por_cedis,consolidado,por_cedis,por_sociedad,hibrido}`, `--sin-master`, `--sin-cliente`, `--powerbi`.
Si `config/config.json` tiene `onedrive_matrices.habilitado = true`, `generar` publica en ese destino
(use `--no-publicar` para omitirlo).

**Códigos de salida:** 0 éxito · 1 uso/datos · 2 falló algún CEDIS · 3 falló la publicación · 4 falló `--sync-estricto`.
`--json` imprime un resumen para automatización; `--log-archivo` guarda un log rotativo.

Variables de entorno: `CEMEX_FUENTE`, `CEMEX_OUTPUT`, `CEMEX_CATALOGOS`, `CEMEX_CACHE_DIR`, `CEMEX_CONFIG`, `CEMEX_TMP`, `CEMEX_HOME`.

## Rendimiento (88 CEDIS, 5 726 filas, 176 archivos)

| | Antes (GUI) | Ahora |
|---|---|---|
| Carga de datos (con caché) | 0.1 s | 0.2 s |
| Cruce | 9.9 s | 2.7 s |
| Escritura | 57 s (serie) | 13 s (4-8 procesos) |
| **Total** | **~67 s** | **~17-22 s** |
| Pico de RAM | n/d | 226 MB (`--workers 1`), 667 MB (4), 1.1 GB (8) |

Por defecto usa `min(CPU, 4)` procesos; ajuste con `--workers`. La primera lectura del `.xlsm` (~20 s) crea
un caché Parquet que se invalida solo si cambia el libro. Los archivos generados son idénticos celda por celda
a los de la versión anterior (valores, formatos, rellenos, fuentes).

## Servidor

* **Windows Server:** `scripts\programar_tarea_windows.ps1` (ejecutar con `powershell -ExecutionPolicy Bypass -File ...`)
  registra una tarea diaria. La sincronización usa Excel por COM: necesita Excel instalado y una sesión iniciada con las
  credenciales de Snowflake; no funciona como servicio sin sesión.
* **Linux:** solo genera (sin `sync`); el libro debe llegar ya actualizado.

## Pruebas

```
pip install -r requirements-dev.txt
pytest                                  # unitarias + extremo a extremo (si hay libro en data/)
bandit -r src ; pip-audit -r requirements.txt
```

Seguridad: ver `docs/SEGURIDAD.md`.
