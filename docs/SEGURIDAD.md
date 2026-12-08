# Revisión de seguridad

Alcance: código en `src/`, configuración y manejo de datos. Herramientas: `bandit` (0 hallazgos
medios o altos tras las correcciones), `pip-audit` (sin vulnerabilidades conocidas en `requirements.txt`) y
revisión manual.

## Corregido

| Riesgo | Antes | Ahora |
|---|---|---|
| Deserialización insegura | Caché del libro y catálogos con `pickle` (ejecuta código si alguien reemplaza el archivo). El caché estaba incluso versionado en git | Caché en Parquet y catálogos en JSON; solo datos. Caché validado por tamaño y fecha del libro |
| Recorrido de rutas | El código de CEDIS (dato del libro o argumento) formaba nombres de archivo/carpeta con un filtro parcial | Lista blanca `[A-Za-z0-9_-]{1,20}` en CLI, motor y publicación; se valida antes de escribir nada |
| Inyección de fórmulas | Un texto del libro que empezara con `=` se guardaba como fórmula en el Excel de salida | Se antepone `'` para que quede como texto |
| Comando de shell | n/a (se evitó `os.system` al cerrar Excel) | `subprocess.run` con lista de argumentos y PID numérico |
| Rutas de otro usuario en código | `C:\Users\E-FACORONAV\...` fijo en el extractor de catálogos | Rutas por argumento/variable de entorno; configuración local fuera de git |
| Escrituras a medias | Un fallo dejaba archivos parciales | Escrituras con `os.replace`; el caché y el JSON de catálogos se escriben a archivo temporal |
| Ejecuciones simultáneas | Dos ejecuciones podían pisarse la salida | Archivo de bloqueo por carpeta de salida (caduca a las 6 h) |
| Sincronización colgada | Sin límite de tiempo | Tiempo máximo (`--sync-timeout`); al vencer se cierra solo el Excel propio |

## Pendiente o a decidir

1. **Libro fuente en el historial de git.** Desde la rama `feature/cli-matriz-precios` el `.xlsm`, los `.pkl` y la
   configuración local ya no se versionan (siguen en disco). Los commits anteriores todavía los contienen; si el
   repositorio sale de la organización, valore reescribir el historial (`git filter-repo`).
2. **La versión "Cliente Final" muestra datos de compra.** Incluye Costo Total TRAOPE, Flete Compra, MP Compra,
   UM Compra y Margen Material %. La documentación anterior la describía "sin costos confidenciales". Confirme con
   el área que es lo esperado para quien la recibe.
3. **Macros habilitados al sincronizar.** Por decisión de operación, el libro se abre con macros activos (como en la interfaz anterior) para no romper su actualización. Un `.xlsm` modificado por un tercero podría ejecutar código con los permisos del usuario. Mitigación: mantener el libro en una carpeta con escritura restringida y, si se comprueba que no necesita macros, usar `--bloquear-macros`.
4. **Credenciales de Snowflake.** No están en el código: las gestiona Excel/ODBC en el equipo. En un servidor use una
   cuenta de servicio con permisos de solo lectura y no comparta el libro fuera de la red.
5. **Dependencias.** Ejecute `pip-audit` en cada despliegue. `openpyxl` está limitado a 3.1.x porque el escritor de
   estilos usa estructuras internas; al subir de versión corra las pruebas.
6. **Permisos de carpetas compartidas.** Cada CEDIS se publica en su carpeta para poder asignar permisos
   por CEDIS; la herramienta no los configura.
7. **Hallazgos Bandit bajos (B110).** Siete `try/except: pass` en limpieza de Excel y conversión de fechas; son
   intencionales (mejor esfuerzo) y no tienen impacto de seguridad.
