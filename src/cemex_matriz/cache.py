"""Caché de lectura del libro fuente en formato Parquet.

Sustituye al caché anterior basado en ``pickle``: deserializar un pickle puede
ejecutar código arbitrario si alguien reemplaza el archivo. Parquet solo
contiene datos.

El caché es válido únicamente si coinciden tamaño y fecha de modificación del
libro fuente y la versión del esquema. Cualquier problema al leerlo se trata
como "caché inexistente" y se vuelve a leer el Excel.
"""
from __future__ import annotations

import hashlib
import json
import logging
import os
import tempfile
from pathlib import Path

import pandas as pd

ESQUEMA = 1
log = logging.getLogger(__name__)


def _huella(fuente: Path) -> dict:
    st = fuente.stat()
    return {"esquema": ESQUEMA, "size": st.st_size, "mtime_ns": st.st_mtime_ns}


def directorio_cache(fuente: Path) -> Path:
    """Carpeta local (fuera de OneDrive) por libro fuente.

    OneDrive bloquea renombrar o borrar carpetas que está sincronizando (WinError 5), así que
    el caché vive en %LOCALAPPDATA% (o CEMEX_CACHE_DIR / el temporal del sistema).
    """
    base = os.environ.get("CEMEX_CACHE_DIR")
    if not base:
        local = os.environ.get("LOCALAPPDATA")
        base = os.path.join(local, "CEMEXMatrices", "cache") if local else os.path.join(tempfile.gettempdir(), "cemex_cache")
    clave = hashlib.sha256(str(fuente.resolve()).lower().encode("utf-8")).hexdigest()[:16]
    return Path(base) / clave


def leer(fuente: str | os.PathLike, hojas: list[str]) -> dict[str, pd.DataFrame] | None:
    fuente = Path(fuente)
    cache = directorio_cache(fuente)
    manifiesto = cache / "manifest.json"
    try:
        meta = json.loads(manifiesto.read_text(encoding="utf-8"))
        if meta.get("huella") != _huella(fuente) or sorted(meta.get("hojas", {})) != sorted(hojas):
            return None
        return {h: pd.read_parquet(cache / meta["hojas"][h]) for h in hojas}
    except Exception as exc:  # caché ausente, corrupto o de otra versión
        log.debug("Caché no utilizable: %s", exc)
        return None


def _escribir_atomico(destino: Path, escribir) -> None:
    fd, tmp = tempfile.mkstemp(prefix="." + destino.name + "_", suffix=".tmp", dir=destino.parent)
    os.close(fd)
    try:
        escribir(tmp)
        os.replace(tmp, destino)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def escribir(fuente: str | os.PathLike, datos: dict[str, pd.DataFrame]) -> None:
    """Escribe el caché; un fallo nunca interrumpe la generación.

    Primero se invalida el manifiesto, luego se escribe cada hoja y al final el manifiesto
    nuevo: si algo falla a la mitad, el caché queda inválido (nunca mezclado).
    """
    fuente = Path(fuente)
    cache = directorio_cache(fuente)
    try:
        cache.mkdir(parents=True, exist_ok=True)
        manifiesto = cache / "manifest.json"
        manifiesto.unlink(missing_ok=True)
        nombres = {}
        for i, (hoja, df) in enumerate(datos.items()):
            nombres[hoja] = f"hoja_{i}.parquet"
            _escribir_atomico(cache / nombres[hoja], lambda ruta, df=df: df.to_parquet(ruta, index=False))
        contenido = json.dumps({"huella": _huella(fuente), "hojas": nombres}, ensure_ascii=False)
        _escribir_atomico(manifiesto, lambda ruta: Path(ruta).write_text(contenido, encoding="utf-8"))
    except Exception as exc:
        log.warning("No se pudo escribir el caché (se continúa sin él): %s", exc)


def invalidar(fuente: str | os.PathLike) -> None:
    try:
        (directorio_cache(Path(fuente)) / "manifest.json").unlink(missing_ok=True)
    except OSError as exc:
        log.warning("No se pudo invalidar el caché: %s", exc)
