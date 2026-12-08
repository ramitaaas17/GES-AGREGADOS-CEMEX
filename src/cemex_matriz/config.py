"""Configuración y rutas del proyecto.

Prioridad: argumento de línea de comandos > variable de entorno > archivo
``config/config.json`` > valor por defecto. No se guardan credenciales aquí.

Variables de entorno reconocidas:
    CEMEX_HOME        raíz del proyecto (por defecto, la carpeta que contiene ``src``)
    CEMEX_FUENTE      libro fuente .xlsm/.xlsx
    CEMEX_OUTPUT      carpeta de salida
    CEMEX_CATALOGOS   JSON de catálogos
    CEMEX_CACHE_DIR   carpeta de caché Parquet
    CEMEX_CONFIG      ruta a un config.json alterno
"""
from __future__ import annotations

import glob
import json
import os
from pathlib import Path


def raiz_proyecto() -> Path:
    env = os.environ.get("CEMEX_HOME")
    if env:
        return Path(env).resolve()
    return Path(__file__).resolve().parents[2]


def cargar_config() -> dict:
    ruta = Path(os.environ.get("CEMEX_CONFIG") or raiz_proyecto() / "config" / "config.json")
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            datos = json.load(f)
        return datos if isinstance(datos, dict) else {}
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def detectar_fuente(explicita: str | None = None) -> Path:
    """Devuelve el libro fuente: argumento > CEMEX_FUENTE > data/Extracci*.xls[xm]."""
    candidato = explicita or os.environ.get("CEMEX_FUENTE")
    if candidato:
        p = Path(candidato).expanduser()
        if not p.is_file():
            raise FileNotFoundError(f"No existe el libro fuente: {p}")
        return p.resolve()
    datos = raiz_proyecto() / "data"
    hallados = sorted(
        (Path(p) for ext in ("*.xlsm", "*.xlsx") for p in glob.glob(str(datos / ext))
         if not Path(p).name.startswith("~$")),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    if not hallados:
        raise FileNotFoundError(f"No hay libro fuente en {datos}. Use --fuente o CEMEX_FUENTE.")
    return hallados[0].resolve()


def carpeta_salida(explicita: str | None = None) -> Path:
    destino = explicita or os.environ.get("CEMEX_OUTPUT") or str(raiz_proyecto() / "output")
    return Path(destino).expanduser().resolve()
