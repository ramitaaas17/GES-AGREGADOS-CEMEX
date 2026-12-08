"""Catálogos maestros (Listado CEDIS y Clientes) en formato JSON.

Antes se guardaban con ``pickle``; JSON no puede ejecutar código al cargarse.
Para regenerarlos desde el libro de catálogos use:

    cemex-matriz catalogos --origen RUTA_AL_LIBRO.xlsx
"""
from __future__ import annotations

import json
import logging
import os
from pathlib import Path

log = logging.getLogger(__name__)

VACIO = {"cedis": {}, "destinos": {}}


def ruta_por_defecto() -> Path:
    env = os.environ.get("CEMEX_CATALOGOS")
    if env:
        return Path(env)
    from .config import raiz_proyecto
    return raiz_proyecto() / "data" / "catalogos_maestros.json"


def normalizar_clave(val) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s.upper()


def cargar_catalogos(ruta: str | os.PathLike | None = None) -> dict:
    ruta = Path(ruta) if ruta else ruta_por_defecto()
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            datos = json.load(f)
        if not isinstance(datos, dict):
            raise ValueError("estructura inesperada")
        return {"cedis": dict(datos.get("cedis", {})), "destinos": dict(datos.get("destinos", {}))}
    except FileNotFoundError:
        log.warning("Catálogos no encontrados en %s; se omiten los nombres de CEDIS/destinos.", ruta)
    except Exception as exc:
        log.warning("No se pudieron leer los catálogos (%s): %s", ruta, exc)
    return {"cedis": {}, "destinos": {}}


def compilar_catalogos(origen: str | os.PathLike, destino: str | os.PathLike | None = None) -> dict:
    """Lee las hojas 'Listado CEDIS' y 'Clientes' de un libro y escribe el JSON."""
    import openpyxl

    origen = Path(origen)
    if not origen.is_file():
        raise FileNotFoundError(f"No se encontró el libro de catálogos: {origen}")
    destino = Path(destino) if destino else ruta_por_defecto()

    wb = openpyxl.load_workbook(origen, read_only=True, data_only=True)
    try:
        map_cedis: dict[str, str] = {}
        if "Listado CEDIS" in wb.sheetnames:
            for r in wb["Listado CEDIS"].iter_rows(min_row=2, values_only=True):
                if r and len(r) >= 2 and r[0] is not None:
                    clave, nombre = normalizar_clave(r[0]), str(r[1] or "").strip()
                    if clave and nombre:
                        map_cedis[clave] = nombre
        else:
            log.warning("No se encontró la pestaña 'Listado CEDIS'.")

        map_destinos: dict[str, str] = {}
        if "Clientes" in wb.sheetnames:
            ws = wb["Clientes"]
            cab = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
            headers = [str(c or "").replace("\u202a", "").replace("\u202c", "").strip().upper() for c in cab]

            def idx(nombres, defecto):
                for n in nombres:
                    if n in headers:
                        return headers.index(n)
                return defecto

            i_fc = idx(["FRENTE CLAVE"], 12)
            i_fn = idx(["FRENTE"], 13)
            i_dc = idx(["DESTINATARIO DE MERCANCIA CLAVE", "DESTINATARIO DE MERCANCÍA CLAVE"], 8)
            i_dn = idx(["DESTINATARIO DE MERCANCIA", "DESTINATARIO DE MERCANCÍA"], 9)

            for r in ws.iter_rows(min_row=2, values_only=True):
                if not r:
                    continue
                for i_c, i_n in ((i_fc, i_fn), (i_dc, i_dn)):
                    if len(r) > i_c and r[i_c] is not None:
                        clave = normalizar_clave(r[i_c])
                        nombre = str(r[i_n] or "").strip() if len(r) > i_n and r[i_n] is not None else ""
                        if clave and nombre and clave not in map_destinos:
                            map_destinos[clave] = nombre
        else:
            log.warning("No se encontró la pestaña 'Clientes'.")
    finally:
        wb.close()

    catalogos = {"cedis": map_cedis, "destinos": map_destinos}
    destino.parent.mkdir(parents=True, exist_ok=True)
    tmp = destino.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(catalogos, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, destino)
    log.info("Catálogos guardados en %s (%d CEDIS, %d destinos).", destino, len(map_cedis), len(map_destinos))
    return catalogos
