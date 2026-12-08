"""Interfaz de línea de comandos (sin interfaz gráfica, apta para servidores).

Códigos de salida:
    0  éxito
    1  error de uso, configuración o datos de entrada
    2  la generación falló en uno o más CEDIS
    3  la publicación falló en uno o más archivos
    4  la sincronización con Snowflake falló y se pidió --sync-estricto
  130  interrumpido por el usuario
"""
from __future__ import annotations

import argparse
import json
import logging
import os
import re
import sys
import tempfile
import time
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

from . import __version__
from . import config as cfg

log = logging.getLogger("cemex_matriz")

OK, ERR_USO, ERR_GENERACION, ERR_PUBLICACION, ERR_SYNC = 0, 1, 2, 3, 4
RE_CEDIS = re.compile(r"[A-Za-z0-9][A-Za-z0-9_-]{0,19}")
FORMATOS = ["archivos_por_cedis", "consolidado", "por_cedis", "por_sociedad", "hibrido"]


class ErrorUso(Exception):
    """Error atribuible a los argumentos o a los datos de entrada."""


# ----------------------------------------------------------------------------
# utilidades
# ----------------------------------------------------------------------------
def _configurar_logging(nivel: str, archivo: str | None) -> None:
    handlers: list[logging.Handler] = [logging.StreamHandler(sys.stderr)]
    if archivo:
        from logging.handlers import RotatingFileHandler
        Path(archivo).parent.mkdir(parents=True, exist_ok=True)
        handlers.append(RotatingFileHandler(archivo, maxBytes=5_000_000, backupCount=5, encoding="utf-8"))
    logging.basicConfig(
        level=getattr(logging, nivel.upper()),
        format="%(asctime)s %(levelname)-7s %(message)s",
        handlers=handlers,
        force=True,
    )


def _normalizar_cedis(valores: list[str] | None) -> list[str] | None:
    """None = todos los CEDIS. Acepta separadores por coma/espacio y valida el formato."""
    if not valores:
        return None
    salida: list[str] = []
    for bruto in valores:
        for parte in re.split(r"[,\s;]+", bruto.strip()):
            if not parte:
                continue
            if parte.upper() == "TODOS":
                return None
            if not RE_CEDIS.fullmatch(parte):
                raise ErrorUso(f"Código de CEDIS no válido: {parte!r} (solo letras, números, '_' y '-')")
            salida.append(parte.upper())
    return sorted(set(salida)) or None


@contextmanager
def _bloqueo(carpeta: Path, nombre: str = ".cemex_matriz.lock", caduca_s: int = 6 * 3600):
    """Evita dos generaciones simultáneas sobre la misma carpeta de salida."""
    carpeta.mkdir(parents=True, exist_ok=True)
    ruta = carpeta / nombre
    for _ in range(2):
        try:
            fd = os.open(ruta, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            with os.fdopen(fd, "w") as f:
                f.write(f"{os.getpid()} {datetime.now().isoformat(timespec='seconds')}\n")
            break
        except FileExistsError:
            try:
                if time.time() - ruta.stat().st_mtime > caduca_s:
                    log.warning("Se elimina un bloqueo antiguo: %s", ruta)
                    ruta.unlink()
                    continue
            except FileNotFoundError:
                continue
            raise ErrorUso(f"Ya hay otra generación en curso ({ruta}). Si es un error, elimine ese archivo.")
    try:
        yield
    finally:
        try:
            ruta.unlink()
        except OSError:
            pass


def _area_local() -> Path:
    base = os.environ.get("CEMEX_TMP")
    if not base:
        local = os.environ.get("LOCALAPPDATA")
        base = os.path.join(local, "CEMEXMatrices") if local else os.path.join(tempfile.gettempdir(), "cemex_matrices")
    p = Path(base)
    p.mkdir(parents=True, exist_ok=True)
    return p


def _destino_publicacion(args) -> Path | None:
    if args.no_publicar:
        return None
    if args.publicar_en:
        return Path(args.publicar_en).expanduser()
    conf = cfg.cargar_config().get("onedrive_matrices", {})
    if conf.get("habilitado") and conf.get("destino"):
        return Path(conf["destino"]).expanduser()
    return None


# ----------------------------------------------------------------------------
# comandos
# ----------------------------------------------------------------------------
def cmd_generar(args) -> int:
    from . import engine

    t0 = time.perf_counter()
    fuente = cfg.detectar_fuente(args.fuente)
    salida = cfg.carpeta_salida(args.output)
    cedis = _normalizar_cedis(args.cedis)
    if args.sin_master and args.sin_cliente and not args.powerbi:
        raise ErrorUso("No hay nada que generar: --sin-master y --sin-cliente sin --powerbi.")

    estado_sync = "omitida"
    from . import sync_snowflake
    if args.sin_sync:
        log.info("Sincronización Snowflake omitida (--sin-sync).")
    elif not sync_snowflake.disponible():
        log.info("Sincronización Snowflake no disponible en este equipo (requiere Windows + Excel); se usa el libro actual.")
    else:
        try:
            sync_snowflake.sincronizar(fuente, timeout=args.sync_timeout, bloquear_macros=args.bloquear_macros)
            estado_sync = "ok"
        except Exception as exc:
            if args.sync_estricto:
                log.error("Sincronización Snowflake fallida: %s", exc)
                return ERR_SYNC
            log.warning("Sincronización Snowflake no completada, se usan los datos locales: %s", exc)
            estado_sync = "fallida"

    log.info("Fuente: %s", fuente)
    t = time.perf_counter()
    datos = engine.cargar_excel(str(fuente), force_refresh=args.refrescar_cache)
    t_carga = time.perf_counter() - t

    t = time.perf_counter()
    df, df_mp, df_flete, df_traope, df_contratos = engine.procesar_datos(
        datos, cedis=cedis, modo_a=True, filtro_traope=args.filtro_traope
    )
    t_cruce = time.perf_counter() - t
    if df.empty:
        raise ErrorUso("No hay datos vigentes para los CEDIS solicitados.")

    existentes = set(df["Centro"].astype(str).str.strip().str.upper())
    if cedis:
        faltan = sorted(set(cedis) - existentes)
        if faltan:
            log.warning("CEDIS sin datos vigentes (se omiten): %s", ", ".join(faltan))
    log.info("Matriz: %d filas, %d CEDIS", len(df), len(existentes))

    destino_pub = _destino_publicacion(args) if args.formato == "archivos_por_cedis" else None
    area = None
    out_dir = str(salida)
    if destino_pub is not None:
        import tempfile as _tf
        area = _tf.TemporaryDirectory(prefix="generacion_", dir=_area_local())
        out_dir = area.name

    t = time.perf_counter()
    try:
        with _bloqueo(salida):
            resultado = engine.escribir_excel(
                df, cedis, out_dir, [df_mp, df_flete, df_traope, df_contratos],
                filtro_traope=args.filtro_traope, formato_hojas=args.formato,
                generar_master=not args.sin_master, generar_cliente=not args.sin_cliente,
                exportar_powerbi=args.powerbi, workers=args.workers,
                progreso=(lambda m: log.info(m)) if args.verbose else None,
            )
            t_escritura = time.perf_counter() - t

            publicados = None
            if destino_pub is not None:
                publicados = _publicar(out_dir, destino_pub, not args.sin_master, not args.sin_cliente)
    except RuntimeError as exc:  # fallos por CEDIS
        log.error("%s", exc)
        return ERR_GENERACION
    finally:
        if area is not None:
            area.cleanup()

    if args.publicar_champions:
        res = engine.publicar_matrices_champions(df, args.publicar_champions, cedis_list=cedis)
        log.info("Champions: %d CEDIS, %d rutas -> %s", res["total_cedis"], res["total_rutas"], res["ruta"])

    resumen = {
        "version": __version__,
        "fuente": str(fuente),
        "salida": str(destino_pub or resultado),
        "cedis": len(existentes),
        "filas": int(len(df)),
        "sync_snowflake": estado_sync,
        "segundos": {
            "carga": round(t_carga, 2), "cruce": round(t_cruce, 2),
            "escritura": round(t_escritura, 2), "total": round(time.perf_counter() - t0, 2),
        },
    }
    if publicados is not None:
        resumen["publicacion"] = publicados
    log.info("Listo en %.1fs (carga %.1f, cruce %.1f, escritura %.1f)",
             resumen["segundos"]["total"], t_carga, t_cruce, t_escritura)
    if args.json:
        print(json.dumps(resumen, ensure_ascii=False))
    if publicados and publicados["errores"]:
        return ERR_PUBLICACION
    return OK


def _publicar(origen_base: str, destino: Path, master: bool, cliente: bool) -> dict:
    from .publicar_onedrive import sincronizar as publicar

    if not destino.is_dir():
        raise ErrorUso(f"La carpeta de publicación no existe: {destino}")
    registros = _area_local() / "registros"
    registros.mkdir(exist_ok=True)
    filas = []
    for version, activa in (("ClienteFinal", cliente), ("Master", master)):
        if not activa:
            continue
        carpeta_final = destino / version
        carpeta_final.mkdir(exist_ok=True)
        registro = registros / f"{version}_{datetime.now():%Y%m%d_%H%M%S_%f}.csv"
        filas.extend(publicar(os.path.join(origen_base, version), carpeta_final, registro))
    errores = [f for f in filas if f[2] == "error"]
    for f in errores:
        log.error("Publicación fallida %s: %s", f[1], f[3])
    log.info("Publicación: %d archivos, %d errores -> %s", len(filas), len(errores), destino)
    return {"destino": str(destino), "archivos": len(filas), "errores": len(errores)}


def cmd_cedis(args) -> int:
    from . import engine

    datos = engine.cargar_excel(str(cfg.detectar_fuente(args.fuente)), force_refresh=False)
    centros = sorted(
        {str(c).strip().upper() for c in datos["PVTA_MAT VK13"]["Centro"].dropna() if str(c).strip()}
    )
    print("\n".join(centros))
    return OK


def cmd_sync(args) -> int:
    from . import sync_snowflake

    fuente = cfg.detectar_fuente(args.fuente)
    try:
        sync_snowflake.sincronizar(fuente, timeout=args.timeout, bloquear_macros=args.bloquear_macros)
    except Exception as exc:
        log.error("Sincronización fallida: %s", exc)
        return ERR_SYNC
    return OK


def cmd_catalogos(args) -> int:
    from . import catalogos

    catalogos.compilar_catalogos(args.origen, args.destino)
    return OK


def cmd_verificar(args) -> int:
    """Comprobación de entorno: útil como health-check en servidores o contenedores."""
    from . import catalogos, sync_snowflake

    problemas = 0

    def linea(ok, texto):
        nonlocal problemas
        print(("[OK]   " if ok else "[FALLA]") + " " + texto)
        problemas += 0 if ok else 1

    print(f"cemex-matriz {__version__} | Python {sys.version.split()[0]} | {sys.platform}")
    try:
        fuente = cfg.detectar_fuente(args.fuente)
        linea(True, f"Libro fuente: {fuente}")
        from . import engine
        import pandas as pd
        hojas = pd.ExcelFile(fuente).sheet_names
        faltan = [h for h in engine.HOJAS_REQUERIDAS if h not in hojas]
        linea(not faltan, "Hojas requeridas" + (f" (faltan {faltan})" if faltan else ""))
    except Exception as exc:
        linea(False, f"Libro fuente: {exc}")
    cat = catalogos.cargar_catalogos()
    linea(bool(cat["cedis"]), f"Catálogos: {len(cat['cedis'])} CEDIS, {len(cat['destinos'])} destinos")
    salida = cfg.carpeta_salida(args.output)
    try:
        salida.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=salida):
            pass
        linea(True, f"Escritura en salida: {salida}")
    except OSError as exc:
        linea(False, f"Escritura en salida {salida}: {exc}")
    print(f"[INFO] Sincronización Snowflake disponible: {'sí' if sync_snowflake.disponible() else 'no (requiere Windows + Excel)'}")
    return OK if problemas == 0 else ERR_USO


# ----------------------------------------------------------------------------
# parser
# ----------------------------------------------------------------------------
def construir_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="cemex-matriz",
        description="CEMEX Agregados: generador de matrices de precios y gobernanza.",
    )
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    comun = argparse.ArgumentParser(add_help=False)
    comun.add_argument("--fuente", help="Libro fuente .xlsm/.xlsx (por defecto, el más reciente en data/ o CEMEX_FUENTE).")
    comun.add_argument("--log-nivel", default="INFO", choices=["DEBUG", "INFO", "WARNING", "ERROR"])
    comun.add_argument("--log-archivo", help="Escribe también el log en este archivo (rotativo).")

    sub = p.add_subparsers(dest="comando", required=True)

    g = sub.add_parser("generar", parents=[comun], help="Genera las matrices.")
    g.add_argument("--cedis", nargs="*", metavar="CEDIS",
                   help="Uno o varios CEDIS (D836 DW66 o D836,DW66). Sin valor o 'TODOS': todos.")
    g.add_argument("--filtro-traope", default="2024", choices=["2024", "2029", "todos"],
                   help="Vigencia de contratos de compra (por defecto 2024).")
    g.add_argument("--formato", default="archivos_por_cedis", choices=FORMATOS,
                   help="Organización de pestañas/archivos (por defecto archivos_por_cedis).")
    g.add_argument("--sin-master", action="store_true", help="No genera la versión Master (interna).")
    g.add_argument("--sin-cliente", action="store_true", help="No genera la versión Cliente Final.")
    g.add_argument("--powerbi", action="store_true", help="Genera también la base y el proyecto Power BI.")
    g.add_argument("--output", help="Carpeta de salida (por defecto output/ o CEMEX_OUTPUT).")
    g.add_argument("--workers", type=int, help="Procesos en paralelo (por defecto min(CPU, 4)). Use 1 para serie.")
    g.add_argument("--refrescar-cache", action="store_true", help="Ignora el caché y relee el Excel fuente.")
    g.add_argument("--sin-sync", action="store_true",
                   help="No actualiza Snowflake antes de generar (por defecto sí, si hay Windows + Excel).")
    g.add_argument("--sync-estricto", action="store_true", help="Falla (código 4) si la sincronización no se completa.")
    g.add_argument("--sync-timeout", type=int, default=1800, help="Segundos máximos de sincronización (1800).")
    g.add_argument("--bloquear-macros", action="store_true", help="Abre el libro sin macros durante la sincronización.")
    g.add_argument("--publicar-en", metavar="CARPETA", help="Copia los resultados a esta carpeta (p. ej. OneDrive sincronizado).")
    g.add_argument("--no-publicar", action="store_true", help="Ignora la publicación configurada en config/config.json.")
    g.add_argument("--publicar-champions", metavar="CARPETA", help="Publica matrices Cliente Final por CEDIS en una carpeta compartida.")
    g.add_argument("--json", action="store_true", help="Imprime un resumen JSON en stdout.")
    g.add_argument("-v", "--verbose", action="store_true", help="Muestra el avance por CEDIS.")
    g.set_defaults(func=cmd_generar)

    c = sub.add_parser("cedis", parents=[comun], help="Lista los CEDIS disponibles en el libro fuente.")
    c.set_defaults(func=cmd_cedis)

    s = sub.add_parser("sync", parents=[comun], help="Solo actualiza las consultas Snowflake (Windows + Excel).")
    s.add_argument("--timeout", type=int, default=1800)
    s.add_argument("--bloquear-macros", action="store_true", help="Abre el libro sin macros.")
    s.set_defaults(func=cmd_sync)

    k = sub.add_parser("catalogos", parents=[comun], help="Regenera data/catalogos_maestros.json desde un libro.")
    k.add_argument("--origen", required=True, help="Libro con las hojas 'Listado CEDIS' y 'Clientes'.")
    k.add_argument("--destino", help="JSON de salida (por defecto data/catalogos_maestros.json).")
    k.set_defaults(func=cmd_catalogos)

    v = sub.add_parser("verificar", parents=[comun], help="Comprueba fuente, catálogos y permisos de escritura.")
    v.add_argument("--output")
    v.set_defaults(func=cmd_verificar)
    return p


def main(argv: list[str] | None = None) -> int:
    args = construir_parser().parse_args(argv)
    _configurar_logging(args.log_nivel, args.log_archivo)
    try:
        return args.func(args)
    except ErrorUso as exc:
        log.error("%s", exc)
        return ERR_USO
    except (FileNotFoundError, ValueError) as exc:
        log.error("%s", exc)
        return ERR_USO
    except KeyboardInterrupt:
        log.error("Interrumpido por el usuario.")
        return 130
    except Exception:
        log.exception("Error inesperado")
        return ERR_GENERACION


if __name__ == "__main__":
    sys.exit(main())
