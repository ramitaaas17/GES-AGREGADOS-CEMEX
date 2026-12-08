"""Actualización de consultas Snowflake del libro fuente (solo Windows con Excel).

Automatiza Excel por COM: abre el libro, ejecuta ``RefreshAll`` y lo guarda. Por eso
requiere Windows, Microsoft Excel instalado y credenciales de Snowflake ya
autenticadas para el usuario que ejecuta el proceso. No funciona en Linux ni en
contenedores; allí se debe entregar el libro ya actualizado.

Macros:
  * Por defecto el libro se abre con los macros HABILITADOS, igual que la interfaz
    anterior, por si el libro depende de ellos para actualizar. Quien necesite
    abrirlo sin macros puede usar ``bloquear_macros=True`` (--bloquear-macros).
  * Antes de guardar se conserva una copia del libro (``.backup``).
  * Hay un tiempo máximo; al vencer se cierra solo el proceso de Excel iniciado
    por esta herramienta, nunca otras instancias del usuario.
"""
from __future__ import annotations

import logging
import os
import shutil
import subprocess  # nosec B404
import sys
import threading
from pathlib import Path

from . import cache as _cache

log = logging.getLogger(__name__)

MSO_AUTOMATION_SECURITY_LOW = 1
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3


class SyncNoDisponible(RuntimeError):
    pass


def disponible() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        return False


def _respaldar(fuente: Path) -> Path:
    destino = fuente.parent / ".backup"
    destino.mkdir(exist_ok=True)
    copia = destino / fuente.name
    shutil.copy2(fuente, copia)
    return copia


def _refrescar(fuente: Path, bloquear_macros: bool, estado: dict) -> None:
    import pythoncom
    import win32com.client
    import win32process

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")  # instancia propia, no reutiliza la del usuario
        try:
            _, estado["pid"] = win32process.GetWindowThreadProcessId(excel.Hwnd)
        except Exception:
            estado["pid"] = None
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        excel.AskToUpdateLinks = False
        try:
            excel.AutomationSecurity = (
                MSO_AUTOMATION_SECURITY_FORCE_DISABLE if bloquear_macros else MSO_AUTOMATION_SECURITY_LOW
            )
        except Exception:
            pass
        wb = excel.Workbooks.Open(
            Filename=str(fuente), UpdateLinks=0, ReadOnly=False, IgnoreReadOnlyRecommended=True
        )
        for i in range(1, wb.Connections.Count + 1):
            conn = wb.Connections.Item(i)
            if hasattr(conn, "OLEDBConnection"):
                conn.OLEDBConnection.BackgroundQuery = False
        wb.RefreshAll()
        excel.CalculateUntilAsyncQueriesDone()
        wb.Save()
    except Exception as exc:
        estado["error"] = exc
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def _matar_excel(pid) -> None:
    if not pid:
        return
    try:
        import psutil
        psutil.Process(pid).kill()
    except Exception:
        subprocess.run(["taskkill", "/PID", str(int(pid)), "/F"], check=False, capture_output=True)  # nosec B603 B607 - pid numérico propio


def sincronizar(fuente: str | os.PathLike, timeout: int = 1800, bloquear_macros: bool = False) -> None:
    """Refresca las consultas Snowflake del libro. Lanza excepción si falla."""
    if not disponible():
        raise SyncNoDisponible(
            "La sincronización con Snowflake requiere Windows, Microsoft Excel y pywin32 "
            "(pip install pywin32). Entregue el libro ya actualizado o use --sin-sync."
        )
    fuente = Path(fuente).resolve()
    if not fuente.is_file():
        raise FileNotFoundError(f"Libro fuente no encontrado: {fuente}")

    copia = _respaldar(fuente)
    log.info("Respaldo del libro: %s", copia)
    log.info("Actualizando consultas Snowflake (máx. %ss)...", timeout)

    estado: dict = {}
    hilo = threading.Thread(target=_refrescar, args=(fuente, bloquear_macros, estado), daemon=True)
    hilo.start()
    hilo.join(timeout)
    if hilo.is_alive():
        _matar_excel(estado.get("pid"))
        raise TimeoutError(f"La actualización excedió {timeout}s y se canceló (el libro original se conservó).")
    if "error" in estado:
        raise RuntimeError(f"Excel/Snowflake reportó un error: {estado['error']}")

    _cache.invalidar(fuente)
    log.info("Snowflake sincronizado.")
