"""Publicacion local de matrices completas; OneDrive realiza la sincronizacion remota."""
import csv
import os
from pathlib import Path
import shutil
import tempfile
import time
from datetime import datetime
from zipfile import ZipFile


REINTENTOS = 4
ESPERA_S = 2  # 2 s, 4 s, 6 s entre intentos
_ERRORES_BLOQUEO = {32, 33, 5, 1175, 1176, 1177}  # en uso, bloqueado, acceso denegado, ReplaceFile


def _es_bloqueo(exc):
    return getattr(exc, 'winerror', None) in _ERRORES_BLOQUEO or isinstance(exc, PermissionError)


def _colocar(temporal, objetivo, existente):
    # Windows ReplaceFile conserva la identidad del archivo existente sin borrarlo antes.
    if existente and os.name == 'nt':
        import ctypes
        from ctypes import wintypes
        reemplazar = ctypes.WinDLL('kernel32', use_last_error=True).ReplaceFileW
        reemplazar.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD, wintypes.LPVOID, wintypes.LPVOID]
        reemplazar.restype = wintypes.BOOL
        if not reemplazar(str(objetivo.resolve()), str(Path(temporal).resolve()), None, 0, None, None):
            raise ctypes.WinError(ctypes.get_last_error())
    elif existente:
        os.replace(temporal, objetivo)
    else:
        # rename en Windows falla si otro proceso acaba de crear el destino.
        os.rename(temporal, objetivo)


def sincronizar(origen, destino, registro):
    origen, destino = Path(origen), Path(destino)
    if not destino.is_dir():
        raise ValueError(f'La carpeta sincronizada no existe: {destino}')
    if origen.resolve().drive.lower() != destino.resolve().drive.lower():
        raise ValueError('El area local y OneDrive deben estar en la misma unidad para reemplazo seguro.')
    resultados = []
    for archivo in sorted(origen.glob('*.xlsx')):
        temporal = None
        estado = 'error'
        detalle = ''
        try:
            if archivo.name.startswith('~$'):
                continue
            with ZipFile(archivo) as libro:
                if libro.testzip() is not None or 'xl/workbook.xml' not in libro.namelist():
                    raise ValueError('Excel incompleto o danado')
            objetivo = destino / archivo.name
            if objetivo.resolve() == archivo.resolve():
                raise ValueError('Origen y destino son el mismo archivo')
            existente = objetivo.exists()
            fd, temporal = tempfile.mkstemp(prefix='.' + archivo.stem + '_', suffix='.tmp', dir=archivo.parent)
            with os.fdopen(fd, 'wb') as salida, archivo.open('rb') as entrada:
                shutil.copyfileobj(entrada, salida)
                salida.flush()
                os.fsync(salida.fileno())
            # Reintentos: OneDrive o un antivirus pueden bloquear el archivo unos segundos.
            # Si sigue bloqueado (p. ej. abierto en Excel) se reporta y se continúa con los demás.
            for intento in range(REINTENTOS):
                try:
                    _colocar(temporal, objetivo, existente)
                    break
                except OSError as exc:
                    if not _es_bloqueo(exc) or intento == REINTENTOS - 1:
                        if _es_bloqueo(exc):
                            raise OSError(f'{objetivo.name} está abierto en otro programa (cierre el archivo en Excel y vuelva a ejecutar)') from exc
                        raise
                    time.sleep(ESPERA_S * (intento + 1))
                    existente = objetivo.exists()
            temporal = None
            estado = 'actualizado' if existente else 'agregado'
        except Exception as exc:
            detalle = str(exc)
        finally:
            if temporal and Path(temporal).exists():
                try:
                    Path(temporal).unlink()
                except OSError:
                    pass
        resultados.append((datetime.now().isoformat(timespec='seconds'), archivo.name, estado, detalle))
    with Path(registro).open('w', newline='', encoding='utf-8-sig') as salida:
        writer = csv.writer(salida)
        writer.writerow(['fecha', 'archivo', 'estado', 'detalle'])
        writer.writerows(resultados)
    return resultados
