import os
import sys
import re
import glob
import time
import logging
from datetime import datetime, date
from pathlib import Path
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter
from openpyxl.styles.cell_style import StyleArray
from openpyxl.styles.numbers import BUILTIN_FORMATS_REVERSE, BUILTIN_FORMATS_MAX_SIZE
from copy import copy

from . import cache as _cache
from . import catalogos as _catalogos

# La configuración de logging la define la CLI (una librería no debe llamar a basicConfig).

# Expresión regular para eliminar caracteres de control ilegales en XML/Excel (evita error de recuperación de Excel)
RE_ILLEGAL_XML = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x84\x86-\x9f]')

def sanitize_xml(val):
    """Limpia caracteres de control invisibles que corrompen el XML de Excel."""
    if isinstance(val, str):
        val = RE_ILLEGAL_XML.sub('', val)
        if val.startswith('='):
            val = "'" + val  # evita que el dato se evalúe como fórmula en Excel
    return val

def sanitize_sheet_name(name, default="Hoja"):
    """Garantiza que el nombre de pestaña cumpla con las reglas estrictas de Excel (max 31 chars, sin caracteres prohibidos)."""
    if not name:
        return default
    clean = re.sub(r'[\\/*?:\[\]]', '_', str(name).strip())
    clean = clean[:31].strip()
    return clean or default

# =============================================================================
# PALETA DE COLORES CORPORATIVA CEMEX
# =============================================================================
CLR_NAVY        = '002D72'  # Azul CEMEX Principal
CLR_BLUE_ACCENT = '005A9C'  # Azul Secundario
CLR_VENTA       = 'BDD7EE'  # Azul claro - columnas de venta
CLR_COSTO       = 'FCE4D6'  # Salmón claro - columnas de costo
CLR_GOB         = 'E7E6E6'  # Gris plata - gobernanza y autorizaciones
CLR_VAL         = 'E2EFDA'  # Verde claro - validaciones de margen
CLR_CONTRATO    = 'FFF2CC'  # Amarillo claro - contratos de venta
CLR_WARN        = 'FFFF00'  # Amarillo alerta - diferencia > 1
CLR_RED         = 'FFC7CE'  # Rojo suave - alerta nacional / fuera de rango
CLR_DARK_RED    = '9C0006'  # Texto rojo oscuro
CLR_ORANGE      = 'FCE4D6'  # Naranja suave - dato faltante
CLR_GREEN       = 'C6EFCE'  # Verde éxito - Champion
CLR_DARK_GREEN  = '006100'  # Texto verde oscuro
CLR_REGIONAL    = 'FFF2CC'  # Amarillo suave - Regional
CLR_DARK_YEL    = '9C6500'  # Texto amarillo oscuro
CLR_HEADER      = 'D9D9D9'  # Gris - encabezados normales
CLR_CARD_BG     = 'F8FAFC'  # Fondo tarjetas KPI
CLR_CARD_BOR    = 'CBD5E1'  # Borde tarjetas
CLR_WHITE       = 'FFFFFF'

FILL_NAVY       = PatternFill(start_color=CLR_NAVY, end_color=CLR_NAVY, fill_type='solid')
FILL_BLUE_ACC   = PatternFill(start_color=CLR_BLUE_ACCENT, end_color=CLR_BLUE_ACCENT, fill_type='solid')
FILL_VENTA      = PatternFill(start_color=CLR_VENTA, end_color=CLR_VENTA, fill_type='solid')
FILL_COSTO      = PatternFill(start_color=CLR_COSTO, end_color=CLR_COSTO, fill_type='solid')
FILL_GOB        = PatternFill(start_color=CLR_GOB, end_color=CLR_GOB, fill_type='solid')
FILL_VAL        = PatternFill(start_color=CLR_VAL, end_color=CLR_VAL, fill_type='solid')
FILL_CONTRATO   = PatternFill(start_color=CLR_CONTRATO, end_color=CLR_CONTRATO, fill_type='solid')
FILL_WARN       = PatternFill(start_color=CLR_WARN, end_color=CLR_WARN, fill_type='solid')
FILL_RED        = PatternFill(start_color=CLR_RED, end_color=CLR_RED, fill_type='solid')
FILL_ORANGE     = PatternFill(start_color=CLR_ORANGE, end_color=CLR_ORANGE, fill_type='solid')
FILL_GREEN      = PatternFill(start_color=CLR_GREEN, end_color=CLR_GREEN, fill_type='solid')
FILL_REGIONAL   = PatternFill(start_color=CLR_REGIONAL, end_color=CLR_REGIONAL, fill_type='solid')
FILL_HEADER     = PatternFill(start_color=CLR_HEADER, end_color=CLR_HEADER, fill_type='solid')
FILL_CARD_BG    = PatternFill(start_color=CLR_CARD_BG, end_color=CLR_CARD_BG, fill_type='solid')
FILL_WHITE      = PatternFill(start_color=CLR_WHITE, end_color=CLR_WHITE, fill_type='solid')

FONT_WHITE_HERO = Font(color=CLR_WHITE, bold=True, name='Segoe UI', size=13)
FONT_WHITE_SUB  = Font(color='CBD5E1', bold=False, name='Segoe UI', size=8.5)
FONT_WHITE_BOLD = Font(color=CLR_WHITE, bold=True, name='Calibri', size=10)
FONT_BLACK_BOLD = Font(color='000000', bold=True, name='Calibri', size=10)
FONT_NORMAL     = Font(color='000000', name='Calibri', size=9)
FONT_KPI_TITLE  = Font(color='475569', bold=True, name='Segoe UI', size=7.5)
FONT_KPI_VAL    = Font(color=CLR_NAVY, bold=True, name='Segoe UI', size=16)
FONT_KPI_SUB    = Font(color='64748B', bold=False, name='Segoe UI', size=7)

ALIGN_CENTER    = Alignment(horizontal='center', vertical='center')
ALIGN_LEFT      = Alignment(horizontal='left', vertical='center')
ALIGN_RIGHT     = Alignment(horizontal='right', vertical='center')

THIN_BORDER = Border(
    left=Side(style='thin', color='CBD5E1'), 
    right=Side(style='thin', color='CBD5E1'), 
    top=Side(style='thin', color='CBD5E1'), 
    bottom=Side(style='thin', color='CBD5E1')
)

CARD_BORDER = Border(
    left=Side(style='thin', color=CLR_CARD_BOR), 
    right=Side(style='thin', color=CLR_CARD_BOR), 
    top=Side(style='thin', color=CLR_CARD_BOR), 
    bottom=Side(style='thin', color=CLR_CARD_BOR)
)

# =============================================================================
# FUNCIONES DE CÁLCULO DE MÁRGENES Y VALIDACIONES
# =============================================================================

def calc_validacion1(um_venta, um_costo, cond_exp, importe_mp, importe_flete, pv):
    """
    Costo Teórico / Margen Esperado (Validación 1):
    - Si UM_venta=TN y UM_costo=TN: MP + Flete (ya están en TN).
    - Si Cond. Expedición = 2 (Recogido): PV * MP (cliente recoge, no lleva flete).
    - Si Cond. Expedición = 1 (Entregado) o 4 (Entrega directa): (MP + Flete) * PV.
    - Si falta PV en ramas que lo necesitan: None.
    """
    mp = importe_mp if pd.notna(importe_mp) else None
    flete = importe_flete if pd.notna(importe_flete) else None
    
    if mp is None:
        return None
        
    um_v = str(um_venta).strip().upper() if pd.notna(um_venta) else ""
    um_c = str(um_costo).strip().upper() if pd.notna(um_costo) else ""
    
    if um_v == 'TN' and um_c == 'TN':
        res = mp + (flete if flete is not None else 0)
        return round(res, 2)
    
    if pd.isna(pv):
        return None
        
    try:
        cond = str(int(cond_exp)).strip() if pd.notna(cond_exp) else ''
    except:
        cond = str(cond_exp).strip() if pd.notna(cond_exp) else ''
    
    # 2 = Recogido (cliente recoge en planta/CEDIS, no lleva flete)
    if cond in ('2', '02'):
        res = pv * mp
    # 1 = Entregado, 4 = Entrega directa (llevan flete)
    elif cond in ('1', '01', '4', '04'):
        res = (mp + (flete if flete is not None else 0)) * pv
    else:
        # Si no hay condición explícita, inferir por presencia de flete
        if flete is not None and flete > 0:
            res = (mp + flete) * pv
        else:
            res = pv * mp
    return round(res, 2)

def calc_validacion2(importe_costo, validacion1, sociedad=None):
    """
    Desviación Real vs Teórico: Costo_TRAOPE - Validación_1.
    - Exclusivo para Sociedad 7100 (Filiales / Intercompañía), donde las transferencias son al costo.
    - Para Sociedades 7180 y 7277 (Trading / Terceros), se devuelve None (N/A) ya que el margen comercial
      se audita mediante la columna Margen Material (MOP %) y la Gobernanza de Autorizaciones.
    """
    soc = str(sociedad).strip() if sociedad is not None else ""
    if soc in ('7180', '7277') or (soc != '7100' and soc != ""):
        return None
        
    if pd.isna(importe_costo) or pd.isna(validacion1):
        return None
    diff = round(importe_costo - validacion1, 2)
    if abs(diff) < 0.05:
        return 0.0
    return diff

def calc_mop(importe_mp, um_venta, mp_compra, um_costo, pv):
    """
    Margen Operativo de Material (MOP %):
    MOP = (Precio Venta MP - MP Compra Puro Homologado) / Precio Venta MP
    Fórmula oficial:
    =@SI.CONJUNTO(
        [UM COMP]="M3", SI([MP COMP]=0, 0, ([MP VTA]-[MP COMP])/[MP VTA]),
        [UM COMP]="TN", SI([MP COMP]=0, 0, ([MP VTA]-[MP COMP])/[MP VTA])
    )
    """
    if pd.isna(importe_mp) or importe_mp <= 0:
        return None
    if pd.isna(mp_compra) or mp_compra <= 0:
        return None
        
    um_v = str(um_venta).strip().upper() if pd.notna(um_venta) else ""
    um_c = str(um_costo).strip().upper() if pd.notna(um_costo) else ""
    
    costo_homo = mp_compra
    if um_v == um_c:
        costo_homo = mp_compra
    elif um_v == 'TN' and um_c == 'M3':
        if pd.notna(pv) and pv > 0:
            costo_homo = mp_compra / pv
        else:
            return None
    elif um_v == 'M3' and um_c == 'TN':
        if pd.notna(pv) and pv > 0:
            costo_homo = mp_compra * pv
        else:
            return None
            
    mop_val = (importe_mp - costo_homo) / importe_mp
    mop_round = round(mop_val, 4)
    if abs(mop_round) < 0.0005:
        return 0.0
    return mop_round

def a_fecha_excel(val):
    """
    Convierte cualquier formato de fecha (YYYYMMDD, float, int, str, DD.MM.YYYY, YYYY-MM-DD)
    en un objeto datetime.date válido para Excel. Retorna None si no es una fecha válida.
    """
    if pd.isna(val) or val is None or str(val).strip() in ('', 'nan', 'None', 'NA'):
        return None
    if isinstance(val, (datetime, date)):
        return val.date() if isinstance(val, datetime) else val
        
    s = str(val).strip().split('.')[0].replace('-', '').replace('/', '')
    if len(s) == 8 and s.isdigit():
        try:
            yyyy = int(s[:4])
            mm = int(s[4:6])
            dd = int(s[6:8])
            if 1900 <= yyyy <= 9999 and 1 <= mm <= 12 and 1 <= dd <= 31:
                return date(yyyy, mm, dd)
        except Exception:
            pass

    partes = str(val).strip().split('.')
    if len(partes) == 3:
        try:
            dd = int(partes[0])
            mm = int(partes[1])
            yyyy = int(partes[2])
            if 1900 <= yyyy <= 9999 and 1 <= mm <= 12 and 1 <= dd <= 31:
                return date(yyyy, mm, dd)
        except Exception:
            pass
            
    return None

def es_proximo_a_vencer(fecha_val, dias_margen=60):
    """
    Verifica si una fecha de fin de vigencia está próxima a vencer (+- 60 días / 2 meses desde hoy).
    """
    if pd.isna(fecha_val) or not fecha_val or str(fecha_val).strip() in ('', 'nan', 'None', 'NA'):
        return False
    if isinstance(fecha_val, (datetime, date)):
        f_dt = datetime(fecha_val.year, fecha_val.month, fecha_val.day)
        diff = (f_dt - datetime.now()).days
        return -dias_margen <= diff <= dias_margen
    fecha_limpia = str(fecha_val).strip().split('.')[0].replace('-', '').replace('/', '')
    if len(fecha_limpia) == 8 and fecha_limpia.isdigit():
        try:
            yyyy = int(fecha_limpia[:4])
            mm = int(fecha_limpia[4:6])
            dd = int(fecha_limpia[6:8])
            f_dt = datetime(yyyy, mm, dd)
            diff = (f_dt - datetime.now()).days
            return -dias_margen <= diff <= dias_margen
        except Exception:
            pass
    return False

def eval_autorizacion(sociedad, tipo_operacion, precio_venta, precio_referencia, mop):
    """
    Niveles de Autorización y Alertas de Gobernanza:
    
    1. SOCIEDAD 7100 (Filial / Intercompañía):
       - No Aplica (Filial)
       
    2. TRADING / SOCIEDADES 7180 y 7277 (Terceros):
       - Si Margen_Material > 8% -> 'Autoriza: Champion'
       - Si Margen_Material entre 5% y 8% -> 'Autoriza: Regional'
       - Si Margen_Material < 5% -> 'Alerta Fuera de Rango: Requiere revision puntual con Nacional'
       - Si MOP es None -> 'Pendiente de Costo TRAOPE'
    """
    soc = str(sociedad).strip()
    if soc == '7100':
        return "No Aplica (Filial)"
        
    if tipo_operacion == 'TRADING' or soc in ('7180', '7277'):
        if mop is None or pd.isna(mop):
            return "Pendiente de Costo TRAOPE"
        if mop > 0.08:
            return "Autoriza: Champion"
        elif mop >= 0.05:
            return "Autoriza: Regional"
        else:
            return "Alerta Fuera de Rango: Requiere revision puntual con Nacional"
            
    return "No Aplica (Filial)"

def eval_semaforo(row):
    """
    Semáforo de inconsistencias operativas y cumplimiento de negocio:
    - SIN_MP: falta precio de venta de material
    - SIN_FLETE: VK13 tiene registro de flete en modalidad entregada (1 Entregado / 4 Entrega directa) pero con importe vacío o $0
    - DISC_COND_EXP: la Cond. de Expedición del contrato de venta (1/2/4) difiere de la derivada de VK13
    - SIN_COSTO: en trading, no se encontró orden de compra
    - SIN_PV: falta factor de peso volumétrico
    - DIFERENCIA: desviación mayor a $1 entre costo real y teórico (exclusivo para 7100 filiales al costo)
    - ALERTA_MARGEN: en trading (7180/7277), margen menor al 5% (requiere revisión Nacional)
    - DISCREPANCIA_ORG: condición inválida por sociedad
    - OK: registro correcto y alineado
    """
    mp = row.get('Importe MP') if 'Importe MP' in row else row.get('Importe_MP')
    if pd.isna(mp) or mp <= 0:
        return 'SIN_MP'
    
    cond_exp = str(row.get('Cond. Expedición', '')).strip()
    modalidad = str(row.get('Modalidad Venta', '')).strip()
    flete = row.get('Importe Flete') if 'Importe Flete' in row else row.get('Importe_Flete')
    
    # 1 Entregado y 4 Entrega directa exigen flete obligatorio.
    # 2 Recogido (o vacío sin flete) -> cliente manda camiones -> NO lleva flete, NO es anomalía.
    if cond_exp in ('1', '01', '4', '04') or modalidad in ('Entregado', 'Entrega directa'):
        if pd.isna(flete) or flete is None or flete <= 0:
            return 'SIN_FLETE'
    
    # Contrato de venta con condición de expedición distinta a la de VK13 (1/2/4)
    if bool(row.get('Disc Cond Exp', False)):
        return 'DISC_COND_EXP'
            
    tipo_op = row.get('Tipo Operación', '')
    sociedad = str(row.get('Sociedad', '')).strip()
    costo = row.get('Costo Total TRAOPE') if 'Costo Total TRAOPE' in row else row.get('MP Compra (Costo Material)')
    if costo is None or pd.isna(costo):
        costo = row.get('Importe Costo')
    if (tipo_op == 'TRADING' or sociedad in ('7180', '7277')) and (pd.isna(costo) or costo is None or costo <= 0):
        return 'SIN_COSTO'
        
    if pd.isna(row.get('Validacion 1')):
        um_v = str(row.get('UM Venta', '')).strip().upper()
        um_c = str(row.get('UM Costo', '')).strip().upper()
        if not (um_v == 'TN' and um_c == 'TN'):
            if pd.isna(row.get('PV')):
                return 'SIN_PV'
                
    # Para Sociedad 7100 (Filial al costo): auditar si hay desviación contable
    if sociedad == '7100':
        v2 = row.get('Validacion 2')
        if pd.notna(v2) and abs(v2) > 1:
            return 'DIFERENCIA'
    else:
        # Para Trading (7180/7277): auditar si el margen cae por debajo del 5%
        mop = row.get('Margen Material (MOP %)')
        if pd.notna(mop) and mop < 0.05:
            return 'ALERTA_MARGEN'
        
    org = sociedad
    clase_mp = str(row.get('Clase Cond. MP', '')).strip()
    if org == '7100' and (clase_mp in ['ZMA6', 'ZMP1']):
        return 'DISCREPANCIA_ORG'
        
    return 'OK'

# =============================================================================
# MANEJO DE ARCHIVOS Y PARSEO
# =============================================================================

def str_val(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ''
    try:
        f = float(v)
        if f == int(f):
            return str(int(f))
        return str(v)
    except (ValueError, TypeError):
        return str(v).strip()

HOJAS_REQUERIDAS = ['PVTA_MAT VK13', 'PVTA_FTE VK13', 'CONT_COMPRA TRAOPE', 'PESO_VOL', 'CONT_VTA ZSDD4501']


def cargar_excel(archivo, force_refresh=False):
    """Lee las hojas requeridas del libro fuente (con caché Parquet validado por tamaño y fecha)."""
    logging.info(f"Cargando archivo Excel: {archivo}")
    if not force_refresh:
        data = _cache.leer(archivo, HOJAS_REQUERIDAS)
        if data is not None:
            logging.info("Datos cargados desde caché.")
            return data

    try:
        xls = pd.ExcelFile(archivo)
    except Exception as e:
        logging.error(f"Error al abrir el archivo Excel: {e}")
        raise ValueError(f"No se pudo cargar el archivo fuente: {archivo}")

    faltantes = [h for h in HOJAS_REQUERIDAS if h not in xls.sheet_names]
    if faltantes:
        logging.error(f"Faltan hojas en el archivo Excel: {faltantes}")
        logging.error(f"Hojas disponibles: {xls.sheet_names}")
        raise ValueError(f"Faltan hojas requeridas en el archivo fuente: {faltantes}")

    data = {}
    for hoja in HOJAS_REQUERIDAS:
        logging.info(f"Parseando hoja {hoja}...")
        data[hoja] = pd.read_excel(xls, sheet_name=hoja, dtype=str)

    _cache.escribir(archivo, data)
    return data

def normalizar_etiq(texto):
    import unicodedata
    sin_tildes = "".join(
        c for c in unicodedata.normalize("NFD", texto)
        if unicodedata.category(c) != "Mn"
    )
    return sin_tildes.strip().lower()

def fecha_ddmmyyyy_a_num(fecha_str):
    try:
        partes = fecha_str.strip().split('.')
        if len(partes) == 3:
            dd, mm, yyyy = partes
            return int(f"{yyyy}{mm.zfill(2)}{dd.zfill(2)}")
    except Exception:
        pass
    return 0

def parse_txt(archivo_txt):
    logging.info(f"Parseando txt: {archivo_txt}")
    registros = []
    for encoding in ('utf-8-sig', 'utf-8', 'cp1252', 'latin-1'):
        try:
            with open(archivo_txt, 'r', encoding=encoding) as f:
                lines = f.readlines()
            break
        except UnicodeDecodeError:
            continue
    else:
        logging.error(f"No se pudo decodificar el archivo: {archivo_txt}")
        return pd.DataFrame()

    current_reg = {}
    for line in lines:
        line = line.rstrip('\n').rstrip('\r')
        if not line.strip():
            continue

        campos = line.split('\t')
        etiq = normalizar_etiq(campos[0])

        if etiq.startswith("clase de condicion"):
            if current_reg.get('Clase Cond.'):
                registros.append(current_reg.copy())
                current_reg = {}
            vals = [c.strip() for c in campos[1:] if c.strip()]
            current_reg['Clase Cond.'] = vals[0] if vals else ''
        elif etiq.startswith("organizacion ventas") or etiq.startswith("org. ventas"):
            vals = [c.strip() for c in campos[1:] if c.strip()]
            current_reg['Org. Ventas'] = vals[0] if vals else ''
        elif etiq == "acreedor":
            vals = [c.strip() for c in campos[1:] if c.strip()]
            current_reg['Shipfrom'] = vals[0] if vals else ''
        elif etiq == "centro":
            vals = [c.strip() for c in campos[1:] if c.strip()]
            current_reg['Centro'] = vals[0] if vals else ''
            if len(vals) > 1:
                current_reg['Desc. Centro'] = vals[-1]
        elif etiq.startswith("destinatario mcia") or etiq.startswith("destinatario"):
            vals = [c.strip() for c in campos[1:] if c.strip()]
            current_reg['Destinatario'] = vals[0] if vals else ''
        elif etiq == "material":
            vals = [c.strip() for c in campos[1:] if c.strip()]
            current_reg['Material'] = vals[0] if vals else ''
            if len(vals) > 1:
                current_reg['Denominacion'] = vals[-1]
        elif etiq.startswith("periodo de validez"):
            fechas = [c.strip() for c in campos if len(c.strip()) == 10 and c.strip()[2] == '.' and c.strip()[5] == '.']
            if fechas:
                current_reg['Inicio Validez'] = fechas[0]
                current_reg['Valido a'] = fechas[-1]
                current_reg['Valido a_num'] = fecha_ddmmyyyy_a_num(fechas[-1])
        elif "MXN" in campos:
            mxn_idx = campos.index("MXN")
            importe = None
            for c in reversed(campos[:mxn_idx]):
                val = c.strip().replace(',', '').replace(' ', '')
                try:
                    importe = float(val)
                    break
                except (ValueError, TypeError):
                    pass
            um = None
            for c in reversed(campos[mxn_idx + 1:]):
                if c.strip() and c.strip().upper() not in ('MXN', 'POR'):
                    um = c.strip()
                    break

            current_reg['Importe'] = importe
            current_reg['Unidad'] = um if um else ''
            if current_reg.get('Clase Cond.'):
                registros.append(current_reg.copy())
            current_reg = {}

    if current_reg.get('Clase Cond.'):
        registros.append(current_reg)

    df = pd.DataFrame(registros)
    if not df.empty:
        if 'Valido a_num' in df.columns:
            df = df[df['Valido a_num'] >= 99991231]
        logging.info(f"  → {len(df)} registros vigentes tras filtro 9999")

    return df

# =============================================================================
# PROCESAMIENTO Y CRUCE UNIFICADO MULTI-CEDIS
# =============================================================================

class FilaDict(dict):
    """Fila de solo lectura con la misma interfaz mínima de una Series (``.index``, ``.get``, ``[]``).

    ``DataFrame.loc[clave]`` construye una Series completa en cada consulta y era el
    principal costo del cruce; con diccionarios la consulta es O(1).
    """
    __slots__ = ()

    @property
    def index(self):
        return self


def _registros(df):
    """Lista de FilaDict, una por fila (conversión por columnas: ~20x más rápida que to_dict)."""
    cols = [str(c) for c in df.columns]
    valores = [df[c].tolist() for c in df.columns]
    return [FilaDict(zip(cols, fila)) for fila in zip(*valores)]


def _a_filas(df):
    """DataFrame indexado por llave -> {llave: FilaDict}."""
    return dict(zip(df.index.tolist(), _registros(df)))


def procesar_datos(data, cedis=None, modo_a=True, filtro_traope='2024'):
    logging.info("Cruzando datos y calculando...")
    
    # Cargar Catálogos Maestros de la Jefa (Listado CEDIS y Clientes)
    try:
        cat_jefa = _catalogos.cargar_catalogos()
        map_cedis_jefa = cat_jefa.get("cedis", {})
        map_destinos_jefa = cat_jefa.get("destinos", {})
        logging.info(f"Catálogos Jefa cargados: {len(map_cedis_jefa)} CEDIS, {len(map_destinos_jefa)} Clientes")
    except Exception as e_cat:
        logging.warning(f"No se pudieron cargar los catálogos de la jefa: {e_cat}")
        map_cedis_jefa = {}
        map_destinos_jefa = {}
    
    if modo_a:
        df_mp = data['PVTA_MAT VK13'].copy()
        df_flete = data['PVTA_FTE VK13'].copy()
        df_traope = data['CONT_COMPRA TRAOPE'].copy()
        df_pv = data['PESO_VOL'].copy()
        df_contratos = data['CONT_VTA ZSDD4501'].copy()
        
        # Filtros de vigencia para Tarifas VK13 (acepta vigencias abiertas 99991231 y tarifas vigentes en el año en curso)
        hoy_num = int(datetime.now().strftime("%Y%m%d"))
        corte_vk13 = 99991231 if str(filtro_traope).strip() == '2029' else hoy_num

        df_mp['Valido a_num'] = pd.to_numeric(df_mp['Valido a'], errors='coerce')
        df_mp['Modif_num'] = pd.to_numeric(df_mp.get('Modif_Date'), errors='coerce').fillna(0)
        df_mp = df_mp[df_mp['Valido a_num'] >= corte_vk13].sort_values(
            by=['Valido a_num', 'Modif_num'], ascending=[False, False]
        )
        
        df_flete['Fin Validez_num'] = pd.to_numeric(df_flete['Fin Validez'], errors='coerce')
        df_flete['Modif_num'] = pd.to_numeric(df_flete.get('Modif_Date'), errors='coerce').fillna(0)
        df_flete = df_flete[df_flete['Fin Validez_num'] >= corte_vk13].sort_values(
            by=['Fin Validez_num', 'Modif_num'], ascending=[False, False]
        )
        
        if 'Validez a' in df_traope.columns:
            df_traope['Validez a_str'] = df_traope['Validez a'].astype(str).str.split('.').str[0].str.replace('-', '').str.replace('.', '')
            df_traope['Validez a_num'] = pd.to_numeric(df_traope['Validez a_str'], errors='coerce')
            df_traope['Valido de_num'] = pd.to_numeric(
                df_traope.get('Válido de', pd.Series('', index=df_traope.index)).astype(str).str.split('.').str[0].str.replace('-', '').str.replace('.', ''),
                errors='coerce'
            ).fillna(0)
            df_traope['Modif_num'] = pd.to_numeric(
                df_traope.get('Modif_Date', pd.Series('', index=df_traope.index)).astype(str).str.split('.').str[0].str.replace('-', '').str.replace('.', ''),
                errors='coerce'
            ).fillna(0)
            
            # Opción configurable de vigencia de contratos TRAOPE
            if str(filtro_traope).strip() == '2029':
                # Modo estricto legado (>= 20291231)
                df_traope = df_traope[df_traope['Validez a_num'] >= 20291231]
            elif str(filtro_traope).strip() == 'todos':
                # Sin filtro de fecha
                pass
            else:
                # Contratos (Vigencia >= 2024) [Recomendado]
                df_traope = df_traope[(df_traope['Validez a_num'] >= 20240101) | (df_traope['Validez a_num'].isna())]
                
            df_traope = df_traope.sort_values(
                by=['Validez a_num', 'Modif_num', 'Valido de_num'], ascending=[False, False, False]
            )
            
        if 'Fecha Fin validez' in df_contratos.columns:
            df_contratos['Fecha Fin validez_num'] = pd.to_numeric(df_contratos['Fecha Fin validez'], errors='coerce')
            df_contratos['Fecha Inicio_num'] = pd.to_numeric(df_contratos.get('Fecha Inicio validez'), errors='coerce').fillna(0)
            df_contratos['Fecha Creacion_num'] = pd.to_numeric(df_contratos.get('Fecha Creación'), errors='coerce').fillna(0)
            if str(filtro_traope).strip() == '2029':
                df_contratos = df_contratos[df_contratos['Fecha Fin validez_num'] >= 20291231]
            elif str(filtro_traope).strip() == 'todos':
                pass
            else:
                df_contratos = df_contratos[(df_contratos['Fecha Fin validez_num'] >= 20240101) | (df_contratos['Fecha Fin validez_num'].isna())]
            df_contratos = df_contratos.sort_values(
                by=['Fecha Fin validez_num', 'Fecha Inicio_num', 'Fecha Creacion_num'],
                ascending=[False, False, False]
            )
            
        # Normalización de llaves
        for df in [df_mp, df_flete]:
            df['Shipfrom'] = df['Shipfrom'].apply(str_val)
            df['Centro'] = df['Centro'].apply(str_val)
            df['Destinatario'] = df['Destinatario'].apply(str_val)
            df['Material'] = df['Material'].apply(str_val)
            df['Concat1'] = df['Shipfrom'] + '-' + df['Centro'] + '-' + df['Destinatario'] + '-' + df['Material']
            df['Concat2'] = df['Shipfrom'] + '-' + df['Centro'] + '-' + df['Material']
            
        # Filtro Multi-CEDIS flexible
        if cedis:
            if isinstance(cedis, (list, tuple)):
                cedis_list = [str(c).strip().upper() for c in cedis if str(c).strip().upper() not in ('TODOS', '')]
            elif isinstance(cedis, str):
                cedis_list = [str(c).strip().upper() for c in cedis.replace(',', ' ').split() if str(c).strip().upper() not in ('TODOS', '')]
            else:
                cedis_list = [str(cedis).strip().upper()]
                
            if cedis_list:
                df_mp = df_mp[df_mp['Centro'].isin(cedis_list)]
                logging.info(f"Filtrando por CEDIS seleccionados ({len(cedis_list)}): {cedis_list}")
            
        if df_mp.empty:
            logging.warning("El archivo está vacío o sin datos vigentes para MP.")
            
        # Importes numéricos
        df_mp['Importe'] = pd.to_numeric(df_mp['Importe'], errors='coerce')
        df_flete['Importe'] = pd.to_numeric(df_flete['Importe'], errors='coerce')
        
        # PV: convertir Cant. UMB / Cant. UMA respetando la base real de SAP (ej. 1000, 100, 1)
        df_pv['Cant. UMB'] = pd.to_numeric(df_pv['Cant. UMB'], errors='coerce')
        if 'Cant. UMA' in df_pv.columns:
            cant_uma_num = pd.to_numeric(df_pv['Cant. UMA'], errors='coerce')
            base_uma = cant_uma_num.where((cant_uma_num > 0) & (cant_uma_num <= 10000), 1000.0)
        else:
            base_uma = 1000.0
        df_pv['PV_calc'] = (df_pv['Cant. UMB'] / base_uma).round(4)
        df_pv['Material'] = df_pv['Material'].apply(str_val)
        pv_idx = _a_filas(df_pv.drop_duplicates('Material').set_index('Material')[['PV_calc', 'Texto de material']])
        
        # TRAOPE: preparación de llaves Concat1 y Concat2
        df_traope['Ship From'] = df_traope['Ship From'].apply(str_val)
        df_traope['Centro'] = df_traope['Centro'].apply(str_val)
        col_destino = 'Destino' if 'Destino' in df_traope.columns else None
        if col_destino:
            df_traope[col_destino] = df_traope[col_destino].apply(str_val)
            df_traope['Concat1'] = df_traope['Ship From'] + '-' + df_traope['Centro'] + '-' + df_traope[col_destino] + '-' + df_traope['Material'].apply(str_val)
        else:
            df_traope['Concat1'] = 'NA'
            
        df_traope['Material'] = df_traope['Material'].apply(str_val)
        df_traope['Concat2'] = df_traope['Ship From'] + '-' + df_traope['Centro'] + '-' + df_traope['Material']
        
        # Índices TRAOPE
        traope_c1 = _a_filas(df_traope[df_traope['Concat1'] != 'NA'].drop_duplicates('Concat1').set_index('Concat1'))
        traope_c2 = _a_filas(df_traope.drop_duplicates('Concat2').set_index('Concat2'))
        
        # Fletes: SOLO cruce exacto por Concat1
        flete_c1 = _a_filas(df_flete.drop_duplicates('Concat1').set_index('Concat1'))
        
        # Contratos de venta: indexados por Ruta A y Ruta B (Ruta A + Condición de Expedición)
        if 'Ruta A' in df_contratos.columns:
            df_contratos['Llave_Contrato'] = df_contratos['Ruta A'].apply(str_val)
        else:
            df_contratos['Llave_Contrato'] = 'NA'

        def norm_cond(v):
            s = str_val(v)
            return s.lstrip('0') if s else ''

        col_cond_cto = next((c for c in df_contratos.columns if 'exp' in str(c).lower()), None)
        df_contratos['Cond_Cto'] = df_contratos[col_cond_cto].apply(norm_cond) if col_cond_cto else ''
        df_contratos['Llave_Contrato_B'] = df_contratos['Llave_Contrato'] + '-' + df_contratos['Cond_Cto']
        contratos_idx_b = _a_filas(df_contratos.drop_duplicates('Llave_Contrato_B').set_index('Llave_Contrato_B'))
        contratos_idx = _a_filas(df_contratos.drop_duplicates('Llave_Contrato').set_index('Llave_Contrato'))
        
        # Precios de referencia base por Material para Canteras Propias (promedio ponderado/media)
        precios_ref_mat = df_mp.groupby('Material')['Importe'].mean().to_dict()
        
        # Catálogos Maestros Globales de Snowflake para Nombres de SF, Descripción de Centros y Nombres de Destino
        col_sf_traope = 'Ship From' if 'Ship From' in df_traope.columns else 'Shipfrom'
        col_nom_sf = 'Nombre SF' if 'Nombre SF' in df_traope.columns else None
        col_desc_centro = 'Descripción Centro' if 'Descripción Centro' in df_traope.columns else 'Desc. Centro'
        col_dest_traope = 'Destino' if 'Destino' in df_traope.columns else None
        col_nom_dest = 'Nombre Destino' if 'Nombre Destino' in df_traope.columns else None
        
        map_shipfrom_nombre = {}
        if col_nom_sf and col_nom_sf in df_traope.columns:
            map_shipfrom_nombre = (
                df_traope.dropna(subset=[col_sf_traope, col_nom_sf])
                .drop_duplicates(col_sf_traope)
                .set_index(col_sf_traope)[col_nom_sf]
                .to_dict()
            )
            
        map_centro_desc = {}
        if col_desc_centro and col_desc_centro in df_traope.columns:
            map_centro_desc = (
                df_traope.dropna(subset=['Centro', col_desc_centro])
                .drop_duplicates('Centro')
                .set_index('Centro')[col_desc_centro]
                .to_dict()
            )

        map_destino_nombre = {}
        if col_dest_traope and col_nom_dest and col_nom_dest in df_traope.columns:
            map_destino_nombre = (
                df_traope.dropna(subset=[col_dest_traope, col_nom_dest])
                .drop_duplicates(col_dest_traope)
                .set_index(col_dest_traope)[col_nom_dest]
                .to_dict()
            )

        # Identificar columnas de Condición de Expedición en cada DataFrame
        col_f_exp = next((c for c in df_flete.columns if 'exp' in str(c).lower()), None)
        col_v_exp = next((c for c in df_contratos.columns if 'exp' in str(c).lower()), None)
        col_t_exp = next((c for c in df_traope.columns if 'cond. exp' in str(c).lower()), None)

        # Normalizar llaves en Contratos de Venta para búsqueda en cascada
        if 'Shipfrom' in df_contratos.columns and 'Centro' in df_contratos.columns and 'Material' in df_contratos.columns:
            df_contratos['Shipfrom_clean'] = df_contratos['Shipfrom'].apply(str_val)
            df_contratos['Centro_clean'] = df_contratos['Centro'].apply(str_val)
            df_contratos['Material_clean'] = df_contratos['Material'].apply(str_val)
            col_dest_v = 'Destino' if 'Destino' in df_contratos.columns else None
            if col_dest_v:
                df_contratos['Destino_clean'] = df_contratos[col_dest_v].apply(str_val)
                df_contratos['Concat1'] = df_contratos['Shipfrom_clean'] + '-' + df_contratos['Centro_clean'] + '-' + df_contratos['Destino_clean'] + '-' + df_contratos['Material_clean']
            else:
                df_contratos['Concat1'] = 'NA'
            df_contratos['Concat2'] = df_contratos['Shipfrom_clean'] + '-' + df_contratos['Centro_clean'] + '-' + df_contratos['Material_clean']

        # Mapeos globales para resolución en cascada de Condición de Expedición
        f_map_c1 = df_flete.dropna(subset=[col_f_exp]).drop_duplicates('Concat1').set_index('Concat1')[col_f_exp].to_dict() if col_f_exp else {}
        f_map_c2 = df_flete.dropna(subset=[col_f_exp]).drop_duplicates('Concat2').set_index('Concat2')[col_f_exp].to_dict() if col_f_exp else {}

        v_map_c1 = df_contratos.dropna(subset=[col_v_exp]).drop_duplicates('Concat1').set_index('Concat1')[col_v_exp].to_dict() if (col_v_exp and 'Concat1' in df_contratos.columns) else {}
        v_map_c2 = df_contratos.dropna(subset=[col_v_exp]).drop_duplicates('Concat2').set_index('Concat2')[col_v_exp].to_dict() if (col_v_exp and 'Concat2' in df_contratos.columns) else {}

        t_map_c1 = df_traope.dropna(subset=[col_t_exp]).drop_duplicates('Concat1').set_index('Concat1')[col_t_exp].to_dict() if (col_t_exp and 'Concat1' in df_traope.columns) else {}
        t_map_c2 = df_traope.dropna(subset=[col_t_exp]).drop_duplicates('Concat2').set_index('Concat2')[col_t_exp].to_dict() if (col_t_exp and 'Concat2' in df_traope.columns) else {}

        # Respaldo de PV: 'Peso Vol.' de TRAOPE (TN/M3) para materiales ausentes en PESO_VOL
        col_pv_traope = next((c for c in df_traope.columns if 'peso vol' in str(c).lower()), None)
        map_mat_pv_traope = {}
        if col_pv_traope:
            _t_pv = df_traope[['Material', col_pv_traope]].copy()
            _t_pv[col_pv_traope] = pd.to_numeric(_t_pv[col_pv_traope], errors='coerce')
            _t_pv = _t_pv[_t_pv[col_pv_traope] > 0].drop_duplicates('Material')
            map_mat_pv_traope = _t_pv.set_index('Material')[col_pv_traope].to_dict()

        # Catálogo de Descripciones de Material de respaldo (TRAOPE y Contratos)
        col_desc_traope = next((c for c in df_traope.columns if 'descrip' in str(c).lower()), None)
        map_mat_desc_traope = {}
        if col_desc_traope:
            map_mat_desc_traope = (
                df_traope.dropna(subset=['Material', col_desc_traope])
                .drop_duplicates('Material')
                .set_index('Material')[col_desc_traope]
                .to_dict()
            )
            
        col_desc_vta = next((c for c in df_contratos.columns if 'desc' in str(c).lower()), None)
        map_mat_desc_vta = {}
        if col_desc_vta and 'Material_clean' in df_contratos.columns:
            map_mat_desc_vta = (
                df_contratos.dropna(subset=['Material_clean', col_desc_vta])
                .drop_duplicates('Material_clean')
                .set_index('Material_clean')[col_desc_vta]
                .to_dict()
            )

        # =====================================================================
        # CONSTRUCCIÓN DE LA MATRIZ FILA POR FILA
        # =====================================================================
        filas = []
        for row in _registros(df_mp):
            c1 = row['Concat1']
            c2 = row['Concat2']
            mat = row['Material']
            sf_str = str(row.get('Shipfrom', '')).strip()
            centro_str = str(row.get('Centro', '')).strip()
            dest_str = str(row.get('Destinatario', '')).strip()
            
            # 1. Flete (match exacto)
            f_row = flete_c1.get(c1)
            
            # 2. PV y Denominación (con respaldo de TRAOPE y Contratos si falta en PESO_VOL)
            _pv_row = pv_idx.get(mat)
            # np.float64 (no float): el redondeo de numpy difiere del de Python en medios centavos
            # y las validaciones históricas se calcularon con él.
            pv_val = np.float64(_pv_row['PV_calc']) if _pv_row is not None else None
            if pv_val is None or pd.isna(pv_val) or pv_val <= 0:
                _pv_t = map_mat_pv_traope.get(mat)
                pv_val = np.float64(_pv_t) if (_pv_t is not None and pd.notna(_pv_t) and _pv_t > 0) else None
            pv_desc = _pv_row['Texto de material'] if _pv_row is not None else ''
            if not pv_desc:
                pv_desc = map_mat_desc_traope.get(mat, '') or map_mat_desc_vta.get(mat, '')
            
            # Condición de Expedición tomada SOLO de VK13 (sin cascada a TRAOPE ni a contratos de venta):
            #   - Ruta con registro de flete en VK13 -> condición del flete (1 Entregado / 4 Entrega directa; vacío => 1)
            #   - Ruta SIN registro de flete en VK13 -> 2 Recogido
            if f_row is not None:
                cond_vk13 = ''
                if col_f_exp and col_f_exp in f_row.index and pd.notna(f_row[col_f_exp]):
                    cond_vk13 = norm_cond(f_row[col_f_exp])
                if cond_vk13 not in ('1', '2', '4'):
                    cond_vk13 = '1'
            else:
                cond_vk13 = '2'
            
            # 3. Contratos de Venta: primero Ruta B (4 llaves + Cond. Exp. de VK13); si no hay, Ruta A (4 llaves) más reciente
            llave_co = f"{row['Centro']}-{row['Shipfrom']}-{row['Destinatario']}-{mat}"
            llave_co_b = f"{llave_co}-{cond_vk13}"
            co_row = contratos_idx_b.get(llave_co_b)
            if co_row is None:
                co_row = contratos_idx.get(llave_co)
            cond_cto = norm_cond(co_row['Cond_Cto']) if (co_row is not None and 'Cond_Cto' in co_row.index) else ''
            disc_cond_exp = bool(co_row is not None and cond_cto and cond_cto != cond_vk13)
            
            # 4. TRAOPE (Costo de Compra)
            t_row = None
            if c1 in traope_c1:
                t_row = traope_c1[c1]
            elif c2 in traope_c2:
                t_row = traope_c2[c2]
                
            # Condición de Expedición: únicamente la derivada de VK13 (ver bloque anterior), sin cascada
            cond_exp = cond_vk13
                
            # Nombres de Ship From y Descripción de Centro con catálogo maestro global
            nombre_sf = ''
            if t_row is not None and 'Nombre SF' in t_row.index and pd.notna(t_row['Nombre SF']):
                nombre_sf = str(t_row['Nombre SF']).strip()
            if not nombre_sf:
                nombre_sf = map_shipfrom_nombre.get(sf_str, '')

            # Descripción de Centro: Prioridad 'Listado CEDIS' de la jefa -> TRAOPE -> map_centro_desc
            desc_centro = map_cedis_jefa.get(centro_str.upper(), '')
            if not desc_centro and t_row is not None and 'Descripción Centro' in t_row.index and pd.notna(t_row['Descripción Centro']):
                desc_centro = str(t_row['Descripción Centro']).strip()
            if not desc_centro:
                desc_centro = map_centro_desc.get(centro_str, '')

            # Nombre Destino: Prioridad 'Clientes' de la jefa -> TRAOPE -> map_destino_nombre
            nombre_destino = map_destinos_jefa.get(dest_str.upper(), '')
            if not nombre_destino and t_row is not None and 'Nombre Destino' in t_row.index and pd.notna(t_row['Nombre Destino']):
                nombre_destino = str(t_row['Nombre Destino']).strip()
            if not nombre_destino:
                nombre_destino = map_destino_nombre.get(dest_str, '')
                
            imp_mp = row['Importe']
            imp_flete = f_row['Importe'] if f_row is not None else None
            inicio_vig_flete = ''
            if f_row is not None and 'Inicio Validez' in f_row.index and pd.notna(f_row['Inicio Validez']):
                inicio_vig_flete = f_row['Inicio Validez']
            clase_cond_flete = ''
            if f_row is not None:
                c_val = f_row.get('Clase Cond.', '') if hasattr(f_row, 'get') else (f_row['Clase Cond.'] if 'Clase Cond.' in f_row.index else '')
                clase_cond_flete = str(c_val).strip() if pd.notna(c_val) and str(c_val).strip().lower() not in ('nan', 'none') else ''
            um_venta = row.get('Unidad', '')
            
            # Modalidad de Venta según VK13 (1=Entregado, 4=Entrega directa, 2=Recogido)
            cond_str = str(cond_exp).strip()
            if cond_str == '1':
                modalidad_venta = 'Entregado'
            elif cond_str == '4':
                modalidad_venta = 'Entrega directa'
            else:
                modalidad_venta = 'Recogido'
            
            imp_costo_total = None
            imp_flete_compra = None
            mp_compra = None
            um_costo = None
            contrato_compra = ''
            inicio_vigencia_compra = ''
            fin_vigencia_compra = ''
            
            if t_row is not None:
                if 'Contrato_Pos' in t_row.index and pd.notna(t_row['Contrato_Pos']):
                    contrato_compra = str(t_row['Contrato_Pos']).strip()
                elif 'Doc. Compras' in t_row.index and pd.notna(t_row['Doc. Compras']):
                    pos_str = str(t_row.get('Pos', '')).strip()
                    contrato_compra = f"{str(t_row['Doc. Compras']).strip()}-{pos_str}" if pos_str else str(t_row['Doc. Compras']).strip()
                    
                # Inicio y Fin de Vigencia de Contrato de Compra (TRAOPE)
                if 'Válido de' in t_row.index and pd.notna(t_row['Válido de']):
                    inicio_vigencia_compra = str(t_row['Válido de']).strip().split('.')[0]
                elif 'In.período validez' in t_row.index and pd.notna(t_row['In.período validez']):
                    inicio_vigencia_compra = str(t_row['In.período validez']).strip().split('.')[0]

                if 'Validez a' in t_row.index and pd.notna(t_row['Validez a']):
                    fin_vigencia_compra = str(t_row['Validez a']).strip().split('.')[0]
                elif 'Fin período validez' in t_row.index and pd.notna(t_row['Fin período validez']):
                    fin_vigencia_compra = str(t_row['Fin período validez']).strip().split('.')[0]

                if 'Precio neto pedido' in t_row.index:
                    imp_costo_total = pd.to_numeric(t_row['Precio neto pedido'], errors='coerce')
                if 'Importe Condición' in t_row.index and pd.notna(t_row['Importe Condición']):
                    imp_flete_compra = pd.to_numeric(t_row['Importe Condición'], errors='coerce')
                    
                if 'UM Precio Pedido' in t_row.index and pd.notna(t_row['UM Precio Pedido']):
                    um_costo = str(t_row['UM Precio Pedido']).strip()
                elif 'UM' in t_row.index and pd.notna(t_row['UM']):
                    um_costo = str(t_row['UM']).strip()
                elif 'UMB' in t_row.index and pd.notna(t_row['UMB']):
                    um_costo = str(t_row['UMB']).strip()
                    
                # Calcular Costo MP Compra puro (descontando componente de flete/condición)
                if imp_costo_total is not None:
                    if imp_flete_compra is not None and imp_flete_compra > 0 and imp_costo_total > imp_flete_compra:
                        mp_compra = imp_costo_total - imp_flete_compra
                    else:
                        mp_compra = imp_costo_total
                        
            # Clasificación Oficial Tipo de Operación:
            # - 7100 = CANTERAS PROPIAS (Filiales Concretos)
            # - 7180 y 7277 = TERCEROS (Agregados y Trading Comercial)
            sociedad_str = str(row.get('Org. Ventas', '')).strip()
            nombre_sf_upper = str(t_row['Nombre SF'] if t_row is not None and 'Nombre SF' in t_row.index else '').upper()
            
            if sociedad_str == '7100':
                tipo_operacion = 'CANTERAS PROPIAS'
            elif sociedad_str in ('7180', '7277'):
                tipo_operacion = 'TERCEROS'
            elif (imp_costo_total is not None and imp_costo_total > 0) or 'TP-' in nombre_sf_upper or 'SF TP' in nombre_sf_upper or 'TC-' in nombre_sf_upper:
                tipo_operacion = 'TERCEROS'
            else:
                tipo_operacion = 'CANTERAS PROPIAS'
                
            # Cálculos de Márgenes y Gobernanza (MOP exclusivamente sobre Material)
            # En Sociedad 7100 (Filial / Canteras Propias), el MOP es siempre 0.0%
            if sociedad_str == '7100':
                mop = 0.0
            else:
                mop = calc_mop(imp_mp, um_venta, mp_compra, um_costo, pv_val)
                
            precio_ref = precios_ref_mat.get(mat, imp_mp)
            nivel_aut = eval_autorizacion(sociedad_str, tipo_operacion, imp_mp, precio_ref, mop)
            
            # Validaciones Integrales
            val1 = calc_validacion1(um_venta, um_costo, cond_exp, imp_mp, imp_flete, pv_val)
            val2 = calc_validacion2(imp_costo_total, val1, sociedad_str)
            
            # Armado de fila con distribución oficial estandarizada
            fila_dict = {
                # DATOS DE RUTA Y MATERIAL (Cols A a K)
                'Concat1': c1,
                'Concat2': c2,
                'Sociedad': row.get('Org. Ventas', ''),
                'Ship From': row.get('Shipfrom', ''),
                'Nombre SF': nombre_sf,
                'Centro': row.get('Centro', ''),
                'Desc. Centro': desc_centro,
                'Destino': dest_str,
                'Nombre Destino': nombre_destino,
                'Material': mat,
                'Denominación': pv_desc,
                
                # DATOS DE VENTA (VK13) (Cols L a S)
                'PV': pv_val,
                'Inicio Vigencia': row.get('Inicio Validez', ''),
                'Fin Vigencia': row.get('Valido a', ''),
                'Cond. Expedición': cond_exp,
                'Modalidad Venta': modalidad_venta,
                'Clase Cond. MP': row.get('Clase Cond.', ''),
                'Importe MP': imp_mp,
                'UM Venta': um_venta,
                'Clase Cond. Flete': clase_cond_flete,
                'Importe Flete': imp_flete,
                'Inicio Vigencia Flete': inicio_vig_flete,
                
                # DATOS DE COMPRA (TRAOPE) (Cols T a Y)
                'No. Contrato Compra': contrato_compra,
                'Inicio Vigencia Compra': inicio_vigencia_compra,
                'Fin Vigencia Compra': fin_vigencia_compra,
                'Costo Total TRAOPE': imp_costo_total,
                'Flete Compra': imp_flete_compra,
                'MP Compra (Costo Material)': mp_compra,
                
                # MARGEN (Col Z)
                'Margen Material (MOP %)': mop,
                
                # AUDITORÍA, GOBERNANZA Y CONTRATOS (Cols AA a AI)
                'UM Costo': um_costo,
                'Tipo Operación': tipo_operacion,
                'Nivel Autorización / Alerta': nivel_aut,
                'Validacion 1': val1,
                'Validacion 2': val2,
                'Semaforo': '',
                'No. Contrato Venta': co_row['Llave'] if co_row is not None and 'Llave' in co_row.index else '',
                'UM Contrato': co_row['UM'] if co_row is not None and 'UM' in co_row.index else '',
                'Precio Contrato': pd.to_numeric(co_row['Precio Neto'], errors='coerce') if co_row is not None and 'Precio Neto' in co_row.index else None,

                # Campos auxiliares (no se exportan a las hojas; sirven para el semáforo y auditoría)
                'Cond Exp VK13': cond_vk13,
                'Cond Exp Contrato': cond_cto,
                'Disc Cond Exp': disc_cond_exp
            }
            
            # Evaluación del Semáforo
            fila_dict['Semaforo'] = eval_semaforo(fila_dict)
            filas.append(fila_dict)
            
        matriz_df = pd.DataFrame(filas)
        return matriz_df, df_mp, df_flete, df_traope, df_contratos
    else:
        return pd.DataFrame(), None, None, None, None

# =============================================================================
# CONSTRUCCIÓN DEL DASHBOARD EJECUTIVO PREMIUM (ESTILO CEMEX UI)
# =============================================================================

def apply_header_style(cell, text, fill, font):
    cell.value = text
    cell.fill = fill
    cell.font = font
    cell.alignment = ALIGN_CENTER
    cell.border = THIN_BORDER

def dibujar_tarjeta_kpi(ws, col_ini, col_fin, titulo, valor_str, subtitulo, accent_fill, val_font=None):
    """Dibuja una tarjeta KPI corporativa con barra de acento superior y sombra sutil."""
    # Fila 5: Barra de Acento Superior (3.5 pt)
    for c in range(col_ini, col_fin + 1):
        cell_acc = ws.cell(row=5, column=c)
        cell_acc.fill = accent_fill
        cell_acc.border = CARD_BORDER
    ws.merge_cells(start_row=5, start_column=col_ini, end_row=5, end_column=col_fin)
    
    # Fila 6: Título
    for c in range(col_ini, col_fin + 1):
        cell_t = ws.cell(row=6, column=c)
        cell_t.fill = FILL_CARD_BG
        cell_t.border = CARD_BORDER
    ws.merge_cells(start_row=6, start_column=col_ini, end_row=6, end_column=col_fin)
    c_tit = ws.cell(row=6, column=col_ini, value=titulo)
    c_tit.font = FONT_KPI_TITLE
    c_tit.alignment = ALIGN_CENTER
    
    # Fila 7: Valor Principal (Grande)
    for c in range(col_ini, col_fin + 1):
        cell_v = ws.cell(row=7, column=c)
        cell_v.fill = FILL_CARD_BG
        cell_v.border = CARD_BORDER
    ws.merge_cells(start_row=7, start_column=col_ini, end_row=7, end_column=col_fin)
    c_val = ws.cell(row=7, column=col_ini, value=valor_str)
    c_val.font = val_font or FONT_KPI_VAL
    c_val.alignment = ALIGN_CENTER
    
    # Fila 8: Subtítulo
    for c in range(col_ini, col_fin + 1):
        cell_s = ws.cell(row=8, column=c)
        cell_s.fill = FILL_CARD_BG
        cell_s.border = CARD_BORDER
    ws.merge_cells(start_row=8, start_column=col_ini, end_row=8, end_column=col_fin)
    c_sub = ws.cell(row=8, column=col_ini, value=subtitulo)
    c_sub.font = FONT_KPI_SUB
    c_sub.alignment = ALIGN_CENTER

def construir_dashboard_ejecutivo(wb, df_matriz, cedis_str, fecha_str, filtro_traope='2024'):
    ws_dash = wb.create_sheet(title="Dashboard", index=0)
    ws_dash.views.sheetView[0].showGridLines = True
    
    # Anchos de columna estilo App Web
    ws_dash.column_dimensions['A'].width = 3.5    # Sidebar
    for c in ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M']:
        ws_dash.column_dimensions[c].width = 16.5
        
    # Alturas de fila
    ws_dash.row_dimensions[1].height = 6
    ws_dash.row_dimensions[2].height = 24
    ws_dash.row_dimensions[3].height = 18
    ws_dash.row_dimensions[4].height = 10
    ws_dash.row_dimensions[5].height = 4.5  # Acento KPI
    ws_dash.row_dimensions[6].height = 16   # Título KPI
    ws_dash.row_dimensions[7].height = 28   # Valor KPI
    ws_dash.row_dimensions[8].height = 16   # Subtítulo KPI
    ws_dash.row_dimensions[9].height = 12   # Separador
    ws_dash.row_dimensions[10].height = 22  # Header Secciones
    ws_dash.row_dimensions[18].height = 12  # Separador
    ws_dash.row_dimensions[19].height = 22  # Header Auditoría
    
    # --- 1. SIDEBAR AZUL CEMEX ---
    for r in range(1, 60):
        c_side = ws_dash.cell(row=r, column=1)
        c_side.fill = FILL_NAVY
        
    # --- 2. HERO BANNER ---
    for c in range(2, 14):
        for r in (1, 2, 3):
            ws_dash.cell(row=r, column=c).fill = FILL_NAVY
    ws_dash.merge_cells("B2:M2")
    ws_dash.merge_cells("B3:M3")
    
    c_hero_t = ws_dash.cell(row=2, column=2, value="CEMEX AGREGADOS  |  Matriz de Precios Venta vs Costo & Gobernanza")
    c_hero_t.font = FONT_WHITE_HERO
    c_hero_t.alignment = ALIGN_LEFT
    
    tag_ft_desc = "Contratos (Vigencia >= 2029)" if str(filtro_traope).strip() == '2029' else "Contratos (Vigencia >= 2024)"
    sub_txt = f"  CEDIS: {cedis_str}   |   TRAOPE: {tag_ft_desc}   |   Fuente: Snowflake 2026   |   {fecha_str}"
    c_hero_s = ws_dash.cell(row=3, column=2, value=sub_txt)
    c_hero_s.font = FONT_WHITE_SUB
    c_hero_s.alignment = ALIGN_LEFT
    
    # --- 3. MÉTRICAS CLAVE ---
    totales = len(df_matriz)
    df_terceros = df_matriz[df_matriz['Sociedad'].astype(str).str.strip() != '7100']
    tot_terceros = len(df_terceros)
    tot_filial = totales - tot_terceros
    
    mop_validos = df_terceros['Margen Material (MOP %)'].dropna() if not df_terceros.empty else df_matriz['Margen Material (MOP %)'].dropna()
    mop_prom = mop_validos.mean() if not mop_validos.empty else 0
    
    auth_champion = len(df_terceros[df_terceros['Nivel Autorización / Alerta'].str.contains('Champion', na=False)])
    auth_regional = len(df_terceros[df_terceros['Nivel Autorización / Alerta'].str.contains('Regional', na=False)])
    auth_nacional = len(df_terceros[df_terceros['Nivel Autorización / Alerta'].str.contains('Nacional|Alerta', na=False)])
    
    pct_champ = (auth_champion / tot_terceros * 100) if tot_terceros > 0 else 0
    pct_reg = (auth_regional / tot_terceros * 100) if tot_terceros > 0 else 0
    pct_nac = (auth_nacional / tot_terceros * 100) if tot_terceros > 0 else 0
    
    # 4 TARJETAS KPI MODERNAS (Nomenclatura Oficial Terceros)
    dibujar_tarjeta_kpi(ws_dash, 2, 4, "TOTAL RUTAS ANALIZADAS", f"{totales:,}", f"Terceros: {tot_terceros:,} | Filial: {tot_filial:,}", FILL_NAVY)
    dibujar_tarjeta_kpi(ws_dash, 5, 7, "MARGEN MATERIAL (TERCEROS)", f"{mop_prom*100:.1f}%", "Ponderado sobre material puro", FILL_GREEN, Font(color=CLR_DARK_GREEN, bold=True, size=16))
    dibujar_tarjeta_kpi(ws_dash, 8, 10, "AUTORIZACIÓN CHAMPION", f"{auth_champion} ({pct_champ:.1f}%)", "Margen > 8% (Terceros)", FILL_BLUE_ACC, Font(color=CLR_BLUE_ACCENT, bold=True, size=16))
    dibujar_tarjeta_kpi(ws_dash, 11, 13, "ALERTAS NIVEL NACIONAL", f"{auth_nacional} ({pct_nac:.1f}%)", "Margen < 5% (Terceros)", FILL_RED, Font(color=CLR_DARK_RED, bold=True, size=16))
    
    # --- 4. SECCIONES ANALÍTICAS LADO A LADO ---
    
    # BLOQUE IZQUIERDO: Mix de Gobernanza
    ws_dash.merge_cells("B10:F10")
    apply_header_style(ws_dash.cell(row=10, column=2), "ESTATUS DE GOBERNANZA Y AUTORIZACIÓN", FILL_NAVY, FONT_WHITE_BOLD)
    
    headers_gob = [("Nivel Autorización", 2), ("Criterio Objetivo", 3), ("Rutas", 5), ("% Terceros", 6)]
    ws_dash.merge_cells("C11:D11")
    for txt, col in headers_gob:
        c = ws_dash.cell(row=11, column=col, value=txt)
        c.fill = FILL_HEADER
        c.font = FONT_BLACK_BOLD
        c.alignment = ALIGN_CENTER
        c.border = THIN_BORDER
        
    filas_gob = [
        ("Nivel Champion", "Margen > 8% (Terceros)", auth_champion, pct_champ, FILL_GREEN, FONT_BLACK_BOLD),
        ("Nivel Regional", "Margen 5% - 8% (Terceros)", auth_regional, pct_reg, FILL_REGIONAL, FONT_NORMAL),
        ("Alerta Nacional", "Margen < 5% (Terceros)", auth_nacional, pct_nac, FILL_RED, FONT_BLACK_BOLD),
        ("No Aplica (Filial)", "Transferencia 0% (Intercompañía)", tot_filial, (tot_filial/totales*100) if totales>0 else 0, FILL_WHITE, FONT_NORMAL)
    ]
    
    for idx, (niv, crit, cant, pct, fill, f_font) in enumerate(filas_gob, start=12):
        ws_dash.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=4)
        c1 = ws_dash.cell(row=idx, column=2, value=niv)
        c2 = ws_dash.cell(row=idx, column=3, value=crit)
        c3 = ws_dash.cell(row=idx, column=5, value=cant)
        c4 = ws_dash.cell(row=idx, column=6, value=f"{pct:.1f}%")
        
        for c_col in [c1, c2, c3, c4]:
            c_col.fill = fill
            c_col.font = f_font
            c_col.border = THIN_BORDER
        c1.alignment = ALIGN_LEFT
        c2.alignment = ALIGN_LEFT
        c3.alignment = ALIGN_CENTER
        c4.alignment = ALIGN_CENTER
        
    # BLOQUE DERECHO: Top 5 Materiales por Margen
    ws_dash.merge_cells("H10:M10")
    apply_header_style(ws_dash.cell(row=10, column=8), "TOP 5 MATERIALES CON MAYOR MARGEN MATERIAL (MOP %)", FILL_NAVY, FONT_WHITE_BOLD)
    
    headers_mat = [("Material", 8), ("Denominación", 9), ("Precio Vta Prom.", 11), ("MP Compra Prom.", 12), ("MOP %", 13)]
    ws_dash.merge_cells("I11:J11")
    for txt, col in headers_mat:
        c = ws_dash.cell(row=11, column=col, value=txt)
        c.fill = FILL_HEADER
        c.font = FONT_BLACK_BOLD
        c.alignment = ALIGN_CENTER
        c.border = THIN_BORDER
        
    # Top 5 materiales con mayor margen (excluyendo filiales 7100 donde MOP es 0%)
    df_top_candidates = df_matriz[df_matriz['Margen Material (MOP %)'].notna() & (df_matriz['Sociedad'].astype(str).str.strip() != '7100')]
    if df_top_candidates.empty:
        df_top_candidates = df_matriz[df_matriz['Margen Material (MOP %)'].notna()]
        
    df_top_mat = df_top_candidates.groupby(['Material', 'Denominación']).agg({
        'Importe MP': 'mean',
        'MP Compra (Costo Material)': 'mean',
        'Margen Material (MOP %)': 'mean'
    }).reset_index().dropna().sort_values(by='Margen Material (MOP %)', ascending=False).head(5)
    
    for idx, (_, row_m) in enumerate(df_top_mat.iterrows(), start=12):
        ws_dash.merge_cells(start_row=idx, start_column=9, end_row=idx, end_column=10)
        c_mat = ws_dash.cell(row=idx, column=8, value=row_m['Material'])
        c_den = ws_dash.cell(row=idx, column=9, value=row_m['Denominación'])
        c_vta = ws_dash.cell(row=idx, column=11, value=row_m['Importe MP'])
        c_cmp = ws_dash.cell(row=idx, column=12, value=row_m['MP Compra (Costo Material)'])
        c_mop = ws_dash.cell(row=idx, column=13, value=row_m['Margen Material (MOP %)'])
        
        for cell_item in [c_mat, c_den, c_vta, c_cmp, c_mop]:
            cell_item.border = THIN_BORDER
            cell_item.font = FONT_NORMAL
            
        c_mat.alignment = ALIGN_CENTER
        c_den.alignment = ALIGN_LEFT
        c_vta.number_format = '$#,##0.00'
        c_vta.alignment = ALIGN_RIGHT
        c_cmp.number_format = '$#,##0.00'
        c_cmp.alignment = ALIGN_RIGHT
        c_mop.number_format = '0.0%'
        c_mop.alignment = ALIGN_RIGHT
        mop_val_top = row_m['Margen Material (MOP %)']
        c_mop.fill = FILL_GREEN if pd.notna(mop_val_top) and mop_val_top > 0.08 else FILL_REGIONAL
        
    # --- 5. TABLA DE AUDITORÍA: TOP RUTAS CON ALERTA O DESVIACIÓN ---
    ws_dash.merge_cells("B19:M19")
    apply_header_style(ws_dash.cell(row=19, column=2), "AUDITORÍA DE RUTAS: DESVIACIONES DE MARGEN Y ALERTAS NACIONALES (TOP 50)", FILL_NAVY, FONT_WHITE_BOLD)
    
    headers_aud = [
        ("Concat1 (Ruta)", 2), ("CEDIS", 3), ("Destino", 4), ("Material", 5),
        ("Denominación", 6), ("Precio Vta", 8), ("MP Compra", 9), ("MOP %", 10),
        ("Nivel Autorización", 11), ("Semáforo", 12), ("Diferencia ($)", 13)
    ]
    ws_dash.merge_cells("F20:G20")
    for txt, col in headers_aud:
        c = ws_dash.cell(row=20, column=col, value=txt)
        c.fill = FILL_HEADER
        c.font = FONT_BLACK_BOLD
        c.alignment = ALIGN_CENTER
        c.border = THIN_BORDER
        
    anomalias = df_matriz[(df_matriz['Semaforo'] != 'OK') | (df_matriz['Nivel Autorización / Alerta'].str.contains('Alerta|Nacional', na=False))].head(50)
    
    for r_idx, (_, row) in enumerate(anomalias.iterrows(), start=21):
        ws_dash.merge_cells(start_row=r_idx, start_column=6, end_row=r_idx, end_column=7)
        c1 = ws_dash.cell(row=r_idx, column=2, value=row.get('Concat1', ''))
        c2 = ws_dash.cell(row=r_idx, column=3, value=row.get('Centro', ''))
        c3 = ws_dash.cell(row=r_idx, column=4, value=row.get('Destino', ''))
        c4 = ws_dash.cell(row=r_idx, column=5, value=row.get('Material', ''))
        c5 = ws_dash.cell(row=r_idx, column=6, value=row.get('Denominación', ''))
        
        c6 = ws_dash.cell(row=r_idx, column=8, value=row.get('Importe MP'))
        c7 = ws_dash.cell(row=r_idx, column=9, value=row.get('MP Compra (Costo Material)'))
        c8 = ws_dash.cell(row=r_idx, column=10, value=row.get('Margen Material (MOP %)'))
        c9 = ws_dash.cell(row=r_idx, column=11, value=row.get('Nivel Autorización / Alerta', ''))
        c10 = ws_dash.cell(row=r_idx, column=12, value=row.get('Semaforo', ''))
        c11 = ws_dash.cell(row=r_idx, column=13, value=row.get('Validacion 2'))
        
        for c_item in [c1, c2, c3, c4, c5, c6, c7, c8, c9, c10, c11]:
            c_item.border = THIN_BORDER
            c_item.font = FONT_NORMAL
            
        c1.alignment = ALIGN_LEFT
        c2.alignment = ALIGN_CENTER
        c3.alignment = ALIGN_CENTER
        c4.alignment = ALIGN_CENTER
        c5.alignment = ALIGN_LEFT
        
        c6.number_format = '$#,##0.00'
        c6.alignment = ALIGN_RIGHT
        c7.number_format = '$#,##0.00'
        c7.alignment = ALIGN_RIGHT
        
        if isinstance(c8.value, (int, float)):
            c8.number_format = '0.0%'
            c8.alignment = ALIGN_RIGHT
            if c8.value < 0.05:
                c8.fill = FILL_RED
            elif c8.value > 0.08:
                c8.fill = FILL_GREEN
                
        c9.alignment = ALIGN_CENTER
        if 'Nacional' in str(c9.value) or 'Alerta' in str(c9.value):
            c9.fill = FILL_RED
            c9.font = FONT_BLACK_BOLD
        elif 'Regional' in str(c9.value):
            c9.fill = FILL_REGIONAL
            
        c10.alignment = ALIGN_CENTER
        if c10.value == 'DIFERENCIA':
            c10.fill = FILL_WARN
        elif c10.value in ('SIN_FLETE', 'SIN_COSTO', 'SIN_PV', 'DISC_COND_EXP'):
            c10.fill = FILL_ORANGE
        elif c10.value == 'OK':
            c10.fill = FILL_GREEN
            
        if isinstance(c11.value, (int, float)):
            c11.number_format = '$#,##0.00'
            c11.alignment = ALIGN_RIGHT
            if abs(c11.value) > 1:
                c11.fill = FILL_WARN

# =============================================================================
# ESCRITURA EN EXCEL FORMATEADO Y ORGANIZACIÓN DE HOJAS
# =============================================================================

def _aplicar_estilo(cell, font, border, fill, alignment, number_format):
    """Asigna el estilo completo de una celda reutilizando combinaciones ya registradas.

    ``cell.font = ...`` / ``cell.fill = ...`` calculan el hash de cada objeto de estilo en
    cada asignación (era ~70 % del tiempo de escritura). Aquí se registra cada combinación
    una vez por libro y luego se copia su StyleArray.
    """
    wb = cell.parent.parent
    cache = wb.__dict__.setdefault('_cemex_estilos', {})
    clave = (id(font), id(border), id(fill), id(alignment), number_format)
    hit = cache.get(clave)
    if hit is None:
        sa = StyleArray()
        sa.fontId = wb._fonts.add(font)
        sa.borderId = wb._borders.add(border)
        sa.fillId = wb._fills.add(fill) if fill is not None else 0
        sa.alignmentId = wb._alignments.add(alignment)
        if number_format in BUILTIN_FORMATS_REVERSE:
            sa.numFmtId = BUILTIN_FORMATS_REVERSE[number_format]
        else:
            sa.numFmtId = wb._number_formats.add(number_format) + BUILTIN_FORMATS_MAX_SIZE
        hit = (sa, (font, border, fill, alignment))  # se guardan las referencias para que id() no se reutilice
        cache[clave] = hit
    cell._style = copy(hit[0])


def _poblar_hoja_cliente_final(ws_matriz, df_matriz_sub, sheet_title="Matriz Precios"):
    """Genera la distribución exclusiva de Cliente Final:
    - 22 columnas comerciales visibles.
    - Columnas confidenciales (códigos de condición, llaves técnicas, contratos internos, auditorías) ELIMINADAS físicamente.
    - Importe MP (Col 13 / M) permanece a la vista.
    - Cero columnas ocultas.
    """
    headers_cli = [
        # === DATOS DE RUTA Y MATERIAL (Cols 1 a 9) ===
        ('Sociedad', FILL_HEADER, FONT_BLACK_BOLD, 10),             # 1 (A)
        ('Ship From', FILL_HEADER, FONT_BLACK_BOLD, 12),            # 2 (B)
        ('Nombre SF', FILL_HEADER, FONT_BLACK_BOLD, 22),            # 3 (C)
        ('Centro', FILL_HEADER, FONT_BLACK_BOLD, 10),               # 4 (D)
        ('Desc. Centro', FILL_HEADER, FONT_BLACK_BOLD, 20),         # 5 (E)
        ('Destino', FILL_HEADER, FONT_BLACK_BOLD, 12),              # 6 (F)
        ('Nombre Destino', FILL_HEADER, FONT_BLACK_BOLD, 24),       # 7 (G)
        ('Material', FILL_HEADER, FONT_BLACK_BOLD, 12),             # 8 (H)
        ('Denominación', FILL_HEADER, FONT_BLACK_BOLD, 30),         # 9 (I)
        
        # === DATOS DE VENTA (VK13) (Cols 10 a 15) ===
        ('PV', FILL_VENTA, FONT_BLACK_BOLD, 10),                    # 10 (J)
        ('Inicio Vigencia', FILL_VENTA, FONT_BLACK_BOLD, 14),       # 11 (K)
        ('Modalidad Venta', FILL_VENTA, FONT_BLACK_BOLD, 16),       # 12 (L)
        ('Importe MP', FILL_VENTA, FONT_BLACK_BOLD, 14),            # 13 (M) [A LA VISTA]
        ('UM Venta', FILL_VENTA, FONT_BLACK_BOLD, 10),              # 14 (N)
        ('Importe Flete', FILL_VENTA, FONT_BLACK_BOLD, 14),         # 15 (O)
        ('Inicio Vigencia Flete', FILL_VENTA, FONT_BLACK_BOLD, 16), # 16 (P)
        
        # === DATOS DE COMPRA (TRAOPE) (Cols 16 a 20) ===
        ('Inicio Vigencia Compra', FILL_COSTO, FONT_BLACK_BOLD, 16),# 17 (Q)
        ('Costo Total TRAOPE', FILL_COSTO, FONT_BLACK_BOLD, 16),    # 18 (R)
        ('Flete Compra', FILL_COSTO, FONT_BLACK_BOLD, 14),          # 19 (S)
        ('MP Compra (Costo Material)', FILL_COSTO, FONT_BLACK_BOLD, 18), # 20 (T)
        
        # === MARGEN MATERIAL (Col 21) ===
        ('UM Compra', FILL_COSTO, FONT_BLACK_BOLD, 12),             # 21 (U)
        ('Margen Material %', FILL_HEADER, FONT_BLACK_BOLD, 18),    # 22 (V)
    ]
    
    # Fila 1: Grupos Superiores Fusionados
    ws_matriz.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
    apply_header_style(ws_matriz.cell(row=1, column=1), "DATOS DE RUTA Y MATERIAL", FILL_NAVY, FONT_WHITE_BOLD)
    
    ws_matriz.merge_cells(start_row=1, start_column=10, end_row=1, end_column=16)
    apply_header_style(ws_matriz.cell(row=1, column=10), "DATOS DE VENTA (VK13)", FILL_NAVY, FONT_WHITE_BOLD)
    
    ws_matriz.merge_cells(start_row=1, start_column=17, end_row=1, end_column=21)
    apply_header_style(ws_matriz.cell(row=1, column=17), "DATOS DE COMPRA (TRAOPE)", FILL_NAVY, FONT_WHITE_BOLD)
    
    apply_header_style(ws_matriz.cell(row=1, column=22), "", FILL_NAVY, FONT_WHITE_BOLD)
    
    # Fila 2: Encabezados individuales
    for col_idx, (col_name, fill, font, width) in enumerate(headers_cli, start=1):
        cell = ws_matriz.cell(row=2, column=col_idx)
        cell.value = col_name
        cell.fill = fill
        cell.font = font
        cell.border = THIN_BORDER
        cell.alignment = ALIGN_CENTER
        ws_matriz.column_dimensions[get_column_letter(col_idx)].width = width
        ws_matriz.column_dimensions[get_column_letter(col_idx)].hidden = False
        
    ws_matriz.freeze_panes = "A3"
    
    cols_order = [
        'Sociedad', 'Ship From', 'Nombre SF', 'Centro', 'Desc. Centro',
        'Destino', 'Nombre Destino', 'Material', 'Denominación',
        'PV', 'Inicio Vigencia', 'Modalidad Venta', 'Importe MP', 'UM Venta', 'Importe Flete', 'Inicio Vigencia Flete',
        'Inicio Vigencia Compra', 'Costo Total TRAOPE', 'Flete Compra', 'MP Compra (Costo Material)', 'UM Costo',
        'Margen Material (MOP %)'
    ]
    
    df_sub_copy = df_matriz_sub.copy()
    for c in cols_order:
        if c not in df_sub_copy.columns:
            df_sub_copy[c] = None
            
    fin_vig_lista = (df_sub_copy['Fin Vigencia Compra'].tolist()
                     if 'Fin Vigencia Compra' in df_sub_copy.columns else [None] * len(df_sub_copy))
    df_out = df_sub_copy[cols_order]
    
    for r_idx, row in enumerate(df_out.itertuples(index=False), start=3):
        soc_val = str(row[0]).strip() if row[0] is not None else ""
        fin_vig_compra = fin_vig_lista[r_idx - 3]  # no se muestra, solo alimenta la alerta
        es_expirando = es_proximo_a_vencer(fin_vig_compra) if soc_val in ('7180', '7277') else False
        
        for c_idx, val in enumerate(row, start=1):
            cell = ws_matriz.cell(row=r_idx, column=c_idx)
            fill = None
            align = ALIGN_LEFT
            numfmt = 'General'
            font = FONT_NORMAL
            try:
                is_na = pd.isna(val)
            except (TypeError, ValueError):
                is_na = False
                
            # Formateo de fechas nativas DD/MM/AAAA (Cols 11, 16, 17)
            if c_idx in [11, 16, 17]:
                f_obj = a_fecha_excel(val)
                if f_obj is not None:
                    cell.value = f_obj
                    numfmt = 'DD/MM/YYYY'
                else:
                    cell.value = "" if is_na else sanitize_xml(val)
                align = ALIGN_CENTER
            elif is_na:
                cell.value = ""
            else:
                cell.value = sanitize_xml(val)
                
            font = FONT_NORMAL
            
            # Formatos numéricos y alineaciones
            # Moneda: Importe MP (13), Importe Flete (15), Costo Total (18), Flete Compra (19), MP Compra (20)
            if c_idx in [13, 15, 18, 19, 20]:
                numfmt = '$#,##0.00'
                align = ALIGN_RIGHT
            elif c_idx == 22: # Margen Material % (Col 22)
                numfmt = '0.0%'
                align = ALIGN_RIGHT
                if isinstance(val, (int, float)) and pd.notna(val):
                    if soc_val == '7100':
                        fill = FILL_WHITE
                    elif val < 0.05:
                        fill = FILL_RED
                    elif val > 0.08:
                        fill = FILL_GREEN
                    else:
                        fill = FILL_REGIONAL
            elif c_idx == 10: # PV (Col 10)
                numfmt = '#,##0.000'
                align = ALIGN_RIGHT
            elif c_idx in [1, 2, 4, 6, 8, 11, 12, 14, 16, 17, 21]:
                align = ALIGN_CENTER
            else:
                align = ALIGN_LEFT
                
            # Alerta Próximo a Vencer en Compra (Cols 16 y 17)
            if c_idx == 17 and es_expirando:
                fill = FILL_WARN
            _aplicar_estilo(cell, font, THIN_BORDER, fill, align, numfmt)


def poblar_hoja_matriz(ws_matriz, df_matriz_sub, sheet_title="Matriz", es_cliente_final=False):
    """Puebla una hoja de cálculo con la distribución oficial estandarizada CEMEX."""
    if es_cliente_final:
        _poblar_hoja_cliente_final(ws_matriz, df_matriz_sub, sheet_title)
        return
    """Puebla una hoja de cálculo con la distribución oficial estandarizada CEMEX (35 columnas, bloques de color y reglas de cliente final)."""
    headers = [
        # === DATOS DE RUTA Y MATERIAL (Cols A a K: 1 a 11) ===
        ('Concat1', FILL_HEADER, FONT_BLACK_BOLD, 30),              # A (1)
        ('Concat2', FILL_HEADER, FONT_BLACK_BOLD, 25),              # B (2)
        ('Sociedad', FILL_HEADER, FONT_BLACK_BOLD, 10),             # C (3)
        ('Ship From', FILL_HEADER, FONT_BLACK_BOLD, 12),            # D (4)
        ('Nombre SF', FILL_HEADER, FONT_BLACK_BOLD, 22),            # E (5)
        ('Centro', FILL_HEADER, FONT_BLACK_BOLD, 10),               # F (6)
        ('Desc. Centro', FILL_HEADER, FONT_BLACK_BOLD, 20),         # G (7)
        ('Destino', FILL_HEADER, FONT_BLACK_BOLD, 12),              # H (8)
        ('Nombre Destino', FILL_HEADER, FONT_BLACK_BOLD, 24),       # I (9) [NUEVO]
        ('Material', FILL_HEADER, FONT_BLACK_BOLD, 12),             # J (10)
        ('Denominación', FILL_HEADER, FONT_BLACK_BOLD, 30),         # K (11)
        
        # === DATOS DE VENTA (VK13) (Cols L a S: 12 a 19) [FILL_VENTA] ===
        ('PV', FILL_VENTA, FONT_BLACK_BOLD, 10),                    # L (12)
        ('Inicio Vigencia', FILL_VENTA, FONT_BLACK_BOLD, 14),       # M (13)
        ('Fin Vigencia', FILL_VENTA, FONT_BLACK_BOLD, 14),          # N (14)
        ('Modalidad Venta', FILL_VENTA, FONT_BLACK_BOLD, 16),       # O (15) [NUEVO]
        ('Clase Cond. MP', FILL_VENTA, FONT_BLACK_BOLD, 14),        # P (16)
        ('Importe MP', FILL_VENTA, FONT_BLACK_BOLD, 14),            # Q (17)
        ('UM Venta', FILL_VENTA, FONT_BLACK_BOLD, 10),              # R (18)
        ('Clase Cond. Flete', FILL_VENTA, FONT_BLACK_BOLD, 14),     # S (19) [NUEVO MASTER]
        ('Importe Flete', FILL_VENTA, FONT_BLACK_BOLD, 14),         # T (20)
        
        # === DATOS DE COMPRA (TRAOPE) (Cols T a Y: 20 a 25) [FILL_COSTO] ===
        ('No. Contrato Compra', FILL_COSTO, FONT_BLACK_BOLD, 18),   # T (20)
        ('Inicio Vigencia Compra', FILL_COSTO, FONT_BLACK_BOLD, 16),# U (21) [NUEVO]
        ('Fin Vigencia Compra', FILL_COSTO, FONT_BLACK_BOLD, 16),   # V (22)
        ('Costo Total TRAOPE', FILL_COSTO, FONT_BLACK_BOLD, 16),    # W (23) [VISIBLE]
        ('Flete Compra', FILL_COSTO, FONT_BLACK_BOLD, 14),          # X (24)
        ('MP Compra (Costo Material)', FILL_COSTO, FONT_BLACK_BOLD, 18), # Y (25)
        
        # === MARGEN MATERIAL (Col Z: 26) [INDEPENDIENTE] ===
        ('Margen Material (MOP %)', FILL_HEADER, FONT_BLACK_BOLD, 18), # Z (26)
        
        # === AUDITORÍA, GOBERNANZA Y CONTRATOS (Cols AA a AI: 27 a 35) ===
        ('UM Costo', FILL_GOB, FONT_BLACK_BOLD, 10),                # AA (27)
        ('Tipo Operación', FILL_GOB, FONT_BLACK_BOLD, 16),          # AB (28)
        ('Nivel Autorización / Alerta', FILL_GOB, FONT_BLACK_BOLD, 36), # AC (29)
        ('Validación 1', FILL_VAL, FONT_BLACK_BOLD, 14),            # AD (30)
        ('Validación 2', FILL_VAL, FONT_BLACK_BOLD, 14),            # AE (31)
        ('Semáforo', FILL_VAL, FONT_BLACK_BOLD, 16),                # AF (32)
        ('No. Contrato Venta', FILL_CONTRATO, FONT_BLACK_BOLD, 18), # AG (33)
        ('UM Contrato', FILL_CONTRATO, FONT_BLACK_BOLD, 12),        # AH (34)
        ('Precio Contrato', FILL_CONTRATO, FONT_BLACK_BOLD, 14)     # AI (35)
    ]
    
    # Fila 1: Grupos Superiores Fusionados
    ws_matriz.merge_cells(start_row=1, start_column=1, end_row=1, end_column=11)
    apply_header_style(ws_matriz.cell(row=1, column=1), "DATOS DE RUTA Y MATERIAL", FILL_NAVY, FONT_WHITE_BOLD)
    
    ws_matriz.merge_cells(start_row=1, start_column=12, end_row=1, end_column=20)
    apply_header_style(ws_matriz.cell(row=1, column=12), "DATOS DE VENTA (VK13)", FILL_NAVY, FONT_WHITE_BOLD)
    
    ws_matriz.merge_cells(start_row=1, start_column=21, end_row=1, end_column=26)
    apply_header_style(ws_matriz.cell(row=1, column=21), "DATOS DE COMPRA (TRAOPE)", FILL_NAVY, FONT_WHITE_BOLD)
    
    apply_header_style(ws_matriz.cell(row=1, column=27), "MARGEN MOP %", FILL_NAVY, FONT_WHITE_BOLD)
    
    ws_matriz.merge_cells(start_row=1, start_column=28, end_row=1, end_column=33)
    apply_header_style(ws_matriz.cell(row=1, column=28), "VALIDACIÓN Y GOBERNANZA", FILL_NAVY, FONT_WHITE_BOLD)
    
    ws_matriz.merge_cells(start_row=1, start_column=34, end_row=1, end_column=36)
    apply_header_style(ws_matriz.cell(row=1, column=34), "CONTRATOS DE VENTA", FILL_NAVY, FONT_WHITE_BOLD)
    
    # Fila 2: Encabezados individuales
    for col_idx, (col_name, fill, font, width) in enumerate(headers, start=1):
        cell = ws_matriz.cell(row=2, column=col_idx)
        cell.value = col_name
        cell.fill = fill
        cell.font = font
        cell.border = THIN_BORDER
        cell.alignment = ALIGN_CENTER
        ws_matriz.column_dimensions[get_column_letter(col_idx)].width = width
        
    ws_matriz.freeze_panes = "A3"
    
    cols_order = [
        # A - K
        'Concat1', 'Concat2', 'Sociedad', 'Ship From', 'Nombre SF',
        'Centro', 'Desc. Centro', 'Destino', 'Nombre Destino', 'Material', 'Denominación',
        # L - S
        'PV', 'Inicio Vigencia', 'Fin Vigencia', 'Modalidad Venta', 'Clase Cond. MP', 'Importe MP', 'UM Venta', 'Clase Cond. Flete', 'Importe Flete',
        # T - Y
        'No. Contrato Compra', 'Inicio Vigencia Compra', 'Fin Vigencia Compra', 'Costo Total TRAOPE', 'Flete Compra', 'MP Compra (Costo Material)',
        # Z
        'Margen Material (MOP %)',
        # AA - AI
        'UM Costo', 'Tipo Operación', 'Nivel Autorización / Alerta',
        'Validacion 1', 'Validacion 2', 'Semaforo',
        'No. Contrato Venta', 'UM Contrato', 'Precio Contrato'
    ]
    
    df_sub_copy = df_matriz_sub.copy()
    for c in cols_order:
        if c not in df_sub_copy.columns:
            df_sub_copy[c] = None
            
    df_out = df_sub_copy[cols_order]
    
    for r_idx, row in enumerate(df_out.itertuples(index=False), start=3):
        soc_val = str(row[2]).strip() if row[2] is not None else ""
        tipo_op_val = str(row[28]).strip() if row[28] is not None else ""
        fin_vig_compra = row[22]
        es_expirando = es_proximo_a_vencer(fin_vig_compra) if (tipo_op_val == 'TERCEROS' or soc_val in ('7180', '7277')) else False
        
        for c_idx, val in enumerate(row, start=1):
            cell = ws_matriz.cell(row=r_idx, column=c_idx)
            fill = None
            align = ALIGN_LEFT
            numfmt = 'General'
            font = FONT_NORMAL
            try:
                is_na = pd.isna(val)
            except (TypeError, ValueError):
                is_na = False
                
            # Formateo de fechas nativas DD/MM/AAAA (Cols 13, 14, 22, 23)
            if c_idx in [13, 14, 22, 23]:
                f_obj = a_fecha_excel(val)
                if f_obj is not None:
                    cell.value = f_obj
                    numfmt = 'DD/MM/YYYY'
                else:
                    cell.value = "" if is_na else sanitize_xml(val)
                align = ALIGN_CENTER
            elif is_na:
                cell.value = ""
            else:
                cell.value = sanitize_xml(val)
                
            font = FONT_NORMAL
            
            # Formatos numéricos y alineaciones
            # Moneda: Importe MP (17), Importe Flete (20), Costo Total (24), Flete Compra (25), MP Compra (26), Val 1 (31), Val 2 (32), Precio Contrato (36)
            if c_idx in [17, 20, 24, 25, 26, 31, 32, 36]: 
                numfmt = '$#,##0.00'
                align = ALIGN_RIGHT
            elif c_idx == 27: # Margen MOP % (Col AA)
                numfmt = '0.0%'
                align = ALIGN_RIGHT
                if isinstance(val, (int, float)) and pd.notna(val):
                    if soc_val == '7100':
                        fill = FILL_WHITE
                    elif val < 0.05:
                        fill = FILL_RED
                    elif val > 0.08:
                        fill = FILL_GREEN
                    else:
                        fill = FILL_REGIONAL
            elif c_idx == 12: # PV (Col L)
                numfmt = '#,##0.000'
                align = ALIGN_RIGHT
            elif c_idx in [3, 4, 6, 8, 10, 13, 14, 15, 16, 18, 19, 21, 22, 23, 28, 29, 30, 33, 34, 35]:
                align = ALIGN_CENTER
            else:
                align = ALIGN_LEFT
                
            # Alerta Próximo a Vencer en Contratos de Compra Terceros (Cols 22 y 23)
            if c_idx in [22, 23] and es_expirando:
                fill = FILL_WARN
                
            # Alertas de Gobernanza (Col 30)
            if c_idx == 30 and isinstance(val, str):
                if 'Champion' in val:
                    fill = FILL_GREEN
                elif 'Regional' in val:
                    fill = FILL_REGIONAL
                elif 'Alerta' in val or 'Nacional' in val:
                    fill = FILL_RED
                    font = FONT_BLACK_BOLD
                    
            # Semáforo (Col 33)
            if c_idx == 33 and isinstance(val, str):
                if val in ('SIN_FLETE', 'SIN_PV', 'SIN_COSTO', 'SIN_MP', 'DISC_COND_EXP'):
                    fill = FILL_ORANGE
                elif val == 'DIFERENCIA':
                    fill = FILL_WARN
                elif val == 'ALERTA_MARGEN':
                    fill = FILL_RED
                    font = FONT_BLACK_BOLD
                elif val == 'DISCREPANCIA_ORG':
                    fill = FILL_RED
                elif val == 'OK':
                    fill = FILL_GREEN
                    
            # Validación 2 amarilla si abs > 1 (Col 32) (Exclusivo para Filiales 7100)
            if c_idx == 32 and isinstance(val, (int, float)) and pd.notna(val):
                if abs(val) > 1 and soc_val == '7100':
                    fill = FILL_WARN
            _aplicar_estilo(cell, font, THIN_BORDER, fill, align, numfmt)


RE_CODIGO_CEDIS = re.compile(r'[A-Za-z0-9][A-Za-z0-9_-]{0,19}')


def validar_codigo_cedis(codigo):
    """Los códigos de CEDIS se usan como nombre de archivo/carpeta: solo alfanuméricos, '_' y '-'."""
    if not isinstance(codigo, str) or not RE_CODIGO_CEDIS.fullmatch(codigo):
        raise ValueError(f'Código de CEDIS no válido para archivo: {codigo!r}')
    return codigo


def _resolver_workers(workers, n_tareas):
    if workers is None:
        cpus = getattr(os, 'process_cpu_count', os.cpu_count)() or 1
        workers = min(cpus, 4)
    return max(1, min(int(workers), n_tareas))


def _generar_cedis(tarea):
    """Escribe las versiones de un CEDIS. Devuelve (centro, None) o (centro, mensaje_de_error)."""
    centro, df_centro, versiones, destino, filtro_traope = tarea
    try:
        for version, master, cliente in versiones:
            carpeta = os.path.join(destino, version)
            archivo = escribir_excel(
                df_centro, cedis=[centro], out_dir=carpeta,
                filtro_traope=filtro_traope, formato_hojas='consolidado',
                generar_master=master, generar_cliente=cliente,
                exportar_powerbi=False,
            )
            if archivo:
                os.replace(archivo, os.path.join(carpeta, f'{centro}.xlsx'))
        return centro, None
    except Exception as exc:  # se reporta y se continúa con los demás CEDIS
        return centro, f'{type(exc).__name__}: {exc}'


def escribir_excel(df_matriz, cedis=None, out_dir=None, raw_data_frames=None, filtro_traope='2024', formato_hojas='consolidado', generar_master=True, generar_cliente=True, exportar_powerbi=True, progreso=None, workers=None):
    """
    Genera el archivo Excel corporativo CEMEX optimizado con Dashboard y distribución de hojas seleccionada.
    Soporta generación de Versión Master (interna), Versión Cliente Final y Dataset para Power BI.
    """
    if df_matriz.empty:
        logging.error("DataFrame vacío, no se generará Excel.")
        return None
        
    if formato_hojas == 'archivos_por_cedis':
        destino = os.path.abspath(out_dir or os.path.join(os.getcwd(), 'output'))
        os.makedirs(destino, exist_ok=True)
        centros = df_matriz['Centro'].astype('string').str.strip()
        lista_centros = [c for c in sorted(centros.dropna().unique()) if c]
        for centro in lista_centros:
            validar_codigo_cedis(centro)
        versiones = []
        if generar_master:
            versiones.append(('Master', True, False))
        if generar_cliente:
            versiones.append(('ClienteFinal', False, True))

        tareas = [
            (centro, df_matriz.loc[centros.eq(centro).fillna(False)].copy(), versiones, destino, filtro_traope)
            for centro in lista_centros
        ]
        n_workers = _resolver_workers(workers, len(tareas))
        logging.info(f"Generando {len(tareas)} CEDIS x {len(versiones)} versión(es) con {n_workers} proceso(s)")
        fallos = []

        def _registrar(numero, resultado):
            centro, error = resultado
            if progreso:
                progreso(f'CEDIS {centro} ({numero}/{len(tareas)})')
            if error:
                logging.error(f"CEDIS {centro}: {error}")
                fallos.append((centro, error))

        if n_workers <= 1:
            for numero, tarea in enumerate(tareas, 1):
                _registrar(numero, _generar_cedis(tarea))
        else:
            from concurrent.futures import ProcessPoolExecutor, as_completed
            with ProcessPoolExecutor(max_workers=n_workers) as pool:
                futuros = [pool.submit(_generar_cedis, t) for t in tareas]
                for numero, fut in enumerate(as_completed(futuros), 1):
                    _registrar(numero, fut.result())
        if fallos:
            detalle = '; '.join(f'{c}: {e}' for c, e in sorted(fallos))
            raise RuntimeError(f"Fallaron {len(fallos)} de {len(tareas)} CEDIS -> {detalle}")
        if exportar_powerbi:
            escribir_excel(
                df_matriz, cedis=cedis, out_dir=os.path.join(destino, 'PowerBI'),
                filtro_traope=filtro_traope, formato_hojas='consolidado',
                generar_master=False, generar_cliente=False, exportar_powerbi=True,
            )
        return destino

    fecha_dt = datetime.now()
    fecha_str = fecha_dt.strftime('%Y%m%d_%H%M%S')
    fecha_legible = fecha_dt.strftime('%d/%m/%Y %H:%M')
    
    # Construcción compacta y limpia del nombre de archivo (evita error de longitud en Windows)
    if isinstance(cedis, (list, tuple)):
        cedis_clean = [str(c).strip().upper() for c in cedis if str(c).strip().upper() not in ('TODOS', '')]
        if len(cedis_clean) == 0:
            cedis_tag = "TODOS"
            cedis_label = "TODOS LOS CEDIS"
        elif len(cedis_clean) == 1:
            cedis_tag = cedis_clean[0]
            cedis_label = cedis_clean[0]
        elif len(cedis_clean) <= 3:
            cedis_tag = "_".join(cedis_clean)
            cedis_label = ", ".join(cedis_clean)
        else:
            cedis_tag = f"MultiCEDIS_{len(cedis_clean)}Centros"
            cedis_label = f"{len(cedis_clean)} CEDIS ({', '.join(cedis_clean[:3])}...)"
    elif cedis and str(cedis).strip().upper() not in ('TODOS', ''):
        c_clean = str(cedis).strip().replace(' ', '_').replace(',', '_')
        cedis_tag = c_clean[:25]
        cedis_label = str(cedis).strip()
    else:
        cedis_tag = "TODOS"
        cedis_label = "TODOS LOS CEDIS"
        
    fmt_tag = {
        'consolidado': 'Consolidado',
        'por_cedis': 'PorCEDIS',
        'por_sociedad': 'PorSociedad',
        'hibrido': 'Hibrido'
    }.get(formato_hojas, 'Consolidado')
    
    tag_ft_file = "C2029" if str(filtro_traope).strip() == '2029' else "C2024"
    if out_dir is None:
        out_dir = os.path.join(os.getcwd(), "output")
    os.makedirs(out_dir, exist_ok=True)
    
    archivos_generados = []
    
    # =========================================================================
    # 1. GENERACIÓN VERSIÓN MASTER (COMPLETA / INTERNA)
    # =========================================================================
    if generar_master:
        out_file_master = os.path.join(out_dir, f"Matriz_Precios_{cedis_tag}_Master_{fmt_tag}_{tag_ft_file}_{fecha_str}.xlsx")
        logging.info(f"Escribiendo Versión Master: {out_file_master}")
        
        wb_master = openpyxl.Workbook()
        
        if formato_hojas == 'consolidado':
            ws_m = wb_master.active
            ws_m.title = "Matriz"
            poblar_hoja_matriz(ws_m, df_matriz, "Matriz", es_cliente_final=False)
        elif formato_hojas == 'por_cedis':
            centros = sorted([str(c) for c in df_matriz['Centro'].dropna().unique()])
            first = True
            for c in centros:
                df_c = df_matriz[df_matriz['Centro'].astype(str) == c]
                if df_c.empty:
                    continue
                title_sheet = sanitize_sheet_name(f"CEDIS_{c}")
                if first:
                    ws_c = wb_master.active
                    ws_c.title = title_sheet
                    first = False
                else:
                    ws_c = wb_master.create_sheet(title=title_sheet)
                poblar_hoja_matriz(ws_c, df_c, f"CEDIS {c}", es_cliente_final=False)
        elif formato_hojas == 'por_sociedad':
            sociedades = sorted([str(s) for s in df_matriz['Sociedad'].dropna().unique()])
            map_soc_names = {
                '7100': '7100 - Filiales Concretos',
                '7180': '7180 - Agregados Terceros',
                '7277': '7277 - Terceros Especial'
            }
            first = True
            for s in sociedades:
                df_s = df_matriz[df_matriz['Sociedad'].astype(str) == s]
                if df_s.empty:
                    continue
                s_nom = map_soc_names.get(s, f"Sociedad_{s}")
                title_sheet = sanitize_sheet_name(s_nom)
                if first:
                    ws_s = wb_master.active
                    ws_s.title = title_sheet
                    first = False
                else:
                    ws_s = wb_master.create_sheet(title=title_sheet)
                poblar_hoja_matriz(ws_s, df_s, s_nom, es_cliente_final=False)
        elif formato_hojas == 'hibrido':
            ws_global = wb_master.active
            ws_global.title = "Matriz Global"
            poblar_hoja_matriz(ws_global, df_matriz, "Matriz Global", es_cliente_final=False)
            
            centros = sorted([str(c) for c in df_matriz['Centro'].dropna().unique()])
            for c in centros:
                df_c = df_matriz[df_matriz['Centro'].astype(str) == c]
                if df_c.empty:
                    continue
                title_sheet = sanitize_sheet_name(f"CEDIS_{c}")
                ws_c = wb_master.create_sheet(title=title_sheet)
                poblar_hoja_matriz(ws_c, df_c, f"CEDIS {c}", es_cliente_final=False)
        else:
            ws_m = wb_master.active
            ws_m.title = "Matriz"
            poblar_hoja_matriz(ws_m, df_matriz, "Matriz", es_cliente_final=False)
            
        construir_dashboard_ejecutivo(wb_master, df_matriz, cedis_label, fecha_legible, filtro_traope=filtro_traope)
        wb_master.save(out_file_master)
        archivos_generados.append(out_file_master)

    # =========================================================================
    # 2. GENERACIÓN VERSIÓN CLIENTE FINAL (COLUMNAS SENSIBLES OCULTAS)
    # =========================================================================
    if generar_cliente:
        out_file_cli = os.path.join(out_dir, f"Matriz_Precios_{cedis_tag}_ClienteFinal_{fmt_tag}_{tag_ft_file}_{fecha_str}.xlsx")
        logging.info(f"Escribiendo Versión Cliente Final: {out_file_cli}")
        
        wb_cli = openpyxl.Workbook()
        
        if formato_hojas == 'consolidado':
            ws_m = wb_cli.active
            ws_m.title = "Matriz Precios"
            poblar_hoja_matriz(ws_m, df_matriz, "Matriz Precios", es_cliente_final=True)
        elif formato_hojas == 'por_cedis':
            centros = sorted([str(c) for c in df_matriz['Centro'].dropna().unique()])
            first = True
            for c in centros:
                df_c = df_matriz[df_matriz['Centro'].astype(str) == c]
                if df_c.empty:
                    continue
                title_sheet = sanitize_sheet_name(f"CEDIS_{c}")
                if first:
                    ws_c = wb_cli.active
                    ws_c.title = title_sheet
                    first = False
                else:
                    ws_c = wb_cli.create_sheet(title=title_sheet)
                poblar_hoja_matriz(ws_c, df_c, f"CEDIS {c}", es_cliente_final=True)
        elif formato_hojas == 'por_sociedad':
            sociedades = sorted([str(s) for s in df_matriz['Sociedad'].dropna().unique()])
            map_soc_names = {
                '7100': '7100 - Filiales Concretos',
                '7180': '7180 - Agregados Terceros',
                '7277': '7277 - Terceros Especial'
            }
            first = True
            for s in sociedades:
                df_s = df_matriz[df_matriz['Sociedad'].astype(str) == s]
                if df_s.empty:
                    continue
                s_nom = map_soc_names.get(s, f"Sociedad_{s}")
                title_sheet = sanitize_sheet_name(s_nom)
                if first:
                    ws_s = wb_cli.active
                    ws_s.title = title_sheet
                    first = False
                else:
                    ws_s = wb_cli.create_sheet(title=title_sheet)
                poblar_hoja_matriz(ws_s, df_s, s_nom, es_cliente_final=True)
        else:
            ws_m = wb_cli.active
            ws_m.title = "Matriz Precios"
            poblar_hoja_matriz(ws_m, df_matriz, "Matriz Precios", es_cliente_final=True)
            
        wb_cli.save(out_file_cli)
        archivos_generados.append(out_file_cli)

    # =========================================================================
    # 3. EXPORTACIÓN DATASET Y PROYECTO PARA POWER BI (.PBIP)
    # =========================================================================
    if exportar_powerbi:
        pbi_file = os.path.join(out_dir, f"Base_PowerBI_Agregados_{fecha_str}.xlsx")
        try:
            with pd.ExcelWriter(pbi_file, engine='openpyxl') as writer:
                df_matriz.to_excel(writer, sheet_name="Data_Agregados", index=False)
            logging.info(f"Dataset Power BI exportado: {pbi_file}")
            archivos_generados.append(pbi_file)
            
            # Generar / Actualizar proyecto completo Power BI (.pbip)
            try:
                from . import powerbi as build_powerbi_pbip
                pbip_proj_dir = os.path.join(out_dir, "PowerBI_Project")
                pbip_path = build_powerbi_pbip.crear_proyecto_pbip(pbip_proj_dir, pbi_file)
                archivos_generados.append(pbip_path)
            except Exception as e_pbip:
                logging.warning(f"No se pudo crear el proyecto .pbip: {e_pbip}")
                
        except Exception as e:
            logging.warning(f"No se pudo generar archivo plano Power BI: {e}")

    logging.info(f"¡Proceso completado exitosamente! Archivos generados: {len(archivos_generados)}")
    return archivos_generados[0] if archivos_generados else None

# =============================================================================
# PUBLICACIÓN SEGMENTADA A CARPETA COMPARTIDA (CHAMPIONS / CLIENTES)
# =============================================================================

def publicar_matrices_champions(df_matriz, ruta_compartida, cedis_list=None, subcarpetas=True):
    """
    Publica las matrices de precios segmentadas para los Champions en la carpeta compartida especificada
    (SharePoint, OneDrive sincronizado, o carpeta de red UNC).
    
    Cada archivo se genera en versión 'Cliente Final' (con costos internos TRAOPE y márgenes protegidos)
    y contiene ÚNICAMENTE la información del CEDIS que le corresponde a dicho Champion.
    """
    if df_matriz.empty:
        raise ValueError("El conjunto de datos está vacío, no hay información para publicar.")
        
    os.makedirs(ruta_compartida, exist_ok=True)
    
    # Determinar qué centros procesar
    if cedis_list:
        centros = [str(c).strip().upper() for c in cedis_list if str(c).strip().upper() not in ('', 'TODOS')]
    else:
        centros = sorted([str(c).strip().upper() for c in df_matriz['Centro'].dropna().unique() if str(c).strip().upper() != ''])
        
    if not centros:
        raise ValueError("No se encontraron centros CEDIS válidos para publicar.")
        
    archivos_generados = []
    rutas_por_cedis = {}
    total_rutas = 0
    
    for c in centros:
        validar_codigo_cedis(c)
        df_c = df_matriz[df_matriz['Centro'].astype(str).str.strip().str.upper() == c]
        if df_c.empty:
            continue
            
        rutas_cnt = len(df_c)
        rutas_por_cedis[c] = rutas_cnt
        total_rutas += rutas_cnt
        
        # Subcarpeta individual por CEDIS si está habilitado (permite asignar permisos individuales)
        dest_dir = os.path.join(ruta_compartida, f"CEDIS_{c}") if subcarpetas else ruta_compartida
        os.makedirs(dest_dir, exist_ok=True)
        
        file_path = os.path.join(dest_dir, f"Matriz_Precios_{c}.xlsx")
        
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = sanitize_sheet_name(f"CEDIS_{c}")
        poblar_hoja_matriz(ws, df_c, f"CEDIS {c}", es_cliente_final=True)
        wb.save(file_path)
        archivos_generados.append(file_path)
        logging.info(f"Publicado CEDIS {c}: {file_path} ({rutas_cnt} rutas)")
        
    # Escribir manifiesto de control de auditoría
    fecha_dt = datetime.now()
    manifest_path = os.path.join(ruta_compartida, "_Control_Publicacion_Champions.txt")
    with open(manifest_path, "w", encoding="utf-8") as f_man:
        f_man.write("=================================================================\n")
        f_man.write("CEMEX AGREGADOS - REGISTRO DE PUBLICACIÓN A CARPETA COMPARTIDA\n")
        f_man.write("=================================================================\n")
        f_man.write(f"Fecha y Hora: {fecha_dt.strftime('%d/%m/%Y %H:%M:%S')}\n")
        f_man.write(f"Usuario emisor: {os.getenv('USERNAME', 'N/A')} en {os.getenv('COMPUTERNAME', 'N/A')}\n")
        f_man.write(f"Destino: {ruta_compartida}\n")
        f_man.write(f"Estructura: {'Subcarpetas individuales por CEDIS' if subcarpetas else 'Archivos directos'}\n")
        f_man.write(f"Nivel de seguridad: Versión Cliente Final (Costos y márgenes sensibles protegidos)\n")
        f_man.write(f"Total CEDIS publicados: {len(rutas_por_cedis)}\n")
        f_man.write(f"Total rutas distribuidas: {total_rutas}\n")
        f_man.write("-----------------------------------------------------------------\n")
        f_man.write("DETALLE DE ARCHIVOS POR CENTRO:\n")
        for c, cnt in rutas_por_cedis.items():
            sub_tag = f"CEDIS_{c}/Matriz_Precios_{c}.xlsx" if subcarpetas else f"Matriz_Precios_{c}.xlsx"
            f_man.write(f"  * Centro {c}: {cnt:4d} rutas -> {sub_tag}\n")
        f_man.write("=================================================================\n")
        
    return {
        'exito': True,
        'ruta': ruta_compartida,
        'total_cedis': len(rutas_por_cedis),
        'total_rutas': total_rutas,
        'archivos': archivos_generados,
        'manifiesto': manifest_path,
        'rutas_por_cedis': rutas_por_cedis
    }
