import json

import openpyxl
import pandas as pd
import pytest

from cemex_matriz import cache, catalogos, cli, engine


# --------------------------------------------------------------- seguridad
@pytest.mark.parametrize("codigo", ["../x", "D8/36", "", "D836 ", "a" * 21, "..\\Windows", "D8*", None])
def test_codigo_cedis_peligroso_rechazado(codigo):
    with pytest.raises(ValueError):
        engine.validar_codigo_cedis(codigo)


@pytest.mark.parametrize("codigo", ["D836", "DW75", "D8_36", "dw-75"])
def test_codigo_cedis_valido(codigo):
    assert engine.validar_codigo_cedis(codigo) == codigo


def test_cli_rechaza_cedis_con_ruta():
    with pytest.raises(cli.ErrorUso):
        cli._normalizar_cedis(["D836", "../../etc"])


def test_cli_cedis_formatos():
    assert cli._normalizar_cedis(None) is None
    assert cli._normalizar_cedis(["TODOS"]) is None
    assert cli._normalizar_cedis(["d836,dw66", "D836"]) == ["D836", "DW66"]


def test_formula_se_neutraliza():
    assert engine.sanitize_xml("=HYPERLINK(\"http://x\")").startswith("'=")
    assert engine.sanitize_xml("normal") == "normal"
    assert engine.sanitize_xml("a\x00b") == "ab"


def test_celda_con_formula_se_guarda_como_texto(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = engine.sanitize_xml("=1+1")
    assert ws["A1"].data_type == "s"


# --------------------------------------------------------------- caché / catálogos
def test_cache_roundtrip_y_invalidacion(tmp_path, monkeypatch):
    monkeypatch.setenv("CEMEX_CACHE_DIR", str(tmp_path / "c"))
    fuente = tmp_path / "f.xlsx"
    fuente.write_bytes(b"uno")
    datos = {"A": pd.DataFrame({"x": ["1", None], "y": ["a", "b"]})}
    assert cache.leer(fuente, ["A"]) is None
    cache.escribir(fuente, datos)
    leido = cache.leer(fuente, ["A"])
    assert leido["A"].equals(datos["A"])
    fuente.write_bytes(b"dos-distinto")  # cambia tamaño
    assert cache.leer(fuente, ["A"]) is None


def test_catalogos_json(tmp_path):
    ruta = tmp_path / "c.json"
    ruta.write_text(json.dumps({"cedis": {"D1": "X"}, "destinos": {"9": "Y"}}), encoding="utf-8")
    assert catalogos.cargar_catalogos(ruta)["cedis"] == {"D1": "X"}
    assert catalogos.cargar_catalogos(tmp_path / "no.json") == {"cedis": {}, "destinos": {}}


# --------------------------------------------------------------- motor
def test_filadict_se_comporta_como_fila():
    f = engine.FilaDict({"a": 1})
    assert "a" in f.index and "b" not in f.index and f.get("b", 2) == 2 and f["a"] == 1


def _df_demo():
    return pd.DataFrame({"Centro": ["D1", "D1", "D2"], "Material": ["m1", "m2", "m3"]})


def test_resolver_workers():
    assert engine._resolver_workers(1, 10) == 1
    assert engine._resolver_workers(99, 3) == 3
    assert engine._resolver_workers(None, 5) >= 1


def test_escritura_paralela_rechaza_cedis_peligroso(tmp_path):
    df = pd.DataFrame({"Centro": ["../mal"], "Material": ["m"]})
    with pytest.raises(ValueError):
        engine.escribir_excel(df, None, str(tmp_path), formato_hojas="archivos_por_cedis", exportar_powerbi=False)
    assert not any(tmp_path.rglob("*.xlsx"))


def test_bloqueo_impide_doble_ejecucion(tmp_path):
    with cli._bloqueo(tmp_path):
        with pytest.raises(cli.ErrorUso):
            with cli._bloqueo(tmp_path):
                pass
    with cli._bloqueo(tmp_path):  # se libera al terminar
        pass


# --------------------------------------------------------------- reglas negocio nov-2026
def _data_minima(mp_rows, fte_rows=None, traope_rows=None, pv_rows=None, cto_rows=None):
    return {
        "PVTA_MAT VK13": pd.DataFrame(mp_rows),
        "PVTA_FTE VK13": pd.DataFrame(
            fte_rows or [],
            columns=["Clase Cond.", "Org. Ventas", "Shipfrom", "Centro", "Destinatario",
                     "Cond. Exp.", "Material", "Inicio Validez", "Fin Validez", "Modif_Date", "Importe", "Unidad"],
        ),
        "CONT_COMPRA TRAOPE": pd.DataFrame(
            traope_rows or [],
            columns=["Doc. Compras", "Pos", "Ship From", "Nombre SF", "Centro", "Descripción Centro",
                     "Destino", "Nombre Destino", "Material", "Descripción Material", "Peso Vol.",
                     "Válido de", "Validez a", "Modif_Date", "Precio neto pedido", "UM Precio Pedido"],
        ),
        "PESO_VOL": pd.DataFrame(
            pv_rows or [],
            columns=["Material", "Texto de material", "Cant. UMB", "Cant. UMA"],
        ),
        "CONT_VTA ZSDD4501": pd.DataFrame(
            cto_rows or [],
            columns=["Org. Ventas", "UM", "Cond. Exp.", "Llave", "Precio Neto",
                     "Fecha Fin validez", "Fecha Inicio validez", "Fecha Creación", "Ruta A",
                     "Shipfrom", "Centro", "Destino", "Material"],
        ),
    }


def test_cond_exp_solo_vk13_y_ruta_b_contratos():
    data = _data_minima(
        mp_rows=[{
            "Clase Cond.": "ZMA6", "Org. Ventas": "7180", "Shipfrom": "900001", "Centro": "D830",
            "Destinatario": "670001", "Material": "100001", "Inicio Validez": "20260101",
            "Valido a": "99991231", "Modif_Date": "20261101", "Importe": "200", "Unidad": "M3",
        }],
        # Sin flete en VK13 -> debe derivar cond_exp='2' (Recogido) sin cascada al contrato '1'
        fte_rows=[],
        traope_rows=[{
            "Doc. Compras": "460001", "Pos": "10", "Ship From": "900001", "Nombre SF": "SF TEST",
            "Centro": "D830", "Descripción Centro": "CEDIS QRO", "Destino": "670001",
            "Nombre Destino": "OBRA 1", "Material": "100001", "Descripción Material": "ARENA",
            "Peso Vol.": "1.500", "Válido de": "20260101", "Validez a": "20291231",
            "Modif_Date": "20261101", "Precio neto pedido": "150", "UM Precio Pedido": "M3",
        }],
        # Contrato en Ruta A tiene Cond. Exp. '1' (Entregado) -> debe marcar DISC_COND_EXP
        cto_rows=[{
            "Org. Ventas": "7180", "UM": "M3", "Cond. Exp.": "01", "Llave": "250001-10",
            "Precio Neto": "200", "Fecha Fin validez": "20291231", "Fecha Inicio validez": "20260101",
            "Fecha Creación": "20260101", "Ruta A": "D830-900001-670001-100001",
            "Shipfrom": "900001", "Centro": "D830", "Destino": "670001", "Material": "100001",
        }],
    )
    matriz, *_ = engine.procesar_datos(data, cedis=["D830"])
    assert len(matriz) == 1
    fila = matriz.iloc[0]
    assert fila["Cond. Expedición"] == "2"
    assert fila["Modalidad Venta"] == "Recogido"
    assert fila["Semaforo"] == "DISC_COND_EXP"
    assert pytest.approx(float(fila["PV"]), rel=1e-3) == 1.5


def test_pv_respeta_cant_uma_y_vigencia_vk13_anio_curso():
    data = _data_minima(
        mp_rows=[{
            "Clase Cond.": "ZMAH", "Org. Ventas": "7100", "Shipfrom": "900001", "Centro": "DW70",
            "Destinatario": "D074", "Material": "100002", "Inicio Validez": "20260101",
            "Valido a": "20291231", "Modif_Date": "20261110", "Importe": "150", "Unidad": "TN",
        }],
        pv_rows=[{"Material": "100002", "Texto de material": "GRAVA", "Cant. UMB": "145", "Cant. UMA": "100"}],
    )
    matriz, *_ = engine.procesar_datos(data, cedis=["DW70"], filtro_traope="2024")
    assert len(matriz) == 1
    assert pytest.approx(float(matriz.iloc[0]["PV"]), rel=1e-4) == 1.45

