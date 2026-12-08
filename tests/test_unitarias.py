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
