"""Prueba de extremo a extremo con el libro real (se omite si no está en data/)."""
import pytest
from openpyxl import load_workbook

from cemex_matriz import cli, config

try:
    FUENTE = config.detectar_fuente()
except FileNotFoundError:
    FUENTE = None

pytestmark = pytest.mark.skipif(FUENTE is None, reason="No hay libro fuente en data/")


def test_generar_un_cedis_cliente_final(tmp_path):
    codigo = cli.main(["generar", "--cedis", "DW75", "--output", str(tmp_path), "--no-publicar",
                       "--workers", "1", "--sin-master", "--sin-sync"])
    assert codigo == 0
    ws = load_workbook(tmp_path / "ClienteFinal" / "DW75.xlsx").worksheets[0]
    cab = [c.value for c in ws[2]]
    assert "Inicio Vigencia Flete" in cab and "UM Compra" in cab
    assert cab[-1] == "Margen Material %"
    assert ws.cell(row=1, column=len(cab)).value in (None, "")
    # PV de DW75 / 10282396 (antes vacío) se toma de TRAOPE
    col_mat, col_pv = cab.index("Material") + 1, cab.index("PV") + 1
    pv = [ws.cell(row=r, column=col_pv).value for r in range(3, ws.max_row + 1)
          if str(ws.cell(row=r, column=col_mat).value) == "10282396"]
    assert pv and all(isinstance(v, (int, float)) and v > 0 for v in pv)


def test_cedis_inexistente_termina_con_error(tmp_path):
    assert cli.main(["generar", "--cedis", "NOEXISTE", "--output", str(tmp_path), "--no-publicar", "--sin-sync"]) == cli.ERR_USO
