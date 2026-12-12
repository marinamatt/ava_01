"""Testes offline do vinculo setor/renda IBGE (sem rede)."""
from __future__ import annotations

from argparse import Namespace
from pathlib import Path

from openpyxl import Workbook, load_workbook

from ibge_renda_por_coordenada import (
    Ponto,
    VAR_MEDIANA,
    achar_coluna,
    area_setor,
    as_id,
    carregar_renda,
    coordenada_brasil,
    corrigir_lat_lon,
    duplicados,
    gravar,
    ler_pontos,
    normalizar_cd_setor,
    parse_num,
    ponto_no_setor,
)


def test_parse_num_formatos():
    assert parse_num("1.500,00") == 1500.0
    assert parse_num("1,500.00") == 1500.0
    assert parse_num("1500,00") == 1500.0
    assert parse_num("X") is None
    assert parse_num("") is None
    assert parse_num(2200) == 2200.0
    assert parse_num("2453.03") == 2453.03


def test_normalizar_cd_setor():
    assert normalizar_cd_setor("420820305000473") == "420820305000473"
    assert normalizar_cd_setor(420820305000473) == "420820305000473"
    assert normalizar_cd_setor("420820305000473.0") == "420820305000473"
    assert normalizar_cd_setor(None) is None


def test_ponto_no_setor_quadrado_e_buraco():
    externo = [[0.0, 0.0], [4.0, 0.0], [4.0, 4.0], [0.0, 4.0], [0.0, 0.0]]
    buraco = [[1.0, 1.0], [1.0, 2.0], [2.0, 2.0], [2.0, 1.0], [1.0, 1.0]]
    assert ponto_no_setor(0.5, 0.5, [externo]) is True
    assert ponto_no_setor(5.0, 5.0, [externo]) is False
    assert ponto_no_setor(1.5, 1.5, [externo, buraco]) is False
    assert ponto_no_setor(0.5, 0.5, [externo, buraco]) is True
    assert ponto_no_setor(0.0, 2.0, [externo]) is True
    assert area_setor([externo, buraco]) < area_setor([externo])


def test_lat_lon_invertidas():
    lat, lon = corrigir_lat_lon(-48.74, -26.90)
    assert coordenada_brasil(lat, lon)
    assert lat == -26.90
    assert lon == -48.74


def test_achar_coluna_e_id():
    header = ["Código", "Latitude", "lng"]
    assert achar_coluna(header, {"LATITUDE", "LAT"}) == 1
    assert achar_coluna(header, {"LONGITUDE", "LNG"}) == 2
    assert as_id(2.0, "9") == "2"
    assert as_id(None, "9") == "9"


def test_carregar_renda_filtra_prefixo(tmp_path: Path):
    csv_path = tmp_path / "renda.csv"
    csv_path.write_text(
        "CD_SETOR;V06001;V06002;V06003;V06004;V06005;V06006\n"
        "420820305000473;10;20;1.5;2690.55;1;2200\n"
        "420540205000001;8;16;1.2;1000;1;900\n"
        '"110001505000002";1;2;1;100;1;80\n',
        encoding="utf-8-sig",
    )
    renda = carregar_renda(csv_path, {"4208203"})
    assert "420820305000473" in renda
    assert "420540205000001" not in renda
    assert renda["420820305000473"][VAR_MEDIANA] == 2200.0


def test_ler_pontos_ignora_rodape_e_fora_do_brasil(tmp_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.append(["id", "lat", "lng", "endereco"])
    ws.append(["A", -26.85, -49.27, "Rua 1"])
    ws.append([None, None, None, None])
    ws.append(["B", 40.0, -3.0, "Madrid"])
    path = tmp_path / "pts.xlsx"
    wb.save(path)
    wb.close()
    wb2 = load_workbook(path)
    args = Namespace(lat=None, lon=None, id=None, municipio=None)
    pontos, meta = ler_pontos(wb2.active, args)
    wb2.close()
    assert meta["col_lat"] == 2
    assert len(pontos) == 2
    assert pontos[0].lat is not None
    assert pontos[1].lat is None
    assert pontos[1].metodo == "sem vínculo"


def test_duplicados_e_gravar_reusa_colunas(tmp_path: Path):
    origem = tmp_path / "imoveis.xlsx"
    destino = tmp_path / "saida.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "dados"
    ws.append(["id", "latitude", "longitude", "setor_censitario", "renda_ibge", "obs"])
    ws.append(["ESP-1", -26.9, -48.7, None, None, "x"])
    wb.save(origem)
    wb.close()
    pontos = [
        Ponto(linha=2, id="ESP-1", lat=-26.9, lon=-48.7, municipio_planilha="Itajai",
              endereco="", setor="420820305000473", metodo="exato", distancia_m=0.0),
    ]
    renda = {"420820305000473": {VAR_MEDIANA: 2200.0}}
    gravar(origem, destino, "dados", pontos, renda)
    out = load_workbook(destino)
    ws = out["dados"]
    assert [c.value for c in ws[1]][:5] == [
        "id", "latitude", "longitude", "setor_censitario", "renda_ibge",
    ]
    assert ws.cell(2, 4).value == "420820305000473"
    assert ws.cell(2, 4).number_format == "@"
    assert ws.cell(2, 5).value == 2200.0
    assert "Auditoria_Setor_Renda" in out.sheetnames
    aud = out["Auditoria_Setor_Renda"]
    assert aud.cell(2, 1).value == "ESP-1"
    assert aud.cell(2, 12).value == 2200.0
    out.close()
    dups = duplicados(pontos + pontos)
    assert len(dups) == 1
