#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ibge_renda_por_coordenada.py
Enriquece uma planilha de imóveis (ou qualquer lista de pontos com latitude/longitude)
com o codigo do setor censitario do Censo 2022 e a renda mediana do responsavel (V06006).

Pipeline:
  1. Le a planilha, identifica lat/lon, conta pontos validos e coordenadas duplicadas.
  2. Consulta a malha oficial 2022 no servico ArcGIS por INTERSECAO (lotes multiponto).
  3. Baixa os aneis dos setores candidatos e testa ponto-em-poligono em Python puro.
  4. Pontos sem intersecao: envelope local + setor mais proximo (limite MAX_DIST_M).
  5. Extrai do CSV nacional, em streaming, as variaveis dos setores do municipio.
  6. Confere se todo setor atribuido existe na base de renda.
  7. Grava CD_SETOR como TEXTO e RENDA_MEDIANA numerica, reusando colunas ja existentes
     quando houver, e cria a aba de auditoria.

Requisitos:  pip install requests openpyxl
Uso:
  python ibge_renda_por_coordenada.py imoveis.xlsx \
      --renda Agregados_por_setores_renda_responsavel_BR.csv
"""
from __future__ import annotations

import argparse
import csv
import json
import math
import statistics
import sys
import time
import unicodedata
from collections import defaultdict
from copy import copy
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Set, Tuple

import requests
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.worksheet.worksheet import Worksheet

# ----------------------------------------------------------------------------
# Configuracao
# ----------------------------------------------------------------------------
ARCGIS_LAYER = (
    "https://services.arcgis.com/BW7E3yqbgRO8dJzM/arcgis/rest/services/"
    "Balance_SEMAE_SC_Base/FeatureServer/8"
)

VAR_MEDIANA = "V06006"
VAR_MEDIA = "V06004"
VAR_RESP = "V06001"
VAR_MORAD = "V06002"
VAR_VAR_MOR = "V06003"
VAR_VAR_REN = "V06005"
VARS = [VAR_RESP, VAR_MORAD, VAR_VAR_MOR, VAR_MEDIA, VAR_VAR_REN, VAR_MEDIANA]

ARCGIS_BATCH = 15
GEOM_CHUNK = 40
MAX_DIST_M = 2000.0
ENVELOPE_M = 120.0
GEOM_PRECISION = 6
TIMEOUT_S = 90
RETRIES = 4

CANDIDATOS_LAT = {"LATITUDE", "LAT", "LATITUDES", "Y", "LAT_DECIMAL"}
CANDIDATOS_LON = {"LONGITUDE", "LON", "LNG", "LONG", "LONGITUDES", "X", "LON_DECIMAL"}
CANDIDATOS_ID = {"ID", "CODIGO", "COD", "INSCRICAO", "MATRICULA", "REF"}
CANDIDATOS_MUN = {"MUNICIPIO", "CIDADE", "NM_MUN", "MUN"}
CANDIDATOS_END = {"ENDERECO", "END", "LOGRADOURO", "DIRECAO"}
CANDIDATOS_SETOR = {"CD_SETOR", "SETOR_CENSITARIO", "SETOR", "COD_SETOR"}
CANDIDATOS_RENDA = {"RENDA_MEDIANA", "RENDA_IBGE", "V06006"}

_SESSION: Optional[requests.Session] = None


# ----------------------------------------------------------------------------
# Utilidades
# ----------------------------------------------------------------------------
def session() -> requests.Session:
    global _SESSION
    if _SESSION is None:
        _SESSION = requests.Session()
        _SESSION.headers.update({"User-Agent": "ibge-renda-por-coordenada/1.1"})
    return _SESSION


def norm(texto: str) -> str:
    if texto is None:
        return ""
    s = unicodedata.normalize("NFKD", str(texto))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return s.strip().upper().replace(" ", "_")


def parse_num(raw) -> Optional[float]:
    if raw is None:
        return None
    if isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        if isinstance(raw, float) and not math.isfinite(raw):
            return None
        return float(raw)
    s = str(raw).strip().strip('"').strip()
    if s in ("", "X", "x", "-", "..", "...", "NA", "nd", "None", "null"):
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        valor = float(s)
    except ValueError:
        return None
    if not math.isfinite(valor):
        return None
    return valor


def as_id(raw, fallback: str) -> str:
    if raw is None:
        return fallback
    if isinstance(raw, float) and raw.is_integer():
        return str(int(raw))
    if isinstance(raw, int):
        return str(raw)
    s = str(raw).strip()
    return s if s and s.lower() != "none" else fallback


def normalizar_cd_setor(raw) -> Optional[str]:
    if raw is None:
        return None
    if isinstance(raw, float):
        if not math.isfinite(raw):
            return None
        raw = int(raw) if raw.is_integer() else raw
    s = str(raw).strip().strip('"').replace(" ", "")
    if not s or s.lower() in ("none", "nan", "null"):
        return None
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    if s.isdigit():
        return s
    try:
        n = float(s.replace(",", "."))
        if math.isfinite(n) and n.is_integer():
            return str(int(n))
    except ValueError:
        return None
    return None


def campo_attrs(attrs: dict, *nomes: str):
    if not attrs:
        return None
    lower = {str(k).lower(): v for k, v in attrs.items()}
    for nome in nomes:
        if nome in attrs:
            return attrs[nome]
        if nome.lower() in lower:
            return lower[nome.lower()]
    return None


def arcgis_get(url: str, params: dict, retries: int = RETRIES, timeout: int = TIMEOUT_S) -> dict:
    erro: Optional[BaseException] = None
    for tentativa in range(retries):
        try:
            r = session().get(url, params=params, timeout=timeout)
            r.raise_for_status()
            data = r.json()
            if isinstance(data, dict) and "error" in data:
                raise RuntimeError(str(data["error"]))
            if not isinstance(data, dict):
                raise RuntimeError("Resposta ArcGIS inesperada")
            return data
        except (requests.RequestException, ValueError, RuntimeError) as exc:
            erro = exc
            time.sleep(1.5 * (tentativa + 1))
    raise RuntimeError(f"Falha ao consultar o servico ArcGIS: {erro}")


def envelope(lon: float, lat: float, metros: float) -> dict:
    dlat = metros / 111320.0
    mlon = 111320.0 * max(0.2, math.cos(math.radians(lat)))
    dlon = metros / mlon
    return {
        "xmin": lon - dlon,
        "ymin": lat - dlat,
        "xmax": lon + dlon,
        "ymax": lat + dlat,
        "spatialReference": {"wkid": 4326},
    }


# ----------------------------------------------------------------------------
# 1) Leitura da planilha
# ----------------------------------------------------------------------------
@dataclass
class Ponto:
    linha: int
    id: str
    lat: Optional[float]
    lon: Optional[float]
    municipio_planilha: str
    endereco: str
    setor: Optional[str] = None
    metodo: str = "sem vínculo"
    distancia_m: Optional[float] = None
    nm_mun: Optional[str] = None
    nm_bairro: Optional[str] = None
    situacao: Optional[str] = None


def achar_coluna(
    header: Sequence[str],
    candidatos: set,
    contem: Tuple[str, ...] = (),
) -> Optional[int]:
    normalizados = [norm(h) for h in header]
    for alvo in candidatos:
        if alvo in normalizados:
            return normalizados.index(alvo)
    for termo in contem:
        for i, h in enumerate(normalizados):
            if termo and termo in h:
                return i
    return None


def _indice_coluna(header: Sequence[str], nome: Optional[str], candidatos: set, contem=()) -> Optional[int]:
    if nome:
        idx = achar_coluna(header, {norm(nome)})
        if idx is not None:
            return idx
    return achar_coluna(header, candidatos, contem)


def coordenada_brasil(lat: float, lon: float) -> bool:
    return -34.0 <= lat <= 6.0 and -74.0 <= lon <= -32.0


def corrigir_lat_lon(lat: Optional[float], lon: Optional[float]) -> Tuple[Optional[float], Optional[float]]:
    if lat is None or lon is None:
        return lat, lon
    if coordenada_brasil(lat, lon):
        return lat, lon
    if coordenada_brasil(lon, lat):
        return lon, lat
    return lat, lon


def ler_pontos(ws: Worksheet, args) -> Tuple[List[Ponto], Dict[str, Optional[int]]]:
    header = [c.value for c in ws[1]]
    i_lat = _indice_coluna(header, args.lat, CANDIDATOS_LAT, ("LATITUDE", "LAT"))
    i_lon = _indice_coluna(header, args.lon, CANDIDATOS_LON, ("LONGITUDE", "LONG", "LNG"))
    i_id = _indice_coluna(header, args.id, CANDIDATOS_ID, ("ID", "CODIGO"))
    i_mun = _indice_coluna(header, args.municipio, CANDIDATOS_MUN, ("MUNICIPIO",))
    i_end = achar_coluna(header, CANDIDATOS_END)
    if i_lat is None or i_lon is None:
        raise SystemExit(
            "Nao encontrei as colunas de latitude/longitude. "
            "Informe com --lat NOME --lon NOME."
        )
    pontos: List[Ponto] = []
    for row in ws.iter_rows(min_row=2):
        linha = row[0].row
        valores = [c.value for c in row]

        def pega(idx):
            return valores[idx] if idx is not None and idx < len(valores) else None

        lat = parse_num(pega(i_lat))
        lon = parse_num(pega(i_lon))
        lat, lon = corrigir_lat_lon(lat, lon)
        pid = pega(i_id)
        mun = pega(i_mun)
        end = pega(i_end)
        if lat is None and lon is None and pid is None and end is None:
            continue
        valido = lat is not None and lon is not None and coordenada_brasil(lat, lon)
        pontos.append(
            Ponto(
                linha=linha,
                id=as_id(pid, str(linha)),
                lat=lat if valido else None,
                lon=lon if valido else None,
                municipio_planilha=str(mun).strip() if mun else "",
                endereco=str(end).strip() if end else "",
            )
        )
    meta = {
        "col_lat": i_lat + 1,
        "col_lon": i_lon + 1,
        "col_id": (i_id + 1) if i_id is not None else None,
        "col_mun": (i_mun + 1) if i_mun is not None else None,
        "col_end": (i_end + 1) if i_end is not None else None,
        "ultima_coluna": ws.max_column,
        "aba": ws.title,
    }
    return pontos, meta


def duplicados(pontos: Iterable[Ponto]) -> Dict[Tuple[float, float], List[str]]:
    grupos: Dict[Tuple[float, float], List[str]] = defaultdict(list)
    for p in pontos:
        if p.lat is not None and p.lon is not None:
            grupos[(round(p.lat, 10), round(p.lon, 10))].append(p.id)
    return {k: v for k, v in grupos.items() if len(v) > 1}


# ----------------------------------------------------------------------------
# 2) Base de renda do IBGE (CSV nacional, leitura em streaming)
# ----------------------------------------------------------------------------
def carregar_renda(caminho: Path, prefixos: set) -> Dict[str, dict]:
    if not caminho.is_file():
        raise SystemExit(f"CSV de renda nao encontrado: {caminho}")
    renda: Dict[str, dict] = {}
    last_err: Optional[BaseException] = None
    for encoding in ("utf-8-sig", "latin-1"):
        try:
            with open(caminho, "r", encoding=encoding, newline="") as fh:
                amostra = fh.read(8192)
                fh.seek(0)
                delim = ";" if amostra.count(";") >= amostra.count(",") else ","
                reader = csv.DictReader(fh, delimiter=delim)
                mapa: Dict[str, str] = {}
                for chave in reader.fieldnames or []:
                    n = norm(chave)
                    if n in ("CD_SETOR", "CDSETOR", "COD_SETOR"):
                        mapa["setor"] = chave
                    elif n in VARS or n.replace("REN_", "") in VARS:
                        mapa[n.replace("REN_", "")] = chave
                if "setor" not in mapa:
                    raise SystemExit(f"CSV sem coluna CD_SETOR. Colunas: {reader.fieldnames}")
                for row in reader:
                    cd = normalizar_cd_setor(row.get(mapa["setor"], ""))
                    if not cd or len(cd) < 7 or cd[:7] not in prefixos:
                        continue
                    renda[cd] = {
                        v: parse_num(row.get(mapa[v])) if v in mapa else None
                        for v in VARS
                    }
            last_err = None
            break
        except UnicodeDecodeError as exc:
            last_err = exc
            renda.clear()
    if last_err is not None and not renda:
        raise SystemExit(f"Nao consegui ler o CSV de renda: {last_err}")
    return renda


# ----------------------------------------------------------------------------
# 3) Malha oficial: candidatos por intersecao e geometrias
# ----------------------------------------------------------------------------
def _coletar_features(data: dict, atributos: Dict[str, dict]) -> Set[str]:
    encontrados: Set[str] = set()
    for feat in data.get("features") or []:
        attrs = feat.get("attributes") or {}
        cd = normalizar_cd_setor(campo_attrs(attrs, "cd_setor", "CD_SETOR"))
        if not cd:
            continue
        encontrados.add(cd)
        atributos[cd] = {
            "nm_mun": campo_attrs(attrs, "nm_mun", "NM_MUN"),
            "nm_bairro": campo_attrs(attrs, "nm_bairro", "NM_BAIRRO"),
            "situacao": campo_attrs(attrs, "situacao", "SITUACAO"),
        }
        rings = (feat.get("geometry") or {}).get("rings")
        if rings:
            atributos[cd]["_rings"] = rings
    return encontrados


def setores_candidatos(
    pontos: Sequence[Ponto],
    atributos: Dict[str, dict],
) -> Dict[int, Set[str]]:
    validos = [(i, p) for i, p in enumerate(pontos) if p.lat is not None]
    cand: Dict[int, Set[str]] = {i: set() for i, _ in validos}
    for inicio in range(0, len(validos), ARCGIS_BATCH):
        lote = validos[inicio:inicio + ARCGIS_BATCH]
        geom = json.dumps({
            "points": [[p.lon, p.lat] for _, p in lote],
            "spatialReference": {"wkid": 4326},
        })
        data = arcgis_get(f"{ARCGIS_LAYER}/query", {
            "f": "json",
            "geometry": geom,
            "geometryType": "esriGeometryMultipoint",
            "inSR": 4326,
            "spatialRel": "esriSpatialRelIntersects",
            "outFields": "cd_setor,nm_mun,nm_bairro,situacao",
            "returnGeometry": "false",
            "returnUnformattedValues": "true",
        })
        encontrados = _coletar_features(data, atributos)
        for i, _ in lote:
            cand[i] |= encontrados
        print(
            f"    lote {inicio // ARCGIS_BATCH + 1}: "
            f"{len(lote)} pontos -> {len(encontrados)} setores candidatos"
        )
        time.sleep(0.2)
    return cand


def geometrias(cd_setores: Iterable[str], atributos: Dict[str, dict]) -> Dict[str, list]:
    geoms: Dict[str, list] = {}
    ids = sorted({s for s in cd_setores if s})
    for inicio in range(0, len(ids), GEOM_CHUNK):
        parte = ids[inicio:inicio + GEOM_CHUNK]
        where = "cd_setor IN (" + ",".join(f"'{s}'" for s in parte) + ")"
        offset = 0
        while True:
            data = arcgis_get(f"{ARCGIS_LAYER}/query", {
                "f": "json",
                "where": where,
                "outFields": "cd_setor,nm_mun,nm_bairro,situacao",
                "returnGeometry": "true",
                "outSR": 4326,
                "geometryPrecision": GEOM_PRECISION,
                "resultOffset": offset,
                "resultRecordCount": 2000,
                "returnUnformattedValues": "true",
            })
            feats = data.get("features") or []
            _coletar_features(data, atributos)
            for feat in feats:
                attrs = feat.get("attributes") or {}
                cd = normalizar_cd_setor(campo_attrs(attrs, "cd_setor", "CD_SETOR"))
                rings = (feat.get("geometry") or {}).get("rings")
                if cd and rings:
                    geoms[cd] = rings
            if not data.get("exceededTransferLimit") or not feats:
                break
            offset += len(feats)
        time.sleep(0.1)
    return geoms


def setores_por_envelope(
    lon: float,
    lat: float,
    atributos: Dict[str, dict],
    metros: float = ENVELOPE_M,
) -> Set[str]:
    data = arcgis_get(f"{ARCGIS_LAYER}/query", {
        "f": "json",
        "geometry": json.dumps(envelope(lon, lat, metros)),
        "geometryType": "esriGeometryEnvelope",
        "inSR": 4326,
        "spatialRel": "esriSpatialRelIntersects",
        "outFields": "cd_setor,nm_mun,nm_bairro,situacao",
        "returnGeometry": "true",
        "outSR": 4326,
        "geometryPrecision": GEOM_PRECISION,
        "returnUnformattedValues": "true",
    })
    cds = _coletar_features(data, atributos)
    return cds


# ----------------------------------------------------------------------------
# 4) Teste ponto-em-poligono (sem shapely/geopandas)
# ----------------------------------------------------------------------------
def _ponto_na_aresta(x: float, y: float, rings: list, eps: float = 1e-9) -> bool:
    for ring in rings:
        n = len(ring)
        if n < 2:
            continue
        for i in range(n):
            x1, y1 = ring[i][0], ring[i][1]
            x2, y2 = ring[(i + 1) % n][0], ring[(i + 1) % n][1]
            dx, dy = x2 - x1, y2 - y1
            if dx == 0 and dy == 0:
                if math.hypot(x - x1, y - y1) <= eps:
                    return True
                continue
            t = ((x - x1) * dx + (y - y1) * dy) / (dx * dx + dy * dy)
            if t < 0.0 or t > 1.0:
                continue
            if math.hypot(x - (x1 + t * dx), y - (y1 + t * dy)) <= eps:
                return True
    return False


def ponto_no_setor(x: float, y: float, rings: list) -> bool:
    """Ray casting par-impar com todos os aneis; ponto na borda conta como dentro."""
    if not rings:
        return False
    if _ponto_na_aresta(x, y, rings):
        return True
    dentro = False
    for ring in rings:
        n = len(ring)
        if n < 3:
            continue
        for i in range(n):
            x1, y1 = ring[i][0], ring[i][1]
            x2, y2 = ring[(i + 1) % n][0], ring[(i + 1) % n][1]
            if (y1 > y) != (y2 > y):
                denom = y2 - y1
                if denom == 0:
                    continue
                xint = x1 + (y - y1) * (x2 - x1) / denom
                if x < xint:
                    dentro = not dentro
    return dentro


def area_setor(rings: list) -> float:
    total = 0.0
    for ring in rings:
        s = 0.0
        n = len(ring)
        for i in range(n):
            x1, y1 = ring[i][0], ring[i][1]
            x2, y2 = ring[(i + 1) % n][0], ring[(i + 1) % n][1]
            s += x1 * y2 - x2 * y1
        total += s
    return abs(total) / 2.0


def _dist_segmento(px, py, x1, y1, x2, y2) -> float:
    dx, dy = x2 - x1, y2 - y1
    if dx == 0 and dy == 0:
        return math.hypot(px - x1, py - y1)
    t = ((px - x1) * dx + (py - y1) * dy) / (dx * dx + dy * dy)
    t = max(0.0, min(1.0, t))
    return math.hypot(px - (x1 + t * dx), py - (y1 + t * dy))


def dist_min_m(lat: float, lon: float, rings: list) -> float:
    mlat = 111320.0
    mlon = 111320.0 * math.cos(math.radians(lat))
    melhor = float("inf")
    for ring in rings:
        n = len(ring)
        if n < 2:
            continue
        for i in range(n):
            x1 = (ring[i][0] - lon) * mlon
            y1 = (ring[i][1] - lat) * mlat
            x2 = (ring[(i + 1) % n][0] - lon) * mlon
            y2 = (ring[(i + 1) % n][1] - lat) * mlat
            melhor = min(melhor, _dist_segmento(0.0, 0.0, x1, y1, x2, y2))
    return melhor


def _aplicar_atributos(p: Ponto, atributos: Dict[str, dict]) -> None:
    if not p.setor:
        return
    atr = atributos.get(p.setor, {})
    p.nm_mun = atr.get("nm_mun")
    p.nm_bairro = atr.get("nm_bairro")
    p.situacao = atr.get("situacao")


def _resolver_ponto(
    p: Ponto,
    candidatos: Set[str],
    geoms: Dict[str, list],
) -> Tuple[Optional[str], str, Optional[float]]:
    dentro = [
        cd for cd in candidatos
        if cd in geoms and ponto_no_setor(p.lon, p.lat, geoms[cd])
    ]
    if len(dentro) == 1:
        return dentro[0], "exato", 0.0
    if len(dentro) > 1:
        escolhido = min(dentro, key=lambda cd: area_setor(geoms[cd]))
        return escolhido, "exato (borda compartilhada)", 0.0
    universo = [cd for cd in candidatos if cd in geoms] or list(geoms)
    melhor_cd, melhor_d = None, float("inf")
    for cd in universo:
        rings = geoms.get(cd)
        if not rings:
            continue
        d = dist_min_m(p.lat, p.lon, rings)
        if d < melhor_d:
            melhor_cd, melhor_d = cd, d
    if melhor_cd is not None and melhor_d <= MAX_DIST_M:
        return melhor_cd, f"aproximado ({melhor_d:.0f} m)", round(melhor_d, 1)
    if melhor_cd:
        return None, f"sem vínculo (setor mais próximo a {melhor_d:.0f} m)", None
    return None, "sem vínculo", None


def vincular(
    pontos: List[Ponto],
    cand: Dict[int, Set[str]],
    atributos: Dict[str, dict],
) -> Dict[str, list]:
    todos = set().union(*cand.values()) if cand else set()
    print(f"  Baixando geometria de {len(todos)} setores candidatos...")
    geoms = geometrias(todos, atributos)
    for cd, atr in atributos.items():
        rings = atr.get("_rings")
        if rings and cd not in geoms:
            geoms[cd] = rings
    print(f"  Geometrias obtidas: {len(geoms)}")
    cache: Dict[Tuple[float, float], Tuple[Optional[str], str, Optional[float]]] = {}
    for i, p in enumerate(pontos):
        if p.lat is None or p.lon is None:
            p.metodo = "sem coordenada"
            continue
        chave = (round(p.lat, 10), round(p.lon, 10))
        if chave in cache:
            p.setor, p.metodo, p.distancia_m = cache[chave]
            _aplicar_atributos(p, atributos)
            continue
        candidatos = set(cand.get(i, set()))
        setor, metodo, dist = _resolver_ponto(p, candidatos, geoms)
        if setor is None or not metodo.startswith("exato"):
            extra = setores_por_envelope(p.lon, p.lat, atributos)
            faltando = extra - set(geoms)
            if faltando:
                geoms.update(geometrias(faltando, atributos))
            for cd, atr in atributos.items():
                rings = atr.get("_rings")
                if rings and cd not in geoms:
                    geoms[cd] = rings
            candidatos |= extra
            setor, metodo, dist = _resolver_ponto(p, candidatos, geoms)
        p.setor, p.metodo, p.distancia_m = setor, metodo, dist
        cache[chave] = (p.setor, p.metodo, p.distancia_m)
        _aplicar_atributos(p, atributos)
    return geoms


# ----------------------------------------------------------------------------
# 5) Gravacao no arquivo + auditoria
# ----------------------------------------------------------------------------
def _copiar_estilo_cabecalho(origem, destino) -> None:
    try:
        destino.font = copy(origem.font)
        destino.alignment = copy(origem.alignment)
        destino.fill = copy(origem.fill)
        destino.border = copy(origem.border)
    except Exception:
        destino.font = Font(name="Arial", bold=True)


def _coluna_existente(ws: Worksheet, candidatos: set) -> Optional[int]:
    header = [norm(c.value) for c in ws[1]]
    for nome in candidatos:
        if nome in header:
            return header.index(nome) + 1
    return None


def _proxima_coluna_livre(ws: Worksheet) -> int:
    usados = 0
    for cell in ws[1]:
        if cell.value not in (None, ""):
            usados = cell.column
    return max(usados, ws.max_column) + 1


def gravar(
    origem: Path,
    destino: Path,
    nome_aba: str,
    pontos: List[Ponto],
    renda: Dict[str, dict],
) -> None:
    wb = load_workbook(origem)
    if nome_aba not in wb.sheetnames:
        raise SystemExit(f"Aba '{nome_aba}' nao encontrada em {origem.name}")
    ws = wb[nome_aba]
    col_setor = _coluna_existente(ws, CANDIDATOS_SETOR)
    col_renda = _coluna_existente(ws, CANDIDATOS_RENDA)
    hdr_ref = ws.cell(row=1, column=1)
    if col_setor is None:
        col_setor = _proxima_coluna_livre(ws)
        cell = ws.cell(row=1, column=col_setor, value="CD_SETOR")
        _copiar_estilo_cabecalho(hdr_ref, cell)
    if col_renda is None:
        col_renda = _proxima_coluna_livre(ws)
        cell = ws.cell(row=1, column=col_renda, value="RENDA_MEDIANA")
        _copiar_estilo_cabecalho(hdr_ref, cell)
    por_linha = {p.linha: p for p in pontos}
    max_row = max((p.linha for p in pontos), default=ws.max_row)
    for linha in range(2, max_row + 1):
        p = por_linha.get(linha)
        c_setor = ws.cell(row=linha, column=col_setor)
        c_renda = ws.cell(row=linha, column=col_renda)
        c_setor.number_format = "@"
        c_renda.number_format = "#,##0.00"
        if p is None or p.setor is None:
            continue
        c_setor.value = str(p.setor)
        valor = renda.get(p.setor, {}).get(VAR_MEDIANA)
        if valor is not None:
            c_renda.value = valor
    nome_aud = "Auditoria_Setor_Renda"
    if nome_aud in wb.sheetnames:
        del wb[nome_aud]
    aud = wb.create_sheet(nome_aud)
    colunas = [
        "id", "endereco", "latitude", "longitude", "CD_SETOR", "SITUACAO",
        "NM_BAIRRO", "V06001", "V06002", "V06003", "V06004", "V06006", "V06005",
        "metodo_vinculo", "distancia_m",
    ]
    aud.append(colunas)
    for c in aud[1]:
        c.font = Font(name="Arial", bold=True)
    for p in pontos:
        dados = renda.get(p.setor, {}) if p.setor else {}
        aud.append([
            p.id, p.endereco, p.lat, p.lon,
            str(p.setor) if p.setor else None,
            p.situacao or ("" if p.setor else None),
            p.nm_bairro, dados.get(VAR_RESP), dados.get(VAR_MORAD),
            dados.get(VAR_VAR_MOR), dados.get(VAR_MEDIA), dados.get(VAR_MEDIANA),
            dados.get(VAR_VAR_REN), p.metodo, p.distancia_m,
        ])
        if p.setor:
            aud.cell(row=aud.max_row, column=5).number_format = "@"
        aud.cell(row=aud.max_row, column=12).number_format = "#,##0.00"
        aud.cell(row=aud.max_row, column=11).number_format = "#,##0.00"
    larguras = {
        "A": 10, "B": 34, "C": 13, "D": 13, "E": 18, "F": 11,
        "G": 20, "H": 10, "I": 10, "J": 10, "K": 11, "L": 11, "M": 11,
        "N": 28, "O": 12,
    }
    for col, w in larguras.items():
        aud.column_dimensions[col].width = w
    aud.freeze_panes = "A2"
    try:
        wb.save(destino)
    except PermissionError:
        alt = destino.with_name(destino.stem + "_ibge" + destino.suffix)
        wb.save(alt)
        print(f"   Arquivo original em uso; salvo em: {alt}")
        destino = alt
    finally:
        wb.close()


# ----------------------------------------------------------------------------
# 6) Relatorio
# ----------------------------------------------------------------------------
def relatorio(pontos: List[Ponto], renda: Dict[str, dict]) -> None:
    validos = [p for p in pontos if p.setor]
    sem_coord = [p for p in pontos if p.metodo == "sem coordenada"]
    sem_vinc = [p for p in pontos if p.lat is not None and not p.setor]
    exatos = [p for p in validos if p.metodo.startswith("exato")]
    borda = [p for p in validos if "borda" in p.metodo]
    aprox = [p for p in validos if p.metodo.startswith("aproximado")]
    print("\n=== RESUMO DO VINCULO ===")
    print(f"Registros na planilha ............ {len(pontos)}")
    print(f"Pontos com coordenada ............ {len(pontos) - len(sem_coord)}")
    print(f"Pontos sem coordenada ............ {len(sem_coord)}")
    print(f"Vinculados como 'exato' .......... {len(exatos)}")
    print(f"  dos quais em borda compartilhada {len(borda)}")
    print(f"Vinculados como 'aproximado' ..... {len(aprox)}")
    print(f"Sem vinculo ...................... {len(sem_vinc)}")
    print(f"Setores distintos atribuidos ..... {len({p.setor for p in validos})}")
    grupo = defaultdict(list)
    for p in validos:
        grupo[p.setor].append(p)
    print("\n=== SETOR x MUNICIPIO x BAIRRO x SITUACAO x RENDA x IMOVEIS ===")
    cab = f"{'CD_SETOR':<17}{'MUNICIPIO':<22}{'BAIRRO':<22}{'SIT.':<8}{'V06006':>12}{'IMOVEIS':>9}"
    print(cab)
    print("-" * len(cab))
    linhas = sorted(
        grupo.items(),
        key=lambda kv: (
            (kv[1][0].nm_mun or ""),
            -(renda.get(kv[0], {}).get(VAR_MEDIANA) or 0),
        ),
    )
    for cd, ps in linhas:
        r = renda.get(cd, {}).get(VAR_MEDIANA)
        print(
            f"{cd:<17}{(ps[0].nm_mun or '—'):<22}{(ps[0].nm_bairro or '—'):<22}"
            f"{(ps[0].situacao or '—'):<8}{(f'{r:,.2f}' if r else 'X'):>12}{len(ps):>9}"
        )
    valores = [
        renda[cd][VAR_MEDIANA] for cd in grupo
        if renda.get(cd, {}).get(VAR_MEDIANA) is not None
    ]
    if valores:
        print("\n=== ESTATISTICAS DA RENDA MEDIANA (V06006) ===")
        print(f"Setores com valor ... {len(valores)}")
        print(f"Minima .............. R$ {min(valores):,.2f}")
        print(f"Mediana ............. R$ {statistics.median(valores):,.2f}")
        print(f"Maxima .............. R$ {max(valores):,.2f}")
    ausentes = [cd for cd in grupo if cd not in renda]
    suprimidos = [cd for cd in grupo if cd in renda and renda[cd].get(VAR_MEDIANA) is None]
    print("\n=== INTEGRIDADE ===")
    print(
        f"Setores atribuidos ausentes na base de renda: {len(ausentes)}"
        + (f" -> {ausentes}" if ausentes else "")
    )
    print(
        f"Setores com V06006 suprimido ('X'): {len(suprimidos)}"
        + (f" -> {suprimidos}" if suprimidos else "")
    )
    divergentes = [
        p for p in validos
        if p.municipio_planilha and p.nm_mun
        and norm(p.municipio_planilha) != norm(p.nm_mun)
    ]
    if divergentes:
        print("\n=== DIVERGENCIAS MUNICIPIO (planilha x malha oficial) ===")
        for p in divergentes:
            print(
                f"id {p.id}: planilha='{p.municipio_planilha}' | "
                f"malha='{p.nm_mun}' | setor={p.setor}"
            )
    print("\nRESSALVAS")
    print("- O valor e a mediana dos RESPONSAVEIS pelo domicilio no setor (V06006),")
    print("  nao do imovel nem do bairro. V06004 e a MEDIA e nao deve ser lida como tipica.")
    print("- Valores em reais de 2022, sem correcao inflacionaria.")
    print("- Imoveis em divisa devem ser conferidos pela coluna distancia_m / metodo_vinculo.")


# ----------------------------------------------------------------------------
# main
# ----------------------------------------------------------------------------
def main(argv: Optional[Sequence[str]] = None) -> None:
    ap = argparse.ArgumentParser(
        description="Enriquece planilha com setor censitario 2022 e renda mediana (V06006)."
    )
    ap.add_argument("planilha", type=Path, help="arquivo .xlsx de imoveis")
    ap.add_argument(
        "--renda", type=Path, required=True,
        help="Agregados_por_setores_renda_responsavel_BR.csv",
    )
    ap.add_argument("--saida", type=Path, default=None, help="saida (padrao: o proprio arquivo)")
    ap.add_argument("--aba", default=None, help="nome da aba de dados (padrao: primeira)")
    ap.add_argument("--lat", default=None)
    ap.add_argument("--lon", default=None)
    ap.add_argument("--id", default=None)
    ap.add_argument("--municipio", default=None)
    ap.add_argument("--uf", default="SC", help="UF da malha (padrao: SC)")
    args = ap.parse_args(argv)

    if not args.planilha.is_file():
        raise SystemExit(f"Planilha nao encontrada: {args.planilha}")
    if args.uf.upper() != "SC":
        print(
            f"AVISO: a camada configurada cobre SC. Para {args.uf} localize um servico "
            f"ArcGIS equivalente e ajuste a constante ARCGIS_LAYER.",
            file=sys.stderr,
        )

    print(f"1) Lendo planilha {args.planilha.name} ...")
    wb = load_workbook(args.planilha, data_only=False)
    nome_aba = args.aba if args.aba else wb.sheetnames[0]
    if nome_aba not in wb.sheetnames:
        wb.close()
        raise SystemExit(f"Aba '{nome_aba}' nao encontrada. Abas: {wb.sheetnames}")
    ws = wb[nome_aba]
    pontos, meta = ler_pontos(ws, args)
    wb.close()
    print(
        f"   {len(pontos)} registros | aba={nome_aba} | "
        f"lat=col {meta['col_lat']} | lon=col {meta['col_lon']}"
    )
    dup = duplicados(pontos)
    if dup:
        print(f"   {len(dup)} pares de coordenadas duplicadas:")
        for (lat, lon), ids in dup.items():
            print(f"     {lat:.10f}/{lon:.10f} -> {len(ids)} registros: {', '.join(ids)}")

    print("\n2) Consultando a malha oficial (interseccao multiponto) ...")
    atributos: Dict[str, dict] = {}
    cand = setores_candidatos(pontos, atributos)
    todos_cand = set().union(*cand.values()) if cand else set()
    prefixos = {cd[:7] for cd in todos_cand}
    print(f"   CD_MUN identificados: {sorted(prefixos)}")

    print("\n3) Teste ponto-em-poligono (ray casting puro) ...")
    vincular(pontos, cand, atributos)
    prefixos |= {p.setor[:7] for p in pontos if p.setor}
    if not prefixos:
        print("   Nenhum setor identificado; a base de renda nao sera filtrada por municipio.")

    print("\n4) Extraindo renda do Censo 2022 (streaming) ...")
    renda = carregar_renda(args.renda, prefixos) if prefixos else {}
    print(f"   {len(renda)} setores lidos na base de renda")

    print("\n5) Gravando resultados ...")
    destino = args.saida or args.planilha
    gravar(args.planilha, destino, nome_aba, pontos, renda)
    print(f"   Arquivo salvo: {destino}")
    relatorio(pontos, renda)


if __name__ == "__main__":
    main()
