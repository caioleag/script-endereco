import json
import os
import re
import time
import unicodedata
from urllib.parse import quote

import openpyxl
import requests
from tqdm import tqdm

# ── Configurações ──────────────────────────────────────────────
ARQUIVO_ENTRADA  = "Beneficiários Importação.xlsx"
ARQUIVO_SAIDA    = "Beneficiários Importação_geo.xlsx"
ARQUIVO_CACHE    = "cache_geo.json"
COLUNA_ENDERECO  = 18
COLUNA_LAT       = 20
COLUNA_LONG      = 21
CIDADE_PADRAO    = "Boa Vista"
UF_PADRAO        = "RR"
DELAY_NOMINATIM  = 1.0   # Nominatim exige >= 1s entre requisições
# ──────────────────────────────────────────────────────────────

SESSION = requests.Session()
SESSION.headers.update({"User-Agent": "AutomacaoEnderecos/1.0 (roraima-br)"})

SEP = "=" * 52


# ── Cache persistente ──────────────────────────────────────────
def carregar_cache() -> dict:
    if os.path.exists(ARQUIVO_CACHE):
        with open(ARQUIVO_CACHE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

def salvar_cache(cache: dict) -> None:
    with open(ARQUIVO_CACHE, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)

_cache_geo = carregar_cache()


# ── Utilitários ────────────────────────────────────────────────
def sem_acento(s: str) -> str:
    return ''.join(c for c in unicodedata.normalize('NFD', s)
                   if unicodedata.category(c) != 'Mn')

def normalizar_endereco(endereco: str) -> str:
    """Remove informações que atrapalham o geocoding (apto, complemento, etc.)."""
    end = str(endereco).strip()
    # Remove complementos entre parênteses: "(apto 02)", "(bloco A)", etc.
    end = re.sub(r'\(.*?\)', '', end)
    # Remove palavras como "apto", "ap.", "bloco", "casa"
    end = re.sub(r'\b(apto?\.?|apartamento|bloco|bl\.?|casa|fundos)\s*\w*', '', end, flags=re.IGNORECASE)
    return re.sub(r'\s{2,}', ' ', end).strip(' -,.')

def gerar_queries(endereco: str, cidade: str, uf: str) -> list[str]:
    """
    Gera variações de query para aumentar a chance de match no Nominatim.
    Mais contexto primeiro (mais preciso), menos contexto no final (mais genérico).
    """
    end_limpo   = normalizar_endereco(endereco)
    end_sacento = sem_acento(end_limpo)

    queries = [
        f"{end_limpo}, {cidade}, {uf}, Brasil",
        f"{end_sacento}, {cidade}, {uf}, Brasil",
        f"{end_limpo}, {uf}, Brasil",
    ]

    # Remove duplicatas mantendo ordem
    vistos = set()
    return [q for q in queries if not (q in vistos or vistos.add(q))]


# ── Geocoding ─────────────────────────────────────────────────
def geocodificar(endereco: str, cidade: str = CIDADE_PADRAO, uf: str = UF_PADRAO) -> tuple[str | None, str | None]:
    """
    Busca lat/long via Nominatim.
    Retorna (latitude, longitude) como strings, ou (None, None) se não encontrar.
    """
    chave = endereco.lower().strip()
    if chave in _cache_geo:
        entry = _cache_geo[chave]
        if entry:
            return entry["lat"], entry["lon"]
        return None, None

    queries = gerar_queries(endereco, cidade, uf)

    for query in queries:
        try:
            resp = SESSION.get(
                "https://nominatim.openstreetmap.org/search",
                params={
                    "q":            query,
                    "format":       "json",
                    "addressdetails": 0,
                    "countrycodes": "br",
                    "limit":        1,
                },
                timeout=10,
            )
            if resp.status_code == 200:
                dados = resp.json()
                if dados:
                    lat = dados[0].get("lat")
                    lon = dados[0].get("lon")
                    if lat and lon:
                        _cache_geo[chave] = {"lat": lat, "lon": lon}
                        return lat, lon
        except Exception:
            pass
        time.sleep(DELAY_NOMINATIM)

    _cache_geo[chave] = None
    return None, None


# ── Processamento ──────────────────────────────────────────────
print(f"\n{SEP}")
print("  BUSCA DE GEOLOCALIZACAO (Lat / Long)")
print(SEP)
print("Carregando planilha...")

wb = openpyxl.load_workbook(ARQUIVO_ENTRADA)
ws = wb.active

ws.cell(row=1, column=COLUNA_LAT).value  = "latitude"
ws.cell(row=1, column=COLUNA_LONG).value = "longitude"

linhas = [
    (row, str(ws.cell(row=row, column=COLUNA_ENDERECO).value).strip())
    for row in range(2, ws.max_row + 1)
    if ws.cell(row=row, column=COLUNA_ENDERECO).value
]

total         = len(linhas)
nao_em_cache  = [(r, e) for r, e in linhas if e.lower().strip() not in _cache_geo]
ja_em_cache   = total - len(nao_em_cache)

print(f"  Linhas com endereco : {total}")
print(f"  Ja em cache         : {ja_em_cache}")
print(f"  A consultar         : {len(nao_em_cache)}")
if len(nao_em_cache) > 0:
    mins = round(len(nao_em_cache) * DELAY_NOMINATIM / 60, 1)
    print(f"  Tempo estimado      : ~{mins} min (1s por endereco)")

def salvar_estado(wb, cache, arquivo_saida, arquivo_cache, motivo="concluido"):
    """Salva cache em disco e planilha no arquivo de saída."""
    salvar_cache(cache)
    try:
        wb.save(arquivo_saida)
        if motivo == "interrompido":
            print(f"\n  Estado salvo:")
            print(f"    Cache     : {arquivo_cache}")
            print(f"    Planilha  : {arquivo_saida}")
    except Exception as e:
        print(f"\n  Erro ao salvar planilha: {e}")
        print(f"  Cache salvo em: {arquivo_cache}")


sem_geo       = 0
com_geo       = 0
sem_geo_total = 0
sem_geo_lista: list[str] = []

try:
    # ── Geocoding sequencial ────────────────────────────────────
    print(f"\n{SEP}")
    print(f"  Consultando Nominatim ({len(nao_em_cache)} enderecos novos)")
    print(SEP)

    if nao_em_cache:
        barra = tqdm(
            nao_em_cache,
            total=len(nao_em_cache),
            desc="  Geocoding",
            unit=" end",
            colour="cyan",
            bar_format="{desc}: {percentage:3.0f}%|{bar}| {n_fmt}/{total_fmt}  [{elapsed}<{remaining}]  {postfix}",
        )

        for _, endereco in barra:
            lat, lon = geocodificar(endereco)
            if lat and lon:
                com_geo += 1
            else:
                sem_geo += 1
            barra.set_postfix({"ok": com_geo, "sem_geo": sem_geo}, refresh=True)

        barra.close()
    else:
        print("  Todos os enderecos ja estao em cache.")

    # ── Preenche planilha ───────────────────────────────────────
    print(f"\n{SEP}")
    print(f"  Preenchendo planilha ({total} linhas)")
    print(SEP)

    barra2 = tqdm(
        linhas,
        total=total,
        desc="  Planilha",
        unit=" linhas",
        colour="green",
        bar_format="{desc}: {percentage:3.0f}%|{bar}| {n_fmt}/{total_fmt} linhas  [{elapsed}<{remaining}]  {postfix}",
    )

    for row, endereco in barra2:
        chave = endereco.lower().strip()
        entry = _cache_geo.get(chave)

        lat = entry["lat"] if entry else None
        lon = entry["lon"] if entry else None

        ws.cell(row=row, column=COLUNA_LAT).value  = lat
        ws.cell(row=row, column=COLUNA_LONG).value = lon

        if not lat:
            sem_geo_total += 1
            sem_geo_lista.append(f"  linha {row}: {endereco}")

        barra2.set_postfix({"sem_geo": sem_geo_total, "ok": total - sem_geo_total}, refresh=True)

    barra2.close()

except KeyboardInterrupt:
    print(f"\n\n{'!' * 52}")
    print("  INTERROMPIDO PELO USUARIO")
    print(f"{'!' * 52}")
    print("  Salvando estado atual...")
    salvar_estado(wb, _cache_geo, ARQUIVO_SAIDA, ARQUIVO_CACHE, motivo="interrompido")
    print("  Ao rodar novamente, o script retoma do cache.")
    raise SystemExit(0)

# Salvamento final normal
print("\nSalvando arquivo...")
salvar_estado(wb, _cache_geo, ARQUIVO_SAIDA, ARQUIVO_CACHE)

print(f"\n{SEP}")
print(f"  RESULTADO")
print(SEP)
print(f"  Arquivo salvo        : {ARQUIVO_SAIDA}")
print(f"  Total processados    : {total}")
print(f"  Com coordenadas      : {total - sem_geo_total}/{total}")
print(f"  Sem coordenadas      : {sem_geo_total}")
if sem_geo_lista:
    print("\n  Enderecos sem geo:")
    for item in sem_geo_lista:
        print(item)
