import json
import os
import re
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import quote

import openpyxl
import requests
from tqdm import tqdm

# ── Configurações ──────────────────────────────────────────────
ARQUIVO_ENTRADA  = "Beneficiários Importação.xlsx"
ARQUIVO_SAIDA    = "Beneficiários Importação_atualizado.xlsx"
ARQUIVO_CACHE    = "cache_cep.json"
COLUNA_ENDERECO  = 18
COLUNA_NUMERO    = 20
COLUNA_CEP       = 21
UF_PADRAO        = "RR"
CIDADE_PADRAO    = "Boa Vista"
DELAY_NOMINATIM  = 1.0
WORKERS_VIACEP   = 10
# ──────────────────────────────────────────────────────────────

SESSION = requests.Session()
SESSION.headers.update({"User-Agent": "AutomacaoEnderecos/1.0 (roraima-br)"})


# ── Cache persistente ──────────────────────────────────────────
def carregar_cache() -> dict:
    if os.path.exists(ARQUIVO_CACHE):
        with open(ARQUIVO_CACHE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

def salvar_cache(cache: dict) -> None:
    with open(ARQUIVO_CACHE, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)

_cache_cep = carregar_cache()


# ── Utilitários ────────────────────────────────────────────────
def sem_acento(s: str) -> str:
    return ''.join(c for c in unicodedata.normalize('NFD', s)
                   if unicodedata.category(c) != 'Mn')

def gerar_variacoes(logradouro: str) -> list[str]:
    original   = logradouro.strip()
    sem_hifen  = original.replace('-', ' ').replace('  ', ' ')
    com_hifen  = re.sub(r'([a-z])([A-Z])', r'\1-\2', original)
    s_acento   = sem_acento(original)
    s_ac_hifen = sem_acento(sem_hifen)
    candidatos = [original, sem_hifen, com_hifen, s_acento, s_ac_hifen]
    vistos = set()
    return [v for v in candidatos if v and not (v in vistos or vistos.add(v))]

def extrair_numero(endereco: str) -> str | None:
    if not endereco:
        return None
    m = re.search(r',\s*(\d+\w*)', endereco)
    if m:
        return m.group(1)
    m = re.search(r'\b(\d+)\b', endereco)
    return m.group(1) if m else None

def extrair_logradouro(endereco: str) -> str | None:
    if not endereco:
        return None
    logradouro = str(endereco).split(',')[0].strip()
    logradouro = re.sub(r'\s+\d+.*$', '', logradouro).strip()
    return logradouro or None


# ── APIs ───────────────────────────────────────────────────────
def _viacep_uma_variacao(args) -> tuple[str, str | None]:
    """Tenta uma variação no ViaCEP. Retorna (chave_original, cep|None)."""
    chave_orig, variacao, cidade, uf = args
    try:
        url  = f"https://viacep.com.br/ws/{uf}/{quote(cidade)}/{quote(variacao)}/json/"
        resp = SESSION.get(url, timeout=8)
        if resp.status_code == 200:
            dados = resp.json()
            if isinstance(dados, list) and dados:
                return chave_orig, dados[0].get("cep")
    except Exception:
        pass
    return chave_orig, None


def fase1_viacep(logradouros: set[str], cidade: str, uf: str, barra: tqdm) -> dict[str, str]:
    """
    Fase 1: dispara TODAS as variações de TODOS os logradouros em paralelo.
    Retorna dict {logradouro_lower: cep} apenas para os encontrados.
    """
    tarefas: list[tuple] = []
    variacoes_por_chave: dict[str, int] = {}

    for log in logradouros:
        chave = log.lower().strip()
        if chave in _cache_cep:
            continue
        vars_log = gerar_variacoes(log)
        variacoes_por_chave[chave] = len(vars_log)
        for v in vars_log:
            tarefas.append((chave, v, cidade, uf))

    resultado:    dict[str, str] = {}
    encontrados:  set[str]       = set()
    resolvidos:   set[str]       = set()   # chaves totalmente processadas
    contagem_var: dict[str, int] = {}      # quantas variações já voltaram por chave

    encontrados_count = 0
    falhas_count      = 0

    with ThreadPoolExecutor(max_workers=WORKERS_VIACEP) as ex:
        futuros = {ex.submit(_viacep_uma_variacao, t): t for t in tarefas}
        for fut in as_completed(futuros):
            chave, cep = fut.result()
            contagem_var[chave] = contagem_var.get(chave, 0) + 1

            if cep and chave not in encontrados:
                encontrados.add(chave)
                resultado[chave] = cep

            # Rua resolvida = CEP encontrado OU todas as variações testadas
            total_vars = variacoes_por_chave.get(chave, 1)
            if chave not in resolvidos and (chave in encontrados or contagem_var[chave] >= total_vars):
                resolvidos.add(chave)
                if chave in encontrados:
                    encontrados_count += 1
                else:
                    falhas_count += 1
                barra.update(1)
                barra.set_postfix(
                    {"encontrados": encontrados_count, "nao_achou": falhas_count},
                    refresh=True,
                )

    return resultado


def fase2_nominatim(logradouros: set[str], enderecos_por_log: dict[str, str],
                    cidade: str, uf: str, barra: tqdm) -> dict[str, str]:
    """
    Fase 2: para logradouros que falharam no ViaCEP, tenta Nominatim (sequencial).
    Retorna dict {logradouro_lower: cep} apenas para os encontrados.
    """
    resultado:        dict[str, str] = {}
    encontrados_count = 0
    falhas_count      = 0

    for log in sorted(logradouros):
        chave    = log.lower().strip()
        endereco = enderecos_por_log.get(log, log)

        barra.set_description(f"  Nominatim  {log[:38]:<38}")
        barra.set_postfix({"encontrados": encontrados_count, "sem_cep": falhas_count}, refresh=True)

        query = f"{endereco}, {cidade}, {uf}, Brasil"
        cep   = None
        try:
            resp = SESSION.get(
                "https://nominatim.openstreetmap.org/search",
                params={"q": query, "format": "json", "addressdetails": 1,
                        "countrycodes": "br", "limit": 1},
                timeout=10,
            )
            if resp.status_code == 200:
                dados = resp.json()
                if dados:
                    cep = dados[0].get("address", {}).get("postcode")
                    if cep:
                        cep = re.sub(r'(\d{5})-?(\d{3})', r'\1-\2', cep)
                        resultado[chave] = cep
        except Exception:
            pass

        if cep:
            encontrados_count += 1
        else:
            falhas_count += 1

        barra.update(1)
        time.sleep(DELAY_NOMINATIM)

    return resultado


# ── Processamento ──────────────────────────────────────────────
SEP = "=" * 52

print(f"\n{SEP}")
print("  AUTOMACAO DE ENDERECOS")
print(SEP)
print("Carregando planilha...")
wb = openpyxl.load_workbook(ARQUIVO_ENTRADA)
ws = wb.active

ws.cell(row=1, column=COLUNA_NUMERO).value = "numero"
ws.cell(row=1, column=COLUNA_CEP).value    = "cep"

linhas = [
    (row, str(ws.cell(row=row, column=COLUNA_ENDERECO).value).strip())
    for row in range(2, ws.max_row + 1)
    if ws.cell(row=row, column=COLUNA_ENDERECO).value
]

total = len(linhas)

enderecos_por_log: dict[str, str] = {}
logradouros_unicos: set[str] = set()
for _, end in linhas:
    log = extrair_logradouro(end)
    if log:
        logradouros_unicos.add(log)
        enderecos_por_log.setdefault(log, end)

nao_em_cache  = {l for l in logradouros_unicos if l.lower().strip() not in _cache_cep}
ja_em_cache   = len(logradouros_unicos) - len(nao_em_cache)

print(f"  Linhas com endereco : {total}")
print(f"  Logradouros unicos  : {len(logradouros_unicos)}")
print(f"  Ja em cache         : {ja_em_cache}")
print(f"  A consultar         : {len(nao_em_cache)}")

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


resultado_viacep:    dict[str, str] = {}
resultado_nominatim: dict[str, str] = {}
sem_cep    = 0
sem_numero = 0
por_fonte  = {"viacep": 0, "nominatim": 0, "cache": 0, "nenhuma": 0}
sem_cep_lista: list[str] = []

try:
    # ── FASE 1: ViaCEP paralelo ────────────────────────────────
    print(f"\n{SEP}")
    print(f"  FASE 1/3 - ViaCEP (paralelo, {WORKERS_VIACEP} workers)")
    print(SEP)
    barra1 = tqdm(
        total=len(nao_em_cache),
        desc="  Progresso",
        unit=" ruas",
        colour="cyan",
        bar_format="{desc}: {percentage:3.0f}%|{bar}| {n_fmt}/{total_fmt} ruas  [{elapsed}<{remaining}]  {postfix}",
    )
    resultado_viacep = fase1_viacep(nao_em_cache, CIDADE_PADRAO, UF_PADRAO, barra1)
    barra1.close()
    _cache_cep.update(resultado_viacep)

    # ── FASE 2: Nominatim para os que falharam ─────────────────
    falhas_viacep = {l for l in nao_em_cache if l.lower().strip() not in _cache_cep}

    print(f"\n{SEP}")
    print(f"  FASE 2/3 - Nominatim ({len(falhas_viacep)} rua(s) restante(s), ~1s cada)")
    print(SEP)
    if falhas_viacep:
        barra2 = tqdm(
            total=len(falhas_viacep),
            desc="  Aguardando",
            unit=" ruas",
            colour="yellow",
            bar_format="{desc}: {percentage:3.0f}%|{bar}| {n_fmt}/{total_fmt} ruas  [{elapsed}<{remaining}]  {postfix}",
        )
        resultado_nominatim = fase2_nominatim(falhas_viacep, enderecos_por_log,
                                              CIDADE_PADRAO, UF_PADRAO, barra2)
        barra2.close()
        _cache_cep.update(resultado_nominatim)
    else:
        print("  Nenhuma rua para consultar no Nominatim.")

    for log in nao_em_cache:
        chave = log.lower().strip()
        if chave not in _cache_cep:
            _cache_cep[chave] = None

    # ── FASE 3: Preenche planilha ───────────────────────────────
    print(f"\n{SEP}")
    print(f"  FASE 3/3 - Preenchendo planilha ({total} linhas)")
    print(SEP)

    chaves_nominatim = set(resultado_nominatim)

    barra3 = tqdm(
        linhas,
        total=total,
        desc="  Progresso",
        unit=" linhas",
        colour="green",
        bar_format="{desc}: {percentage:3.0f}%|{bar}| {n_fmt}/{total_fmt} linhas  [{elapsed}<{remaining}]  {postfix}",
    )

    for row, endereco in barra3:
        numero = extrair_numero(endereco)
        ws.cell(row=row, column=COLUNA_NUMERO).value = numero
        if not numero:
            sem_numero += 1

        logradouro = extrair_logradouro(endereco)
        cep   = None
        fonte = "nenhuma"

        if logradouro:
            chave = logradouro.lower().strip()
            cep   = _cache_cep.get(chave)
            if cep:
                if chave in resultado_viacep:
                    fonte = "viacep"
                elif chave in chaves_nominatim:
                    fonte = "nominatim"
                else:
                    fonte = "cache"

        ws.cell(row=row, column=COLUNA_CEP).value = cep
        por_fonte[fonte] = por_fonte.get(fonte, 0) + 1

        if not cep:
            sem_cep += 1
            sem_cep_lista.append(f"  linha {row}: {endereco}")

        barra3.set_postfix({"sem_cep": sem_cep, "cep_ok": total - sem_cep}, refresh=True)

    barra3.close()

except KeyboardInterrupt:
    print(f"\n\n{'!' * 52}")
    print("  INTERROMPIDO PELO USUARIO")
    print(f"{'!' * 52}")
    print("  Salvando estado atual...")
    salvar_estado(wb, _cache_cep, ARQUIVO_SAIDA, ARQUIVO_CACHE, motivo="interrompido")
    print("  Ao rodar novamente, o script retoma do cache.")
    raise SystemExit(0)

# Salvamento final normal
print("\nSalvando arquivo...")
salvar_estado(wb, _cache_cep, ARQUIVO_SAIDA, ARQUIVO_CACHE)

print(f"\n=== RESULTADO ===")
print(f"  Arquivo salvo       : {ARQUIVO_SAIDA}")
print(f"  Total processados   : {total}")
print(f"  Sem numero          : {sem_numero}")
print(f"  CEPs encontrados    : {total - sem_cep}/{total}")
print(f"    via ViaCEP        : {por_fonte['viacep']}")
print(f"    via Nominatim     : {por_fonte['nominatim']}")
print(f"    via Cache         : {por_fonte['cache']}")
print(f"  Sem CEP             : {sem_cep}")
if sem_cep_lista:
    print("\n  Enderecos sem CEP:")
    for item in sem_cep_lista:
        print(item)
