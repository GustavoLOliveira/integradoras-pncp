# -*- coding: utf-8 -*-
"""
Integradoras no PNCP — rodada semanal (BNP / GuardCity / DirectLuz)

O que faz, em cada rodada:
  1. Busca no PNCP as contratações ENCERRADAS dos últimos 12 meses com os termos abaixo,
     filtra pelo OBJETO da compra e desce até o resultado de cada item (quem venceu).
  2. Monta o ranking de vencedores (integradoras) e busca contatos na BrasilAPI (com cache).
  3. Busca os editais ABERTOS (recebendo proposta) com o mesmo tipo de objeto.
  4. Guarda tudo em SQLite (pncp.db) para destacar só o que é novo desde a rodada anterior.
  5. Gera um Excel em ./relatorios/ com uma aba por entrega + "Novidades da semana".

Uso:
  python pncp_vencedores.py                 # rodada completa
  python pncp_vencedores.py --sem-contatos  # pula a BrasilAPI
  python pncp_vencedores.py --conferir      # só confere o caso de Veranópolis/RS e sai
  python pncp_vencedores.py --so-relatorio  # refaz Excel e painel da última rodada, sem consultar as APIs
Saídas: relatorios/Integradoras_PNCP_AAAA-MM-DD.xlsx, relatorios/Painel_Integradoras_AAAA-MM-DD.html
e Painel_Integradoras.html (sempre a rodada mais recente; abra no navegador).

Requer: pip install requests openpyxl
"""

import argparse
import base64
import gzip
import json
import os
import logging
import re
import sqlite3
import sys
import threading
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime, timedelta
from pathlib import Path

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter

# =====================================================================================
# CONFIGURAÇÃO — edite aqui
# =====================================================================================

# Termos de busca. "frase" = busca a expressão exata (entre aspas no PNCP).
# "palavras" = busca as palavras soltas (o PNCP trata como OU; o filtro de objeto abaixo
# é quem garante a relevância). Atenção: sem aspas o PNCP devolve muito ruído.
TERMOS = {
    "videomonitoramento": "frase",
    "cercamento eletrônico": "frase",
    "cerco eletrônico": "frase",
    "muralha digital": "frase",
    "leitura de placas": "frase",
    "reconhecimento facial": "frase",
    "centro de comando e controle": "frase",
    "guarda civil municipal sistema": "palavras",
    "telegestão": "frase",
    "gestão de iluminação pública": "frase",
}

JANELA_DIAS = 365  # vitórias consideradas no ranking (pela data do resultado)

# Modalidades que contam como licitação vencida por integradora.
# Dispensa/inexigibilidade só entram quando o objeto indica ADESÃO A ATA (marcadas à parte).
MODALIDADES_LICITACAO = ("Pregão", "Concorrência", "Diálogo Competitivo")

# A busca do PNCP procura no texto INTEIRO do edital (anexos inclusive), então o filtro
# de verdade é no OBJETO da compra. Expressões regulares aplicadas ao objeto sem acentos
# e em minúsculas.
OBJETO_FORTE = [  # se aparecer, o objeto é nosso
    r"video ?monitor", r"videovigilancia", r"cerc(o|amento) (eletronico|digital|inteligente|virtual)",
    r"muralha digital", r"leitura (automatica )?de placas?", r"\b(a?lpr)\b",
    r"reconhecimento (facial|de placas)", r"centro (integrado )?de (comando|controle|operac|monitoramento)",
    r"monitoramento (urbano|inteligente|por imagens|por cameras)", r"telegestao",
    r"gestao (integral |e manutencao )?(do parque )?de iluminacao publica", r"parque de iluminacao",
    r"iluminacao publica (inteligente|com telegestao)", r"cidade inteligente|smart ?city",
    r"(?=.*guarda (civil )?municipal)(?=.*(sistema|software|plataforma))",
]
OBJETO_FRACO = [  # relacionado, mas sozinho não basta para vencer exclusões "se fraco"
    r"\bcameras?\b", r"\bcftv\b", r"circuito fechado( de)? (tv|televisao)", r"captura (de )?imagens",
    r"monitoramento eletronico", r"seg(uranca|\.)? eletronica", r"sistema de monitoramento",
]
EXCLUIR_SEMPRE = [  # descarta a compra mesmo que cite câmeras etc.
    r"relogios? (eletronicos? )?de ponto", r"registr\w* (eletronic\w* )?de ponto", r"\brep-?[cp]\b",
    r"ponto (biometrico|eletronico)", r"controle de frequencia",
    r"materia(l|is) (de |e equipamentos de )?(informatica|consumo|expediente|escritorio|eletricos?|construcao)",
    r"suprimentos de informatica", r"\btoner", r"insumos de impressao", r"eletrodomesticos", r"mobiliario",
    r"(realizacao|organizacao|producao|estrutura para|locacao de estrutura).{0,30}eventos?", r"festividades",
    r"\bshows?\b", r"carnaval",
    r"vigilancia (patrimonial )?(armada|ostensiva)", r"vigilantes?", r"seguranca armada",
    r"dedicacao exclusiva de mao de obra",
    r"equipamentos? de protecao individual|\bepis?\b",
    r"frequencia escolar", r"gestao (de informacoes )?(gerenciais )?educaciona",
    r"locacao de veiculos", r"\bonibus\b", r"transporte (publico|coletivo|escolar)",
    r"frota de veiculos|gestao (e controle )?(informatizad\w+ )?da frota",
    r"\bdrones?\b|aeronaves? remotamente", r"\bviaturas?\b", r"aquisicao de (\w+ )?(veiculos?|automove\w+)",
    # internet/conectividade como objeto principal (mesmo citando videomonitoramento)
    r"servicos? de (acesso a )?internet", r"internet dedicada", r"servicos? de conectividade",
    r"computadores, impressoras|manutencao de computadores", r"\brastreamento\b",
]
EXCLUIR_SE_FRACO = [  # descarta se não houver termo FORTE no objeto
    r"internet", r"fibra optica", r"\blinks?\b", r"banda larga", r"telefonia", r"\bdrones?\b",
    r"materiais diversos",
]
ITEM_EXCLUIR = [  # itens que não contam no ranking mesmo dentro de compra relevante
    r"internet", r"\blinks?\b (de )?(dados|dedicad|internet)", r"fibra optica", r"banda larga",
    r"\btoner", r"vigilante", r"mao de obra de vigilancia",
]
ADESAO = [r"\badesao\b", r"\bcarona\b", r"\barp\b.{0,40}(orgao gerenciador|ades)"]
CONSORCIO_INTERMUNICIPAL = [
    r"consorcio (publico|intermunicipal|interfederativo|regional)",
    r"consorcio .{0,80}(intermunicipal|de municipios|dos municipios|interfederativo)",
]

# Rede
PNCP_PAUSA = 0.15        # segundos entre chamadas ao PNCP (por thread)
PNCP_THREADS = 4
BRASILAPI_PAUSA = 1.5    # BrasilAPI é gratuita: ~40 consultas/min
BRASILAPI_CACHE_DIAS = 90
# A BrasilAPI não devolve e-mail. Estas duas fontes gratuitas devolvem o e-mail cadastrado na Receita
# e são consultadas em paralelo (cada uma no seu limite por minuto). Cache igual ao da BrasilAPI.
EMAIL_FONTES = {
    "CNPJá": ("https://open.cnpja.com/office/{}", 12.5),      # 5 consultas/min
    "CNPJ.ws": ("https://publica.cnpj.ws/cnpj/{}", 20.5),     # 3 consultas/min
}
EMAIL_MAX_MINUTOS = 150   # teto por rodada; o que sobrar fica para a semana seguinte
# E-mails ficam guardados sem prazo. Depois disto o painel avisa e oferece "Renovar pesquisa".
EMAIL_AVISO_DIAS = 90

PASTA = Path(__file__).resolve().parent
DB_PATH = PASTA / "pncp.db"
PASTA_RELATORIOS = PASTA / "relatorios"
LOG_PATH = PASTA / "pncp_vencedores.log"

BASE_SEARCH = "https://pncp.gov.br/api/search/"
BASE_PNCP = "https://pncp.gov.br/api/pncp/v1"
BASE_BRASILAPI = "https://brasilapi.com.br/api/cnpj/v1"

log = logging.getLogger("pncp")
PAGINAS_PERDIDAS = []  # páginas da busca que falharam mesmo após todas as tentativas


# =====================================================================================
# Texto e classificação
# =====================================================================================

def norm(s):
    s = unicodedata.normalize("NFKD", s or "")
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s.lower()).strip()


def limpa_objeto(s):
    # remove prefixos tipo "[Portal de Compras Públicas] - "
    return re.sub(r"^\s*\[[^\]]{1,60}\]\s*-\s*", "", (s or "").strip())


def _algum(padroes, texto):
    for p in padroes:
        if re.search(p, texto):
            return p
    return None


def classifica_objeto(objeto):
    """Retorna (relevante: bool, motivo: str)."""
    t = norm(objeto)
    forte = _algum(OBJETO_FORTE, t)
    fraco = _algum(OBJETO_FRACO, t)
    if not (forte or fraco):
        return False, "objeto sem termo do nosso tipo"
    ex = _algum(EXCLUIR_SEMPRE, t)
    if ex:
        return False, f"excluído: {ex}"
    if not forte:
        ex = _algum(EXCLUIR_SE_FRACO, t)
        if ex:
            return False, f"excluído: {ex}"
    return True, f"ok: {forte or fraco}"


def eh_adesao(objeto):
    return _algum(ADESAO, norm(objeto)) is not None


def eh_consorcio_intermunicipal(nome):
    return _algum(CONSORCIO_INTERMUNICIPAL, norm(nome)) is not None


def eh_licitacao(modalidade):
    return any((modalidade or "").startswith(m) for m in MODALIDADES_LICITACAO)


def link_pncp(cnpj, ano, seq):
    return f"https://pncp.gov.br/app/editais/{cnpj}/{ano}/{seq}"


# =====================================================================================
# HTTP com retry
# =====================================================================================

class Http:
    """GET com nova tentativa.
    - Queda de conexão (o /api/search do PNCP derruba ~metade das conexões): tenta de novo rápido.
    - 429 e 5xx: espera crescente (2, 4, 8, 16, 32, 60 s).
    - 404: devolve None sem insistir.
    Nunca levanta exceção: devolve None e registra a falha, para a rodada seguir.
    """

    def __init__(self, pausa, tentativas_conexao=15, tentativas_http=7):
        self.pausa = pausa
        self.tc = tentativas_conexao
        self.th = tentativas_http
        self.falhas = []
        self.chamadas = 0
        self._lock = threading.Lock()
        self.headers = {"User-Agent": "Mozilla/5.0 (pncp-integradoras)", "Accept": "application/json",
                        "Connection": "close"}

    def get_json(self, url, params=None):
        conn_err = http_err = 0
        ultimo = ""
        while conn_err < self.tc and http_err < self.th:
            time.sleep(self.pausa)
            with self._lock:
                self.chamadas += 1
            try:
                r = requests.get(url, params=params, headers=self.headers, timeout=90)
            except (requests.exceptions.ConnectionError, requests.exceptions.ChunkedEncodingError) as e:
                conn_err += 1
                ultimo = type(e).__name__
                time.sleep(min(1 + conn_err * 0.5, 8))
                continue
            except requests.exceptions.Timeout:
                conn_err += 1
                ultimo = "Timeout"
                time.sleep(5)
                continue
            if r.status_code == 404:
                return None
            if r.status_code == 429 or r.status_code >= 500:
                http_err += 1
                ultimo = f"HTTP {r.status_code}"
                espera = int(r.headers.get("Retry-After", "0") or 0) or min(60, 2 ** http_err)
                time.sleep(espera)
                continue
            if r.status_code == 204 or not r.content:
                return []
            if not r.ok:
                ultimo = f"HTTP {r.status_code}"
                break
            try:
                return json.loads(r.content.decode("utf-8"))
            except ValueError:
                ultimo = "JSON inválido"
                http_err += 1
                continue
        with self._lock:
            self.falhas.append((url + ("?" + "&".join(f"{k}={v}" for k, v in params.items()) if params else ""),
                                ultimo))
        log.warning("Falhou após tentativas: %s (%s)", url, ultimo)
        return None


# =====================================================================================
# Banco local
# =====================================================================================

SCHEMA = """
CREATE TABLE IF NOT EXISTS rodadas (
    id INTEGER PRIMARY KEY AUTOINCREMENT, inicio TEXT, fim TEXT, resumo TEXT);
CREATE TABLE IF NOT EXISTS compras (
    id TEXT PRIMARY KEY, orgao_cnpj TEXT, ano TEXT, seq TEXT, orgao_nome TEXT, unidade_nome TEXT,
    municipio TEXT, uf TEXT, esfera TEXT, modalidade TEXT, objeto TEXT, termos TEXT,
    data_publicacao TEXT, data_atualizacao TEXT, valor_estimado REAL, valor_homologado REAL,
    relevante INTEGER, motivo TEXT, adesao INTEGER, consorcio_orgao INTEGER,
    itens_buscados_em TEXT, itens_ok INTEGER DEFAULT 0, primeira_rodada INTEGER);
CREATE TABLE IF NOT EXISTS resultados (
    compra_id TEXT, numero_item INTEGER, seq_resultado INTEGER, item_descricao TEXT,
    ni TEXT, tipo_pessoa TEXT, nome TEXT, porte TEXT, natureza TEXT, valor REAL, data_resultado TEXT,
    PRIMARY KEY (compra_id, numero_item, seq_resultado));
CREATE TABLE IF NOT EXISTS vitorias_vistas (
    compra_id TEXT, ni TEXT, primeira_rodada INTEGER, PRIMARY KEY (compra_id, ni));
CREATE TABLE IF NOT EXISTS fornecedores_vistos (ni TEXT PRIMARY KEY, primeira_rodada INTEGER);
CREATE TABLE IF NOT EXISTS editais (
    id TEXT PRIMARY KEY, orgao_cnpj TEXT, ano TEXT, seq TEXT, orgao_nome TEXT, municipio TEXT, uf TEXT,
    modalidade TEXT, objeto TEXT, termos TEXT, valor_estimado REAL, sigiloso INTEGER,
    abertura TEXT, encerramento TEXT, link TEXT, primeira_rodada INTEGER, ultima_rodada INTEGER);
CREATE TABLE IF NOT EXISTS empresas (
    cnpj TEXT PRIMARY KEY, dados TEXT, consultado_em TEXT, ok INTEGER);
CREATE TABLE IF NOT EXISTS emails (
    cnpj TEXT PRIMARY KEY, emails TEXT, fonte TEXT, consultado_em TEXT, ok INTEGER);
"""


def abre_db():
    db = sqlite3.connect(DB_PATH)
    db.row_factory = sqlite3.Row
    db.executescript(SCHEMA)
    return db


# =====================================================================================
# Coleta
# =====================================================================================

def busca_termo(http, termo, modo, status, corte_atualizacao=None):
    """Pagina a busca do PNCP. Para em 'corte_atualizacao' (a busca vem ordenada pela
    data de atualização, da mais recente para a mais antiga)."""
    q = f'"{termo}"' if modo == "frase" else termo
    pagina, achados, total_paginas = 1, [], None
    while True:
        params = {"q": q, "tipos_documento": "edital", "ordenacao": "-data",
                  "pagina": pagina, "tam_pagina": 100, "status": status}
        d = None
        for rodada_extra in range(4):  # a busca do PNCP oscila muito: insiste antes de desistir da página
            d = http.get_json(BASE_SEARCH, params)
            if d is not None:
                break
            time.sleep(20 * (rodada_extra + 1))
        if d is None:
            PAGINAS_PERDIDAS.append(f"{termo}/{status} p.{pagina}")
            log.warning("  [%s/%s] página %d falhou de vez; pulando para a próxima", termo, status, pagina)
            if total_paginas is None or pagina >= total_paginas:
                break
            pagina += 1
            continue
        itens = d.get("items") or []
        if total_paginas is None:
            total_paginas = -(-int(d.get("total") or 0) // 100)
            log.info("  [%s/%s] total no PNCP: %s", termo, status, d.get("total"))
        achados.extend(itens)
        if len(itens) < 100 or pagina >= total_paginas:
            break
        if corte_atualizacao:
            datas = [(x.get("data_atualizacao_pncp") or "")[:10] for x in itens]
            if max(datas) < corte_atualizacao:
                break
        pagina += 1
        if pagina > 200:
            break
    return achados


def coleta_busca(http, status, corte=None):
    por_id = {}
    for termo, modo in TERMOS.items():
        for x in busca_termo(http, termo, modo, status, corte):
            if corte and (x.get("data_atualizacao_pncp") or "")[:10] < corte:
                continue
            k = x["numero_controle_pncp"]
            if k in por_id:
                por_id[k]["_termos"].add(termo)
            else:
                x["_termos"] = {termo}
                por_id[k] = x
    return por_id


def busca_itens(http, cnpj, ano, seq):
    url = f"{BASE_PNCP}/orgaos/{cnpj}/compras/{ano}/{seq}/itens"
    todos, pagina = [], 1
    while True:
        lote = http.get_json(url, {"pagina": pagina, "tamanhoPagina": 500})
        if lote is None:
            return None if pagina == 1 else todos
        todos.extend(lote)
        if len(lote) < 500:
            return todos
        pagina += 1


def busca_vencedores_compra(http, cnpj, ano, seq):
    """Retorna (lista de resultados, ok)."""
    itens = busca_itens(http, cnpj, ano, seq)
    if itens is None:
        return [], False
    saida, ok = [], True
    for it in itens:
        if not it.get("temResultado"):
            continue
        desc = it.get("descricao") or ""
        if _algum(ITEM_EXCLUIR, norm(desc)):
            continue
        n = it["numeroItem"]
        res = http.get_json(f"{BASE_PNCP}/orgaos/{cnpj}/compras/{ano}/{seq}/itens/{n}/resultados")
        if res is None:
            ok = False
            continue
        for r in res:
            if r.get("dataCancelamento") or r.get("motivoCancelamento"):
                continue
            saida.append({
                "numero_item": n, "seq_resultado": r.get("sequencialResultado") or 1,
                "item_descricao": desc[:500], "ni": r.get("niFornecedor"), "tipo_pessoa": r.get("tipoPessoa"),
                "nome": (r.get("nomeRazaoSocialFornecedor") or "").strip(), "porte": r.get("porteFornecedorNome"),
                "natureza": r.get("naturezaJuridicaNome"), "valor": r.get("valorTotalHomologado"),
                "data_resultado": (r.get("dataResultado") or "")[:10],
            })
    return saida, ok


def atualiza_vencedores(db, http, rodada, corte):
    log.info("== Contratações encerradas (atualizadas desde %s)", corte)
    achados = coleta_busca(http, "encerradas", corte)
    log.info("Contratações únicas na busca: %d", len(achados))

    a_buscar, n_rel = [], 0
    for k, x in achados.items():
        objeto = limpa_objeto(x.get("description"))
        relevante, motivo = classifica_objeto(objeto)
        adesao = eh_adesao(objeto)
        modalidade = x.get("modalidade_licitacao_nome") or ""
        if relevante and not (eh_licitacao(modalidade) or adesao):
            relevante, motivo = False, f"modalidade fora: {modalidade}"
        if relevante and x.get("cancelado"):
            relevante, motivo = False, "cancelada"
        if relevante and not x.get("tem_resultado"):
            relevante, motivo = False, "sem resultado publicado"
        n_rel += relevante
        ant = db.execute("SELECT data_atualizacao, itens_ok FROM compras WHERE id=?", (k,)).fetchone()
        db.execute("""INSERT INTO compras (id, orgao_cnpj, ano, seq, orgao_nome, unidade_nome, municipio, uf, esfera,
                        modalidade, objeto, termos, data_publicacao, data_atualizacao, valor_estimado, valor_homologado,
                        relevante, motivo, adesao, consorcio_orgao, primeira_rodada)
                      VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                      ON CONFLICT(id) DO UPDATE SET orgao_nome=excluded.orgao_nome, municipio=excluded.municipio,
                        uf=excluded.uf, modalidade=excluded.modalidade, objeto=excluded.objeto, termos=excluded.termos,
                        data_atualizacao=excluded.data_atualizacao, valor_estimado=excluded.valor_estimado,
                        valor_homologado=excluded.valor_homologado, relevante=excluded.relevante,
                        motivo=excluded.motivo, adesao=excluded.adesao, consorcio_orgao=excluded.consorcio_orgao""",
                   (k, x["orgao_cnpj"], x["ano"], x["numero_sequencial"], x.get("orgao_nome"), x.get("unidade_nome"),
                    x.get("municipio_nome"), x.get("uf"), x.get("esfera_nome"), modalidade, objeto,
                    ", ".join(sorted(x["_termos"])), (x.get("data_publicacao_pncp") or "")[:10],
                    x.get("data_atualizacao_pncp"), x.get("valor_total_estimado"), x.get("valor_total_homologado"),
                    int(relevante), motivo, int(adesao), int(eh_consorcio_intermunicipal(x.get("orgao_nome"))),
                    rodada))
        if relevante and not (ant and ant["data_atualizacao"] == x.get("data_atualizacao_pncp") and ant["itens_ok"]):
            a_buscar.append((k, x["orgao_cnpj"], x["ano"], x["numero_sequencial"]))
    db.commit()
    log.info("Relevantes pelo objeto/modalidade: %d | a consultar itens agora: %d (o resto já está no cache)",
             n_rel, len(a_buscar))

    feitos = 0
    with ThreadPoolExecutor(PNCP_THREADS) as ex:
        futuros = {ex.submit(busca_vencedores_compra, http, c, a, s): k for k, c, a, s in a_buscar}
        for f in as_completed(futuros):
            k = futuros[f]
            try:
                res, ok = f.result()
            except Exception as e:  # não derruba a rodada
                log.exception("Erro na compra %s: %s", k, e)
                res, ok = [], False
            db.execute("DELETE FROM resultados WHERE compra_id=?", (k,))
            db.executemany("""INSERT OR REPLACE INTO resultados VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                           [(k, r["numero_item"], r["seq_resultado"], r["item_descricao"], r["ni"], r["tipo_pessoa"],
                             r["nome"], r["porte"], r["natureza"], r["valor"], r["data_resultado"]) for r in res])
            db.execute("UPDATE compras SET itens_buscados_em=?, itens_ok=? WHERE id=?",
                       (datetime.now().isoformat(timespec="seconds"), int(ok), k))
            feitos += 1
            if feitos % 25 == 0:
                db.commit()
                log.info("  itens/resultados: %d/%d compras", feitos, len(a_buscar))
    db.commit()


def atualiza_editais(db, http, rodada):
    log.info("== Editais abertos (recebendo proposta)")
    achados = coleta_busca(http, "recebendo_proposta")
    agora = datetime.now().strftime("%Y-%m-%dT%H:%M")
    n = 0
    for k, x in achados.items():
        objeto = limpa_objeto(x.get("description"))
        relevante, _ = classifica_objeto(objeto)
        fim = x.get("data_fim_vigencia") or x.get("data_fim_recebimento_propostas") or ""
        if not relevante or x.get("cancelado") or (fim and fim[:16] < agora):
            continue
        n += 1
        db.execute("""INSERT INTO editais (id, orgao_cnpj, ano, seq, orgao_nome, municipio, uf, modalidade, objeto,
                        termos, valor_estimado, sigiloso, abertura, encerramento, link, primeira_rodada, ultima_rodada)
                      VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                      ON CONFLICT(id) DO UPDATE SET objeto=excluded.objeto, valor_estimado=excluded.valor_estimado,
                        encerramento=excluded.encerramento, termos=excluded.termos, ultima_rodada=excluded.ultima_rodada""",
                   (k, x["orgao_cnpj"], x["ano"], x["numero_sequencial"], x.get("orgao_nome"), x.get("municipio_nome"),
                    x.get("uf"), x.get("modalidade_licitacao_nome"), objeto, ", ".join(sorted(x["_termos"])),
                    x.get("valor_total_estimado"), int(bool(x.get("indicador_orcamento_sigiloso"))),
                    x.get("data_inicio_vigencia"), fim,
                    link_pncp(x["orgao_cnpj"], x["ano"], x["numero_sequencial"]), rodada, rodada))
    db.commit()
    log.info("Editais abertos relevantes: %d (de %d achados na busca)", n, len(achados))


# =====================================================================================
# Ranking
# =====================================================================================

def vitorias(db, corte_resultado):
    """Uma linha por (contratação, vencedor), só itens relevantes e resultados na janela."""
    q = """
      SELECT c.id compra_id, c.orgao_cnpj, c.ano, c.seq, c.orgao_nome, c.municipio, c.uf, c.modalidade, c.objeto,
             c.adesao, c.consorcio_orgao, c.termos, c.valor_estimado, c.valor_homologado, c.data_publicacao, r.ni, MAX(r.nome) nome, MAX(r.porte) porte, MAX(r.natureza) natureza,
             SUM(r.valor) valor, COUNT(*) itens, MAX(r.data_resultado) data_resultado,
             v.primeira_rodada
        FROM resultados r JOIN compras c ON c.id = r.compra_id
        LEFT JOIN vitorias_vistas v ON v.compra_id = r.compra_id AND v.ni = r.ni
       WHERE c.relevante = 1 AND r.data_resultado >= ? AND r.tipo_pessoa = 'PJ'
       GROUP BY c.id, r.ni
    """
    brutas = [dict(x) for x in db.execute(q, (corte_resultado,))]
    # reaplica o filtro de objeto atual (se a lista de exclusões mudou, vale sem baixar nada de novo)
    # e tira contratações publicadas em dobro pelo mesmo órgão (mesmo vencedor, objeto e valor)
    linhas, vistas = [], set()
    for v in sorted(brutas, key=lambda v: v["data_resultado"] or "", reverse=True):
        if not classifica_objeto(v["objeto"])[0]:
            continue
        chave = (v["orgao_cnpj"], v["ni"], round(v["valor"] or 0), norm(v["objeto"])[:200])
        if chave in vistas:
            continue
        vistas.add(chave)
        linhas.append(v)
    for v in linhas:
        cons_venc = eh_consorcio_intermunicipal(v["nome"]) or "consórcio público" in (v["natureza"] or "").lower()
        if v["adesao"]:
            v["canal"] = "Adesão a ata"
        elif v["consorcio_orgao"] or cons_venc:
            v["canal"] = "Consórcio intermunicipal"
        else:
            v["canal"] = "Licitação"
        v["consorcio_detalhe"] = ("órgão comprador" if v["consorcio_orgao"] else "") + \
                                 (" vencedor" if cons_venc else "")
        v["link"] = link_pncp(v["orgao_cnpj"], v["ano"], v["seq"])
    return linhas


def marca_novidades(db, linhas, rodada):
    for v in linhas:
        db.execute("INSERT OR IGNORE INTO vitorias_vistas VALUES (?,?,?)", (v["compra_id"], v["ni"], rodada))
        db.execute("INSERT OR IGNORE INTO fornecedores_vistos VALUES (?,?)", (v["ni"], rodada))
    db.commit()
    vistos = dict(db.execute("SELECT compra_id || '|' || ni, primeira_rodada FROM vitorias_vistas").fetchall())
    forn = dict(db.execute("SELECT ni, primeira_rodada FROM fornecedores_vistos").fetchall())
    for v in linhas:
        v["primeira_rodada"] = vistos[v["compra_id"] + "|" + v["ni"]]
        v["fornecedor_novo"] = forn[v["ni"]] == rodada


def monta_ranking(linhas):
    rk = {}
    for v in linhas:
        e = rk.setdefault(v["ni"], {"cnpj": v["ni"], "nome": v["nome"], "porte_pncp": v["porte"], "vitorias": 0,
                                    "valor": 0.0, "adesoes": 0, "consorcios": 0, "valor_outros": 0.0,
                                    "ufs": set(), "municipios": set(), "ultima": "", "primeira_rodada": 99999})
        if v["canal"] == "Licitação":
            e["vitorias"] += 1
            e["valor"] += v["valor"] or 0
            e["ufs"].add(v["uf"] or "")
            e["municipios"].add(f'{v["municipio"]}/{v["uf"]}')
            e["ultima"] = max(e["ultima"], v["data_resultado"] or "")
        else:
            e["adesoes"] += v["canal"] == "Adesão a ata"
            e["consorcios"] += v["canal"] == "Consórcio intermunicipal"
            e["valor_outros"] += v["valor"] or 0
        e["primeira_rodada"] = min(e["primeira_rodada"], v["primeira_rodada"])
    out = [e for e in rk.values() if e["vitorias"] > 0]
    out.sort(key=lambda e: (-e["vitorias"], -e["valor"]))
    # quem só ganhou por adesão/consórcio vai para o fim, também visível
    resto = sorted([e for e in rk.values() if e["vitorias"] == 0], key=lambda e: -(e["adesoes"] + e["consorcios"]))
    return out + resto


# =====================================================================================
# BrasilAPI
# =====================================================================================

def contatos(db, http, cnpjs):
    limite = (datetime.now() - timedelta(days=BRASILAPI_CACHE_DIAS)).isoformat()
    falta = [c for c in cnpjs
             if not db.execute("SELECT 1 FROM empresas WHERE cnpj=? AND ok=1 AND consultado_em>=?",
                               (c, limite)).fetchone()]
    log.info("== BrasilAPI: %d CNPJs no ranking, %d a consultar (resto em cache)", len(cnpjs), len(falta))
    for i, c in enumerate(falta, 1):
        d = http.get_json(f"{BASE_BRASILAPI}/{c}")
        db.execute("INSERT OR REPLACE INTO empresas VALUES (?,?,?,?)",
                   (c, json.dumps(d, ensure_ascii=False) if d else None,
                    datetime.now().isoformat(timespec="seconds"), int(bool(d))))
        if i % 20 == 0:
            db.commit()
            log.info("  BrasilAPI %d/%d", i, len(falta))
    db.commit()
    out = {}
    for row in db.execute("SELECT cnpj, dados FROM empresas WHERE dados IS NOT NULL"):
        out[row["cnpj"]] = json.loads(row["dados"])
    return out


EMAIL_GRATUITOS = re.compile(r"@(gmail|hotmail|outlook|live|yahoo|bol|uol|terra|ig|icloud|msn)\.")
EMAIL_CONTADOR = re.compile(r"contab|contador|escritorio|assessoria|consultoria")


def tipo_email(endereco, dono=None):
    """Classifica o e-mail para a equipe saber o que esperar ao escrever."""
    if EMAIL_CONTADOR.search(endereco):
        return "provável contador"
    if dono == "PERSONAL" or EMAIL_GRATUITOS.search(endereco):
        return "pessoal"
    return "empresa"


def _extrai_emails(fonte, d):
    if not isinstance(d, dict):
        return None
    if fonte == "CNPJá":
        lista = [(x.get("address"), x.get("ownership")) for x in d.get("emails") or []]
    else:
        est = d.get("estabelecimento") or {}
        lista = [(est.get("email"), None)]
    out = []
    for end, dono in lista:
        end = (end or "").strip().lower()
        if "@" in end and end not in [o["email"] for o in out]:
            out.append({"email": end, "tipo": tipo_email(end, dono)})
    return out


def _grava_emails(db, lote):
    agora = datetime.now().isoformat(timespec="seconds")
    for c, em, fonte in lote:
        db.execute("INSERT OR REPLACE INTO emails VALUES (?,?,?,?,?)",
                   (c, json.dumps(em or [], ensure_ascii=False), fonte, agora, int(em is not None)))
    db.commit()


def busca_emails(db, cnpjs):
    """Consulta e-mails nas duas fontes ao mesmo tempo, na ordem do ranking. Nunca derruba a rodada."""
    falta = [c for c in cnpjs
             if not db.execute("SELECT 1 FROM emails WHERE cnpj=? AND ok=1", (c,)).fetchone()]
    log.info("== E-mails (CNPJá + CNPJ.ws): %d CNPJs, %d a consultar (resto já guardado)", len(cnpjs), len(falta))
    cont = {"consultas": 0, "falhas": 0, "pendentes": 0}
    if not falta:
        return cont
    fila, trava = list(falta), threading.Lock()
    prazo = time.monotonic() + EMAIL_MAX_MINUTOS * 60
    res = []

    def trabalha(fonte, url, pausa):
        http = Http(pausa, tentativas_conexao=4, tentativas_http=4)
        while time.monotonic() < prazo:
            with trava:
                if not fila:
                    return
                c = fila.pop(0)
            em = _extrai_emails(fonte, http.get_json(url.format(c)))
            with trava:
                cont["consultas"] += 1
                cont["falhas"] += em is None
                res.append((c, em, fonte))

    ts = [threading.Thread(target=trabalha, args=(f, u, p), daemon=True) for f, (u, p) in EMAIL_FONTES.items()]
    for t in ts:
        t.start()
    feitos = 0
    while any(t.is_alive() for t in ts):
        time.sleep(5)
        with trava:
            lote, res[:] = res[:], []
        if lote:
            _grava_emails(db, lote)
            antes, feitos = feitos, feitos + len(lote)
            if feitos // 25 != antes // 25:
                log.info("  e-mails %d/%d", feitos, len(falta))
    _grava_emails(db, res)
    cont["pendentes"] = len(fila)
    if fila:
        log.info("  Teto de %d min atingido: %d CNPJs ficam para a próxima rodada.", EMAIL_MAX_MINUTOS, len(fila))
    return cont


def supabase_config():
    """URL e chave pública do Supabase (segredos do GitHub ou arquivo .env local). Vazio = sem CRM compartilhado."""
    env = {}
    arq = PASTA / ".env"
    if arq.exists():
        for linha in arq.read_text(encoding="utf-8").splitlines():
            if "=" in linha and not linha.lstrip().startswith("#"):
                k, v = linha.split("=", 1)
                env[k.strip()] = v.strip().strip('"').strip("'")
    url = (os.environ.get("SUPABASE_URL") or env.get("SUPABASE_URL") or "").strip()
    # aceita o endereço do projeto com ou sem o caminho da API (…supabase.co/rest/v1/)
    m = re.match(r"(https://[^/]+)", url)
    url = m.group(1) if m else ""
    chave = os.environ.get("SUPABASE_KEY") or env.get("SUPABASE_KEY") or ""
    return (url, chave) if url.startswith("https://") and chave else (None, None)


def supabase_le(tabela):
    """Lê uma tabela inteira do Supabase. Nunca derruba a rodada: em erro, devolve []."""
    url, chave = supabase_config()
    if not url:
        return []
    cab = {"apikey": chave, "Accept": "application/json"}
    if chave.startswith("eyJ"):  # chave anon antiga (JWT)
        cab["Authorization"] = f"Bearer {chave}"
    out, ini = [], 0
    try:
        while True:
            r = requests.get(f"{url}/rest/v1/{tabela}", params={"select": "*"},
                             headers={**cab, "Range": f"{ini}-{ini + 999}"}, timeout=60)
            if r.status_code not in (200, 206):
                log.warning("Supabase %s: HTTP %s %s", tabela, r.status_code, r.text[:200])
                return out
            lote = r.json()
            out += lote
            if len(lote) < 1000:
                return out
            ini += 1000
    except (requests.RequestException, ValueError) as e:
        log.warning("Supabase %s indisponível: %s", tabela, e)
        return out


def junta_emails(db, empresas):
    """Coloca os e-mails guardados dentro dos dados de cada empresa, com a data da pesquisa.
    Renovações feitas pelo botão do painel (Supabase) entram aqui e ficam guardadas na base."""
    renov = supabase_le("emails_renovados")
    for x in renov:
        c = re.sub(r"\D", "", x.get("cnpj") or "")
        quando = (x.get("consultado_em") or "")[:19]
        atual = db.execute("SELECT consultado_em FROM emails WHERE cnpj=?", (c,)).fetchone()
        if len(c) == 14 and quando and (not atual or (atual["consultado_em"] or "") < quando):
            db.execute("INSERT OR REPLACE INTO emails VALUES (?,?,?,?,1)",
                       (c, json.dumps(x.get("emails") or [], ensure_ascii=False),
                        (x.get("fonte") or "painel") + " (renovado no painel)", quando))
    if renov:
        db.commit()
        log.info("Supabase: %d renovações de e-mail lidas.", len(renov))
    for row in db.execute("SELECT cnpj, emails, consultado_em, fonte FROM emails WHERE ok=1"):
        if empresas.get(row["cnpj"]) is not None:
            empresas[row["cnpj"]]["emails"] = json.loads(row["emails"] or "[]")
            empresas[row["cnpj"]]["emails_em"] = (row["consultado_em"] or "")[:10]
            empresas[row["cnpj"]]["emails_fonte"] = row["fonte"]
    return empresas


def emails_de(emp):
    lista = emp.get("emails") or []
    if not lista and emp.get("email"):
        lista = [{"email": emp["email"].lower(), "tipo": tipo_email(emp["email"].lower())}]
    return lista


def fone(s):
    s = re.sub(r"\D", "", s or "")
    if len(s) == 10:
        return f"({s[:2]}) {s[2:6]}-{s[6:]}"
    if len(s) == 11:
        return f"({s[:2]}) {s[2:7]}-{s[7:]}"
    return s


def fmt_cnpj(c):
    c = re.sub(r"\D", "", c or "")
    return f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}" if len(c) == 14 else c


# =====================================================================================
# Excel
# =====================================================================================

AZUL = PatternFill("solid", fgColor="1F3A5F")
NOVO = PatternFill("solid", fgColor="FFF2CC")
MOEDA = 'R$ #,##0.00'
DATA = "DD/MM/YYYY"
DATAHORA = "DD/MM/YYYY HH:MM"


def d(s):
    if not s:
        return None
    try:
        return datetime.fromisoformat(s[:19]) if len(s) > 10 else datetime.fromisoformat(s[:10])
    except ValueError:
        return None


def aba(wb, titulo, colunas, linhas, larguras=None, destacar=None, nota=None):
    """colunas: [(cabeçalho, formato|None)]; linhas: listas de valores."""
    ws = wb.create_sheet(titulo)
    r0 = 1
    if nota:
        ws.cell(1, 1, nota).font = Font(italic=True, color="555555")
        r0 = 3
    for j, (cab, _) in enumerate(colunas, 1):
        c = ws.cell(r0, j, cab)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = AZUL
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for i, linha in enumerate(linhas, r0 + 1):
        for j, val in enumerate(linha, 1):
            if isinstance(val, str):
                val = ILLEGAL_CHARACTERS_RE.sub(" ", val)
            c = ws.cell(i, j, val)
            fmt = colunas[j - 1][1]
            if fmt == "link" and val:
                c.hyperlink = val
                c.value = "abrir no PNCP"
                c.font = Font(color="0563C1", underline="single")
            elif fmt:
                c.number_format = fmt
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if destacar and destacar(i - r0 - 1):
                c.fill = NOVO
    ws.row_dimensions[r0].height = 32
    for j, (cab, fmt) in enumerate(colunas, 1):
        if larguras and j - 1 < len(larguras) and larguras[j - 1]:
            w = larguras[j - 1]
        else:
            vals = [len(str(l[j - 1])) for l in linhas[:300] if l[j - 1] is not None]
            w = max([len(cab)] + vals) + 2
            w = 14 if fmt in (MOEDA, DATA, DATAHORA, "link") else w
        ws.column_dimensions[get_column_letter(j)].width = min(max(w, 8), 70)
    ultima = get_column_letter(len(colunas))
    ws.auto_filter.ref = f"A{r0}:{ultima}{max(r0, r0 + len(linhas))}"
    ws.freeze_panes = ws.cell(r0 + 1, 3 if len(colunas) > 4 else 1)
    return ws


def gera_excel(caminho, ranking, linhas, empresas, editais, rodada, primeira, resumo):
    wb = Workbook()
    wb.remove(wb.active)
    novo = lambda r: r == rodada  # noqa: E731

    # 1. Ranking
    rk_linhas = []
    for pos, e in enumerate(ranking, 1):
        emp = empresas.get(e["cnpj"], {})
        rk_linhas.append([
            pos, fmt_cnpj(e["cnpj"]), emp.get("razao_social") or e["nome"], emp.get("porte") or "",
            e["porte_pncp"], e["vitorias"], e["valor"], ", ".join(sorted(x for x in e["ufs"] if x)),
            len(e["municipios"]), "; ".join(sorted(e["municipios"])), d(e["ultima"]),
            e["adesoes"], e["consorcios"], e["valor_outros"],
            "NOVA" if novo(e["primeira_rodada"]) and not primeira else ""])
    aba(wb, "1. Ranking integradoras",
        [("#", None), ("CNPJ", None), ("Razão social", None), ("Porte (Receita)", None), ("Porte (PNCP)", None),
         ("Contratações vencidas", "0"), ("Valor homologado total", MOEDA), ("Estados", None),
         ("Nº municípios", "0"), ("Municípios", None), ("Última vitória", DATA),
         ("Adesões a ata (à parte)", "0"), ("Consórcio intermunicipal (à parte)", "0"),
         ("Valor adesões/consórcios", MOEDA), ("Nova nesta rodada", None)],
        rk_linhas, larguras=[5, 20, 42, 16, 12, 12, 18, 18, 10, 60, 12, 12, 14, 18, 10],
        destacar=lambda i: rk_linhas[i][-1] == "NOVA",
        nota=f"Vitórias com resultado entre {resumo['corte']} e {resumo['hoje']}. Ordenado por contratações vencidas "
             f"(licitação). Adesão a ata e consórcio intermunicipal contados à parte.")

    # 2. Contatos
    crm = {re.sub(r"\D", "", x.get("cnpj") or ""): x for x in supabase_le("crm")}
    ct = []
    for e in ranking:
        emp = empresas.get(e["cnpj"])
        cr = crm.get(e["cnpj"], {})
        if not emp:
            ct.append([fmt_cnpj(e["cnpj"]), e["nome"], "", "", "", "", "", cr.get("status") or "Não contatado",
                       cr.get("responsavel") or "", "", "", "", "", "", "BrasilAPI sem dados"])
            continue
        socios = "; ".join(f'{s.get("nome_socio")} ({s.get("qualificacao_socio")})' for s in emp.get("qsa") or [])
        fones = " / ".join(x for x in (fone(emp.get("ddd_telefone_1")), fone(emp.get("ddd_telefone_2"))) if x)
        mails = emails_de(emp)
        ct.append([fmt_cnpj(e["cnpj"]), emp.get("razao_social"), emp.get("nome_fantasia") or "", fones,
                   "; ".join(m["email"] for m in mails), "; ".join(sorted({m["tipo"] for m in mails})),
                   d(emp.get("emails_em")), cr.get("status") or "Não contatado", cr.get("responsavel") or "",
                   f'{emp.get("municipio") or ""}/{emp.get("uf") or ""}',
                   socios, emp.get("descricao_situacao_cadastral") or "", emp.get("porte") or "",
                   emp.get("cnae_fiscal_descricao") or "", ""])
    aba(wb, "2. Contatos",
        [("CNPJ", None), ("Razão social", None), ("Nome fantasia", None), ("Telefone", None), ("E-mail", None),
         ("Tipo do e-mail", None), ("E-mail pesquisado em", DATA), ("Status no CRM", None), ("Responsável", None),
         ("Município-sede", None), ("Sócios", None), ("Situação", None), ("Porte", None), ("Atividade principal", None),
         ("Obs.", None)],
        ct, larguras=[20, 40, 25, 30, 36, 16, 14, 18, 16, 24, 60, 10, 16, 40, 16],
        nota="Fonte: BrasilAPI (Receita Federal); e-mails via CNPJá e CNPJ.ws (o e-mail cadastrado na Receita, "
             f"às vezes é o do contador). E-mails ficam guardados; o painel avisa depois de {EMAIL_AVISO_DIAS} dias. "
             "Status e responsável vêm do CRM do painel. Mesma ordem do ranking.")

    # 3. Editais abertos
    ed = []
    for x in editais:
        ed.append([x["orgao_nome"], f'{x["municipio"]}/{x["uf"]}', x["modalidade"], x["objeto"],
                   None if x["sigiloso"] or not x["valor_estimado"] else x["valor_estimado"],
                   "sigiloso" if x["sigiloso"] else "", d(x["encerramento"]), x["termos"], x["link"],
                   "NOVO" if novo(x["primeira_rodada"]) and not primeira else ""])
    aba(wb, "3. Editais abertos",
        [("Órgão", None), ("Município/UF", None), ("Modalidade", None), ("Objeto", None),
         ("Valor estimado", MOEDA), ("Obs. valor", None), ("Data-limite proposta", DATAHORA), ("Termos", None),
         ("Link PNCP", "link"), ("Novo", None)],
        ed, larguras=[34, 22, 18, 80, 16, 9, 16, 22, 13, 7],
        destacar=lambda i: ed[i][-1] == "NOVO",
        nota="Editais recebendo proposta, ordenados pela data-limite. Valor 0 no PNCP aparece em branco.")

    # 4. Histórico de vitórias
    hv = sorted(linhas, key=lambda v: v["data_resultado"] or "", reverse=True)
    hist = [[d(v["data_resultado"]), fmt_cnpj(v["ni"]), v["nome"], v["canal"], v["consorcio_detalhe"].strip(),
             v["orgao_nome"], f'{v["municipio"]}/{v["uf"]}', v["modalidade"], v["objeto"], v["itens"], v["valor"],
             v["link"], "NOVA" if novo(v["primeira_rodada"]) and not primeira else ""] for v in hv]
    aba(wb, "4. Histórico de vitórias",
        [("Data resultado", DATA), ("CNPJ vencedor", None), ("Vencedor", None), ("Canal", None),
         ("Consórcio em", None), ("Órgão", None), ("Município/UF", None), ("Modalidade", None), ("Objeto", None),
         ("Itens vencidos", "0"), ("Valor homologado", MOEDA), ("Link PNCP", "link"), ("Nova", None)],
        hist, larguras=[12, 20, 36, 16, 14, 34, 22, 18, 70, 8, 16, 13, 7],
        destacar=lambda i: hist[i][-1] == "NOVA",
        nota="Uma linha por contratação × vencedor (itens relevantes somados). Base local em pncp.db; "
             "'Canal' separa licitação, adesão a ata e consórcio intermunicipal.")

    # 5. Novidades
    nov = []
    if primeira:
        nota = ("PRIMEIRA RODADA: a base começou agora, então tudo seria 'novo'. Abaixo, só as vitórias com "
                "resultado nos últimos 7 dias e os editais publicados nos últimos 7 dias. A partir da próxima "
                "rodada esta aba mostra exatamente o que surgiu desde a anterior.")
        sete = (date.today() - timedelta(days=7)).isoformat()
        nv = [v for v in hv if (v["data_resultado"] or "") >= sete]
        ne = [x for x in editais if (x["abertura"] or "")[:10] >= sete]
    else:
        nota = "O que apareceu desde a rodada anterior: vitórias novas (e se a integradora é nova) e editais novos."
        nv = [v for v in hv if v["primeira_rodada"] == rodada]
        ne = [x for x in editais if x["primeira_rodada"] == rodada]
    for v in nv:
        nov.append(["Vitória", d(v["data_resultado"]), v["nome"], fmt_cnpj(v["ni"]),
                    "sim" if v.get("fornecedor_novo") and not primeira else "", v["canal"],
                    f'{v["municipio"]}/{v["uf"]}', v["objeto"], v["valor"], None, v["link"]])
    for x in ne:
        nov.append(["Edital aberto", None, x["orgao_nome"], "", "", x["modalidade"], f'{x["municipio"]}/{x["uf"]}',
                    x["objeto"], x["valor_estimado"] or None, d(x["encerramento"]), x["link"]])
    aba(wb, "Novidades da semana",
        [("Tipo", None), ("Data resultado", DATA), ("Vencedor / Órgão", None), ("CNPJ", None),
         ("Integradora nova?", None), ("Canal / Modalidade", None), ("Município/UF", None), ("Objeto", None),
         ("Valor", MOEDA), ("Data-limite proposta", DATAHORA), ("Link PNCP", "link")],
        nov, larguras=[13, 12, 38, 20, 10, 18, 22, 70, 16, 16, 13], nota=nota)
    wb.move_sheet("Novidades da semana", offset=-4)

    # Sobre
    ws = wb.create_sheet("Sobre a rodada")
    for i, (k, v) in enumerate(resumo.items(), 1):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, str(v))
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 100
    wb.active = 0
    caminho.parent.mkdir(parents=True, exist_ok=True)
    wb.save(caminho)


# =====================================================================================
# Painel HTML (abre no navegador, sem internet)
# =====================================================================================

MODELO_PAINEL = PASTA / "painel_modelo.html"

# --- Publicação protegida por senha (GitHub Pages) ---------------------------------
# O painel publicado leva os dados CIFRADOS (AES-256-GCM, chave derivada da senha com
# PBKDF2-SHA256). Sem a senha o arquivo é ilegível; o navegador decifra com a Web Crypto.
# A base histórica (pncp.db) também vai cifrada para o repositório, para a rodada
# seguinte saber o que é novo.
PASTA_DOCS = PASTA / "docs"                 # o GitHub Pages publica esta pasta
PASTA_ESTADO = PASTA / "estado"
ESTADO_CIFRADO = PASTA_ESTADO / "pncp.db.enc"
SAL_PATH = PASTA_ESTADO / "sal.bin"         # fixo por instalação: permite "lembrar a senha"
PBKDF2_ITER = 600_000


def _sal():
    if not SAL_PATH.exists():
        SAL_PATH.parent.mkdir(parents=True, exist_ok=True)
        SAL_PATH.write_bytes(os.urandom(16))
    return SAL_PATH.read_bytes()


def _chave(senha, sal):
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
    return PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=sal, iterations=PBKDF2_ITER).derive(
        senha.encode("utf-8"))


def cifra(dados, senha):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    sal, iv = _sal(), os.urandom(12)
    return sal, iv, AESGCM(_chave(senha, sal)).encrypt(iv, gzip.compress(dados, 9), None)


def decifra(iv, ct, senha):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    return gzip.decompress(AESGCM(_chave(senha, _sal())).decrypt(iv, ct, None))


def senha_publicacao():
    senha = os.environ.get("PAINEL_SENHA", "")
    if len(senha) < 8:
        sys.exit("Defina PAINEL_SENHA (8+ caracteres) para publicar o painel protegido.")
    return senha


def abre_estado(senha):
    """Recupera a base histórica cifrada (rodadas anteriores), se houver."""
    if not ESTADO_CIFRADO.exists():
        log.info("Sem base histórica cifrada: esta será tratada como primeira rodada.")
        return
    bruto = ESTADO_CIFRADO.read_bytes()
    for s in (senha, os.environ.get("PAINEL_SENHA_ANTIGA", "")):
        if not s:
            continue
        try:
            DB_PATH.write_bytes(decifra(bruto[:12], bruto[12:], s))
            log.info("Base histórica recuperada%s.", "" if s == senha else " (com a senha antiga)")
            return
        except Exception:
            continue
    sys.exit("Não consegui abrir a base histórica: a senha mudou? Rode uma vez com PAINEL_SENHA_ANTIGA.")


def fecha_estado(senha):
    _, iv, ct = cifra(DB_PATH.read_bytes(), senha)
    ESTADO_CIFRADO.parent.mkdir(parents=True, exist_ok=True)
    ESTADO_CIFRADO.write_bytes(iv + ct)


def segmento(objeto):
    return "Iluminação" if re.search(r"telegestao|iluminacao", norm(objeto)) else "Videomonitoramento"


def gera_painel(caminho, linhas, empresas, editais, rodada, primeira, resumo, chamadas, falhas,
                senha=None, xlsx=None):
    def dias(a, b):
        try:
            return (date.fromisoformat(b[:10]) - date.fromisoformat(a[:10])).days
        except (TypeError, ValueError):
            return None

    vit = []
    for v in linhas:
        est, hom = v.get("valor_estimado") or 0, v.get("valor_homologado") or 0
        desconto = round(1 - hom / est, 4) if est > 0 and hom > 0 else None
        vit.append({
            "compra": v["compra_id"], "data": v["data_resultado"], "cnpj": fmt_cnpj(v["ni"]), "nome": v["nome"],
            "porte": v["porte"], "canal": v["canal"], "orgao": v["orgao_nome"], "municipio": v["municipio"],
            "uf": v["uf"], "modalidade": v["modalidade"], "objeto": v["objeto"], "itens": v["itens"],
            "valor": v["valor"], "link": v["link"], "segmento": segmento(v["objeto"]), "termos": v.get("termos"),
            "estimado": est or None, "homologado_total": hom or None, "desconto": desconto,
            "publicacao": v.get("data_publicacao"), "dias": dias(v.get("data_publicacao"), v["data_resultado"]),
            "nova": (v["primeira_rodada"] == rodada) and not primeira,
            "empresaNova": bool(v.get("fornecedor_novo")) and not primeira,
        })
    emp = {}
    for cnpj, e in empresas.items():
        if not e:
            continue
        emp[fmt_cnpj(cnpj)] = {
            "razao": e.get("razao_social"), "fantasia": e.get("nome_fantasia") or "",
            "telefone": " / ".join(x for x in (fone(e.get("ddd_telefone_1")), fone(e.get("ddd_telefone_2"))) if x),
            "email": "; ".join(m["email"] for m in emails_de(e)),
            "emails": emails_de(e), "emails_em": e.get("emails_em") or "", "sede": f'{e.get("municipio") or ""}/{e.get("uf") or ""}',
            "socios": [f'{s.get("nome_socio")} ({s.get("qualificacao_socio")})' for s in e.get("qsa") or []],
            "situacao": e.get("descricao_situacao_cadastral") or "", "porte": e.get("porte") or "",
            "cnae": e.get("cnae_fiscal_descricao") or "",
        }
    eds = [{
        "orgao": x["orgao_nome"], "municipio": x["municipio"], "uf": x["uf"], "modalidade": x["modalidade"],
        "objeto": x["objeto"], "valor": None if x["sigiloso"] else (x["valor_estimado"] or None),
        "sigiloso": bool(x["sigiloso"]), "encerramento": x["encerramento"], "abertura": x["abertura"],
        "link": x["link"], "segmento": segmento(x["objeto"]), "novo": x["primeira_rodada"] == rodada and not primeira,
    } for x in editais]
    dados = {
        "primeira": primeira,
        "resumo": {"rodada": rodada, "hoje": resumo["hoje"], "corte": resumo["corte"],
                   "sete_dias": (date.fromisoformat(resumo["hoje"]) - timedelta(days=7)).isoformat(),
                   "gerado": datetime.now().isoformat(timespec="minutes"), "termos": ", ".join(TERMOS),
                   "chamadas_pncp": chamadas, "falhas_pncp": falhas,
                   "paginas_perdidas": resumo.get("Páginas de busca perdidas (dados incompletos)", "nenhuma")},
        "vitorias": vit, "empresas": emp, "editais": eds,
        "fornecedores_novos": sorted({x["cnpj"] for x in vit if x["empresaNova"]}),
        "email_aviso_dias": EMAIL_AVISO_DIAS,
    }
    sb_url, sb_chave = supabase_config()
    if sb_url:
        # só vai dentro do painel: no site, isso fica cifrado junto com os dados
        dados["crm"] = {"url": sb_url, "chave": sb_chave}
    js = json.dumps(dados, ensure_ascii=False).replace("<", "\\u003c")
    modelo = MODELO_PAINEL.read_text(encoding="utf-8")
    if senha:
        if xlsx:
            dados["xlsx"] = {"nome": Path(xlsx).name, "b64": base64.b64encode(Path(xlsx).read_bytes()).decode()}
        sal, iv, ct = cifra(json.dumps(dados, ensure_ascii=False).encode("utf-8"), senha)
        pacote = {"v": 1, "iter": PBKDF2_ITER, "salt": base64.b64encode(sal).decode(),
                  "iv": base64.b64encode(iv).decode(), "ct": base64.b64encode(ct).decode()}
        html = modelo.replace("/*__DADOS__*/", "").replace("/*__CIFRADO__*/", json.dumps(pacote))
    else:
        html = modelo.replace("/*__DADOS__*/", js).replace("/*__CIFRADO__*/", "")
    caminho.parent.mkdir(parents=True, exist_ok=True)
    caminho.write_text(html, encoding="utf-8")


# =====================================================================================
# Conferência
# =====================================================================================

def conferir(http):
    res, ok = busca_vencedores_compra(http, "98671597000109", "2026", "360")
    r = [x for x in res if x["numero_item"] == 1]
    esperado = ("09053477000100", "VISION NET SISTEMAS LTDA", 388000.0)
    achado = (r[0]["ni"], r[0]["nome"], r[0]["valor"]) if r else None
    print("Veranópolis/RS 98671597000109/2026/360 item 1:", achado)
    print("CONFERE" if achado == esperado else f"NÃO CONFERE (esperado {esperado})")
    return achado == esperado


# =====================================================================================

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--sem-contatos", action="store_true")
    ap.add_argument("--conferir", action="store_true")
    ap.add_argument("--so-relatorio", action="store_true",
                    help="refaz Excel e painel da ultima rodada, sem consultar as APIs")
    ap.add_argument("--nuvem", action="store_true",
                    help="rodada completa no GitHub Actions: abre a base cifrada, roda e publica docs/ cifrado")
    ap.add_argument("--publicar", action="store_true",
                    help="gera docs/index.html cifrado e a base cifrada a partir da última rodada (sem consultar APIs)")
    args = ap.parse_args()
    if args.publicar:
        args.so_relatorio = True
    publicar = args.nuvem or args.publicar
    senha = senha_publicacao() if publicar else None

    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(message)s", datefmt="%H:%M:%S",
                        handlers=[logging.FileHandler(LOG_PATH, encoding="utf-8"),
                                  logging.StreamHandler(sys.stdout)])
    pncp = Http(PNCP_PAUSA)
    if args.conferir:
        sys.exit(0 if conferir(pncp) else 1)

    ap_so = args.so_relatorio
    if args.nuvem or (args.publicar and not DB_PATH.exists()):
        abre_estado(senha)  # no GitHub a base só existe cifrada
    inicio = datetime.now()
    hoje = date.today()
    corte = (hoje - timedelta(days=JANELA_DIAS)).isoformat()
    db = abre_db()
    finalizadas = db.execute("SELECT COUNT(*) FROM rodadas WHERE fim IS NOT NULL").fetchone()[0]
    if ap_so:
        # refaz Excel e painel com a última rodada concluída, sem consultar as APIs
        # a última rodada, mesmo que tenha caído depois de baixar os dados
        ult = db.execute("SELECT id, inicio, fim, resumo FROM rodadas ORDER BY id DESC LIMIT 1").fetchone()
        if not ult:
            sys.exit("Nenhuma rodada concluída ainda.")
        rodada, fim_original = ult["id"], ult["fim"] or datetime.now().isoformat(timespec="seconds")
        primeira = db.execute("SELECT COUNT(*) FROM rodadas WHERE fim IS NOT NULL AND id<?", (rodada,)).fetchone()[0] == 0
        anterior = json.loads(ult["resumo"] or "{}")
        corte = anterior.get("corte", corte)
        log.info("Refazendo relatórios da rodada %d", rodada)
    else:
        primeira = finalizadas == 0
        rodada = db.execute("INSERT INTO rodadas (inicio) VALUES (?)", (inicio.isoformat(timespec="seconds"),)).lastrowid
        db.commit()
        log.info("Rodada %d (%s)%s", rodada, hoje, " — primeira rodada" if primeira else "")
        if not conferir(pncp):
            log.warning("Conferência de Veranópolis não bateu — verifique a API antes de confiar no relatório.")
        atualiza_vencedores(db, pncp, rodada, corte)
        atualiza_editais(db, pncp, rodada)

    linhas = vitorias(db, corte)
    marca_novidades(db, linhas, rodada)
    ranking = monta_ranking(linhas)

    brasil = Http(BRASILAPI_PAUSA, tentativas_http=6)
    st_emails = None
    if args.sem_contatos or ap_so:
        empresas = {row["cnpj"]: json.loads(row["dados"])
                    for row in db.execute("SELECT cnpj, dados FROM empresas WHERE dados IS NOT NULL")}
    else:
        empresas = contatos(db, brasil, [e["cnpj"] for e in ranking])
        st_emails = busca_emails(db, [e["cnpj"] for e in ranking])
    junta_emails(db, empresas)

    agora = datetime.now().strftime("%Y-%m-%dT%H:%M")
    editais = [dict(x) for x in db.execute(
        "SELECT * FROM editais WHERE ultima_rodada=? AND (encerramento>=? OR encerramento='') "
        "ORDER BY encerramento='', encerramento", (rodada, agora)) if classifica_objeto(x["objeto"])[0]]
    # o mesmo órgão às vezes publica o edital duas vezes: mesmo prazo e mesmo valor = um só
    vistos, unicos = set(), []
    for x in editais:
        chave = (x["orgao_cnpj"], (x["encerramento"] or "")[:16], round(x["valor_estimado"] or 0))
        if chave in vistos:
            continue
        vistos.add(chave)
        if (x["valor_estimado"] or 0) <= 1:  # valor simbólico (R$ 0 ou R$ 1) = não informado
            x["valor_estimado"] = None
        unicos.append(x)
    editais = unicos

    if ap_so:
        resumo = {k: v for k, v in anterior.items() if k not in ("Falhas (amostra)", "Arquivo", "Painel")}
        dia_rodada = (ult["inicio"] or hoje.isoformat())[:10]
        resumo.setdefault("Rodada", rodada)
        resumo.setdefault("Data", dia_rodada)
        resumo.setdefault("hoje", dia_rodada)
        resumo["corte"] = corte
        resumo["Integradoras no ranking (com licitação)"] = sum(1 for e in ranking if e["vitorias"])
        resumo["Vitórias (contratação × vencedor) na janela"] = len(linhas)
        resumo["Editais abertos relevantes"] = len(editais)
        resumo.setdefault("Páginas de busca perdidas (dados incompletos)", "nenhuma")
        resumo.setdefault("Termos", ", ".join(TERMOS))
        chamadas = anterior.get("Chamadas PNCP", 0)
        n_falhas = anterior.get("Falhas PNCP (após novas tentativas)", 0)
        dia = resumo["hoje"]
    else:
        resumo = {
            "Rodada": rodada, "Data": hoje.isoformat(), "hoje": hoje.isoformat(), "corte": corte,
            "Integradoras no ranking (com licitação)": sum(1 for e in ranking if e["vitorias"]),
            "Vitórias (contratação × vencedor) na janela": len(linhas),
            "Editais abertos relevantes": len(editais),
            "Chamadas PNCP": pncp.chamadas, "Chamadas BrasilAPI": brasil.chamadas,
            "Falhas PNCP (após novas tentativas)": len(pncp.falhas),
            "Falhas BrasilAPI": len(brasil.falhas),
            "Consultas de e-mail": (st_emails or {}).get("consultas", 0),
            "E-mails pendentes (próxima rodada)": (st_emails or {}).get("pendentes", 0),
            "Páginas de busca perdidas (dados incompletos)": ", ".join(PAGINAS_PERDIDAS) or "nenhuma",
            "Termos": ", ".join(TERMOS),
            "Duração": str(datetime.now() - inicio).split(".")[0],
        }
        chamadas, n_falhas = pncp.chamadas, len(pncp.falhas)
        dia = hoje.isoformat()

    nome = PASTA_RELATORIOS / f"Integradoras_PNCP_{dia}.xlsx"
    painel = PASTA_RELATORIOS / f"Painel_Integradoras_{dia}.html"
    gera_excel(nome, ranking, linhas, empresas, editais, rodada, primeira, resumo)
    gera_painel(painel, linhas, empresas, editais, rodada, primeira, resumo, chamadas, n_falhas)
    # cópia fixa com o painel mais recente, para deixar nos favoritos do navegador
    (PASTA / "Painel_Integradoras.html").write_text(painel.read_text(encoding="utf-8"), encoding="utf-8")
    resumo["Arquivo"] = str(nome)
    resumo["Painel"] = str(painel)
    if ap_so:
        fim = fim_original
    else:
        fim = datetime.now().isoformat(timespec="seconds")
        resumo["Falhas (amostra)"] = (pncp.falhas + brasil.falhas)[:20]
    db.execute("UPDATE rodadas SET fim=?, resumo=? WHERE id=?",
               (fim, json.dumps(resumo, ensure_ascii=False, default=str), rodada))
    db.commit()
    if publicar:
        PASTA_DOCS.mkdir(parents=True, exist_ok=True)
        gera_painel(PASTA_DOCS / "index.html", linhas, empresas, editais, rodada, primeira, resumo, chamadas,
                    n_falhas, senha=senha, xlsx=nome)
        (PASTA_DOCS / ".nojekyll").write_text("", encoding="utf-8")
        db.close()
        fecha_estado(senha)
        log.info("Publicação cifrada pronta em docs/index.html e estado/pncp.db.enc")
    log.info("Pronto: %s | %s", nome, painel)
    log.info(json.dumps({k: v for k, v in resumo.items() if k != "Falhas (amostra)"}, ensure_ascii=False,
                        default=str))


if __name__ == "__main__":
    main()
