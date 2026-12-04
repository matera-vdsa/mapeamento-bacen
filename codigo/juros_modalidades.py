# -*- coding: utf-8 -*-
"""
Modalidades de crédito que cada instituição opera — pelas taxas de juros do BCB
================================================================================
Fonte: Olinda/BCB, serviço taxaJuros v2 (dados abertos, "Taxas de juros de operações de
crédito"). Cada instituição que concedeu crédito numa modalidade durante um período de 5
dias úteis aparece no ranking daquela modalidade. Se ela aparece, ela OPERA a linha.

Para que serve no radar: começar a operar uma linha de crédito (consignado privado, capital
de giro, desconto de duplicatas...) é o momento em que a instituição monta originação,
formalização e cobrança — gatilho do produto Crédito da Matera.

Módulo autocontido (biblioteca padrão apenas). Toda chamada de rede passa pelo
fetch_json(url, params) -> dict | list | None injetado por quem chama (o gerador já tem
retry, truststore e diagnóstico de falha). Este módulo sempre chama fetch_json(url, None)
com a query já montada na URL. Nenhum dado pessoal sai daqui: a fonte só traz instituições
financeiras (pessoa jurídica) e o módulo devolve CNPJ raiz + nome da modalidade.

Interface pública
-----------------
coleta_modalidades(hoje, fetch_json, semanas_ano_anterior=13) -> (atuais, novas, info)
    atuais : dict[str cnpj8, set[str rótulo]]  modalidades presentes nos 2 períodos semanais
                                               (disjuntos) mais recentes publicados
    novas  : dict[str cnpj8, set[str rótulo]]  atuais ausentes em TODAS as semanas da janela
                                               que termina ~52 semanas antes (ver abaixo)
    info   : dict com períodos usados, contagens e diagnósticos (chaves no fim do arquivo)
    Falha da fonte ou dado suspeito -> ({}, {}, {"erro": "..."}). Nunca devolve meio resultado.

rotulo_modalidade(segmento, modalidade) -> str   "Cheque especial - Prefixado (PJ)"
motivo_destaque(rotulo) -> str                    por que a modalidade importa p/ Crédito; "" se não
cnpj8_de(valor) -> str                            CNPJ raiz com 8 dígitos ou ""
MODALIDADES_DESTAQUE : dict[str trecho sem acento, str motivo]

Por que a janela do ano anterior tem 13 semanas, e não 2
--------------------------------------------------------
O pedido original era comparar com 2 semanas de ~52 semanas antes. Medido em 30/11/2026
(atual = semanas de 09/11 e 30/10/2026; histórico de 115 semanas disjuntas, jul/2024 a
nov/2026). "Re-entrada" = par marcado novo que aparece em alguma semana MAIS ANTIGA que a
janela, ou seja, a instituição já operava a linha e só sumiu do ranking por um tempo:
  - 2 semanas  (03/11 e 10/11/2025): 94 pares; 30 de instituições sem NENHUMA linha naquelas
    2 semanas (lacuna de reporte, não entrada) e, dos 64 restantes, 36 re-entradas (56%).
  - 4 semanas: 51 pares, 20 re-entradas (39%).   8 semanas: 44 pares, 13 (30%).
  - 13 semanas (um trimestre terminando na âncora): 37 pares, 6 re-entradas (16%).
  - 17 semanas: 36, 5.   26 semanas: 35, 4.
  A partir de 13 o ganho é marginal, e 13 custa 16 chamadas (~15 s). Por isso o padrão é 13;
  semanas_ano_anterior=2 reproduz exatamente a regra original.
  A janela termina na âncora (não é centrada nela): assim "nova" significa "começou nas
  últimas ~52 semanas depois de ao menos ~3 meses sem operar a linha". Centrada em 8 semanas
  dava 34 pares com 11 re-entradas (32%).
"""

import datetime as dt
import re
import unicodedata
from urllib.parse import quote

BASE = "https://olinda.bcb.gov.br/olinda/servico/taxaJuros/versao/v2/odata"

SEMANAS_ANO_ANTERIOR = 13

# $top por período. Medido: 714 a 844 linhas por semana em 115 semanas (jul/2024 a nov/2026),
# em 22 modalidades. 10.000 dá folga de 12x; se vier exatamente o teto, a resposta pode estar
# truncada e o módulo recusa (melhor vazio que lista cortada).
TOP_PERIODO = 10000

# Semanas não podem diferir demais em volume. Medido em 115 semanas: a menor (714) tem 85% da
# maior (844); a janela móvel de 03/11/2025 (fora da cadeia padrão) teve 644 = 80%.
# Abaixo de 70% é sinal de publicação parcial — recusa.
RAZAO_MINIMA_VOLUME = 0.70

# Um período com menos linhas que isto não é o ranking completo (o real tem 22 modalidades
# com dezenas de instituições cada; mínimo medido 644).
MINIMO_LINHAS_PERIODO = 300

# A janela antiga termina na âncora = início do período mais recente - 364 dias (mesmo dia
# da semana). Se a semana publicada mais próxima estiver a mais de 7 dias da âncora, há
# buraco na série — recusa.
TOLERANCIA_ANO_ANTERIOR_DIAS = 7

# Se o período mais recente publicado terminar há mais que isto, a fonte parou de atualizar.
# O dado continua correto para a data dele, então não recusa: só avisa em info["avisos"].
# Medido em 30/11/2026: o último período publicado é 09/11 a 13/11 (17 dias de defasagem).
DEFASAGEM_MAXIMA_DIAS = 45


# ------------------------------------------------------------------ destaques p/ Crédito
# Chave = trecho do nome da modalidade, sem acento e em minúsculas (casamento por trecho,
# para tolerar pequena mudança de redação do BCB). Regra de marketing, não dado do BCB.
# Todas as 10 chaves casam com modalidades publicadas (medido em 30/11/2026); se o BCB mudar
# a redação, a chave órfã aparece em info["avisos"].
MODALIDADES_DESTAQUE = {
    "consignado privado": "Consignado privado: linha que exige convênio com empregador, "
                          "averbação e cobrança em folha — originação e formalização do zero.",
    "consignado inss": "Consignado INSS: originação com averbação e regras de margem; "
                       "operação de alto volume e alta regulação.",
    "consignado publico": "Consignado público: convênios com órgãos e averbação por ente; "
                          "esteira de formalização própria.",
    "pessoal nao consignado": "Crédito pessoal não consignado: decisão de crédito e cobrança "
                              "inteiramente na instituição (sem garantia de folha).",
    "capital de giro": "Capital de giro: crédito PJ com análise de empresa, garantias e "
                       "contratos mais longos.",
    "desconto de duplicatas": "Desconto de duplicatas: operação com recebíveis, que exige "
                              "registro, checagem de lastro e cobrança do sacado.",
    "antecipacao de faturas de cartao": "Antecipação de recebíveis de cartão: operação com "
                                        "registradora de recebíveis e gestão de trava.",
    "conta garantida": "Conta garantida: limite rotativo PJ com garantia — gestão de limite "
                       "e cobrança contínua.",
    "vendor": "Vendor: financiamento de vendas com risco compartilhado entre fornecedor e "
              "comprador.",
    "aquisicao de veiculos": "Financiamento de veículos: originação no ponto de venda, "
                             "gravame e cobrança de carteira longa.",
}


def _sem_acento(texto):
    texto = unicodedata.normalize("NFKD", str(texto or ""))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto).strip().lower()


def motivo_destaque(rotulo):
    """Motivo pelo qual a modalidade importa para Crédito; "" se não for destaque."""
    chave = _sem_acento(rotulo)
    for trecho, motivo in MODALIDADES_DESTAQUE.items():
        if trecho in chave:
            return motivo
    return ""


# ------------------------------------------------------------------ identidade da modalidade
# A fonte NÃO traz código: codigoSegmento e codigoModalidade vêm null em 100% das linhas
# (medido em 10/11/2025, 11/05/2026 e 09/11/2026). A identidade é o par (Segmento,
# Modalidade) em texto. "Cheque especial - Prefixado" e "Desconto de cheques - Prefixado"
# existem tanto para PF quanto para PJ, por isso o segmento entra no rótulo.
_SEGMENTO_CURTO = {"pessoa fisica": "PF", "pessoa juridica": "PJ"}


def _segmento_curto(segmento):
    s = _sem_acento(segmento)
    return _SEGMENTO_CURTO.get(s, str(segmento or "").strip())


def rotulo_modalidade(segmento, modalidade):
    """Nome legível e único: o texto do BCB + (PF/PJ). Ex.: 'Cheque especial - Prefixado (PJ)'."""
    nome = re.sub(r"\s+", " ", str(modalidade or "")).strip()
    seg = _segmento_curto(segmento)
    return f"{nome} ({seg})" if seg else nome


def _chave_modalidade(segmento, modalidade):
    # Comparação entre anos é feita sem acento e sem caixa: o Segmento vem "PESSOA JURÍDICA"
    # no ranking e "Pessoa Jurídica" em ParametrosConsulta — uma troca de caixa no BCB não
    # pode virar "modalidade nova" para todo mundo.
    return (_segmento_curto(segmento).lower(), _sem_acento(modalidade))


# ------------------------------------------------------------------ CNPJ raiz
def cnpj8_de(valor):
    """CNPJ raiz com 8 dígitos, como texto. Vazio continua vazio — "00000000" é o CNPJ raiz
    REAL do Banco do Brasil (aparece em 22 modalidades) e não pode nascer de um campo vazio.
    Na fonte, 100% dos cnpj8 vêm com 8 dígitos (medido em 2.279 linhas de 3 períodos)."""
    digitos = re.sub(r"\D", "", str(valor)) if valor is not None else ""
    if not digitos:
        return ""
    if len(digitos) == 14:
        return digitos[:8]
    if len(digitos) <= 8:
        return digitos.zfill(8)      # zero à esquerda perdido em algum ponto (ex.: 360305)
    return ""                        # 9 a 13 ou 15+ dígitos: ambíguo, não chuta


# ------------------------------------------------------------------ rede
def _url(recurso, params):
    # Monta a query com quote (espaço vira %20). requests/urlencode trocam espaço por '+',
    # e o $filter do Olinda com '+' não é garantido. Por isso o fetch_json recebe params=None.
    return f"{BASE}/{recurso}?" + "&".join(f"{k}={quote(str(v), safe='')}"
                                          for k, v in params.items())


def _valores(resposta):
    if isinstance(resposta, dict) and isinstance(resposta.get("value"), list):
        return resposta["value"]
    return None


def _data(texto):
    try:
        return dt.date.fromisoformat(str(texto)[:10])
    except (TypeError, ValueError):
        return None


def _periodos_publicados(fetch_json, hoje):
    """Lista ordenada de (inicio, fim) dos períodos 'D' publicados, via ConsultaDatas.

    O ranking "diário" é uma janela MÓVEL de 5 dias úteis: começa um período novo a cada dia
    útil (ex.: 03/11, 04/11, 05/11, 06/11 e 09/11/2026). Uma chamada ao ConsultaDatas devolve
    todos os períodos publicados (3.906 linhas, 3.728 do tipo 'D' desde 2012), o que evita
    sondar data por data. Os do tipo 'M' (financiamento imobiliário, mensal) ficam de fora.
    """
    resp = fetch_json(_url("ConsultaDatas", {"$format": "json", "$top": 100000}), None)
    linhas = _valores(resp)
    if linhas is None:
        return None
    periodos = set()
    for r in linhas:
        if str(r.get("tipoModalidade") or "").upper() != "D":
            continue
        ini, fim = _data(r.get("inicioPeriodo")), _data(r.get("fimPeriodo"))
        if ini and fim and ini <= fim and ini <= hoje:
            periodos.add((ini, fim))
    return sorted(periodos)


def _cadeia_semanal(periodos, topo, n):
    """n períodos SEM sobreposição, do mais recente (início <= topo) para trás: cada um é o
    mais recente que termina antes do anterior começar.

    Como as janelas são móveis, os 2 períodos "mais recentes" da lista dividiriam 4 dos 5 dias
    úteis (09-13/11 e 06-12/11/2026) e não provariam nada sobre oscilação; com janelas
    disjuntas, são semanas independentes. Devolve None se houver buraco (> 7 dias) na série.
    """
    candidatos = [p for p in periodos if p[0] <= topo]
    if not candidatos:
        return None
    cadeia = [max(candidatos)]
    while len(cadeia) < n:
        anteriores = [p for p in periodos if p[1] < cadeia[-1][0]]
        if not anteriores:
            return None
        prox = max(anteriores)
        if (cadeia[-1][0] - prox[1]).days > 7:
            return None
        cadeia.append(prox)
    return cadeia


def _baixa_periodo(fetch_json, inicio):
    """(linhas, "") de um período, ou (None, motivo)."""
    iso = inicio.isoformat()
    params = {"$filter": f"InicioPeriodo eq '{iso}'", "$format": "json", "$top": TOP_PERIODO}
    linhas = _valores(fetch_json(_url("TaxasJurosDiariaPorInicioPeriodo", params), None))
    if linhas is None:
        return None, f"período {iso}: fonte não respondeu ou resposta não é OData"
    if len(linhas) >= TOP_PERIODO:
        return None, f"período {iso}: {len(linhas)} linhas = teto $top (resposta truncada)"
    if len(linhas) < MINIMO_LINHAS_PERIODO:
        return None, (f"período {iso}: só {len(linhas)} linhas (mínimo {MINIMO_LINHAS_PERIODO})"
                      " — publicação parcial?")
    # Se o $filter fosse ignorado, viria a série inteira misturada.
    fora = sum(1 for r in linhas if str(r.get("InicioPeriodo") or "")[:10] != iso)
    if fora:
        return None, f"período {iso}: {fora} linhas de outro período (filtro ignorado?)"
    return linhas, ""


def _pares(linhas, rotulos, nomes, descartes):
    """Conjunto (cnpj8, chave_modalidade). Preenche rótulo legível e nome da instituição."""
    pares = set()
    for r in linhas:
        c8 = cnpj8_de(r.get("cnpj8"))
        seg, mod = r.get("Segmento"), r.get("Modalidade")
        if not c8 or not str(mod or "").strip():
            descartes["sem_cnpj_ou_modalidade"] += 1
            continue
        chave = _chave_modalidade(seg, mod)
        rotulos.setdefault(chave, rotulo_modalidade(seg, mod))
        nome = str(r.get("InstituicaoFinanceira") or "").strip()
        if nome:
            nomes.setdefault(c8, nome)
        pares.add((c8, chave))
    return pares


# ------------------------------------------------------------------ função principal
def coleta_modalidades(hoje, fetch_json, semanas_ano_anterior=SEMANAS_ANO_ANTERIOR):
    """Modalidades atuais e novas (entrada nos últimos ~12 meses) por CNPJ raiz.

    ATUAL = aparece nas 2 semanas disjuntas mais recentes publicadas. Exigir as duas corta a
            instituição que fez uma operação avulsa numa semana só (50 dos 779 pares da semana
            de 09/11/2026 não estavam na semana anterior).
    NOVA  = é atual, NÃO aparece em nenhuma das `semanas_ano_anterior` semanas disjuntas
            que terminam ~52 semanas antes, E a instituição tem alguma linha nessa janela.
            Instituição sem nenhuma linha na janela antiga é lacuna de reporte ou CNPJ novo
            (incorporação, instituição recém-criada): não dá para afirmar "entrou" — ela vai
            para info["cnpj_sem_historico_ano_anterior"] e fica fora de `novas`. O mesmo vale
            para modalidade que a fonte não publicava na janela antiga
            (info["modalidades_sem_historico_ano_anterior"]).

    Custo: 1 chamada ao ConsultaDatas + 2 + semanas_ano_anterior períodos (16 no padrão).
    """
    if isinstance(hoje, dt.datetime):
        hoje = hoje.date()
    if not isinstance(hoje, dt.date):
        return {}, {}, {"erro": f"'hoje' inválido: {hoje!r}"}
    if not isinstance(semanas_ano_anterior, int) or not 1 <= semanas_ano_anterior <= 26:
        return {}, {}, {"erro": f"semanas_ano_anterior fora de 1..26: {semanas_ano_anterior!r}"}

    periodos = _periodos_publicados(fetch_json, hoje)
    if not periodos:
        return {}, {}, {"erro": "ConsultaDatas (taxaJuros) não respondeu ou veio sem períodos"}

    recente = _cadeia_semanal(periodos, hoje, 2)
    if not recente:
        return {}, {}, {"erro": "não há 2 períodos semanais consecutivos publicados recentes"}

    # Janela antiga: a semana da âncora e as anteriores a ela.
    ancora = recente[0][0] - dt.timedelta(days=364)
    antigo = _cadeia_semanal(periodos, ancora, semanas_ano_anterior)
    if not antigo or (ancora - antigo[0][0]).days > TOLERANCIA_ANO_ANTERIOR_DIAS:
        return {}, {}, {"erro": f"não há {semanas_ano_anterior} semanas publicadas em torno de "
                                f"{ancora} (1 ano antes de {recente[0][0]})"}

    usados = recente + antigo
    linhas = []
    for ini, _fim in usados:
        lin, motivo = _baixa_periodo(fetch_json, ini)
        if lin is None:
            return {}, {}, {"erro": motivo}
        linhas.append(lin)

    volumes = [len(x) for x in linhas]
    if min(volumes) / max(volumes) < RAZAO_MINIMA_VOLUME:
        return {}, {}, {"erro": f"volumes desiguais entre períodos {volumes} — publicação "
                                "parcial em algum deles"}

    rotulos, nomes = {}, {}
    descartes = {"sem_cnpj_ou_modalidade": 0}
    conjuntos = [_pares(x, rotulos, nomes, descartes) for x in linhas]
    # Medido: 0 linhas sem cnpj8/Modalidade em 115 semanas. Se a fonte renomear um campo,
    # tudo seria descartado e o módulo devolveria "ninguém opera nada" sem erro — recusa.
    if descartes["sem_cnpj_ou_modalidade"] > 0.05 * sum(volumes):
        return {}, {}, {"erro": f"{descartes['sem_cnpj_ou_modalidade']} de {sum(volumes)} linhas "
                                "sem cnpj8 ou Modalidade — a fonte mudou de formato?"}
    p_r1, p_r2 = conjuntos[0], conjuntos[1]
    pares_antigos = set().union(*conjuntos[2:])

    pares_atuais = p_r1 & p_r2
    cnpj_antigos = {c for c, _ in pares_antigos}
    # Modalidade que a fonte passou a publicar depois da janela antiga (ex.: "Arrendamento
    # mercantil de veículos (PF)" aparece só na semana de 30/10/2026 em 115 semanas medidas)
    # sairia "nova" para TODA instituição que a opera. Não é entrada — fica fora e é listada.
    mods_antigas = {m for _, m in pares_antigos}
    candidatos = pares_atuais - pares_antigos
    pares_novos = {x for x in candidatos if x[0] in cnpj_antigos and x[1] in mods_antigas}
    sem_historico = sorted({c for c, _ in candidatos if c not in cnpj_antigos})
    mods_sem_historico = sorted({rotulos[m] for _, m in candidatos if m not in mods_antigas})

    atuais, novas = {}, {}
    for c8, chave in pares_atuais:
        atuais.setdefault(c8, set()).add(rotulos[chave])
    for c8, chave in pares_novos:
        novas.setdefault(c8, set()).add(rotulos[chave])

    avisos = []
    defasagem = (hoje - recente[0][1]).days
    if defasagem > DEFASAGEM_MAXIMA_DIAS:
        avisos.append(f"período mais recente termina em {recente[0][1]} ({defasagem} dias "
                      "atrás) — fonte pode ter parado de atualizar")
    destaques_sem_par = [t for t in MODALIDADES_DESTAQUE
                         if not any(t in _sem_acento(r) for r in rotulos.values())]
    if destaques_sem_par:
        avisos.append("trechos de MODALIDADES_DESTAQUE que não casam com nenhuma modalidade "
                      f"da fonte (BCB mudou a redação?): {destaques_sem_par}")

    def fmt(p):
        return {"inicio": p[0].isoformat(), "fim": p[1].isoformat()}

    info = {
        "fonte": f"{BASE}/TaxasJurosDiariaPorInicioPeriodo",
        "regra": (f"atual = presente nas 2 semanas mais recentes; nova = atual e ausente nas "
                  f"{semanas_ano_anterior} semanas que terminam em {antigo[0][1].isoformat()}"),
        "periodos_recentes": [fmt(p) for p in recente],
        "periodos_ano_anterior": [fmt(p) for p in antigo],
        "linhas_por_periodo": {p[0].isoformat(): n for p, n in zip(usados, volumes)},
        "modalidades_na_fonte": len(rotulos),
        "instituicoes_atuais": len(atuais),
        "pares_atuais": len(pares_atuais),
        "pares_novos": len(pares_novos),
        "instituicoes_com_novas": len(novas),
        # Comparação ingênua (semana mais recente x semana da âncora), só para medir o corte.
        "pares_novos_regra_1_periodo": len(p_r1 - conjuntos[2]),
        "pares_descartados_sem_historico": len(candidatos) - len(pares_novos),
        "cnpj_sem_historico_ano_anterior": sem_historico,
        "modalidades_sem_historico_ano_anterior": mods_sem_historico,
        "nome_bcb": {c: nomes.get(c, "") for c in atuais},   # nome da IF como o BCB publica
        "descartes": descartes,
        "avisos": avisos,
    }
    return atuais, novas, info
