"""Indicadores por instituição a partir dos relatórios 10, 14 e 5 do IF.data (BCB).

O que sai daqui, por CNPJ raiz das instituições do cadastro IF.data:
  - clientes com operações de crédito ativas (relatório 10) e crescimento em 12 meses;
  - % da carteira de crédito PJ concentrada em micro e pequenas empresas (relatório 14);
  - Índice de Basileia em % (relatório 5);
  - o NÍVEL do número: "Instituição" (a própria) ou "Conglomerado prudencial" (o grupo).

Por que o nível é obrigatório: com TipoInstituicao=1 o BCB publica um número só por
conglomerado prudencial — o membro de um grupo NÃO tem número próprio. Na data-base
202606, 640 dos 1.398 códigos do relatório 10 são conglomerados ("C0080099" etc.).
Uma DTVM de um grupo grande herda os clientes do grupo inteiro; quem lê a planilha
precisa saber que aquilo é o grupo, não a empresa.

Por que TipoInstituicao=1: com 3 (instituições individuais) os relatórios 10, 14 e 5
voltam vazios — conferido ao vivo pelos analistas e de novo neste módulo.

Módulo autocontido (biblioteca padrão apenas). Toda chamada de rede passa pelo
fetch_json(url, params) -> dict|list|None injetado por quem chama.

Princípio: na dúvida, vazio. Rótulo de coluna que mudou, linha de outro relatório,
CodInst duplicado com valores diferentes, percentual fora de 0–100, Basileia que não
bate com PR/RWA: o valor sai None/"" — nunca um número possivelmente trocado.
Nenhum dado pessoal circula aqui: o IF.data publica só agregados por instituição.
"""

import math
import re

URL_IFDATA_VALORES = (
    "https://olinda.bcb.gov.br/olinda/servico/IFDATA/versao/v1/odata/"
    "IfDataValores(AnoMes=@AnoMes,TipoInstituicao=@TipoInstituicao,Relatorio=@Relatorio)"
)
TIPO_INSTITUICAO = 1          # conglomerados prudenciais e instituições independentes

# ---------------------------------------------------------------------------------------
# Contrato da fonte — rótulos EXATOS de NomeColuna conferidos ao vivo em 30/11/2026
# (data-bases 202606 e 202506, TipoInstituicao=1). Os do relatório 5 têm quebra de linha
# literal ("\n") no meio do rótulo; a comparação normaliza espaços em branco (ver _norm),
# mas qualquer outra mudança de texto faz a métrica sair vazia e cair no diagnóstico.
# "conta" é o código Conta que acompanhava o rótulo — registrado para o integrador
# conferir, NÃO usado para casar (casar por código sem rótulo poderia trocar coluna).
#
# Unidades (medidas, não presumidas):
#   rel 10 — contagens inteiras (0 de 2.796 valores com casa decimal). Clientes = só os
#            "identificados" no SCR, acima do limite de individualização; a porção
#            agregada do doc 3040 não entra (DescricaoColuna do próprio BCB).
#   rel 14 — saldos em R$ (com centavos; maior total PJ em 202606: R$ 594,98 bi).
#            "Total da Carteira de Pessoa Jurídica" = Micro + Pequena + Média + Grande +
#            Indisponível + Total não Individualizado + Total Exterior: confere em 829 de
#            829 instituições com total > 0 (só os 5 portes fecham em 381).
#   rel 5  — Índice de Basileia em FRAÇÃO (0,1688 = 16,88%): bate com PR (e) / RWA (j)
#            em 1.325 de 1.325 códigos com os três valores. Aqui sai convertido para %.
# ---------------------------------------------------------------------------------------
COLUNAS_IFDATA = {
    "10": {
        "nome_relatorio": "Carteira de crédito ativa - quantidade de clientes e de operações",
        "colunas": {
            "clientes": {"rotulo": "Quantidade de clientes com operações ativas",
                         "conta": "113786", "unidade": "quantidade"},
            "operacoes": {"rotulo": "Quantidade de operações ativas",
                          "conta": "113787", "unidade": "quantidade"},
        },
    },
    "14": {
        "nome_relatorio": "Carteira de crédito ativa Pessoa Jurídica - por porte do tomador",
        "colunas": {
            "pj_micro": {"rotulo": "Micro", "conta": "23363", "unidade": "R$"},
            "pj_pequena": {"rotulo": "Pequena", "conta": "23364", "unidade": "R$"},
            "pj_total": {"rotulo": "Total da Carteira de Pessoa Jurídica",
                         "conta": "24453", "unidade": "R$"},
        },
    },
    "5": {
        "nome_relatorio": "Informações de Capital",
        "colunas": {
            "basileia": {"rotulo": "Índice de Basileia \n(n) = (e) / (j)",
                         "conta": "79664", "unidade": "fração"},
            "pr": {"rotulo": "Patrimônio de Referência para Comparação com o RWA \n(e)",
                   "conta": "79649", "unidade": "R$"},
            "rwa": {"rotulo": "Ativos Ponderados pelo Risco (RWA) \n(j) = (f) + (g) + (h) + (i)",
                    "conta": "79665", "unidade": "R$"},
        },
    },
}

NIVEL_INSTITUICAO = "Instituição"
NIVEL_CONGLOMERADO = "Conglomerado prudencial"

# Base mínima para calcular crescimento de clientes: abaixo de 100 clientes, +1 cliente
# já vira +1% e uma instituição que saiu de 3 para 40 aparece com +1.233%. Medido
# 202506 -> 202606: 110 dos 1.052 códigos com clientes nas duas datas têm base < 100, e
# 9 desses dariam YoY > 500% — ruído de base ínfima, não sinal comercial.
BASE_MINIMA_CLIENTES_YOY = 100
# Acima disto o número sai, mas marcado "verificar": crescimento > 500% em 12 meses em
# base >= 100 costuma ser reestruturação do grupo (carteira transferida para dentro do
# conglomerado), não crescimento orgânico. Medido: 8 códigos em 202606, de +522% a
# +11.505% (ex.: conglomerado Stone, 32.599 -> 202.936 clientes).
YOY_LIMITE_VERIFICAR_PCT = 500
# Tolerância do confere Basileia = PR / RWA (em fração). Medido: diferença máxima 0
# nos 1.325 códigos de 202606; 0,001 só absorve arredondamento de publicação.
TOLERANCIA_BASILEIA = 1e-3


def _norm(rotulo):
    """Colapsa espaços/quebras de linha: o BCB publica "Índice de Basileia \\n(n) = ...";
    se um dia trocar "\\n" por espaço, o rótulo continua o mesmo para nós."""
    return re.sub(r"\s+", " ", str(rotulo or "")).strip()


def cnpj8_de(valor):
    """CNPJ raiz como texto de 8 dígitos, ou "" se não houver dígito nenhum.

    Nunca devolve "00000000" a partir de vazio: esse é o CNPJ raiz REAL do Banco do Brasil.
    14 dígitos (CNPJ completo) -> 8 primeiros; até 8 dígitos -> zfill(8); outro tamanho
    é ambíguo -> ""."""
    if valor is None:
        return ""
    if isinstance(valor, float):
        if not math.isfinite(valor) or valor != int(valor):
            return ""
        valor = int(valor)
    digitos = re.sub(r"\D", "", str(valor))
    if not digitos:
        return ""
    if len(digitos) == 14:
        return digitos[:8]
    if len(digitos) <= 8:
        return digitos.zfill(8)
    return ""


def _cod_inst(valor):
    """CodInst do IF.data normalizado: numérico -> CNPJ raiz (8 dígitos); conglomerado
    ("C0080099") fica como veio. Vazio -> ""."""
    s = str(valor or "").strip()
    if not s:
        return ""
    if s.isdigit():
        return cnpj8_de(s)
    return s.upper()


def _numero(v):
    """Saldo do IF.data como float finito, ou None."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v) if math.isfinite(float(v)) else None
    try:
        f = float(str(v).replace(",", "."))
    except ValueError:
        return None
    return f if math.isfinite(f) else None


def _baixa_relatorio(anomes, relatorio, fetch_json, diag):
    """Baixa um relatório e devolve {cod: {chave_metrica: valor}} com só as colunas do
    contrato. Linhas de outra data-base/relatório/tipo são descartadas (não deveriam
    vir, mas se vierem seriam número de outra coisa). CodInst com o mesmo rótulo
    repetido e valores diferentes: a métrica fica None (não dá para saber qual vale)."""
    spec = COLUNAS_IFDATA[relatorio]
    por_rotulo = {_norm(c["rotulo"]): chave for chave, c in spec["colunas"].items()}
    info = {"ok": False, "linhas": 0, "linhas_descartadas": 0, "instituicoes": 0,
            "rotulos_ausentes": [], "conflitos": 0, "erro": ""}
    diag[relatorio] = info

    params = {"@AnoMes": str(anomes), "@TipoInstituicao": TIPO_INSTITUICAO,
              "@Relatorio": f"'{relatorio}'", "$format": "json", "$top": 200000}
    data = fetch_json(URL_IFDATA_VALORES, params)
    if isinstance(data, dict):
        data = data.get("value")
    if not isinstance(data, list):
        info["erro"] = "sem resposta (falha de rede ou resposta fora do formato OData)"
        return {}
    if not data:
        info["erro"] = "relatório vazio para esta data-base"
        return {}

    out, vistos, conflito = {}, set(), set()
    for r in data:
        if not isinstance(r, dict):
            info["linhas_descartadas"] += 1
            continue
        if (str(r.get("AnoMes") or "") != str(anomes)
                or str(r.get("NumeroRelatorio") or "") != relatorio
                or str(r.get("TipoInstituicao") or "") != str(TIPO_INSTITUICAO)):
            info["linhas_descartadas"] += 1
            continue
        info["linhas"] += 1
        chave = por_rotulo.get(_norm(r.get("NomeColuna")))
        cod = _cod_inst(r.get("CodInst"))
        if not cod:
            continue
        reg = out.setdefault(cod, {})
        if chave is None:
            continue
        vistos.add(chave)
        valor = _numero(r.get("Saldo"))
        if chave in reg and reg[chave] != valor:
            conflito.add((cod, chave))
        reg[chave] = valor
    for cod, chave in conflito:
        out[cod][chave] = None
    info["conflitos"] = len(conflito)
    info["rotulos_ausentes"] = sorted(spec["colunas"][k]["rotulo"]
                                      for k in spec["colunas"] if k not in vistos)
    info["instituicoes"] = len(out)
    info["ok"] = info["linhas"] > 0 and not info["rotulos_ausentes"]
    if info["linhas"] == 0:
        info["erro"] = "nenhuma linha da data-base/relatório pedidos"
    elif info["rotulos_ausentes"]:
        info["erro"] = ("rótulo(s) de NomeColuna não encontrado(s) — o BCB pode ter "
                        "renomeado a coluna; métrica sai vazia")
    return out


def _inteiro_nao_negativo(v):
    if v is None or v < 0 or v != int(v):
        return None
    return int(v)


def coleta_indicadores(anomes, fetch_json, diagnostico=None):
    """Baixa os relatórios 10, 14 e 5 (TipoInstituicao=1) de uma data-base AAAAMM.

    Retorna {CodInst: {"clientes": int|None, "operacoes": int|None,
                       "pj_micro_pequena_pct": float|None, "basileia_pct": float|None}}
    CodInst = CNPJ raiz de 8 dígitos (instituição independente) ou código "C00....."
    (conglomerado prudencial). Percentuais em 0–100 com 2 casas.

    Relatório que falhar deixa a métrica correspondente None em todos os códigos — o
    motivo vai para `diagnostico` (dict opcional, preenchido por relatório:
    ok, linhas, linhas_descartadas, instituicoes, rotulos_ausentes, conflitos, erro).
    Se os três falharem, devolve {}.
    """
    diag = diagnostico if isinstance(diagnostico, dict) else {}
    anomes = str(anomes).strip()
    if not re.fullmatch(r"\d{6}", anomes):
        diag["erro"] = f"data-base inválida: {anomes!r} (esperado AAAAMM)"
        return {}

    r10 = _baixa_relatorio(anomes, "10", fetch_json, diag)
    r14 = _baixa_relatorio(anomes, "14", fetch_json, diag)
    r5 = _baixa_relatorio(anomes, "5", fetch_json, diag)

    out = {}
    descartes = {"pj_fora_0_100": 0, "basileia_nao_confere": 0}
    for cod in set(r10) | set(r14) | set(r5):
        a, b, c = r10.get(cod, {}), r14.get(cod, {}), r5.get(cod, {})

        # Relatório 14: (Micro + Pequena) / Total PJ. Total zero ou ausente -> None
        # (272 códigos de 202606 têm total PJ = 0: não operam crédito PJ).
        pj_pct = None
        total = b.get("pj_total")
        if total is not None and total > 0:
            mp = (b.get("pj_micro") or 0) + (b.get("pj_pequena") or 0)
            pct = mp / total * 100
            if -1e-6 <= pct <= 100 + 1e-6:
                pj_pct = round(min(max(pct, 0.0), 100.0), 2)
            else:
                descartes["pj_fora_0_100"] += 1

        # Relatório 5: Basileia (fração -> %). Confere com PR/RWA quando os dois existem;
        # se não bater, sai vazio. Basileia negativa é real (PR negativo: 24 códigos em
        # 202606) e é mantida — é justamente o sinal de instituição em dificuldade.
        basileia = c.get("basileia")
        pr, rwa = c.get("pr"), c.get("rwa")
        if basileia is not None and pr is not None and rwa:
            if abs(pr / rwa - basileia) > TOLERANCIA_BASILEIA:
                basileia = None
                descartes["basileia_nao_confere"] += 1
        basileia_pct = round(basileia * 100, 2) if basileia is not None else None

        out[cod] = {
            "clientes": _inteiro_nao_negativo(a.get("clientes")),
            "operacoes": _inteiro_nao_negativo(a.get("operacoes")),
            "pj_micro_pequena_pct": pj_pct,
            "basileia_pct": basileia_pct,
        }
    diag["descartes"] = descartes
    diag["anomes"] = anomes
    return out


def _vazio(v):
    return "" if v is None else v


def _yoy_clientes(atual, anterior):
    """(pct, verificar). pct = "" quando não há base comparável ou base < 100."""
    if not isinstance(atual, int) or not isinstance(anterior, int):
        return "", False
    if anterior < BASE_MINIMA_CLIENTES_YOY:
        return "", False
    pct = round((atual / anterior - 1) * 100, 1)
    return pct, pct > YOY_LIMITE_VERIFICAR_PCT


def indicadores_por_instituicao(atual, ano_anterior, ifdata_rows):
    """Atribui os indicadores a cada CNPJ raiz.

    atual / ano_anterior: retornos de coleta_indicadores (mesma estrutura; ano_anterior
      pode ser {} — aí o YoY sai "").
    ifdata_rows: registros do IfDataCadastro (precisa de CodInst, Td,
      CodConglomeradoPrudencial). Registros de conglomerado (Td="C", inclusive os
      reconstruídos pelo gerador) são ignorados; só os individuais com CodInst numérico.

    Casamento: 1) CodInst numérico do relatório = CNPJ raiz (instituição independente);
    2) senão, CodConglomeradoPrudencial do registro individual (o número é do GRUPO).
    O YoY usa SEMPRE o mesmo código nas duas datas-base; se a instituição mudou de
    nível (entrou/saiu de conglomerado), não há base comparável e o YoY sai "".
    Medido (autorizadas de 30/11, data-base 202606): casam 1.605 das 1.738 com CNPJ raiz
    (733 pelo próprio CNPJ, 872 pelo conglomerado; 0 casos em que o CNPJ aparece direto
    E o conglomerado dele também tem linha). Das 133 sem casamento, 112 não estão no
    cadastro IF.data (100 são administradoras de consórcio) e 21 são grupos/instituições
    novas ainda sem linha nos relatórios.

    Retorna {cnpj8: {"clientes": int|"", "clientes_yoy_pct": float|"",
                     "verificar": bool, "pj_micro_pequena_pct": float|"",
                     "basileia_pct": float|"", "nivel": "Instituição"|"Conglomerado prudencial",
                     "cod_ifdata": str, "membros_conglomerado": int|""}}
    Só entra quem casou com um código presente em `atual`. Valor ausente = "".
    "membros_conglomerado" = quantos registros individuais do cadastro apontam para o
    código ("" no nível Instituição). Existe porque 487 das 872 autorizadas casadas por
    conglomerado (30/11) estão em grupo de UM membro: ali o número do grupo é, na
    prática, o da própria instituição — e quem lê consegue distinguir isso de um membro
    de grupo grande (ex.: a SCD Redecard recebe os 47,3 mi de clientes do Itaú).
    """
    atual = atual or {}
    ano_anterior = ano_anterior or {}
    membros = {}
    cong_de = {}
    for r in ifdata_rows or []:
        if not isinstance(r, dict) or r.get("Td") == "C":
            continue
        bruto = str(r.get("CodInst") or "").strip()
        if not bruto.isdigit():
            continue
        cnpj8 = cnpj8_de(bruto)
        if not cnpj8:
            continue
        cong = _cod_inst(r.get("CodConglomeradoPrudencial"))
        cong_de[cnpj8] = cong if cong and not cong.isdigit() else ""
        # um CodConglomeradoPrudencial numérico não é código de conglomerado — tratá-lo
        # como tal faria a instituição herdar o número de OUTRA instituição.
        if cong_de[cnpj8]:
            membros.setdefault(cong_de[cnpj8], set()).add(cnpj8)

    # Instituições independentes publicadas no relatório mas ausentes do cadastro
    # também casam pelo próprio CNPJ (o código numérico do IF.data É o CNPJ raiz).
    universo = set(cong_de) | {c for c in atual if c.isdigit()}

    out = {}
    for cnpj8 in universo:
        if cnpj8 in atual:
            cod, nivel = cnpj8, NIVEL_INSTITUICAO
        elif cong_de.get(cnpj8) and cong_de[cnpj8] in atual:
            cod, nivel = cong_de[cnpj8], NIVEL_CONGLOMERADO
        else:
            continue
        ind = atual[cod]
        ant = ano_anterior.get(cod) or {}
        yoy, verificar = _yoy_clientes(ind.get("clientes"), ant.get("clientes"))
        out[cnpj8] = {
            "clientes": _vazio(ind.get("clientes")),
            "clientes_yoy_pct": yoy,
            "verificar": verificar,
            "pj_micro_pequena_pct": _vazio(ind.get("pj_micro_pequena_pct")),
            "basileia_pct": _vazio(ind.get("basileia_pct")),
            "nivel": nivel,
            "cod_ifdata": cod,
            "membros_conglomerado": (len(membros.get(cod, ())) or "")
                                    if nivel == NIVEL_CONGLOMERADO else "",
        }
    return out
