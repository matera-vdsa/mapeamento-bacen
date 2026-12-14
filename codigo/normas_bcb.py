# -*- coding: utf-8 -*-
"""Normas novas do BCB — o que o regulador publicou desde o último e-mail.

Por que existe: o calendário regulatório (regulatorio.json) é curado à mão. Entre a revisão de
04/12/2026 e o e-mail de 14/12 o BCB publicou 20 normas — entre elas a Res. BCB 614
(metodologia do LCRS), a 616 (remessa do RWA) e a 617 (muda o prazo do boleto de cobrança
dinâmico). O e-mail passa a listar as normas novas que tocam os produtos Matera: pauta para o
time e lembrete para revisar o calendário.

Fonte: a busca de normas do site do BCB (a mesma da página "Busca de normas"), JSON:
  https://www.bcb.gov.br/api/search/app/normativos/buscanormativos
    ?querytext=ContentType:normativo AND contentSource:normativos
    &rowlimit=200&startrow=N&sortlist=Data1OWSDATE:descending
Campos usados: title, data (UTC), RefinableString01 ("dd/mm/aaaa hh:mm", horário de
Brasília), TipodoNormativoOWSCHCS, NumeroOWSNMBR, AssuntoNormativoOWSMTXT (ementa, às vezes
com HTML), RevogadoOWSBOOL, CanceladoOWSBOOL. Norma pelo título: querytext com
title:"Resolução CMN Nº 4.995".
Link público (abre a norma inteira): https://www.bcb.gov.br/estabilidadefinanceira/
exibenormativo?tipo=<tipo>&numero=<número>

Fora do e-mail de propósito: Comunicados (187 de 225 publicações em 30 dias — pedidos de
autorização e avisos operacionais, que o radar já acompanha pelo cadastro), atos e portarias,
e as normas internas do próprio BCB (políticas, regimento). Ficam na aba quando aparecem.

O produto Matera de cada norma é palavra-chave na ementa — heurística, não leitura da norma.
"""
import datetime as dt
import html
import re
import unicodedata
from urllib.parse import quote

BUSCA = "https://www.bcb.gov.br/api/search/app/normativos/buscanormativos"
QUERY_BASE = "ContentType:normativo AND contentSource:normativos"
LINK = "https://www.bcb.gov.br/estabilidadefinanceira/exibenormativo?tipo={tipo}&numero={numero}"
DIAS_JANELA = 35             # normas publicadas até 35 dias atrás são candidatas
POR_PAGINA = 200
MAX_PAGINAS = 5
MAX_CONSULTAS_ALTERADA = 12  # ementas "Altera a Resolução X" sem assunto: busca a ementa da X
MAX_NO_EMAIL = 8

TIPOS = ("Resolução CMN", "Resolução BCB", "Resolução Conjunta", "Instrução Normativa BCB",
         "Circular", "Carta Circular")
ABREV = {"Resolução CMN": "Res. CMN", "Resolução BCB": "Res. BCB",
         "Resolução Conjunta": "Res. Conjunta", "Instrução Normativa BCB": "IN BCB",
         "Circular": "Circular", "Carta Circular": "Carta Circular"}
CAMPOS = ("title", "data", "TipodoNormativoOWSCHCS", "NumeroOWSNMBR", "AssuntoNormativoOWSMTXT")

COLUNAS = ("Publicada em", "Norma", "Novo desde o último e-mail", "No e-mail desta semana",
           "Ementa", "Produto Matera provável", "Base da classificação", "Link")
COL_EMAIL = "No e-mail desta semana"

# palavra-chave na ementa (sem acento, minúsculas) -> produto Matera
PRODUTOS = (
    ("Pagamentos", r"\bpix\b|pagamento|arranjo|\bspb\b|\bspi\b|boleto|debito (automatico|em conta)"
                   r"|transferencia|cobranca|varejo|cartao|credenciad|open finance"),
    ("Crédito", r"credito|emprestimo|financiamento|consignad|direitos creditorios|originacao"
                r"|recebiveis|cedula"),
    ("RegTech", r"leiaute|remessa de (informac|documentos|dados)|prestacao de informac"
                r"|envio de informac|documento (de codigo )?\d{4}|demonstrativo|demonstracoes"
                r"|cosif|contab"
                r"|patrimonio de referencia|\brwa\b|ativos ponderados|\bcapital\b|basileia"
                r"|liquidez|\blcrs?\b|\bnsfr\b|limites operacionais|cadoc|\bscr\b"),
    ("Riscos", r"gerenciamento de riscos?|gestao de riscos|risco (de credito|operacional|de mercado"
               r"|social|ambiental|climatico)|lavagem|terrorismo|ciberneti|controles internos"),
    ("Core", r"contas? de deposito|abertura,? (a )?manutencao|cooperativ|banking as a service"
             r"|\bbaas\b|correspondente"),
)
# políticas, regimento e estrutura do PRÓPRIO BCB não mudam nada para o mercado
INTERNA = re.compile(r"(politica|regimento|codigo de conduta|estrutura organizacional)[^.]{0,140}"
                     r"do banco central do brasil|servidores do banco central|\b[a-z]{2,6}-bcb\b")
# "Altera a Resolução CMN nº 4.995", "Altera as Resoluções BCB ns. 352 ... e 15" (a 1ª citada)
ALTERA = re.compile(r"^altera\w* (?:a |o |as |os )?(?:o anexo a |o regulamento anexo a )?"
                    r"(resoluc(?:ao|oes)(?: (?:cmn|bcb|conjunta))?|instruc(?:ao|oes) normativas?"
                    r"(?: bcb)?|cartas? circular(?:es)?|circular(?:es)?)\s+n[o°]?s?\.?\s*([\d.]+)")


def _sem_acento(s):
    s = unicodedata.normalize("NFKD", str(s or ""))
    return "".join(c for c in s if not unicodedata.combining(c)).lower()


def _titulo_norm(s):
    """'Resolução CMN N° 4.995' e 'Resolução CMN Nº 4.995' comparam iguais (o BCB usa °)."""
    return re.sub(r"\s+", " ", _sem_acento(s).replace("°", "o")).strip()


def _tipo_do_titulo(sigla):
    if sigla.startswith("resoluc"):
        for fim, tipo in (("cmn", "Resolução CMN"), ("bcb", "Resolução BCB"),
                          ("conjunta", "Resolução Conjunta")):
            if sigla.endswith(fim):
                return tipo
        return "Resolução"
    if sigla.startswith("instruc"):
        return "Instrução Normativa BCB"
    return "Carta Circular" if sigla.startswith("carta") else "Circular"


def limpa_ementa(s):
    s = html.unescape(re.sub(r"<[^>]+>", " ", str(s or "")))
    return re.sub(r"\s+", " ", s).strip()


def numero_formatado(numero, tipo):
    """5354 -> '5.354' (o BCB escreve com ponto a partir de mil); 793 -> '793'."""
    return f"{numero:,}".replace(",", ".")


def link(tipo, numero):
    return LINK.format(tipo=quote(tipo), numero=numero)


def chave(tipo, numero):
    return f"{tipo}|{numero}"


def classifica(ementa):
    """-> (produtos, interna). Produtos na ordem de PRODUTOS."""
    e = _sem_acento(ementa)
    if INTERNA.search(e):
        return [], True
    return [p for p, rx in PRODUTOS if re.search(rx, e)], False


def _publicada(row):
    """Data de publicação no horário de Brasília (o campo 'data' vem em UTC)."""
    # o BCB escreve "9/12/2026 17:01" (dia e mês sem zero à esquerda)
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(row.get("RefinableString01") or ""))
    if m:
        return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    try:
        utc = dt.datetime.strptime(str(row.get("data"))[:19], "%Y-%m-%dT%H:%M:%S")
        return (utc - dt.timedelta(hours=3)).date()
    except ValueError:
        return None


def _numero(row):
    try:
        return int(float(str(row.get("NumeroOWSNMBR") or "").strip()))
    except ValueError:
        m = re.search(r"([\d.]+)\s*$", str(row.get("title") or ""))
        return int(m.group(1).replace(".", "")) if m else None


def busca(fetch, hoje, dias=DIAS_JANELA):
    """Normas publicadas nos últimos `dias`, do tipo que interessa, sem revogada/cancelada.
    -> (linhas, problema). `fetch(url, params)` devolve o JSON ou None (fetch_json do gerador).
    Nunca levanta: problema vira texto para o resumo e o Leia-me."""
    limite = hoje - dt.timedelta(days=dias)
    brutas, inicio = [], 0
    for _pagina in range(MAX_PAGINAS):
        j = fetch(BUSCA, {"querytext": QUERY_BASE, "rowlimit": POR_PAGINA, "startrow": inicio,
                          "sortlist": "Data1OWSDATE:descending"})
        lote = (j or {}).get("Rows") if isinstance(j, dict) else None
        if lote is None:
            return [], "a busca de normas do BCB não respondeu"
        if lote and any(c not in lote[0] for c in CAMPOS):
            return [], ("a busca de normas do BCB mudou de formato (faltam campos: "
                        + ", ".join(c for c in CAMPOS if c not in lote[0]) + ")")
        brutas += lote
        mais_velha = _publicada(lote[-1]) if lote else None
        if len(lote) < POR_PAGINA or (mais_velha and mais_velha < limite):
            break
        inicio += POR_PAGINA
    linhas, vistas = [], set()
    for r in brutas:
        tipo = str(r.get("TipodoNormativoOWSCHCS") or "").strip()
        publicada, numero = _publicada(r), _numero(r)
        if (tipo not in TIPOS or not publicada or publicada < limite or numero is None
                or str(r.get("RevogadoOWSBOOL")) == "1" or str(r.get("CanceladoOWSBOOL")) == "1"):
            continue
        if chave(tipo, numero) in vistas:
            continue
        vistas.add(chave(tipo, numero))
        ementa = limpa_ementa(r.get("AssuntoNormativoOWSMTXT"))
        produtos, interna = classifica(ementa)
        linhas.append({"_tipo": tipo, "_numero": numero, "_publicada": publicada,
                       "_interna": interna, "_produtos": produtos, "_base": "ementa",
                       "ementa": ementa})
    completa_pela_alterada(fetch, linhas)
    linhas.sort(key=lambda l: (l["_publicada"], l["_tipo"], l["_numero"]), reverse=True)
    return [_linha_da_aba(l) for l in linhas], ""


def completa_pela_alterada(fetch, linhas):
    """Ementa só "Altera a Resolução CMN nº 4.995, de ..." não diz o assunto: busca a ementa
    da norma alterada e classifica por ela (marcado na coluna Base da classificação)."""
    consultas = 0
    for l in linhas:
        if l["_produtos"] or l["_interna"] or consultas >= MAX_CONSULTAS_ALTERADA:
            continue
        m = ALTERA.search(_sem_acento(l["ementa"]))
        if not m:
            continue
        tipo_alvo = _tipo_do_titulo(m.group(1))
        numero_alvo = m.group(2).strip(".")
        titulos = ([f"{tipo_alvo} N° {numero_alvo}"] if tipo_alvo != "Resolução" else
                   [f"Resolução CMN N° {numero_alvo}", f"Resolução N° {numero_alvo}"])
        for titulo in titulos:
            consultas += 1
            j = fetch(BUSCA, {"querytext": f'{QUERY_BASE} AND title:"{titulo}"', "rowlimit": 3,
                              "startrow": 0})
            achadas = (j.get("Rows") or []) if isinstance(j, dict) else []
            alvo = next((r for r in achadas
                         if _titulo_norm(r.get("title")) == _titulo_norm(titulo)), None)
            if alvo:
                ementa_alvo = limpa_ementa(alvo.get("AssuntoNormativoOWSMTXT"))
                produtos, interna = classifica(ementa_alvo)
                l["_produtos"], l["_interna"] = produtos, interna
                l["_base"] = f"ementa da norma alterada ({titulo}): {ementa_alvo[:160]}"
                break


def _linha_da_aba(l):
    tipo, numero = l["_tipo"], l["_numero"]
    return {
        "Publicada em": l["_publicada"].strftime("%d/%m/%Y"),
        "Norma": f"{tipo} nº {numero_formatado(numero, tipo)}",
        "Ementa": l["ementa"],
        "Produto Matera provável": ("— (norma interna do BCB)" if l["_interna"]
                                    else ", ".join(l["_produtos"]) or "—"),
        "Base da classificação": l["_base"],
        "Link": link(tipo, numero),
        "_chave": chave(tipo, numero),
        "_curta": f"{ABREV.get(tipo, tipo)} {numero_formatado(numero, tipo)}",
        "_publicada": l["_publicada"],
        "_relevante": bool(l["_produtos"]) and not l["_interna"],
    }


def marca_email(normas, col_novo):
    """Coluna 'No e-mail desta semana': as novas desde o último e-mail com produto Matera
    provável, da mais recente para a mais antiga, até MAX_NO_EMAIL."""
    escolhidas = 0
    for n in normas:
        if n.get(col_novo) != "sim":
            motivo = "não — já esteve em e-mail"
        elif n["Produto Matera provável"].startswith("— (norma interna"):
            motivo = "não — norma interna do BCB"
        elif not n["_relevante"]:
            motivo = "não — sem produto Matera na ementa"
        elif escolhidas >= MAX_NO_EMAIL:
            motivo = f"não — passou de {MAX_NO_EMAIL} no e-mail"
        else:
            motivo = "sim"
            escolhidas += 1
        n[COL_EMAIL] = motivo
    return normas


def para_aba(normas):
    """Linhas na ordem das COLUNAS (sem os campos internos)."""
    return [{c: n.get(c, "") for c in COLUNAS} for n in normas]
