# -*- coding: utf-8 -*-
"""
Filiação a sistema cooperativo e Open Finance via sistema
=========================================================
O BCB NÃO publica a que central/sistema cada cooperativa singular é filiada. Este módulo
infere o sistema (Sicoob, Sicredi, Unicred, Cresol, Ailos, Credisis, Uniprime) por tokens
no nome, nome fantasia, sigla e nos domínios do site e do e-mail cadastrados no BCB, e
diz se o sistema tem alguma entidade própria (central, confederação, banco cooperativo)
no diretório do Open Finance.

Medido na planilha de 30/11/2026 (706 singulares): 293 Sicoob, 96 Sicredi, 52 Cresol,
24 Unicred, 14 Credisis, 12 Ailos, 5 Uniprime e 210 sem grande sistema identificado.
20 singulares sorteadas conferidas à mão: 20 corretas.

Princípio: dado trocado é pior que dado faltando. Quando os campos apontam para sistemas
diferentes, o módulo devolve "" (sem sistema) em vez de escolher um — ver _decide().

Autocontido: só biblioteca padrão, sem rede. Quem chama entrega as linhas da aba
Autorizadas e o conjunto de CNPJ raiz do Open Finance que o gerador já baixou.

Interface pública:
  SISTEMAS_COOP, ROTULO_SEM_SISTEMA
  sistema_cooperativo(nome, fantasia="", sigla="", site="", email="") -> str
  diagnostico_sistema(nome, fantasia="", sigla="", site="", email="") -> dict
  entidades_de_sistema(linhas) -> dict[str, set[str]]
  open_finance_via_sistema(sistema, entidades_sistema, of_cnpjs) -> str
  cnpjs_raiz_open_finance(participantes) -> set[str]
"""

import re
import unicodedata

# --------------------------------------------------------------------------------------
# Lista editável: (nome do sistema como aparece na planilha, [tokens]).
# - Tokens são comparados sem acento e em maiúsculas; pode escrever como quiser.
# - No texto (nome, fantasia, sigla) o token precisa ser PALAVRA inteira: "CRESOL" casa
#   "CRESOL TRANSAMAZONICA" mas não casaria uma palavra como "CRESOLUCAO".
# - No domínio (site/e-mail) o token pode ser o INÍCIO de um pedaço do domínio, porque
#   domínio não tem espaço: "sicoobgoias.com.br", "cresolcentral.coop.br". Medido em 30/11:
#   o prefixo acrescenta 1 singular (CCLA de Palmeiras e Região, e-mail @sicoobgoias.com.br)
#   às 495 casadas só por palavra inteira; casar por substring em qualquer posição não
#   acrescentaria nenhuma outra.
# - Token com menos de 4 letras/dígitos é recusado na carga do módulo: tokens curtos
#   casariam pedaços genéricos de domínio ("coop", "cred").
# - Tokens secundários existem porque algumas singulares não usam o nome do sistema:
#   AILOS entra quase sempre pelo e-mail @ailos.coop.br (10 das 12 Ailos de 30/11);
#   VIACREDI, CREDIMINAS, CECREMGE e CREDICITRUS são marcas históricas dos sistemas.
# --------------------------------------------------------------------------------------
SISTEMAS_COOP = [
    ("Sicoob", ["sicoob", "crediminas", "cecremge", "credicitrus"]),
    ("Sicredi", ["sicredi"]),
    ("Unicred", ["unicred"]),
    ("Cresol", ["cresol"]),
    ("Ailos", ["ailos", "viacredi"]),
    ("Credisis", ["credisis"]),
    ("Uniprime", ["uniprime"]),
]

# Rótulo que o integrador usa para singular sem sistema identificado. Não é "independente":
# o módulo só sabe que nenhum token casou (ver ressalvas no fim do arquivo).
ROTULO_SEM_SISTEMA = "Nenhum grande sistema identificado"

# Marcas que se repetem entre cooperativas mas NÃO têm central nem confederação no cadastro
# do BCB (medido em 04/12/2026: todas as centrais estão nos 7 sistemas acima). Não viram
# "sistema" — sem central não há quem decida a plataforma, e o redutor de sistema estaria
# errado —, só aparecem no rótulo para o SDR saber que a marca é compartilhada.
MARCAS_SEM_CENTRAL = [("Sulcredi", ["sulcredi"])]


def rotulo_sem_sistema(nome, fantasia="", sigla="", site="", email=""):
    texto = " ".join(str(x or "") for x in (nome, fantasia, sigla, site, email)).lower()
    for marca, tokens in MARCAS_SEM_CENTRAL:
        if any(t in texto for t in tokens):
            return f"{ROTULO_SEM_SISTEMA} (marca {marca}, sem central no cadastro do BCB)"
    return ROTULO_SEM_SISTEMA

# Tipos (BCB) e classes (BcBase) das entidades que REPRESENTAM o sistema, não uma singular.
# Medido em 30/11: 2 bancos cooperativos (Sicoob, Sicredi), 1 confederação de serviços
# (Sicoob), 26 centrais e 2 confederações de crédito (Cresol, Sicredi) — 31 entidades,
# todas casadas com um sistema da lista.
TIPOS_ENTIDADE_SISTEMA = ("Banco Múltiplo Cooperativo", "Confederação de Serviços")
CLASSES_ENTIDADE_SISTEMA = ("Central", "Confederação")

# Rótulos de domínio que não identificam nada (prefixo, sufixos públicos).
_ROTULOS_DOMINIO_IGNORADOS = {"WWW", "WWW1", "WWW2", "WWW3", "HTTP", "HTTPS",
                              "COM", "BR", "COOP", "ORG", "NET", "GOV", "ADV", "IND"}


def _norm(texto):
    """Sem acento, maiúsculo, só letras/dígitos separados por espaço."""
    s = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode()
    return " ".join(re.findall(r"[A-Z0-9]+", s.upper()))


def _carrega_tokens():
    """Valida SISTEMAS_COOP na importação: lista mal configurada tem de falhar alto,
    não gerar coluna errada em silêncio."""
    tabela, visto = [], {}
    for sistema, tokens in SISTEMAS_COOP:
        normalizados = []
        for t in tokens:
            n = _norm(t)
            if len(n.replace(" ", "")) < 4:
                raise ValueError(f"SISTEMAS_COOP: token curto demais para {sistema!r}: {t!r}")
            if n in visto and visto[n] != sistema:
                raise ValueError(f"SISTEMAS_COOP: token {t!r} em {visto[n]!r} e {sistema!r}")
            visto[n] = sistema
            normalizados.append(n)
        tabela.append((sistema, normalizados))
    return tabela


_TOKENS = _carrega_tokens()


def _hosts(valor):
    """Domínios contidos num campo de site ou e-mail (pode haver mais de um, separados
    por ; , ou espaço). E-mail: a parte depois do @. Site: até a primeira barra — o
    caminho é ignorado de propósito, porque página hospedada em domínio de terceiro
    (ex.: sicoob.com.br/web/<central>) já casa pelo domínio, e caminho de terceiro
    poderia citar um sistema sem ser dele."""
    hosts = []
    for parte in re.split(r"[;,\s]+", str(valor or "").strip()):
        if not parte:
            continue
        if "@" in parte:
            host = parte.rsplit("@", 1)[1]
        else:
            host = re.sub(r"^[A-Za-z][A-Za-z0-9+.-]*://", "", parte).split("/", 1)[0]
        host = host.split(":", 1)[0].strip(".").upper()
        if host:
            hosts.append(host)
    return hosts


def _rotulos_dominio(valor):
    """Pedaços do domínio (separados por . e -), sem acento, sem os rótulos genéricos."""
    rotulos = []
    for host in _hosts(valor):
        for r in re.split(r"[.\-]+", _norm(host).replace(" ", ".")):
            if r and r not in _ROTULOS_DOMINIO_IGNORADOS:
                rotulos.append(r)
    return rotulos


def _sistemas_no_texto(texto):
    """Sistemas cujo token aparece como palavra (ou sequência de palavras) inteira."""
    alvo = f" {_norm(texto)} "
    return {s for s, toks in _TOKENS if any(f" {t} " in alvo for t in toks)}


def _sistemas_no_dominio(valor):
    """Sistemas cujo token é um rótulo do domínio ou o começo de um rótulo."""
    rotulos = _rotulos_dominio(valor)
    achados = set()
    for s, toks in _TOKENS:
        for t in toks:
            t_sem_espaco = t.replace(" ", "")
            if any(r == t_sem_espaco or r.startswith(t_sem_espaco) for r in rotulos):
                achados.add(s)
    return achados


def diagnostico_sistema(nome, fantasia="", sigla="", site="", email=""):
    """Mesma decisão de sistema_cooperativo(), com o porquê — para auditoria e testes.

    Retorna {"sistema": str, "motivo": str, "por_campo": {campo: [sistemas]}}.
    motivo é um de: "campos concordam", "só a sigla indica", "conflito entre campos",
    "conflito na sigla", "nenhum token".
    """
    por_campo = {
        "nome": _sistemas_no_texto(nome),
        "fantasia": _sistemas_no_texto(fantasia),
        "site": _sistemas_no_dominio(site),
        "email": _sistemas_no_dominio(email),
        "sigla": _sistemas_no_texto(sigla),
    }
    sistema, motivo = _decide(por_campo)
    return {"sistema": sistema, "motivo": motivo,
            "por_campo": {k: sorted(v) for k, v in por_campo.items() if v}}


def _decide(por_campo):
    # A sigla é o campo mais desatualizado do cadastro: nos 3 conflitos de 30/11 ela
    # guardava o sistema ANTIGO ("UNICRED SERTAO" numa Sicredi com site e e-mail Sicredi;
    # "SICOOB" na Cresol Transamazônica, que o protótipo anterior classificava como Sicoob).
    # Por isso ela só decide quando nenhum outro campo indica sistema. Isso acontece em 2
    # singulares de 30/11 ("SICOOB COOPCRED", "SICOOB COOPJUST"), ambas conferidas no site
    # público do Sicoob.
    fortes = set().union(*(por_campo[c] for c in ("nome", "fantasia", "site", "email")))
    if len(fortes) == 1:
        return next(iter(fortes)), "campos concordam"
    if len(fortes) > 1:
        return "", "conflito entre campos"
    sigla = por_campo["sigla"]
    if len(sigla) == 1:
        return next(iter(sigla)), "só a sigla indica"
    if len(sigla) > 1:
        return "", "conflito na sigla"
    return "", "nenhum token"


def sistema_cooperativo(nome, fantasia="", sigla="", site="", email=""):
    """Nome do sistema ("Sicoob", "Sicredi", ...) ou "" se nenhum token casar ou se os
    campos apontarem para sistemas diferentes (na dúvida, vazio).

    Não verifica o tipo da entidade: "SICOOB DISTRIBUIDORA DE TVM" também devolve
    "Sicoob". Quem chama decide a quem aplicar (o esperado é só às singulares)."""
    return diagnostico_sistema(nome, fantasia, sigla, site, email)["sistema"]


def _cnpj_raiz(valor):
    """CNPJ raiz de 8 dígitos como texto, ou "".

    NUNCA devolve "00000000" para vazio: é o CNPJ raiz REAL do Banco do Brasil. Pelo
    mesmo motivo, um valor curto só de zeros ("0", 0) é tratado como vazio — no cadastro
    o BB vem com os 8 (ou 14) dígitos completos. Entre 9 e 13 dígitos é ambíguo e
    também vira ""."""
    digitos = re.sub(r"\D", "", str(valor if valor is not None else ""))
    if not digitos:
        return ""
    if len(digitos) == 14:
        return digitos[:8]
    if len(digitos) == 8:
        return digitos
    if len(digitos) < 8:
        return "" if not digitos.strip("0") else digitos.zfill(8)
    return ""


def _mesmo_texto(a, b):
    return _norm(a) == _norm(b)


def entidades_de_sistema(linhas):
    """CNPJ raiz das entidades que representam cada sistema: centrais e confederações
    (classe da cooperativa), bancos cooperativos e confederação de serviços (tipo BCB).

    linhas: iterável de dicts com as colunas da aba Autorizadas ("CNPJ raiz", "Nome",
    "Nome fantasia", "Sigla", "Tipo de entidade (BCB)", "Classe da cooperativa", "Site",
    "E-mail"). Chave ausente conta como vazia.

    Retorna {sistema: {cnpj_raiz, ...}} só com sistemas que tenham ao menos uma entidade.
    Entidade sem sistema identificado (ou com conflito) fica de fora — não há como
    atribuí-la sem chutar."""
    resultado = {}
    for r in linhas or ():
        tipo = r.get("Tipo de entidade (BCB)")
        classe = r.get("Classe da cooperativa")
        representa = (any(_mesmo_texto(tipo, t) for t in TIPOS_ENTIDADE_SISTEMA)
                      or any(_mesmo_texto(classe, c) for c in CLASSES_ENTIDADE_SISTEMA))
        if not representa:
            continue
        raiz = _cnpj_raiz(r.get("CNPJ raiz"))
        if not raiz:
            continue
        sistema = sistema_cooperativo(r.get("Nome"), r.get("Nome fantasia") or "",
                                      r.get("Sigla") or "", r.get("Site") or "",
                                      r.get("E-mail") or "")
        if sistema:
            resultado.setdefault(sistema, set()).add(raiz)
    return resultado


def open_finance_via_sistema(sistema, entidades_sistema, of_cnpjs):
    """"Via sistema <X>" se alguma entidade do sistema X está no diretório do Open Finance
    (of_cnpjs = conjunto de CNPJ raiz); senão "".

    Afirma só que o SISTEMA participa por uma entidade própria — não que aquela singular
    tenha produtos expostos. O integrador deve usar apenas quando a própria singular não
    consta no diretório (aí a coluna já é "Sim")."""
    if not sistema or not entidades_sistema:
        return ""
    entidades = {_cnpj_raiz(c) for c in (entidades_sistema.get(sistema) or ())} - {""}
    of = {_cnpj_raiz(c) for c in (of_cnpjs or ())} - {""}
    return f"Via sistema {sistema}" if entidades & of else ""


def cnpjs_raiz_open_finance(participantes):
    """CNPJ raiz dos participantes do diretório do Open Finance
    (https://data.directory.openbankingbrasil.org.br/participants).

    RegistrationId traz a raiz, mas vem nulo em parte das organizações (38 de 105 em
    30/11/2026); nesse caso a raiz sai dos 8 primeiros dígitos de RegistrationNumber
    (CNPJ de 14 dígitos). Organização sem nenhum dos dois fica de fora."""
    raizes = set()
    for o in participantes or ():
        if not isinstance(o, dict):
            continue
        raiz = _cnpj_raiz(o.get("RegistrationId")) or _cnpj_raiz(o.get("RegistrationNumber"))
        if raiz:
            raizes.add(raiz)
    return raizes


# --------------------------------------------------------------------------------------
# O que este módulo NÃO garante
# - Filiação inferida por texto, não por fonte oficial. Singular que não usa o nome do
#   sistema em nenhum campo (nem no domínio) cai em "sem sistema": é falso negativo, não
#   prova de independência.
# - Singular que saiu de um sistema mas manteve o nome/domínio antigo em TODOS os campos
#   continua atribuída ao sistema antigo.
# - "Via sistema" diz que o sistema tem entidade no diretório do Open Finance; não diz
#   quais produtos/APIs cobrem aquela singular.
# --------------------------------------------------------------------------------------
