"""Papéis e famílias de API de cada organização do Open Finance Brasil.

O radar já baixa o diretório oficial (https://data.directory.openbankingbrasil.org.br/participants)
mas guarda só "Sim/não está no diretório". Este módulo abre o JSON e devolve, por CNPJ raiz,
quais PAPÉIS a organização exerce (CONTA, DADOS, PAGTO, CCORR...) e quais FAMÍLIAS de API ela
mantém registradas — com destaque para as que importam para Pagamentos e Crédito (Pix
Automático, Pix sem redirecionamento/JSR, portabilidade de crédito...).

Autocontido: biblioteca padrão apenas. Não faz rede sozinho — quem chama injeta fetch_json
(o gerador já tem retry, truststore e diagnóstico de falha).

Medido no diretório de 30/11/2026 (105 organizações, todas com Status "Active"):
  - papéis ativos: CONTA 78, DADOS 70, PAGTO 52, CCORR 14 (+ RA/CA 1, FORTEC 1,
    "FORTEC - DIRECTORY" 1, que são papéis de infraestrutura do próprio diretório);
  - 215 servidores de autorização; 25 organizações têm mais de um (uma tem 51).
    Olhar só o primeiro servidor erra: o resultado muda em 26 organizações e o JSR cairia
    de 62 para 60 — por isso TODOS os servidores da organização são agregados;
  - 62 organizações com "enrollments" (JSR), 73 com Pix Automático.
"""

import re
from datetime import date

URL_PARTICIPANTES = "https://data.directory.openbankingbrasil.org.br/participants"

# Família (ApiFamilyType, exatamente como vem no diretório) -> rótulo legível.
# Editável. Nomes conferidos ao vivo em 30/11/2026; o número ao lado é de organizações com a
# família ativa.
#
# ATENÇÃO ao ler: a família é a API que a instituição EXPÕE a terceiros. As de pagamento só
# aparecem em quem tem o papel CONTA (75 de 75 em payments-pix; 62 de 62 em enrollments):
# significam "como detentora de conta, aceita que uma iniciadora dispare esse pagamento".
# Quem só INICIA pagamentos (papel PAGTO) consome as APIs dos outros e não registra estas.
# As de crédito (loans, financings...) significam que a instituição COMPARTILHA os contratos
# daquele produto pelo Open Finance — não que ela concede crédito via Open Finance.
APIS_CHAVE = {
    # Pagamentos (lado detentora de conta)
    "payments-pix": "Pix via Open Finance (detentora de conta)",                   # 75
    "payments-pix-recurring-payments-automatic": "Pix Automático via Open Finance (detentora de conta)",  # 73
    # Mesma API "automatic-payments v2" do Pix Automático (mesmos endpoints, mesmo arquivo de
    # certificação); o diretório separa as duas pelo sufixo "-automatic". A família sem
    # sufixo é a dos pagamentos recorrentes entre contas do mesmo titular (Transferências
    # Inteligentes / sweeping).
    "payments-pix-recurring-payments": "Transferências Inteligentes via Open Finance (detentora de conta)",  # 75
    "enrollments": "Pix sem redirecionamento - JSR (detentora de conta)",          # 62
    # Crédito
    "credit-portability": "Portabilidade de crédito via Open Finance",             # 29
    "loans": "Empréstimos (compartilhamento de dados)",                            # 43
    "financings": "Financiamentos (compartilhamento de dados)",                    # 27
    "invoice-financings": "Direitos creditórios descontados (compartilhamento de dados)",  # 18
    "unarranged-accounts-overdraft": "Adiantamento a depositantes (compartilhamento de dados)",  # 18
    "credit-cards-accounts": "Cartão de crédito (compartilhamento de dados)",      # 38
    # Base de conta
    "accounts": "Contas (compartilhamento de dados)",                              # 48
}

# Certificações que NÃO contam como API em operação, mesmo com o recurso em Status "Active".
# "Deprecated" é versão substituída; "Rejected" é submissão de conformidade recusada.
# Medido: 92 recursos (50 Rejected + 42 Deprecated) de 3.435; sozinhos sustentavam 62 pares
# organização-família, TODOS de dados abertos, canais ou admin — nenhum de APIS_CHAVE.
CERTIFICACOES_DESCARTADAS = {"Rejected", "Deprecated"}


def baixa_participantes(fetch_json):
    """Baixa o diretório via o fetch_json injetado. Devolve a lista ou None se a resposta
    não for uma lista (falha de rede, página de erro) — nunca uma lista "parcial" inventada."""
    data = fetch_json(URL_PARTICIPANTES, {})
    return data if isinstance(data, list) else None


def _ativo(item):
    return str((item or {}).get("Status") or "").strip().casefold() == "active"


def _cnpj8(valor):
    """CNPJ raiz (8 dígitos, texto) ou "".

    Mesma regra do gerador (cnpj8_de) para o join bater: 14 dígitos -> 8 primeiros;
    1 a 8 dígitos -> completa com zeros à esquerda (RegistrationId vem com 8 dígitos em
    67 de 105 organizações). Vazio NUNCA vira "00000000" — esse é o CNPJ raiz REAL do
    Banco do Brasil. Tamanho intermediário (9 a 13) é ambíguo: devolve "".
    """
    so_digitos = re.sub(r"\D", "", str(valor or ""))
    if not so_digitos:
        return ""
    if len(so_digitos) == 14:
        return so_digitos[:8]
    if len(so_digitos) <= 8:
        return so_digitos.zfill(8)
    return ""


def _servidor_aposentado(servidor, hoje_iso):
    """RetirementDate vem como "AAAA-MM-DD". Servidor com data de aposentadoria já atingida
    não conta: medido, a MIDWAY tinha 6 famílias só num servidor aposentado em 2025."""
    ret = str(servidor.get("RetirementDate") or "").strip()[:10]
    return bool(re.fullmatch(r"\d{4}-\d{2}-\d{2}", ret)) and ret <= hoje_iso


def papeis_e_apis(of_rows, diagnostico=None, hoje=None):
    """Por CNPJ raiz, papéis e famílias de API ATIVOS de cada organização do diretório.

    of_rows: lista de organizações exatamente como o endpoint /participants devolve.
    diagnostico: lista opcional; recebe uma frase por organização descartada e por que.
    hoje: datetime.date usado para aposentadoria de servidor (padrão: date.today()).

    Retorno: {cnpj8: {"papeis": [códigos ordenados],
                      "apis_chave": [rótulos de APIS_CHAVE ordenados],
                      "familias": [todas as ApiFamilyType ordenadas]}}

    Regras:
      - organização só entra com Status "Active";
      - papel conta se OrgDomainRoleClaims[].Status == "Active";
      - família conta se o recurso tem Status "Active", certificação fora de
        CERTIFICACOES_DESCARTADAS, e está num servidor de autorização com Status "Active"
        e não aposentado. TODOS os servidores da organização são agregados;
      - cnpj8 de RegistrationId; se nulo, de RegistrationNumber. Se os dois existirem e
        divergirem, a organização é descartada (dado ambíguo; medido: 0 casos hoje);
      - a mesma raiz em mais de uma organização: os conjuntos são unidos.
    Organização ativa sem papel nem família ativa entra com listas vazias (está no
    diretório, mas não exerce nada hoje — ex.: 2 instituições de pagamento em 30/11/2026).
    """
    diag = diagnostico if isinstance(diagnostico, list) else []
    hoje_iso = (hoje or date.today()).isoformat()
    if not isinstance(of_rows, list):
        diag.append("Open Finance: diretório ausente ou em formato inesperado; nada devolvido.")
        return {}

    papeis, familias = {}, {}
    for org in of_rows:
        if not isinstance(org, dict):
            continue
        nome = str(org.get("OrganisationName") or org.get("OrganisationId") or "?")[:60]
        if not _ativo(org):
            diag.append(f"Open Finance: {nome} ignorada (Status da organização "
                        f"'{org.get('Status')}').")
            continue
        raiz_id = _cnpj8(org.get("RegistrationId"))
        raiz_num = _cnpj8(org.get("RegistrationNumber"))
        if raiz_id and raiz_num and raiz_id != raiz_num:
            diag.append(f"Open Finance: {nome} descartada (RegistrationId e "
                        f"RegistrationNumber apontam raízes diferentes).")
            continue
        raiz = raiz_id or raiz_num
        if not raiz:
            diag.append(f"Open Finance: {nome} descartada (sem CNPJ utilizável).")
            continue

        p = papeis.setdefault(raiz, set())
        f = familias.setdefault(raiz, set())
        for claim in org.get("OrgDomainRoleClaims") or []:
            if isinstance(claim, dict) and _ativo(claim):
                role = str(claim.get("Role") or "").strip()
                if role:
                    p.add(role)
        for servidor in org.get("AuthorisationServers") or []:
            if not isinstance(servidor, dict):
                continue
            # Servidor sem campo Status é tratado como ativo (hoje 215 de 215 trazem
            # "Active"); com Status diferente, ou aposentado, fica de fora.
            if servidor.get("Status") is not None and not _ativo(servidor):
                continue
            if _servidor_aposentado(servidor, hoje_iso):
                continue
            for recurso in servidor.get("ApiResources") or []:
                if not isinstance(recurso, dict) or not _ativo(recurso):
                    continue
                if str(recurso.get("CertificationStatus") or "").strip() in CERTIFICACOES_DESCARTADAS:
                    continue
                fam = str(recurso.get("ApiFamilyType") or "").strip()
                if fam:
                    f.add(fam)

    return {
        raiz: {
            "papeis": sorted(papeis[raiz]),
            "apis_chave": sorted({APIS_CHAVE[x] for x in familias[raiz] if x in APIS_CHAVE}),
            "familias": sorted(familias[raiz]),
        }
        for raiz in sorted(papeis)
    }
