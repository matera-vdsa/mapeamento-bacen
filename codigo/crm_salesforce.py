# -*- coding: utf-8 -*-
"""Quem já é cliente da Matera ou está em negociação — lido de exportações do Salesforce.

Por que existe: as Contas da semana e os gatilhos são para prospecção. Conta que já é cliente,
ou que tem oportunidade aberta, não é prospecção: é assunto de quem cuida da conta. Sem esse
cruzamento, o SDR descobria na ligação.

Entrada — pasta crm\\ na pasta do radar, FORA do git (é dado de cliente):
- clientes*.csv ou clientes*.xlsx         contas que são clientes
- oportunidades*.csv ou oportunidades*.xlsx contas com oportunidade aberta
Cada arquivo precisa de UMA coluna com "CNPJ" no título; as outras são ignoradas (exporte só
CNPJ e nome). Vale o arquivo mais recente de cada tipo. O radar guarda só o CNPJ raiz e a
situação, nada mais do Salesforce — e nada disso vai para o histórico.

Regras:
- CNPJ de 14 dígitos com dígito verificador válido (com ou sem pontuação, ou número do Excel
  que perdeu os zeros à esquerda); CNPJ raiz de 8 dígitos só como texto. Zero é recusado: o
  CNPJ raiz 00000000 é do Banco do Brasil, e célula vazia virando "0" não pode virar o BB.
  11 dígitos (formato de CPF) é recusado — o radar nunca trata CPF.
- Situação: Cliente; Oportunidade aberta; Cliente com oportunidade aberta; e, pelo
  conglomerado prudencial, Grupo de cliente / Grupo em negociação.
- Arquivo exportado há mais de 14 dias vira aviso; sem a pasta, o radar segue como antes.
"""
import csv
import datetime as dt
import io
import re
import unicodedata
from pathlib import Path

PASTA = "crm"
TIPOS = (("clientes", "Cliente"), ("oportunidades", "Oportunidade aberta"))
DIAS_VALIDADE = 14
COLUNA = "Salesforce"
CLIENTE, OPORTUNIDADE, AMBOS = "Cliente", "Oportunidade aberta", "Cliente com oportunidade aberta"
GRUPO_CLIENTE, GRUPO_NEGOCIACAO = "Grupo de cliente", "Grupo em negociação"


def _norm(s):
    s = unicodedata.normalize("NFKD", str(s or ""))
    return "".join(c for c in s if not unicodedata.combining(c)).lower().strip()


def dv_ok(cnpj14):
    if not re.fullmatch(r"\d{14}", cnpj14) or cnpj14 == "0" * 14:
        return False
    c = [int(x) for x in cnpj14]
    for n, pesos in ((12, [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]),
                     (13, [6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2])):
        s = sum(a * b for a, b in zip(c[:n], pesos))
        if c[n] != (0 if s % 11 < 2 else 11 - s % 11):
            return False
    return True


def cnpj_raiz(v):
    """CNPJ raiz (8 dígitos) de uma célula, ou None se não for um CNPJ confiável."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        if v != int(v) or v <= 0:
            return None
        d = str(int(v)).zfill(14)            # número do Excel: perdeu os zeros à esquerda
        return d[:8] if len(d) == 14 and dv_ok(d) else None
    s = str(v).strip()
    d = re.sub(r"\D", "", s)
    if len(d) == 14:
        return d[:8] if dv_ok(d) else None
    if len(d) == 8 and re.fullmatch(r"[\d.\s]+", s):   # raiz digitada como texto
        return d
    return None


def _linhas_csv(caminho):
    bruto = Path(caminho).read_bytes()
    for enc in ("utf-8-sig", "cp1252"):
        try:
            texto = bruto.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError("codificação desconhecida")
    amostra = texto[:4000]
    delim = max((";", ",", "\t"), key=amostra.count)
    return list(csv.reader(io.StringIO(texto), delimiter=delim))


def _linhas_xlsx(caminho):
    from openpyxl import load_workbook
    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        return [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
    finally:
        wb.close()


def le_arquivo(caminho):
    """-> (cnpjs_raiz, coluna_usada, n_linhas, problema). A linha de títulos é a primeira (das
    30 iniciais) com uma célula contendo "CNPJ": a exportação formatada do Salesforce traz o
    nome do relatório e os filtros antes da tabela."""
    caminho = Path(caminho)
    try:
        linhas = _linhas_xlsx(caminho) if caminho.suffix.lower() == ".xlsx" else _linhas_csv(caminho)
    except Exception as e:                                   # noqa: BLE001
        return set(), "", 0, f"{caminho.name} não pôde ser lido ({e.__class__.__name__})"
    for i, linha in enumerate(linhas[:30]):
        cols = [j for j, c in enumerate(linha) if "cnpj" in _norm(c)]
        if cols:
            j = cols[0]
            dados = [l for l in linhas[i + 1:] if any(x not in (None, "") for x in l)]
            cnpjs = {r for l in dados if j < len(l) and (r := cnpj_raiz(l[j]))}
            problema = "" if cnpjs or not dados else \
                f"{caminho.name}: nenhum CNPJ válido na coluna '{linha[j]}'"
            return cnpjs, str(linha[j]), len(dados), problema
    return set(), "", 0, f"{caminho.name}: nenhuma coluna com 'CNPJ' no título"


def le_crm(base, hoje):
    """-> {"situacao": {cnpj8: rótulo}, "arquivos": [...], "problemas": [...], "ativo": bool}."""
    pasta = Path(base) / PASTA
    res = {"situacao": {}, "arquivos": [], "problemas": [], "ativo": pasta.is_dir()}
    if not pasta.is_dir():
        return res
    por_tipo = {}
    for prefixo, rotulo in TIPOS:
        achados = [p for p in pasta.iterdir() if p.is_file()
                   and p.name.lower().startswith(prefixo) and p.suffix.lower() in (".csv", ".xlsx")
                   and not p.name.startswith("~$")]
        if not achados:
            res["problemas"].append(f"pasta crm sem arquivo de {prefixo} (.csv ou .xlsx)")
            continue
        arq = max(achados, key=lambda p: p.stat().st_mtime)
        cnpjs, coluna, n, problema = le_arquivo(arq)
        exportado = dt.date.fromtimestamp(arq.stat().st_mtime)
        idade = (hoje - exportado).days
        res["arquivos"].append({"tipo": prefixo, "nome": arq.name, "exportado_em": exportado,
                                "idade": idade, "coluna": coluna, "linhas": n, "validos": len(cnpjs)})
        if problema:
            res["problemas"].append(problema)
        if idade > DIAS_VALIDADE:
            res["problemas"].append(f"{arq.name} foi exportado em {exportado.strftime('%d/%m/%Y')} "
                                    f"({idade} dias) — exporte de novo do Salesforce")
        por_tipo[rotulo] = cnpjs
    clientes, oport = por_tipo.get(CLIENTE, set()), por_tipo.get(OPORTUNIDADE, set())
    for c in clientes | oport:
        res["situacao"][c] = AMBOS if c in clientes and c in oport else (
            CLIENTE if c in clientes else OPORTUNIDADE)
    return res


def situacoes(direto, autorizadas):
    """Situação de cada CNPJ raiz: a do Salesforce e, por conglomerado prudencial, a do grupo
    (controlada ou controladora de cliente não é prospecção fria)."""
    lider = {l["CNPJ raiz"]: (l.get("CNPJ raiz do líder") or l["CNPJ raiz"])
             for l in autorizadas if l.get("CNPJ raiz")}
    grupos_cli = {lider.get(c, c) for c, s in direto.items() if s in (CLIENTE, AMBOS)}
    grupos_neg = {lider.get(c, c) for c, s in direto.items() if s in (OPORTUNIDADE, AMBOS)}
    out = dict(direto)
    for c, ld in lider.items():
        if c in out:
            continue
        if ld in grupos_cli:
            out[c] = GRUPO_CLIENTE
        elif ld in grupos_neg:
            out[c] = GRUPO_NEGOCIACAO
    return out


def sinais_em_clientes(autorizadas, situacao, eventos_por_cnpj, gatilhos, base_data, hoje, col_novo):
    """Clientes e contas em negociação com sinal novo desde o último e-mail (sem e-mail
    anterior: últimos 7 dias) — eventos da janela do radar e gatilhos novos. Para quem cuida
    da conta: essas instituições saem das listas de prospecção."""
    if not situacao:
        return []
    try:
        base = dt.date.fromisoformat(base_data) if base_data else None
    except ValueError:
        base = None
    gat_novos, nome_gat = {}, {}
    for g in gatilhos:
        c = g.get("CNPJ raiz") or ""
        if c and situacao.get(c) and g.get(col_novo) == "sim":
            gat_novos.setdefault(c, []).append(g["Gatilho"])
            nome_gat.setdefault(c, g.get("Conta", ""))
    out, vistos = [], set()
    for l in autorizadas:
        c = l.get("CNPJ raiz")
        if not c or not situacao.get(c):
            continue
        vistos.add(c)
        evs = [e for e in eventos_por_cnpj.get(c) or []
               if (e["data"] > base if base else (hoje - e["data"]).days <= 7)]
        gs = list(dict.fromkeys(gat_novos.get(c, [])))
        if evs or gs:
            out.append(_sinal(l.get("Nome", ""), c, situacao[c], evs, gs))
    for c, gs in gat_novos.items():          # ex.: cliente com pedido de licença, ainda sem cadastro
        if c not in vistos:
            out.append(_sinal(nome_gat[c], c, situacao[c], [], list(dict.fromkeys(gs))))
    out.sort(key=lambda x: (-x["_ultimo"].toordinal(), x["Conta"]))
    return out


def _sinal(nome, cnpj, situacao, evs, gatilhos_novos):
    partes = [f"{e['categoria']} ({e['data'].strftime('%d/%m')})"
              for e in sorted(evs, key=lambda e: e["data"], reverse=True)]
    partes += [f"gatilho: {g}" for g in gatilhos_novos]
    return {"Conta": nome, "CNPJ raiz": cnpj, "Salesforce": situacao,
            "Sinais": "; ".join(dict.fromkeys(partes)),
            "_ultimo": max((e["data"] for e in evs), default=dt.date.min)}


def resumo_leiame(crm):
    """Linhas para o Leia-me: o que foi lido, de quando, quantos CNPJs válidos."""
    if not crm["ativo"]:
        return ["Salesforce: pasta crm não existe — o radar não sabe quem já é cliente ou está "
                "em negociação (ver README)."]
    out = [f"Salesforce: {a['nome']} ({a['tipo']}), exportado em "
           f"{a['exportado_em'].strftime('%d/%m/%Y')}, coluna '{a['coluna']}': {a['validos']} CNPJs "
           f"válidos em {a['linhas']} linhas" for a in crm["arquivos"]]
    return out + [f"Salesforce: {p}" for p in crm["problemas"]]
