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


def _coluna(cab, *termos):
    """Índice da primeira coluna cujo título contém um dos termos (sem acento), na ordem dos termos."""
    nomes = [_norm(c) for c in cab]
    for t in termos:
        for j, n in enumerate(nomes):
            if t in n:
                return j
    return None


def data_br(v):
    """'15/12/2026' (o Salesforce exporta texto dia/mês/ano) ou data do Excel -> date."""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    m = re.fullmatch(r"\s*(\d{1,2})/(\d{1,2})/(\d{4})\s*", str(v or ""))
    if not m:
        return None
    try:
        return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None


def motivo_invalido(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return "CNPJ vazio"
    d = re.sub(r"\D", "", str(int(v)) if isinstance(v, (int, float)) and not isinstance(v, bool)
               and v == int(v) else str(v))
    if not d or set(d) == {"0"}:
        return "CNPJ zerado"
    if len(d) == 11:
        return "11 dígitos (formato de CPF)"
    if len(d) == 14 or (isinstance(v, (int, float)) and len(d) < 14):
        return "dígito verificador não confere"
    return f"{len(d)} dígitos"


NAO = ("false", "falso", "nao", "não", "0", "n", "no")


def le_arquivo(caminho):
    """Lê uma exportação. A linha de títulos é a primeira (das 30 iniciais) com uma célula
    contendo "CNPJ": a exportação formatada do Salesforce traz o nome do relatório e os filtros
    antes da tabela. -> dict com cnpjs, coluna, linhas, problema, invalidos (linha, nome,
    valor, motivo) e meta por CNPJ raiz (nome, dono, datas de criação) — só em memória."""
    caminho = Path(caminho)
    vazio = {"cnpjs": set(), "coluna": "", "linhas": 0, "invalidos": [], "meta": {}}
    try:
        linhas = _linhas_xlsx(caminho) if caminho.suffix.lower() == ".xlsx" else _linhas_csv(caminho)
    except Exception as e:                                   # noqa: BLE001
        return dict(vazio, problema=f"{caminho.name} não pôde ser lido ({e.__class__.__name__})")
    for i, cab in enumerate(linhas[:30]):
        j = _coluna(cab, "cnpj")
        if j is None:
            continue
        j_nome = _coluna(cab, "nome da conta", "nome")
        j_dono = _coluna(cab, "propriet", "owner", "dono")
        j_cria = _coluna(cab, "data de cria", "created")
        j_cli = _coluna(cab, "cliente matera")      # se o relatório trouxer não-clientes, filtra
        res = dict(vazio, coluna=str(cab[j]), cnpjs=set(), invalidos=[], meta={})
        for k, l in enumerate(linhas[i + 1:], start=i + 2):
            if not any(x not in (None, "") for x in l):
                continue
            if j_cli is not None and j_cli < len(l) and _norm(l[j_cli]) in NAO:
                continue
            res["linhas"] += 1
            pega = lambda jj: l[jj] if jj is not None and jj < len(l) else None   # noqa: E731
            r = cnpj_raiz(pega(j))
            if not r:
                res["invalidos"].append({"linha": k, "nome": str(pega(j_nome) or ""),
                                         "valor": "" if pega(j) is None else str(pega(j)),
                                         "motivo": motivo_invalido(pega(j))})
                continue
            res["cnpjs"].add(r)
            m = res["meta"].setdefault(r, {"nome": "", "dono": "", "criacao": []})
            m["nome"] = m["nome"] or str(pega(j_nome) or "")
            m["dono"] = m["dono"] or str(pega(j_dono) or "")
            d = data_br(pega(j_cria))
            if d:
                m["criacao"].append(d)
        res["problema"] = "" if res["cnpjs"] or not res["linhas"] else \
            f"{caminho.name}: nenhum CNPJ válido na coluna '{cab[j]}'"
        return res
    return dict(vazio, problema=f"{caminho.name}: nenhuma coluna com 'CNPJ' no título")


def le_crm(base, hoje):
    """-> {"situacao": {cnpj8: rótulo}, "meta": {rótulo: {cnpj8: {...}}}, "invalidos": [...],
    "arquivos": [...], "problemas": [...], "ativo": bool}. Nada disso é gravado no histórico."""
    pasta = Path(base) / PASTA
    res = {"situacao": {}, "meta": {}, "invalidos": [], "arquivos": [], "problemas": [],
           "ativo": pasta.is_dir()}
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
        lido = le_arquivo(arq)
        exportado = dt.date.fromtimestamp(arq.stat().st_mtime)
        idade = (hoje - exportado).days
        res["arquivos"].append({"tipo": prefixo, "nome": arq.name, "exportado_em": exportado,
                                "idade": idade, "coluna": lido["coluna"], "linhas": lido["linhas"],
                                "validos": len(lido["cnpjs"]), "recusados": len(lido["invalidos"])})
        if lido["problema"]:
            res["problemas"].append(lido["problema"])
        if idade > DIAS_VALIDADE:
            res["problemas"].append(f"{arq.name} foi exportado em {exportado.strftime('%d/%m/%Y')} "
                                    f"({idade} dias) — exporte de novo do Salesforce")
        por_tipo[rotulo] = lido["cnpjs"]
        res["meta"][rotulo] = lido["meta"]
        res["invalidos"] += [dict(x, arquivo=arq.name) for x in lido["invalidos"]]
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


def donos(crm):
    """Dono da conta no Salesforce por CNPJ raiz (cliente primeiro, depois a oportunidade)."""
    out = {}
    for rotulo in (CLIENTE, OPORTUNIDADE):
        for c, m in (crm.get("meta") or {}).get(rotulo, {}).items():
            if m.get("dono") and c not in out:
                out[c] = m["dono"]
    return out


# eventos do radar que, num cliente ou numa negociação, são risco ou mudança na conta
RISCO = {"Deixou de ser autorizada": "deixou de ser autorizada",
         "Mudou de situação": "mudou de situação no BCB",
         "Mudou de razão social": "trocou de razão social",
         "Mudou de tipo de licença": "mudou de licença",
         "Saiu do Pix": "saiu do Pix",
         "Saiu do Open Finance": "saiu do Open Finance"}


def alertas_em_clientes(novidades, gatilhos, situacao, dono_de, col_novo):
    """Alertas para quem cuida da conta: eventos de risco (desde o último e-mail — a aba
    Novidades já cobre esse período) e mudança de grupo no IF.data, em quem tem situação no
    Salesforce. -> [{"Conta", "CNPJ raiz", "Salesforce", "Dono", "Alertas": [...]}]."""
    out = {}
    for n in novidades:
        c, cat = n.get("CNPJ raiz") or "", n.get("Categoria")
        if cat not in RISCO or not c or not situacao.get(c):
            continue
        reg = out.setdefault(c, {"Conta": n.get("Item", ""), "CNPJ raiz": c, "Salesforce": situacao[c],
                                 "Dono": dono_de.get(c, ""), "Alertas": []})
        detalhe = str(n.get("Detalhe") or "").split(" | ")[0].split(" — ")[0].strip()
        texto = RISCO[cat] + (f" ({detalhe[:90]})" if detalhe and cat != "Mudou de razão social" else "")
        if texto not in reg["Alertas"]:
            reg["Alertas"].append(texto)
    for g in gatilhos:
        c = g.get("CNPJ raiz") or ""
        if g.get("Gatilho") == "Mudou de grupo (IF.data)" and g.get(col_novo) == "sim" \
                and c and situacao.get(c):
            reg = out.setdefault(c, {"Conta": g.get("Conta", ""), "CNPJ raiz": c, "Salesforce": situacao[c],
                                     "Dono": dono_de.get(c, ""), "Alertas": []})
            if "mudou de grupo no IF.data" not in reg["Alertas"]:
                reg["Alertas"].append("mudou de grupo no IF.data")
    return sorted(out.values(), key=lambda r: r["Conta"])


ARQ_FAXINA = "faxina-salesforce.xlsx"


def faxina(crm, autorizadas, estados, cnpjs_em_processo, base):
    """crm\\faxina-salesforce.xlsx: o que está errado ou estranho no CRM, para o Operador
    corrigir no Salesforce. Fica na pasta crm (fora do git, do e-mail e do anexo).
    -> {pendência: quantidade}."""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    aut = {l["CNPJ raiz"]: l for l in autorizadas if l.get("CNPJ raiz")}
    visto_em = {}
    for e in estados:                         # em ordem: fica a última data no cadastro
        for c in (e.get("autorizadas") or {}):
            visto_em[c] = e.get("data", "")

    def fora(c):
        if c in visto_em:
            d = visto_em[c]
            return f"saiu do cadastro do BCB (última vez visto pelo radar em {d[8:10]}/{d[5:7]}/{d[:4]})"
        if c in cnpjs_em_processo:
            return "pedido de autorização em análise no BCB (ainda não autorizada)"
        return "nunca apareceu no cadastro de autorizadas: empresa não regulada pelo BCB ou CNPJ trocado"
    clientes = (crm.get("meta") or {}).get(CLIENTE, {})
    oport = (crm.get("meta") or {}).get(OPORTUNIDADE, {})
    abas = {
        "CNPJ inválido": [{"Arquivo": x["arquivo"], "Linha do arquivo": x["linha"], "Conta": x["nome"],
                           "CNPJ como está": x["valor"], "Motivo": x["motivo"]} for x in crm.get("invalidos", [])],
        "Cliente fora do cadastro": [{"Conta": m["nome"], "CNPJ raiz": c, "Dono": m["dono"], "Situação": fora(c)}
                                     for c, m in sorted(clientes.items()) if c not in aut],
        "Cliente com situação especial": [
            {"Conta": m["nome"], "CNPJ raiz": c, "Dono": m["dono"], "Situação no BCB": aut[c].get("Situação")}
            for c, m in sorted(clientes.items())
            if c in aut and aut[c].get("Situação") not in (None, "", "Autorizada em Atividade")],
        "Oportunidade em quem saiu": [{"Conta": m["nome"], "CNPJ raiz": c, "Dono": m["dono"], "Situação": fora(c)}
                                      for c, m in sorted(oport.items()) if c not in aut and c in visto_em],
    }
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumo"
    ws.append(["Pendência", "Quantidade", "O que fazer"])
    dicas = {"CNPJ inválido": "corrigir o CNPJ no Salesforce: sem ele a conta não entra no cruzamento",
             "Cliente fora do cadastro": "conferir o CNPJ; se a instituição saiu do mercado, rever o cadastro do cliente",
             "Cliente com situação especial": "avisar quem cuida da conta: autorizada sem atividade, em liquidação etc.",
             "Oportunidade em quem saiu": "fechar ou rever a oportunidade: a instituição deixou o cadastro do BCB"}
    for k, v in abas.items():
        ws.append([k, len(v), dicas[k]])
    for nome, linhas in abas.items():
        wsa = wb.create_sheet(nome[:31])
        if not linhas:
            wsa["A1"] = "Nenhuma pendência."
            continue
        wsa.append(list(linhas[0]))
        for l in linhas:
            wsa.append([l[c] for c in linhas[0]])
    for w in wb.worksheets:
        for cell in w[1]:
            cell.font = Font(bold=True)
        for col in "ABCDE":
            w.column_dimensions[col].width = 45
    destino = Path(base) / PASTA / ARQ_FAXINA
    tmp = destino.with_name("~tmp-" + ARQ_FAXINA)
    wb.save(tmp)
    tmp.replace(destino)
    return {k: len(v) for k, v in abas.items()}


def resumo_leiame(crm):
    """Linhas para o Leia-me: o que foi lido, de quando, quantos CNPJs válidos."""
    if not crm["ativo"]:
        return ["Salesforce: pasta crm não existe — o radar não sabe quem já é cliente ou está "
                "em negociação (ver README)."]
    out = [f"Salesforce: {a['nome']} ({a['tipo']}), exportado em "
           f"{a['exportado_em'].strftime('%d/%m/%Y')}, coluna '{a['coluna']}': {a['validos']} CNPJs "
           f"válidos em {a['linhas']} linhas"
           + (f" ({a['recusados']} recusado(s): ver {ARQ_FAXINA})" if a.get("recusados") else "")
           for a in crm["arquivos"]]
    return out + [f"Salesforce: {p}" for p in crm["problemas"]]
