# -*- coding: utf-8 -*-
"""O radar no funil: as contas que o e-mail mostrou viraram oportunidade no Salesforce?

Por que existe: sem medir, não dá para dizer se o radar ajuda o time nem como calibrar os
pesos da pontuação (que são heurística). O radar guarda quais contas cada e-mail AO TIME
mostrou e, em toda execução com a pasta crm, cruza com a data de criação das oportunidades.

Leitura honesta: "virou oportunidade depois de aparecer no radar" não prova que o radar
causou — a oportunidade pode ter vindo de outro canal. É correlação, com data.

Arquivo historico/radar-no-funil.json (fora do git, como todo o historico/):
- contas: {cnpj8: {conta, primeiro_email, ultimo_email, emails, origem, produto}}
- conversoes: {cnpj8: {oportunidade_criada_em, vista_em}} — gravada quando o radar a vê, para
  não se perder quando a oportunidade fechar e sair do relatório de oportunidades abertas.
  É o único dado do Salesforce que fica guardado, e só para contas que o radar mostrou.
"""
import datetime as dt
import json
import os
import statistics
from collections import OrderedDict
from pathlib import Path

ARQ = Path("historico") / "radar-no-funil.json"
JANELA_DIAS = 180            # oportunidade criada até 180 dias depois do 1º e-mail conta
MAX_NOMEADOS_GATILHO = 4     # o e-mail cita até 4 nomes novos por tipo de gatilho
MAX_NOMEADOS_ESTOQUE = 3     # primeiro e-mail (sem memória): até 3 nomes por tipo
COLUNAS = ("Conta", "CNPJ raiz", "Primeiro e-mail", "E-mails", "Como apareceu", "Produto sugerido",
           "Salesforce hoje", "Oportunidade criada em", "Dias até a oportunidade", "Resultado")
VIROU, JA_NEGOCIACAO, E_CLIENTE, SEM = ("Virou oportunidade", "Já estava em negociação",
                                         "É cliente da Matera", "Sem oportunidade")


def le(base):
    try:
        dados = json.loads((Path(base) / ARQ).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        dados = {}
    if not isinstance(dados, dict):
        dados = {}
    dados.setdefault("contas", {})
    dados.setdefault("conversoes", {})
    return dados


def grava(base, dados):
    destino = Path(base) / ARQ
    destino.parent.mkdir(exist_ok=True)
    tmp = destino.with_suffix(".tmp")
    tmp.write_text(json.dumps(dados, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, destino)


def gatilhos_nomeados(gatilhos_sdr, com_memoria, col_novo):
    """Os gatilhos cujo NOME o e-mail cita — a mesma escolha do resumo (escreve_resumo): sem
    cliente/negociação do Salesforce; com memória do e-mail, os 4 primeiros NOVOS de cada tipo;
    sem memória, os 3 primeiros de cada tipo."""
    por_tipo = OrderedDict()
    for g in gatilhos_sdr or []:
        if not g.get("Salesforce"):
            por_tipo.setdefault(g["Gatilho"], []).append(g)
    out = []
    for itens in por_tipo.values():
        out += ([i for i in itens if i.get(col_novo) == "sim"][:MAX_NOMEADOS_GATILHO] if com_memoria
                else itens[:MAX_NOMEADOS_ESTOQUE])
    return out


def mostradas(contas, nomeados, col_conta, no_email):
    """O que o e-mail mostrou, por CNPJ raiz: Contas da semana marcadas para o e-mail e os
    gatilhos citados pelo nome (Conta da semana vale mais que gatilho)."""
    out = OrderedDict()
    for c in contas or []:
        if c.get("CNPJ raiz") and (col_conta not in c or no_email(c.get(col_conta))):
            out[c["CNPJ raiz"]] = {"cnpj": c["CNPJ raiz"], "conta": c.get("Conta", ""),
                                   "produto": c.get("Produto sugerido", ""), "origem": "Conta da semana"}
    for g in nomeados or []:
        cnpj = g.get("CNPJ raiz") or ""
        if cnpj and cnpj not in out:
            out[cnpj] = {"cnpj": cnpj, "conta": g.get("Conta", ""), "produto": g.get("Produto", ""),
                         "origem": f"Gatilho: {g.get('Gatilho', '')}"}
    return list(out.values())


def registra_envio(base, mostradas_no_email, data_email):
    """Chamado quando o e-mail vai para a LISTA: soma as contas mostradas ao histórico."""
    if not mostradas_no_email:
        return 0
    dados = le(base)
    for m in mostradas_no_email:
        h = dados["contas"].get(m["cnpj"])
        if h is None:
            dados["contas"][m["cnpj"]] = {"conta": m["conta"], "primeiro_email": data_email,
                                          "ultimo_email": data_email, "emails": 1,
                                          "origem": m["origem"], "produto": m["produto"]}
        elif h.get("ultimo_email") != data_email:     # reenvio no mesmo dia não conta 2 vezes
            h["ultimo_email"] = max(h.get("ultimo_email", ""), data_email)
            h["primeiro_email"] = min(h.get("primeiro_email", data_email), data_email)
            h["emails"] = int(h.get("emails", 1)) + 1
            if m["origem"] == "Conta da semana":
                h["origem"] = m["origem"]
    grava(base, dados)
    return len(mostradas_no_email)


def avalia(base, crm, situacao, hoje, cliente, oportunidade):
    """Cruza o histórico com o Salesforce de hoje; grava as conversões vistas agora.
    -> (linhas da aba, resumo)."""
    dados = le(base)
    if not dados["contas"] or not crm.get("ativo"):
        return [], None
    op = (crm.get("meta") or {}).get(oportunidade, {})
    cli = (crm.get("meta") or {}).get(cliente, {})
    linhas, novas, mudou = [], [], False
    for c, h in dados["contas"].items():
        try:
            primeiro = dt.date.fromisoformat(h["primeiro_email"])
        except (KeyError, ValueError):
            continue
        criacoes = sorted(op.get(c, {}).get("criacao") or [])
        depois = [d for d in criacoes if primeiro <= d <= primeiro + dt.timedelta(days=JANELA_DIAS)]
        conv = dados["conversoes"].get(c)
        if depois and (not conv or conv["oportunidade_criada_em"] > depois[0].isoformat()):
            if not conv:
                novas.append(c)
            conv = dados["conversoes"][c] = {"oportunidade_criada_em": depois[0].isoformat(),
                                             "vista_em": h["primeiro_email"]}
            mudou = True
        if conv:
            resultado, criada = VIROU, dt.date.fromisoformat(conv["oportunidade_criada_em"])
        elif criacoes and criacoes[0] < primeiro:
            resultado, criada = JA_NEGOCIACAO, criacoes[0]
        elif c in cli:
            resultado, criada = E_CLIENTE, None
        else:
            resultado, criada = SEM, None
        linhas.append({"Conta": h.get("conta", ""), "CNPJ raiz": c,
                       "Primeiro e-mail": primeiro.strftime("%d/%m/%Y"), "E-mails": h.get("emails", 1),
                       "Como apareceu": h.get("origem", ""), "Produto sugerido": h.get("produto", ""),
                       "Salesforce hoje": situacao.get(c, ""),
                       "Oportunidade criada em": criada.strftime("%d/%m/%Y") if criada else "",
                       "Dias até a oportunidade": (criada - primeiro).days if resultado == VIROU else "",
                       "Resultado": resultado})
    if mudou:
        grava(base, dados)
    ordem = {VIROU: 0, JA_NEGOCIACAO: 1, E_CLIENTE: 2, SEM: 3}
    linhas.sort(key=lambda l: (ordem[l["Resultado"]], l["Primeiro e-mail"][6:] + l["Primeiro e-mail"][3:5]
                               + l["Primeiro e-mail"][:2], l["Conta"]))
    viraram = [l for l in linhas if l["Resultado"] == VIROU]
    resumo = {"mostradas": len(linhas), "viraram": len(viraram),
              "ja_negociacao": sum(1 for l in linhas if l["Resultado"] == JA_NEGOCIACAO),
              "clientes": sum(1 for l in linhas if l["Resultado"] == E_CLIENTE),
              "mediana_dias": (statistics.median(l["Dias até a oportunidade"] for l in viraram)
                               if viraram else None),
              "desde": min(dados["contas"][c]["primeiro_email"] for c in dados["contas"]),
              "novas": [l for l in viraram if l["CNPJ raiz"] in novas]}
    return linhas, resumo
