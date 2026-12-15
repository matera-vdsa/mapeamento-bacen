# -*- coding: utf-8 -*-
"""O que o e-mail de segunda já disse ao time — a base para ele mostrar só o que mudou.

Por que existe: no piloto (e-mails de 04 e 07/12/2026), 9 das 10 Contas da semana e todas as
listas de gatilhos se repetiram de um e-mail para o outro, porque o resumo mostrava o
ESTOQUE, não o que mudou. Leitor que recebe a mesma lista duas segundas seguidas para de ler.

A referência é o ÚLTIMO E-MAIL ENVIADO AO TIME, não a última execução: uma execução manual no
meio da semana, ou a segunda que ficou só com o Operador, não pode "gastar" novidades que o
time ainda não recebeu.

Arquivos (ambos em pastas fora do git — são dados da máquina, não código):
- historico/ultimo-envio.json — gravado SÓ quando o e-mail vai para a lista (não no teste,
  não na simulação, não na semana que ficou só com o Operador): a data do resumo enviado e a
  memória do que ele mostrou. Guarda também o envio anterior, para a execução que roda de
  novo no mesmo dia comparar com a mesma base do e-mail da manhã.
- relatorios/novidades-<data>.json — ao lado do .txt: a memória que passa a valer SE este
  resumo for enviado. O envio para a lista promove esse arquivo a ultimo-envio.json.

Regras:
- Conta da semana vai ao e-mail com sinal novo desde o último envio (★), quando acabou de
  entrar na lista, ou na 2ª semana do mesmo sinal; depois de 2 e-mails sem sinal novo, fica
  só na planilha (coluna "No e-mail desta semana" diz o porquê).
- Gatilho: o e-mail lista só o que não estava em nenhum e-mail dos últimos 180 dias (quem
  sai da lista por uma semana e volta não é novidade).
- Prazo regulatório: confiança alta, com instituição no perfil, vencendo em até 60 dias — ou
  que entrou no calendário desde o último e-mail.
"""
import datetime as dt
import json
import os
from pathlib import Path

ARQ_ULTIMO_ENVIO = Path("historico") / "ultimo-envio.json"
SEMANAS_NO_EMAIL = 2         # e-mails com o mesmo sinal antes de a conta sair do e-mail
DIAS_MEMORIA = 180           # gatilho/prazo/conta fora de e-mail há mais que isso é esquecido
DIAS_PRAZOS = 60             # prazos regulatórios que entram no e-mail
DIAS_PRAZO_NOVO = 365        # prazo que entrou no calendário: até 1 ano à frente

COL_CONTA = "No e-mail desta semana"
COL_NOVO = "Novo desde o último e-mail"
COL_RECORTE = "No recorte, fora de S1/S2 e de sistema cooperativo"
NOVO = "sim — sinal novo"
ENTROU = "sim — entrou na lista"
PRIMEIRO = "sim"
FORA = f"não — já esteve em {SEMANAS_NO_EMAIL} e-mails sem sinal novo"


def rotulo_semana(n):
    return f"sim — {n}ª semana"


def no_email(rotulo):
    return str(rotulo or "").startswith("sim")


def _data(s):
    try:
        return dt.date.fromisoformat(str(s))
    except ValueError:
        return None


def _vezes(v):
    try:
        return max(1, int(v))
    except (TypeError, ValueError):
        return 1


def le_ultimo_envio(pasta, hoje):
    """O registro do último e-mail ao time, ou None (nunca enviado ou arquivo ilegível). Se o
    último envio é de HOJE (o radar rodou de novo depois do e-mail), a base é o envio anterior
    a ele: o resumo de hoje sai igual ao que foi enviado de manhã, mais o que surgiu depois."""
    try:
        reg = json.loads((Path(pasta) / ARQ_ULTIMO_ENVIO).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if not isinstance(reg, dict) or not _data(reg.get("data")):
        return None
    if reg["data"] >= hoje.isoformat():
        reg = reg.get("anterior")
        if not isinstance(reg, dict) or not _data(reg.get("data")):
            return None
    return reg


def chave_gatilho(g):
    return f"{g.get('Gatilho')}|{g.get('CNPJ raiz') or g.get('Conta')}"


def chave_prazo(c):
    return f"{c.get('Tema')}|{c.get('Obrigação')}|{c.get('Prazo')}"


def _com_coluna(linha, depois_de, coluna, valor):
    out = {}
    for k, v in linha.items():
        if k == coluna:
            continue
        out[k] = v
        if k == depois_de:
            out[coluna] = valor
    out.setdefault(coluna, valor)
    return out


com_coluna = _com_coluna     # usado pelo gerador para pôr colunas no lugar certo


def planeja(contas, eventos_por_cnpj, gatilhos, calendario, base, hoje, normas=None,
            normas_ok=True):
    """Marca o que vai ao e-mail e calcula a memória que vale SE ele for enviado.

    Devolve {"base", "contas", "gatilhos", "calendario", "memoria"}: as três listas voltam
    com uma coluna a mais (a planilha mostra o critério de cada linha). `eventos_por_cnpj`
    é o mesmo da pontuação: {cnpj: [{"data": date, ...}]}, data = execução que detectou."""
    base = base if isinstance(base, dict) else None
    base_data = _data((base or {}).get("data"))
    hoje_iso = hoje.isoformat()
    corte = (hoje - dt.timedelta(days=DIAS_MEMORIA)).isoformat()

    # ---- contas da semana
    na_lista = {c.get("CNPJ raiz") for c in contas}
    mem_c = {k: v for k, v in ((base or {}).get("contas") or {}).items()
             if isinstance(v, dict) and (k in na_lista or str(v.get("ultimo_email", "")) >= corte)}
    contas_out = []
    for c in contas:
        cnpj = c.get("CNPJ raiz")
        datas = [e["data"] for e in eventos_por_cnpj.get(cnpj) or [] if e.get("data")]
        prev = mem_c.get(cnpj)
        if base_data is None:
            rotulo, vezes = PRIMEIRO, 1
        elif any(d > base_data for d in datas):
            rotulo, vezes = NOVO, 1
        elif prev:
            vezes = _vezes(prev.get("vezes")) + 1
            rotulo = rotulo_semana(vezes) if vezes <= SEMANAS_NO_EMAIL else FORA
        else:
            rotulo, vezes = ENTROU, 1
        if no_email(rotulo):
            mem_c[cnpj] = {"vezes": vezes, "ultimo_email": hoje_iso}
        contas_out.append(_com_coluna(c, "Pontuação", COL_CONTA, rotulo))

    # ---- gatilhos: novo = não estava em nenhum e-mail dos últimos 180 dias
    tem_base_g = base_data is not None and isinstance((base or {}).get("gatilhos"), dict)
    mem_g = {k: v for k, v in ((base or {}).get("gatilhos") or {}).items() if str(v) >= corte}
    gat_out = [_com_coluna(g, "Gatilho", COL_NOVO,
                           "sim" if tem_base_g and chave_gatilho(g) not in mem_g else "")
               for g in gatilhos]
    nova_g = dict(mem_g)
    nova_g.update({chave_gatilho(g): hoje_iso for g in gatilhos})

    # ---- calendário: novo = entrou no regulatorio.json depois do último e-mail
    mem_p = {k: v for k, v in ((base or {}).get("prazos") or {}).items() if str(v) >= corte}
    tem_base_p = base_data is not None and bool(mem_p)
    cal_out = [_com_coluna(c, "Dias até o prazo", COL_NOVO,
                           "sim" if tem_base_p and chave_prazo(c) not in mem_p else "")
               for c in calendario]
    nova_p = dict(mem_p)
    nova_p.update({chave_prazo(c): hoje_iso for c in calendario})

    # ---- normas do BCB: novo = fora de todo e-mail dos últimos 180 dias. Sem memória de
    # normas (1º e-mail com a seção), as publicadas desde o último e-mail; sem e-mail nenhum,
    # as dos últimos 7 dias
    tem_mem_n = isinstance((base or {}).get("normas"), dict)
    mem_n = {k: v for k, v in ((base or {}).get("normas") or {}).items() if str(v) >= corte}
    normas_out = []
    for n in normas or []:
        if base_data is None:
            novo = (hoje - n["_publicada"]).days <= 7
        elif tem_mem_n:
            novo = n["_chave"] not in mem_n
        else:
            novo = n["_publicada"] >= base_data
        normas_out.append(dict(n, **{COL_NOVO: "sim" if novo else ""}))
    memoria = {"contas": mem_c, "gatilhos": nova_g, "prazos": nova_p}
    if normas_ok or tem_mem_n:       # busca fora do ar: não cria memória vazia (inundaria depois)
        memoria["normas"] = dict(mem_n)
        if normas_ok:
            memoria["normas"].update({n["_chave"]: hoje_iso for n in normas or []})

    return {"base": base_data.isoformat() if base_data else None,
            "contas": contas_out, "gatilhos": gat_out, "calendario": cal_out,
            "normas": normas_out, "memoria": memoria}


def prazos_do_email(calendario):
    """Os prazos que o e-mail mostra (o resto fica na aba Calendário regulatório)."""
    sel = []
    for c in calendario or []:
        dias = c.get("Dias até o prazo")
        if c.get("Confiança") != "alta" or not c.get(COL_RECORTE) or not isinstance(dias, int):
            continue
        if 0 <= dias <= DIAS_PRAZOS or (c.get(COL_NOVO) == "sim" and 0 <= dias <= DIAS_PRAZO_NOVO):
            sel.append(c)
    return sel


def execucoes_intermediarias(replay, base, hoje):
    """Execuções entre o último e-mail e hoje, que o time não recebeu: [(data, linhas)].
    Os eventos delas entram no e-mail de hoje — sem isso, a segunda que ficou só com o
    Operador (ou uma execução manual no meio da semana) sumiria com eles."""
    if not isinstance(base, dict) or not _data(base.get("data")):
        return []
    b, h = base["data"], hoje.isoformat()
    return [(d, linhas) for d, linhas in replay if b < d < h]


def grava_plano(caminho_txt, plano, hoje, intermediarias=(), mostradas=()):
    """relatorios/novidades-<data>.json, ao lado do resumo: a memória para o envio e as contas
    que o e-mail mostra (o envio para a lista as soma ao histórico do funil)."""
    dados = {"data": hoje.isoformat(), "base": plano.get("base"),
             "intermediarias": list(intermediarias), "memoria": plano["memoria"],
             "mostradas": list(mostradas)}
    destino = Path(caminho_txt).with_suffix(".json")
    destino.write_text(json.dumps(dados, ensure_ascii=False, indent=1), encoding="utf-8")
    return destino


def le_plano(caminho_txt):
    try:
        plano = json.loads(Path(caminho_txt).with_suffix(".json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    return plano if isinstance(plano, dict) else None


def promove(pasta, plano, enviado_em):
    """Chamado só depois de o e-mail ir para a LISTA: o que ele mostrou vira a base do
    próximo. -> (ok, mensagem para o log). Nunca levanta."""
    if not isinstance(plano, dict) or not _data(plano.get("data")) \
            or not isinstance(plano.get("memoria"), dict):
        return False, ("resumo sem o .json da memória do e-mail — o próximo e-mail continua "
                       "comparando com o envio anterior")
    destino = Path(pasta) / ARQ_ULTIMO_ENVIO
    try:
        atual = json.loads(destino.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        atual = None
    atual = atual if isinstance(atual, dict) and _data(atual.get("data")) else None
    if atual and atual["data"] > plano["data"]:
        return False, (f"já há envio registrado de {atual['data']}, mais recente que este — "
                       f"memória do e-mail mantida")
    reg = {"data": plano["data"], "enviado_em": enviado_em, **plano["memoria"]}
    if atual and atual["data"] == plano["data"]:
        if isinstance(atual.get("anterior"), dict):      # reenvio no mesmo dia: mesma base
            reg["anterior"] = atual["anterior"]
    elif atual:
        reg["anterior"] = {k: v for k, v in atual.items() if k != "anterior"}
    try:
        destino.parent.mkdir(exist_ok=True)
        tmp = destino.with_suffix(".tmp")
        tmp.write_text(json.dumps(reg, ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, destino)
    except OSError as e:
        return False, f"não consegui gravar {destino.name}: {e}"
    return True, f"memória do e-mail atualizada (base do próximo: {plano['data']})"
