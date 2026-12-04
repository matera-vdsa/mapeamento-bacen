# -*- coding: utf-8 -*-
"""Calendário regulatório e o que muda ao subir de segmento — a partir de regulatorio.json.

Por que um arquivo de dados curado e não uma fonte automática: o BCB não publica uma API de
prazos regulatórios. O regulatorio.json é mantido à mão, com a norma e a URL oficial de cada
item; o radar só cruza cada prazo com a base (quantas instituições são afetadas). Item sem
fonte oficial não entra. Prazo vencido sai sozinho. Arquivo velho (revisado há mais de 120
dias) vira aviso: prazo novo pode ter surgido.

Formato:
{"revisado_em": "AAAA-MM-DD",
 "segmentos":  [{"de": "S5", "para": "S4", "mudancas": [{"texto", "norma", "url", "confianca"}]}],
 "calendario": [{"tema", "obrigacao", "prazo": "AAAA-MM-DD",
                 "aplica_a": {"tipos": [...], "segmentos": [...], "condicao": "participa_pix|open_finance|nenhuma"},
                 "produto_matera", "norma", "url", "confianca": "alta|media|baixa", "nota"}]}
"""
import datetime as dt
import json
from pathlib import Path

import gatilhos

DIAS_PARA_REVISAR = 120
CONDICOES = ("participa_pix", "open_finance", "nenhuma")


def carrega(caminho):
    """-> (dados | None, [problemas]). Arquivo ausente = (None, []) — o radar segue sem."""
    caminho = Path(caminho)
    if not caminho.exists():
        return None, []
    try:
        dados = json.loads(caminho.read_text(encoding="utf-8-sig"))
    except (json.JSONDecodeError, OSError, UnicodeDecodeError) as e:
        return None, [f"regulatorio.json não pôde ser lido ({e.__class__.__name__}) — calendário e "
                      f"exigências por segmento ficam de fora nesta execução."]
    problemas = []
    validos = []
    for i, e in enumerate(dados.get("calendario") or [], 1):
        falta = [k for k in ("tema", "obrigacao", "prazo", "norma", "url") if not e.get(k)]
        cond = ((e.get("aplica_a") or {}).get("condicao") or "nenhuma")
        try:
            dt.date.fromisoformat(str(e.get("prazo")))
        except ValueError:
            falta.append("prazo AAAA-MM-DD")
        if not str(e.get("url", "")).startswith("https://"):
            falta.append("url oficial (https)")
        if cond not in CONDICOES:
            falta.append(f"condicao em {CONDICOES}")
        if falta:
            problemas.append(f"regulatorio.json, item {i} do calendário ignorado: falta {', '.join(falta)}")
        else:
            validos.append(e)
    dados["calendario"] = validos
    return dados, problemas


def regras_segmento(dados):
    """{(de, para): [mudanças com confiança alta/média]}."""
    out = {}
    for t in (dados or {}).get("segmentos") or []:
        mud = [m for m in t.get("mudancas") or []
               if m.get("confianca") in ("alta", "media") and m.get("texto") and m.get("norma")]
        if mud:
            out[(t.get("de"), t.get("para"))] = mud
    return out


def tipos_regulados(dados):
    """Tipos que seguem a segmentação/regras prudenciais próprias do BCB (Res. BCB 436/2024)."""
    return (dados or {}).get("tipos_regulados_bcb") or {}


def aplica(linha, regra):
    a = regra.get("aplica_a") or {}
    tipos, segs = a.get("tipos") or [], a.get("segmentos") or []
    cond = a.get("condicao") or "nenhuma"
    if tipos and linha.get("Tipo de entidade (BCB)") not in tipos:
        return False
    if segs and gatilhos._seg(linha) not in segs:
        return False
    if cond == "participa_pix" and not linha.get("Participa do Pix"):
        return False
    if cond == "open_finance" and linha.get("Open Finance") != "Sim":
        return False
    return True


def descreve(regra):
    a = regra.get("aplica_a") or {}
    partes = [", ".join(a.get("tipos") or []) or "todos os tipos",
              ("segmentos " + ", ".join(a.get("segmentos"))) if a.get("segmentos") else "",
              {"participa_pix": "que participam do Pix", "open_finance": "no diretório do Open Finance"}
              .get(a.get("condicao") or "", "")]
    return " · ".join(p for p in partes if p)


def calendario(linhas, hoje, dados):
    """Uma linha por prazo ainda não vencido, com o tamanho do público afetado na base."""
    out = []
    for e in (dados or {}).get("calendario") or []:
        prazo = dt.date.fromisoformat(e["prazo"])
        if prazo < hoje:
            continue
        afetadas = [l for l in linhas if aplica(l, e)]
        no_perfil = [l for l in afetadas if not gatilhos.fora_do_perfil(l)]
        parcial = e.get("alcance") != "total"
        out.append({
            "Prazo": prazo.strftime("%d/%m/%Y"), "Dias até o prazo": (prazo - hoje).days,
            "Tema": e["tema"], "Obrigação": e["obrigacao"], "Aplica a": descreve(e),
            # "no recorte" e não "afetadas": quando o alcance é parcial (só quem presta o
            # serviço, apuração no conglomerado...) o número é um teto, não o público exato
            "Instituições no recorte": len(afetadas),
            "No recorte, fora de S1/S2 e de sistema cooperativo": len(no_perfil),
            "Alcance": ("parte do recorte: " + (e.get("motivo_alcance") or "ver nota")) if parcial
                       else "todas do recorte",
            "Produto Matera": e.get("produto_matera", ""), "Norma": e["norma"], "Fonte": e["url"],
            "Confiança": e.get("confianca", ""), "Nota": e.get("nota", ""),
        })
    return sorted(out, key=lambda r: r["Dias até o prazo"])


def dias_desde_revisao(dados, hoje):
    try:
        return (hoje - dt.date.fromisoformat(str((dados or {}).get("revisado_em")))).days
    except ValueError:
        return None
