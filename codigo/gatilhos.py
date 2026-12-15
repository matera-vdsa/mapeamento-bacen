# -*- coding: utf-8 -*-
"""Gatilhos de prospecção para o SDR: listas com o FATO, a FONTE e uma abertura sugerida.

Por que existe: a pontuação diz QUEM priorizar; os gatilhos dizem POR QUE LIGAR AGORA, com um
fato público e verificável que o SDR pode citar na primeira frase. Toda frase aqui é montada
só com dado da planilha — nada de afirmação sobre a Matera ou sobre clientes.

Gatilhos (cada um uma função):
  subiu_de_segmento        IF.data: subiu de segmento nos últimos 12 meses (nova exigência)
  pix_indireto_grande      SPI + chaves: participante indireto com base grande
  ondas_de_credito         ranking de juros: quem começou uma linha e quem tem perfil para começar
  cooperativas_de_porte    cooperativa singular sem grande sistema, ativo >= R$ 300 mi
  pedidos_em_analise       fila de autorização: pedidos do ICP (antes de existir a instituição)
  mudanca_de_grupo         IF.data: trocou de conglomerado/líder; cadastro: trocou de razão social
  consolidacao_cooperativas saídas de cooperativas por sistema e UF (o BCB não publica quem
                           incorporou quem — fica explícito)
"""
import datetime as dt
import re

import juros_modalidades
import pontuacao

COLUNAS = ["Gatilho", "Conta", "CNPJ raiz", "Tipo", "UF", "Produto", "Pontuação", "Fato",
           "Fonte", "Abertura sugerida", "Site"]
TIPOS_DE_SISTEMA = ("Banco Múltiplo Cooperativo", "Confederação de Serviços")
AREA = {"Core": "a plataforma de core", "Crédito": "a operação de crédito",
        "Digital Twin": "o processamento transacional", "Pagamentos": "a operação de Pix e pagamentos",
        "RegTech": "o reporte regulatório", "Cash Management": "a gestão de caixa dos clientes PJ"}
ORDEM_SEG = {"S1": 1, "S2": 2, "S3": 3, "S4": 4, "S5": 5}
CHAVES_PIX_GRANDE = 100_000
ATIVO_COOP_DE_PORTE = 300          # R$ mi
MIN_INICIOS_ONDA = 3               # instituições que começaram a linha em 12 meses
# famílias de modalidades (texto do BCB sem acento): quem opera uma irmã e não opera a da
# onda tem a estrutura de originação/cobrança daquele público e é o próximo candidato
FAMILIAS = {
    "consignado": ("consignado privado", "consignado inss", "consignado publico"),
    "capital de giro PJ": ("capital de giro", "desconto de duplicatas", "antecipacao de faturas",
                           "conta garantida", "vendor"),
}
MESES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]


def _num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _br(n):
    return f"{n:,.0f}".replace(",", ".")


# partículas que ficam em minúscula no meio do nome (português e as de nomes estrangeiros comuns)
_PARTICULAS = {"de", "da", "do", "das", "dos", "e", "em", "na", "no", "nas", "nos", "para", "por",
               "com", "a", "o", "as", "os", "ao", "aos", "à", "às", "of", "and", "the", "del", "la", "y"}


_VOGAIS = set("AEIOUYÁÉÍÓÚÂÊÎÔÛÃÕÀÜaeiouyáéíóúâêîôûãõàü")


def titulo_pt(n):
    """'BANCO DO ESTADO DE SERGIPE' -> 'Banco do Estado de Sergipe' (a 1ª palavra fica maiúscula);
    palavra sem vogal é sigla e fica como veio: 'BTG PACTUAL' -> 'BTG Pactual', 'XYZ DTVM'."""
    orig = str(n or "").split(" ")
    tit = str(n or "").title().split(" ")
    out = []
    for i, (o, t) in enumerate(zip(orig, tit)):
        letras = [c for c in o if c.isalpha()]
        if len(letras) >= 2 and not _VOGAIS.intersection(letras):
            out.append(o)
        elif i and t.lower() in _PARTICULAS:
            out.append(t.lower())
        else:
            out.append(t)
    return " ".join(out)


def _curto(nome):
    n = re.split(r" - | S\.?A\.?(?:\s|$)|\bS/A\b| LTDA", nome or "")[0]
    n = re.sub(r"\s+", " ", n).strip()
    return (titulo_pt(n) if n.isupper() else n)[:60]


_FEMININOS = ("Cooperativa", "Sociedade", "Instituição", "Instituicao", "Agência", "Agencia",
              "Companhia", "Caixa", "Associação", "Associacao", "Corretora", "Distribuidora",
              "Financeira", "Administradora", "Confederação", "Central")


def _quem(nome):
    """'o Banco Honda', 'o Paraná Banco', 'a Cooperativa X', 'a Midway' (empresa)."""
    n = _curto(nome)
    palavras = n.split()
    if palavras and ("Banco" in (palavras[0], palavras[-1]) or palavras[0] in ("BNDES", "Bndes", "Bank")):
        return f"o {n}"
    return f"a {n}"


def modalidade_curta(rotulo):
    """'Crédito pessoal consignado público - Prefixado (PF)' -> 'crédito pessoal consignado público'."""
    s = re.sub(r"\s*\((PF|PJ)\)\s*$", "", str(rotulo or ""))
    s = re.sub(r"\s+-\s+(Prefixado|Pós-fixado|Pos-fixado|Flutuante).*$", "", s, flags=re.I)
    return (s[:1].lower() + s[1:]).strip()


# assunto da pergunta: o do FATO citado (citar crédito e perguntar de reporte regulatório soa
# desconexo); eventos sem assunto próprio usam o produto mais aderente
ASSUNTO_DO_EVENTO = {
    "Entrou em modalidade de crédito nova": "Crédito", "Novo participante do Pix": "Pagamentos",
    "Publicou API no Open Finance": "Pagamentos", "Entrou no Open Finance": "Pagamentos",
    "Mudança de segmento (IF.data)": "RegTech", "Mudança de segmento (lista oficial)": "RegTech",
}


def _seg(linha):
    return pontuacao.segmento_do_perfil(linha)


def _de_sistema(linha):
    return (linha.get("Tipo de entidade (BCB)") in TIPOS_DE_SISTEMA
            or linha.get("Classe da cooperativa") in ("Central", "Confederação")
            or (linha.get("Classe da cooperativa") == "Singular"
                and not str(linha.get("Sistema cooperativo") or "").startswith("Nenhum")
                and bool(linha.get("Sistema cooperativo"))))


def fora_do_perfil(linha):
    """Mesmo corte das Contas da semana: S1/S2 (stack próprio) e sistema cooperativo
    (a plataforma é decidida pela central/confederação)."""
    return _seg(linha) in ("S1", "S2") or _de_sistema(linha)


def mes_ano(anomes):
    s = str(anomes or "")
    return f"{MESES[int(s[4:6]) - 1]}/{s[:4]}" if len(s) == 6 and s.isdigit() else s


def abertura(fato, produto):
    """Primeira frase do SDR: o fato com a fonte embutida e uma pergunta aberta sobre a área
    do produto. Sem adjetivo e sem promessa (tom Matera)."""
    return f"Vi {fato}. Como vocês estão pensando {AREA.get(produto, 'essa frente')}?"


def _linha(gatilho, l, produto, fato, fonte, abertura_txt):
    return {"Gatilho": gatilho, "Conta": l.get("Nome", ""), "CNPJ raiz": l.get("CNPJ raiz", ""),
            "Tipo": l.get("Tipo de entidade (BCB)", ""), "UF": l.get("UF", ""), "Produto": produto,
            "Pontuação": l.get(f"Score {produto}", ""), "Fato": fato, "Fonte": fonte,
            "Abertura sugerida": abertura_txt, "Site": l.get("Site", "")}


# ---------------------------------------------------------------------------- gatilhos
def subiu_de_segmento(linhas, migracoes, hoje, regras_segmento=None, tipos_regulados=None):
    """Migração MAIS RECENTE de cada instituição nos últimos 12 meses, se for subida. Quem
    chega a S1/S2 fica de fora (entrou em conglomerado grande — caso Avenue)."""
    por_cnpj = {l["CNPJ raiz"]: l for l in linhas if l.get("CNPJ raiz")}
    corte = (hoje - dt.timedelta(days=365)).strftime("%Y-%m")
    vistos, out = set(), []
    for m in migracoes:                      # mais recente primeiro
        c = m.get("CNPJ raiz")
        if not c or c in vistos or m.get("Trimestre", "") < corte:
            continue
        vistos.add(c)
        de, para = m.get("De"), m.get("Para")
        if not (ORDEM_SEG.get(para, 9) < ORDEM_SEG.get(de, 0)) or para in ("S1", "S2"):
            continue
        l = por_cnpj.get(c)
        if not l or fora_do_perfil(l):
            continue
        nivel = str(l.get("Nível dos indicadores") or "")
        do_grupo = nivel.startswith("Conglomerado") and "só esta" not in nivel
        regulado_bcb = tipos_regulados or {}
        if l.get("Tipo de entidade (BCB)") in (regulado_bcb.get("tipos") or []):
            # IP, corretoras, DTVM, câmbio e consórcio: desde 2025 fora das Res. CMN 4.557/4.606
            # (Res. CMN 5.194/2024) — citar as exigências do CMN seria afirmar regra errada
            implicacao, normas = regulado_bcb["texto"], [regulado_bcb["norma"]]
        else:
            mudancas = (regras_segmento or {}).get((de, para)) or []
            implicacao = ("; ".join(x["texto"].rstrip(".") for x in mudancas[:2]) if mudancas
                          else "muda o conjunto de exigências prudenciais (Res. CMN 4.553/2017)")
            normas = sorted({x["norma"] for x in mudancas[:2]}) or ["Res. CMN 4.553/2017"]
        fato = (f"passou de {de} para {para} no IF.data ({m['Trimestre']})"
                + (" — segmento do conglomerado" if do_grupo else "") + f": {implicacao}")
        out.append(_linha("Subiu de segmento", l, "RegTech", fato,
                          f"IF.data (BCB), trimestre {m['Trimestre']}; {', '.join(normas)} — conferir na norma",
                          abertura(f"no IF.data que {_quem(l['Nome'])} passou de {de} para {para}",
                                   "RegTech")))
    return sorted(out, key=lambda r: -(r["Pontuação"] or 0))


def pix_indireto_grande(linhas, pix_map, db_pix, db_chaves):
    out = []
    for l in linhas:
        c = l.get("CNPJ raiz")
        px = pix_map.get(c) or {}
        chaves = _num(l.get("Chaves Pix (qtd)")) or 0
        if (px.get("tipoParticipanteSpi") != "IDRT" or chaves < CHAVES_PIX_GRANDE
                or fora_do_perfil(l)):
            continue
        fato = (f"participa do Pix como indireto (liquida por outra instituição) com "
                f"{_br(chaves)} chaves registradas")
        out.append((chaves, _linha("Pix indireto com base grande", l, "Pagamentos", fato,
                                   f"Participantes do SPI (BCB), {db_pix}; chaves Pix (BCB), {db_chaves}",
                                   abertura(f"na lista do SPI que {_quem(l['Nome'])} participa do Pix "
                                            f"como indireto, com {_br(chaves)} chaves", "Pagamentos"))))
    return [r for _, r in sorted(out, key=lambda x: -x[0])]          # maior base primeiro


def _familia(rotulo_norm):
    for nome, trechos in FAMILIAS.items():
        if any(t in rotulo_norm for t in trechos):
            return nome, next(t for t in trechos if t in rotulo_norm)
    return None, None


def ondas_de_credito(linhas, juros_atuais, juros_novas, periodo_txt):
    """Onda = modalidade de uma família que >= 3 instituições começaram em 12 meses. Lista
    quem começou e quem opera uma modalidade irmã mas ainda não a da onda."""
    if not juros_atuais:
        return []
    por_cnpj = {l["CNPJ raiz"]: l for l in linhas if l.get("CNPJ raiz")}
    norm = juros_modalidades._sem_acento
    inicios = {}                              # trecho da onda -> {cnpj}
    for c, mods in juros_novas.items():
        for m in mods:
            fam, trecho = _familia(norm(m))
            if fam:
                inicios.setdefault((fam, trecho), set()).add(c)
    out = []
    for (fam, trecho), quem in sorted(inicios.items()):
        if len(quem) < MIN_INICIOS_ONDA:
            continue
        irmas = [t for t in FAMILIAS[fam] if t != trecho]
        for c in sorted(quem):
            l = por_cnpj.get(c)
            if l and not fora_do_perfil(l):
                mods = ", ".join(sorted(modalidade_curta(m) for m in juros_novas[c] if trecho in norm(m)))
                out.append(_linha(f"Onda de crédito: {trecho} (começou)", l, "Crédito",
                                  f"começou a conceder {mods} nos últimos 12 meses — "
                                  f"{len(quem)} instituições começaram essa linha",
                                  f"Ranking de taxas de juros (BCB), {periodo_txt}",
                                  abertura(f"no ranking de taxas do BCB que {_quem(l['Nome'])} "
                                           f"começou a conceder {trecho}", "Crédito")))
        for c, mods in sorted(juros_atuais.items()):
            if c in quem:
                continue
            nm = [norm(m) for m in mods]
            if any(trecho in m for m in nm):
                continue
            tem = sorted({t for t in irmas for m in nm if t in m})
            l = por_cnpj.get(c)
            if tem and l and not fora_do_perfil(l):
                out.append(_linha(f"Onda de crédito: {trecho} (perfil para começar)", l, "Crédito",
                                  f"opera {', '.join(tem)} mas não {trecho}, que {len(quem)} "
                                  f"instituições começaram a conceder em 12 meses",
                                  f"Ranking de taxas de juros (BCB), {periodo_txt}",
                                  abertura(f"no ranking de taxas do BCB que {_quem(l['Nome'])} "
                                           f"concede {tem[0]}, e que {len(quem)} instituições "
                                           f"começaram {trecho} no último ano", "Crédito")))
    return sorted(out, key=lambda r: (r["Gatilho"], -(r["Pontuação"] or 0)))


def cooperativas_de_porte(linhas, db_ifdata):
    out = []
    for l in linhas:
        ativo = _num(l.get("Ativo total (R$ mi)"))
        if (l.get("Classe da cooperativa") != "Singular" or ativo is None or ativo < ATIVO_COOP_DE_PORTE
                or not str(l.get("Sistema cooperativo") or "").startswith("Nenhum")):
            continue
        yoy = _num(l.get("Carteira YoY (%)"))
        fato = (f"cooperativa singular sem grande sistema identificado, ativo R$ {_br(ativo)} mi"
                + (f", carteira {yoy:+.0f}% em 12 meses" if yoy is not None else "")
                + (f", {_seg(l)}" if _seg(l) else ""))
        out.append((ativo, _linha("Cooperativa independente de porte", l, "Core", fato,
                                  f"IF.data (BCB), {mes_ano(db_ifdata)}; sistema inferido do cadastro BCB",
                                  abertura(f"no IF.data que {_quem(l['Nome'])} tem ativo de "
                                           f"R$ {_br(ativo)} mi"
                                           + (f" e carteira {yoy:+.0f}% em 12 meses" if yoy is not None else ""),
                                           "Core"))))
    return [r for _, r in sorted(out, key=lambda x: -x[0])]          # maior ativo primeiro


def pedidos_em_analise(processos, estados, eh_icp, fit, nome_pedido, eh_pf, ligados, db_processos,
                       segmento_excluido):
    """Pedidos do ICP em análise, com a data em que o RADAR viu o pedido pela primeira vez
    (o BCB deixa a data de protocolo vazia em quase todos)."""
    visto = {}
    for e in estados:
        for pe in (e.get("processos") or {}):
            visto.setdefault(str(pe), e.get("data", ""))
    out = []
    for p in processos:
        seg = (p.get("SegmentoPretendido") or "").strip()
        if not seg or segmento_excluido in seg or not eh_icp(seg) or eh_pf(p):
            continue
        pe, nome = str(p.get("NumeroPE")), nome_pedido(p)
        desde = visto.get(pe, "")
        produto = (fit(seg) or "").split(" / ")[0].replace(" (coop)", "") or "Core"
        grupo = ligados.get(p.get("NomeInteressado") or "", "")
        if len(grupo.replace(" ", "")) < 5 and " " not in grupo:
            grupo = ""                     # prefixo curto ("UP") não sustenta vínculo de grupo
        fato = (f"pedido de autorização como {seg} em análise no BCB (PE {pe})"
                + (f"; visto pelo radar desde {desde[8:10]}/{desde[5:7]}/{desde[:4]}" if desde else "")
                + (f"; mesmo prefixo de nome de instituição já autorizada ({grupo})" if grupo else ""))
        out.append({"Gatilho": "Pedido de licença em análise", "Conta": nome,
                    "CNPJ raiz": (re.sub(r"\D", "", str(p.get("CNPJInteressado") or ""))[:8]),
                    "Tipo": f"pedido: {seg}", "UF": "", "Produto": produto, "Pontuação": "",
                    "Fato": fato, "Fonte": f"Processos de autorização em aberto (BCB), base {db_processos}",
                    "Abertura sugerida": abertura(f"que {_quem(nome)} tem pedido de autorização "
                                                  f"como {seg} em análise no Banco Central", produto),
                    "Site": "", "_desde": desde})
    out.sort(key=lambda r: r["_desde"], reverse=True)
    for r in out:
        r.pop("_desde")
    return out


def mudanca_de_grupo(linhas, ifd_atual, ifd_anterior, nomes_congl, db_atual, db_anterior,
                     razao_social_janela):
    """Troca de conglomerado prudencial ou de líder entre os 2 últimos trimestres do IF.data
    (dado oficial), e troca de razão social nos últimos 180 dias. Mudança de grupo costuma
    acompanhar troca de controle — o fato é a mudança; o controle, o SDR confirma."""
    por_cnpj = {l["CNPJ raiz"]: l for l in linhas if l.get("CNPJ raiz")}
    nome_de = {c: l.get("Nome", "") for c, l in por_cnpj.items()}
    out = []
    if ifd_atual and ifd_anterior:
        for c, l in por_cnpj.items():
            a, b = ifd_anterior.get(c), ifd_atual.get(c)
            if not a or not b or fora_do_perfil(l):
                continue
            ca, cb = a.get("CodConglomeradoPrudencial") or "", b.get("CodConglomeradoPrudencial") or ""
            la, lb = a.get("CnpjInstituicaoLider") or "", b.get("CnpjInstituicaoLider") or ""
            if ca == cb and (not la or not lb or la == lb):
                continue

            def grupo(cod, lider):
                if not cod:
                    return "nenhum conglomerado"
                return (nomes_congl.get(cod) or f"conglomerado {cod}") + (
                    f", líder {_curto(nome_de.get(lider) or lider)}" if lider else "")
            # o que mudou, com a palavra certa: a abertura não pode dizer "trocou de
            # conglomerado" quando só o líder do mesmo conglomerado mudou (caso Listo)
            if ca and cb and ca == cb:
                o_que = "teve troca de líder no conglomerado prudencial"
            elif ca and cb:
                o_que = "passou para outro conglomerado prudencial"
            elif cb:
                o_que = "passou a integrar um conglomerado prudencial"
            else:
                o_que = "deixou de integrar um conglomerado prudencial"
            fato = (f"{o_que}: no IF.data, de {grupo(ca, la)} ({mes_ano(db_anterior)}) para "
                    f"{grupo(cb, lb)} ({mes_ano(db_atual)})")
            produto = l.get("Produto mais aderente") or "Core"
            out.append(_linha("Mudou de grupo (IF.data)", l, produto, fato,
                              f"IF.data cadastro (BCB), {mes_ano(db_anterior)} e {mes_ano(db_atual)}",
                              abertura(f"no IF.data que {_quem(l['Nome'])} {o_que} no último "
                                       f"trimestre", produto)))
    for c, evs in (razao_social_janela or {}).items():
        l = por_cnpj.get(c)
        if not l or fora_do_perfil(l):
            continue
        e = max(evs, key=lambda x: x["data"])
        produto = l.get("Produto mais aderente") or "Core"
        out.append(_linha("Mudou de razão social (180 d)", l, produto,
                          f"trocou de razão social em {e['data'].strftime('%d/%m/%Y')} "
                          f"({e.get('detalhe', '')})",
                          "Cadastro de entidades (BcBase/BCB), detectado pelo radar",
                          abertura(f"no cadastro do Banco Central que {_quem(l['Nome'])} mudou de "
                                   f"razão social", produto)))
    return out


def consolidacao_cooperativas(estados, hoje, autorizadas_hoje, sistema_de, dias=180):
    """Cooperativas que deixaram o cadastro de autorizadas nos últimos `dias`, por sistema e
    UF. Não é lista de contas: o BCB não publica quem incorporou quem."""
    limite = (hoje - dt.timedelta(days=dias)).isoformat()
    saidas = {}
    for ant, atu in zip(estados, estados[1:]):
        if atu.get("data", "") <= limite:
            continue
        sit = atu.get("situacao_saidas") or {}
        for c in set(ant.get("autorizadas") or {}) - set(atu.get("autorizadas") or {}):
            v = ant["autorizadas"][c]
            if (v.get("tipo") != "Cooperativa de Crédito" or c in autorizadas_hoje
                    or "integridade" in str(sit.get(c, ""))):
                continue
            sistema = v.get("sistema") if "sistema" in v else sistema_de(c, v.get("nome", ""))
            chave = (sistema or "sem grande sistema", v.get("uf") or "UF não informada")
            saidas.setdefault(chave, []).append((atu.get("data", ""), v.get("nome", "")))
    out = []
    for (sistema, uf), itens in sorted(saidas.items(), key=lambda kv: -len(kv[1])):
        nomes = "; ".join(f"{_curto(n)} ({d[8:10]}/{d[5:7]})" for d, n in sorted(itens))
        out.append({"Gatilho": "Consolidação de cooperativas (180 d)",
                    "Conta": f"{len(itens)} cooperativa(s) {sistema} — {uf}", "CNPJ raiz": "",
                    "Tipo": "Cooperativa de Crédito", "UF": uf, "Produto": "Core", "Pontuação": "",
                    "Fato": f"deixaram o cadastro de autorizadas: {nomes}",
                    "Fonte": "Cadastro de entidades (BcBase/BCB). O BCB não publica quem incorporou "
                             "quem: a incorporadora costuma ser do mesmo sistema e região — confirmar",
                    "Abertura sugerida": "", "Site": ""})
    return out


# ---------------------------------------------------------------------------- contas da semana
FATO_DO_EVENTO = {
    "Nova autorizada": "no cadastro do Banco Central que {n} recebeu autorização",
    "Nova autorizada (já operava no Pix)": "no cadastro do Banco Central que {n} recebeu autorização",
    "Começou a operar": "no cadastro do Banco Central que {n} passou a operar",
    "Novo participante do Pix": "na lista de participantes do Pix que {n} entrou no Pix",
    "Entrou no Open Finance": "no diretório do Open Finance que {n} entrou no Open Finance",
    "Novo pedido em análise": "que {n} tem pedido de nova licença em análise no Banco Central",
}


def _fato_do_evento(e, nome):
    cat, det = e["categoria"], str(e.get("detalhe") or "")
    n = _quem(nome)
    if cat == "Mudou de tipo de licença" and "→" in det:
        de, para = [x.strip() for x in det.split(" | ")[0].split("→")]
        return f"no cadastro do Banco Central que {n} passou de {de} para {para}"
    if cat.startswith("Mudança de segmento") and "→" in det:
        de, para = [x.strip() for x in det.split(" — ")[0].split("→")]
        return f"no IF.data que {n} passou de {de} para {para}"
    if cat == "Publicou API no Open Finance" and det:
        return f"no diretório do Open Finance que {n} publicou {det.split(',')[0].strip()}"
    if cat == "Entrou em modalidade de crédito nova" and det:
        return (f"no ranking de taxas do BCB que {n} começou a conceder "
                f"{modalidade_curta(det.split(',')[0].strip())}")
    modelo = FATO_DO_EVENTO.get(cat)
    return modelo.format(n=n) if modelo else ""


def ficha(linha, nome_lider=""):
    """5 linhas para o SDR ler antes de ligar (a linha da planilha tem ~50 colunas)."""
    ativo, carteira = _num(linha.get("Ativo total (R$ mi)")), _num(linha.get("Carteira de crédito (R$ mi)"))
    yoy = _num(linha.get("Carteira YoY (%)"))
    lider = str(linha.get("CNPJ raiz do líder") or "")
    sis = str(linha.get("Sistema cooperativo") or "")
    if sis and not sis.startswith("Nenhum") and linha.get("Classe da cooperativa") == "Singular":
        decide = f"sistema {sis} (central/confederação influenciam a plataforma)"
    elif lider and lider != linha.get("CNPJ raiz"):
        decide = f"grupo — líder {_curto(nome_lider) or lider}"
    else:
        decide = "a própria instituição"
    porte = " · ".join(x for x in (
        f"ativo R$ {_br(ativo)} mi" if ativo is not None else "",
        (f"carteira R$ {_br(carteira)} mi" + (f" ({yoy:+.0f}% a/a)" if yoy is not None else ""))
        if carteira is not None else "", _seg(linha)) if x) or "sem dado de porte no IF.data"
    pix = linha.get("Participa do Pix") or "não"
    chaves = _num(linha.get("Chaves Pix (qtd)"))
    of = linha.get("Open Finance") or "não"
    mods = [m for m in str(linha.get("Modalidades de crédito (BCB)") or "").split("; ") if m]
    novas = [m for m in str(linha.get("Modalidade de crédito nova (12 meses)") or "").split("; ") if m]
    return "\n".join([
        f"Quem decide: {decide}",
        f"Porte: {porte}",
        f"Pix: {pix}" + (f", {_br(chaves)} chaves" if chaves else "") + f" · Open Finance: {of}",
        f"Crédito (ranking BCB): {len(mods)} modalidade(s)" + (f"; nova: {novas[0]}" if novas else ""),
        f"Sinais (180 d): {linha.get('Eventos recentes (180 d)') or '—'}",
    ])


def enriquece_contas(contas, por_cnpj, eventos_por_cnpj, db_ifdata, teto_crescimento=300):
    """Acrescenta Ficha, Abertura sugerida e Fonte às Contas da semana."""
    for c in contas:
        l = por_cnpj.get(c.get("CNPJ raiz")) or {}
        evs = sorted(eventos_por_cnpj.get(c.get("CNPJ raiz"), []), key=lambda e: e["data"], reverse=True)
        com_fato = next(((e, f) for e in evs if (f := _fato_do_evento(e, l.get("Nome", "")))), (None, ""))
        evento, fato = com_fato
        yoy = _num(l.get("Carteira YoY (%)"))
        numero = (f", e que a carteira de crédito cresceu {yoy:.0f}% em 12 meses (IF.data "
                  f"{mes_ano(db_ifdata)})" if yoy is not None and 20 <= yoy <= teto_crescimento else "")
        lider = l.get("CNPJ raiz do líder")
        c["Ficha"] = ficha(l, (por_cnpj.get(lider) or {}).get("Nome", ""))
        assunto = ASSUNTO_DO_EVENTO.get((evento or {}).get("categoria"), c.get("Produto sugerido"))
        c["Abertura sugerida"] = abertura(fato + numero, assunto) if fato else ""
        c["Fonte"] = "; ".join(sorted({x for x in (
            "cadastro BCB" if "cadastro" in fato else "", "SPI/BCB" if "Pix" in fato else "",
            "diretório Open Finance" if "Open Finance" in fato else "",
            "ranking de juros BCB" if "ranking" in fato else "",
            f"IF.data {mes_ano(db_ifdata)}" if ("IF.data" in fato or numero) else "") if x}))
    return contas
