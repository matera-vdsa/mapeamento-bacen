# -*- coding: utf-8 -*-
"""Pontuação de 0 a 100 por produto Matera e a lista "Contas da semana".

Por que existe: a coluna "Fit Matera" é um mapa fixo tipo -> produtos. Ela diz O QUE vender
para cada tipo de instituição, mas não ordena ninguém — em 30/11/2026 indicava Core para 888
das 1.740 autorizadas, inclusive 524 cooperativas de sistemas que usam o core da própria
central. A pontuação diz QUEM priorizar, e mostra o porquê.

Origem das regras: testadas na planilha de 30/11/2026 (protótipo da reanálise, com
perturbação aleatória de ±30% nos pesos para checar a estabilidade do topo do ranking).
São heurística de marketing, NÃO dado do BCB — os pesos estão nas tabelas abaixo para
serem ajustados com o retorno qualitativo do time de vendas. Não calibrar com dado de CRM
(decisão do dono: não cruzar com a carteira de clientes da Matera).
"""

PRODUTOS = ["Core", "Crédito", "Digital Twin", "Pagamentos", "RegTech", "Cash Management"]

BANCOS = ("Banco Múltiplo", "Banco Comercial", "Caixa Econômica", "Associação de Poupança")
TIPOS_DE_SISTEMA_COOP = ("Banco Múltiplo Cooperativo", "Confederação de Serviços")

# pontos-base por tipo de instituição (prefixo do tipo do BCB -> pontos)
BASE_CREDITO = {
    "Sociedade de Crédito Direto": 30, "Sociedade de Empréstimo entre Pessoas": 30,
    "Sociedade de Crédito, Financiamento": 30, "Sociedade de Crédito ao Microempreendedor": 25,
    "Companhia Hipotecária": 20, "Agência de Fomento": 20, "Banco de Desenvolvimento": 15,
    "Sociedade de Arrendamento": 10,
}
BASE_DIGITAL_TWIN = {
    "Instituição de Pagamento": 30, "Sociedade de Crédito Direto": 25, "Banco de Câmbio": 30,
    "Sociedade Corretora de Câmbio": 15, "Sociedade de Empréstimo entre Pessoas": 15,
    "Sociedade Prestadora de Serviços de Ativos Virtuais": 35,
}
BASE_PAGAMENTOS = {
    "Instituição de Pagamento": 25, "Sociedade de Crédito Direto": 25,
    "Sociedade de Crédito, Financiamento": 15, "Sociedade de Empréstimo": 10,
}
TIPOS_REGTECH = (
    "Sociedade de Crédito", "Sociedade de Empréstimo", "Instituição de Pagamento",
    "Sociedade Distribuidora", "Sociedade Corretora", "Agência de Fomento", "Banco de Câmbio",
    "Banco de Investimento", "Sociedade de Arrendamento", "Companhia Hipotecária",
)

# redutores: contas que dificilmente compram (stack próprio, decisão de plataforma no sistema)
REDUTOR_S1, REDUTOR_S2 = 0.2, 0.5
REDUTOR_SISTEMA_COOP = 0.25
REDUTOR_MEMBRO_NAO_LIDER = 0.5
# cooperativa singular pequena: sem isto as 210 independentes tinham piso estrutural de 40-45
# pontos, inclusive as de R$ 1 mi (174 com ativo abaixo de R$ 50 mi ou sem dado)
REDUTOR_COOP_PEQUENA, ATIVO_COOP_PEQUENA = 0.6, 50
REDUTOR_COOP_ASSOCIACAO_RESTRITA = 0.8          # empregados ou servidores
TETO_CRESCIMENTO_PADRAO = 300
CHAVES_VAREJO = 10_000                          # abaixo disso o banco não tem varejo no Pix                   # mesmo padrão do config.json do gerador

ORDEM_SEGMENTO = {"S1": 1, "S2": 2, "S3": 3, "S4": 4, "S5": 5}


def segmento_do_perfil(linha):
    """O segmento que vale para o perfil, a pontuação e a ficha: o MAIS ALTO entre a lista
    oficial e o IF.data. As duas fontes são do BCB, mas saem em datas diferentes — em
    14/12/2026 a lista oficial era de junho/2026 e o IF.data de 09/2026: o Banco C6 já era
    S2 no IF.data, ainda S3 na lista, e entrou como conta nº 1 da semana sem o redutor de S2.
    Pelo mais alto, quem sobe para S1/S2 sai do perfil assim que uma das fontes mostrar."""
    segs = [s for s in (linha.get("Segmento individual (lista oficial)"),
                        linha.get("Segmento do conglomerado (IF.data)")) if s in ORDEM_SEGMENTO]
    return min(segs, key=ORDEM_SEGMENTO.get) if segs else ""


def _num(x):
    return x if isinstance(x, (int, float)) and not isinstance(x, bool) else None


def _comeca(tipo, prefixos):
    return next((v for k, v in prefixos.items() if tipo.startswith(k)), 0)


def _fmt_mi(v):
    return f"R$ {v:,.0f} mi".replace(",", ".")


def contexto_da_linha(linha, eventos=None, membros_do_grupo=0, subiu_segmento="",
                      pix_tipo="", modalidades_novas=None, pedido_nova_licenca="",
                      pix_ok=True, teto_crescimento=TETO_CRESCIMENTO_PADRAO, chaves_ok=True):
    """Junta, para uma linha da aba Autorizadas, os sinais que não estão nas colunas."""
    return {
        "eventos": eventos or [],                 # [{"data", "categoria", "detalhe"}] da janela
        "membros_do_grupo": membros_do_grupo,     # quantas autorizadas têm esta como líder
        "subiu_segmento": subiu_segmento,         # ex.: "S5->S4 em 2026-03" (últimos 12 meses)
        "pix_tipo": pix_tipo,                     # "Direto" / "Indireto" / ""
        "modalidades_novas": sorted(modalidades_novas or []),
        "pedido_nova_licenca": pedido_nova_licenca,  # segmento pretendido de pedido em aberto
        # Pix fora do ar não pode virar "fora do Pix" para 1.193 contas
        "pix_ok": pix_ok,
        "chaves_ok": chaves_ok,
        # acima disso o crescimento é reorganização societária, não sinal (como no ranking)
        "teto_crescimento": teto_crescimento,
    }


def pontua(linha, ctx):
    """-> {produto: (pontos 0-100, porquê)} para uma linha da aba Autorizadas."""
    t = linha.get("Tipo de entidade (BCB)") or ""
    classe = linha.get("Classe da cooperativa") or ""
    categoria = linha.get("Categoria da cooperativa") or ""
    sistema = linha.get("Sistema cooperativo") or ""
    if sistema.startswith("Nenhum"):        # "Nenhum grande sistema identificado"
        sistema = ""
    seg = segmento_do_perfil(linha)
    teto = ctx.get("teto_crescimento", TETO_CRESCIMENTO_PADRAO)

    def plausivel(v):
        return v if v is not None and v <= teto else None

    ativo = _num(linha.get("Ativo total (R$ mi)"))
    carteira = _num(linha.get("Carteira de crédito (R$ mi)"))
    cart_yoy = plausivel(_num(linha.get("Carteira YoY (%)")))
    ativo_yoy = plausivel(_num(linha.get("Ativo YoY (%)")))
    chaves = _num(linha.get("Chaves Pix (qtd)")) or 0
    clientes_yoy = plausivel(_num(linha.get("Clientes de crédito YoY (%)")))
    pj_micro = _num(linha.get("PJ micro e pequena (% da carteira PJ)"))
    basileia = _num(linha.get("Índice de Basileia (%)"))
    cnpj8 = linha.get("CNPJ raiz") or ""
    lider = linha.get("CNPJ raiz do líder") or ""
    no_pix = bool(linha.get("Participa do Pix"))
    sem_atividade = linha.get("Situação") == "Autorizada sem Atividade"
    nao_lider = bool(lider) and lider != cnpj8
    # Indicador publicado no nível do conglomerado é do GRUPO: só pontua a instituição da
    # linha quando é dela mesma ou quando ela lidera o grupo (e o porquê diz "do grupo").
    nivel = linha.get("Nível dos indicadores") or ""
    ind_proprio = nivel.startswith("Instituição") or "só esta instituição" in nivel
    if not ind_proprio and nao_lider:
        clientes_yoy = pj_micro = basileia = None
    do_grupo = "" if ind_proprio else " (do grupo)"

    coop = t == "Cooperativa de Crédito"
    entidade_de_sistema = (t in TIPOS_DE_SISTEMA_COOP
                           or (coop and classe in ("Central", "Confederação")))
    coop_independente = coop and classe == "Singular" and not sistema
    coop_de_sistema = coop and classe == "Singular" and bool(sistema)
    banco = any(t.startswith(b) for b in BANCOS) and not entidade_de_sistema

    cats = {e.get("categoria") for e in ctx.get("eventos", [])}
    # "novo" só com EVENTO: "Autorizada sem Atividade" sozinha marcava como recém-autorizada
    # IPs paradas desde julho. A regularização de quem já operava no Pix não é operação nova.
    novo = bool(cats & {"Nova autorizada", "Começou a operar"})
    regularizou = "Nova autorizada (já operava no Pix)" in cats
    # "fora do Pix" só é lacuna para quem opera conta de varejo (IP, SCD, cooperativa) e está
    # operando — banco de atacado, SCFI e SEP não precisam do Pix; conta parada também não
    conta_transacional = coop or t.startswith(("Instituição de Pagamento",
                                               "Sociedade de Crédito Direto"))
    fora_do_pix = (ctx.get("pix_ok", True) and not no_pix and conta_transacional
                   and (not sem_atividade or novo))
    mudou_licenca = "Mudou de tipo de licença" in cats
    entrou_pix = "Novo participante do Pix" in cats
    publicou_api = "Publicou API no Open Finance" in cats
    modalidades_novas = ctx.get("modalidades_novas") or []

    P, W = {}, {}

    def soma(produto, pontos, porque):
        if pontos:
            P[produto] = P.get(produto, 0) + pontos
            W.setdefault(produto, []).append(porque)

    # ------------------------------------------------------------------ Core
    if coop_independente:
        soma("Core", 35, "cooperativa singular sem grande sistema")
        soma("Core", 10 if categoria in ("Plena", "Clássica") else 0, f"categoria {categoria}")
        if ativo:
            soma("Core", 25 if ativo >= 1000 else 18 if ativo >= 300 else 10 if ativo >= 100
                 else 3 if ativo >= 30 else 0, f"ativo {_fmt_mi(ativo)}")
    elif banco:
        soma("Core", 30, t)
        if ativo:
            if ativo > 30000:
                soma("Core", -10, "ativo acima de R$ 30 bi (stack próprio provável)")
            else:
                soma("Core", 20 if ativo >= 500 else 8, f"ativo {_fmt_mi(ativo)}")
        # banco sem varejo (fora do Pix ou com poucas chaves): estrangeiro de atacado, cativo
        # de montadora/indústria, de câmbio. Também compra core, mas depois do banco de varejo
        # (91 dos 113 bancos fora de S1/S2 em 04/12/2026, 62 deles com Core >= 55)
        # só com Pix e chaves sadios: fonte fora do ar faria todo banco parecer "sem varejo"
        if (ctx.get("pix_ok", True) and ctx.get("chaves_ok", True)
                and (not no_pix or chaves < CHAVES_VAREJO)):
            soma("Core", -15, "banco sem varejo no Pix (fora do Pix ou com poucas chaves)")
        soma("Core", {"S3": 10, "S4": 15, "S5": 8}.get(seg, 0), f"segmento {seg}")
    elif t.startswith(("Agência de Fomento", "Banco de Desenvolvimento")):
        soma("Core", 20, t)
    if P.get("Core"):
        if cart_yoy is not None and cart_yoy >= 20:
            soma("Core", 10, f"carteira +{cart_yoy:.0f}% a/a")
        if novo:
            soma("Core", 10, "recém-autorizada ou começando a operar")
        if mudou_licenca:
            soma("Core", 10, "mudou de licença")

    # ------------------------------------------------------------------ Crédito
    b = _comeca(t, BASE_CREDITO)
    if banco:
        b = 25
    if coop_independente:
        b = 25
    if coop_de_sistema:
        b = 5
    if b:
        soma("Crédito", b, t if not coop else ("cooperativa sem grande sistema"
                                               if coop_independente else "cooperativa de sistema"))
        if carteira:
            soma("Crédito", 15 if 50 <= carteira <= 20000 else 8 if carteira < 50 else 5,
                 f"carteira {_fmt_mi(carteira)}")
        if cart_yoy is not None and carteira and carteira >= 50:
            soma("Crédito", 25 if cart_yoy >= 50 else 18 if cart_yoy >= 20 else 6 if cart_yoy >= 0
                 else 0, f"carteira {cart_yoy:+.0f}% a/a")
        # acima de 500% é quase sempre reorganização do grupo, não crescimento
        if clientes_yoy is not None and clientes_yoy >= 20:
            soma("Crédito", 10, f"clientes de crédito +{clientes_yoy:.0f}% a/a{do_grupo}")
        if modalidades_novas:
            soma("Crédito", 15, "começou a operar " + ", ".join(modalidades_novas[:2]).lower())
        if novo:
            soma("Crédito", 15, "recém-autorizada ou começando a operar")
        if mudou_licenca:
            soma("Crédito", 10, "mudou de licença")

    # ------------------------------------------------------------------ Digital Twin
    b = _comeca(t, BASE_DIGITAL_TWIN)
    if banco and seg in ("S4", "S5", ""):
        b = 15
    if b:
        soma("Digital Twin", b, t)
        soma("Digital Twin", 20 if chaves >= 1_000_000 else 12 if chaves >= 100_000
             else 5 if chaves >= 10_000 else 0, f"{chaves:,.0f} chaves Pix".replace(",", "."))
        if ativo_yoy is not None and ativo_yoy >= 30:
            soma("Digital Twin", 15, f"ativo +{ativo_yoy:.0f}% a/a")
        if novo:
            soma("Digital Twin", 15, "recém-autorizada ou começando a operar")
        if entrou_pix:
            soma("Digital Twin", 10, "entrou no Pix")
        if ctx.get("pix_tipo") == "Direto":
            soma("Digital Twin", 5, "Pix direto")
        if ativo and ativo >= 30000:
            soma("Digital Twin", -20, "ativo acima de R$ 30 bi (stack próprio provável)")

    # ------------------------------------------------------------------ Pagamentos
    b = _comeca(t, BASE_PAGAMENTOS)
    if banco:
        b = 20
    if coop_independente:
        b = 25
    if coop_de_sistema:
        b = 3
    if b:
        soma("Pagamentos", b, t if not coop else ("cooperativa sem grande sistema"
                                                  if coop_independente else "cooperativa de sistema"))
        # SCFI e SEP não oferecem conta: estar fora do Pix não é lacuna para elas
        if fora_do_pix:
            soma("Pagamentos", 20, "fora do Pix")
        elif ctx.get("pix_ok", True) and ctx.get("pix_tipo") == "Indireto":
            soma("Pagamentos", 15, "Pix indireto (depende de liquidante)")
            if chaves >= 100_000:
                soma("Pagamentos", 10, "indireto com base relevante de chaves")
        if publicou_api:
            soma("Pagamentos", 10, "publicou API nova no Open Finance")
        if novo:
            soma("Pagamentos", 15, "recém-autorizada ou começando a operar")
        if ativo and ativo >= 100:
            soma("Pagamentos", 5, f"ativo {_fmt_mi(ativo)}")

    # ------------------------------------------------------------------ RegTech
    b = 0
    if banco:
        b = 25
    elif coop_independente:
        b = 20
    elif t.startswith(TIPOS_REGTECH):
        b = 12
    elif coop_de_sistema:
        b = 3
    if b:
        soma("RegTech", b, t if not coop else ("cooperativa sem central de sistema"
                                               if coop_independente else "cooperativa de sistema"))
        soma("RegTech", {"S3": 20, "S4": 15, "S5": 5, "S2": 5}.get(seg, 0), f"segmento {seg}")
        if ctx.get("subiu_segmento"):
            soma("RegTech", 25, "subiu de segmento " + ctx["subiu_segmento"])
        if ctx.get("membros_do_grupo", 0) >= 3:
            soma("RegTech", 10, f"líder de conglomerado com {ctx['membros_do_grupo']} instituições")
        if basileia is not None and basileia < 13:
            soma("RegTech", 5, f"Basileia {basileia:.1f}%{do_grupo} (pouca folga de capital)")
        if novo:
            soma("RegTech", 10, "recém-autorizada ou começando a operar")
        if mudou_licenca:
            soma("RegTech", 15, "mudou de licença")
        if ativo and ativo >= 1000:
            soma("RegTech", 5, f"ativo {_fmt_mi(ativo)}")

    # ------------------------------------------------------------------ Cash Management
    atividade = linha.get("Atividade (IF.data)") or ""
    b = 0
    if "relevância em PJ" in atividade:
        b = 30
    elif banco:
        b = 15
    if b:
        soma("Cash Management", b, atividade or t)
        if carteira:
            soma("Cash Management", 15 if 100 <= carteira <= 30000 else 5,
                 f"carteira {_fmt_mi(carteira)}")
        if pj_micro is not None and pj_micro >= 40:
            soma("Cash Management", 10, f"{pj_micro:.0f}% da carteira PJ em micro e pequenas{do_grupo}")
        if cart_yoy is not None and cart_yoy >= 20:
            soma("Cash Management", 10, f"carteira +{cart_yoy:.0f}% a/a")
        soma("Cash Management", {"S3": 10, "S4": 10, "S5": 5}.get(seg, 0), f"segmento {seg}")

    # ------------------------------------------------------------------ pedido de licença nova
    # Instituição já autorizada pedindo outra licença: é a mudança de licença ANTES de
    # acontecer (ex.: em 30/11/2026, Dock IP pedindo licença de SEP).
    pedido = ctx.get("pedido_nova_licenca") or ""
    pl = pedido.lower()                     # o BCB escreve "Empréstimo Entre Pessoas"
    if pedido:
        if any(k in pl for k in ("empréstimo entre pessoas", "crédito direto",
                                 "crédito, financiamento", "banco")):
            soma("Crédito", 15, f"pediu licença de {pedido}")
            soma("RegTech", 15, f"pediu licença de {pedido}")
        if any(k in pl for k in ("pagamento", "ativos virtuais")):
            soma("Digital Twin", 15, f"pediu licença de {pedido}")

    if regularizou:
        soma("RegTech", 15, "recebeu autorização do BCB depois de já operar no Pix")

    # ------------------------------------------------------------------ redutores
    fator, motivos = 1.0, []
    if seg == "S1":
        fator *= REDUTOR_S1
        motivos.append("S1 (x0,2)")
    elif seg == "S2":
        fator *= REDUTOR_S2
        motivos.append("S2 (x0,5)")
    if coop_de_sistema or entidade_de_sistema:
        fator *= REDUTOR_SISTEMA_COOP
        motivos.append(f"sistema cooperativo {sistema}".strip() + " (x0,25)")
    if nao_lider:
        fator *= REDUTOR_MEMBRO_NAO_LIDER
        motivos.append("membro não líder de conglomerado (x0,5)")
    if coop and classe == "Singular":
        if ativo is None or ativo < ATIVO_COOP_PEQUENA:
            fator *= REDUTOR_COOP_PEQUENA
            motivos.append(f"cooperativa pequena: ativo abaixo de R$ {ATIVO_COOP_PEQUENA} mi "
                           f"ou não publicado (x0,6)")
        if "Empregados" in (linha.get("Tipo da cooperativa") or ""):
            fator *= REDUTOR_COOP_ASSOCIACAO_RESTRITA
            motivos.append("cooperativa de empregados ou servidores (x0,8)")

    resultado = {}
    for p in PRODUTOS:
        # limita a 100 ANTES do redutor: assim o redutor vale de verdade (uma conta S2 com
        # 130 pontos brutos não pode chegar a 65)
        pts = max(0, round(min(100, P.get(p, 0)) * fator))
        porque = "; ".join(x for x in W.get(p, []) if x)
        if motivos and P.get(p):
            porque += " | redutor: " + ", ".join(motivos)
        resultado[p] = (pts, porque)
    return resultado


def melhor_produto(scores):
    """(produto, pontos, porquê) do produto de maior pontuação; ("", 0, "") se tudo zero."""
    produto, (pts, porque) = max(scores.items(), key=lambda kv: kv[1][0])
    return (produto, pts, porque) if pts > 0 else ("", 0, "")


# ---------------------------------------------------------------- Contas da semana

GANCHOS = {
    "Nova autorizada": "acabou de ser autorizada: está montando a operação e escolhendo a plataforma",
    "Começou a operar": "começou a operar: a operação vai escalar sobre a stack que escolher agora",
    "Mudou de tipo de licença": "mudou de licença: novas obrigações regulatórias e novos produtos",
    "Novo participante do Pix": "entrou no Pix: a operação de pagamentos está crescendo",
    "Entrou no Open Finance": "entrou no Open Finance: integração e dados viram prioridade",
    "Publicou API no Open Finance": "publicou API nova no Open Finance",
    "Mudança de segmento (IF.data)": "mudou de segmento prudencial: muda o nível de exigência do BCB",
    "Mudança de segmento (lista oficial)": "mudou de segmento prudencial: muda o nível de exigência do BCB",
    "Entrou em modalidade de crédito nova": "começou a oferecer uma linha de crédito nova",
    "Novo pedido em análise": "pediu uma licença nova ao BCB: vai precisar de operação e conformidade para ela",
    "Nova autorizada (já operava no Pix)": "regularizou a licença no BCB: passa a ter reporte e "
                                           "conformidade de instituição autorizada",
}
PONTUACAO_MINIMA = 40


def contas_da_semana(linhas, scores_por_cnpj, eventos_por_cnpj, hoje, n=10, dias=90):
    """As n contas com sinal recente E aderência a algum produto — o 'por onde começar' do SDR.

    Fora da lista: S1 e S2 (stack próprio), entidades de sistema cooperativo e contas sem
    nenhum produto acima de PONTUACAO_MINIMA. Ordem: evento mais recente primeiro (o momento
    da abordagem vale mais que o porte), depois a pontuação.
    """
    import datetime as dt
    limite = hoje - dt.timedelta(days=dias)
    candidatas = []
    for linha in linhas:
        c = linha.get("CNPJ raiz") or ""
        evs = [e for e in eventos_por_cnpj.get(c, []) if e["data"] > limite]
        if not c or not evs:
            continue
        seg = segmento_do_perfil(linha)
        if seg in ("S1", "S2"):
            continue
        if linha.get("Salesforce"):          # cliente ou em negociação: não é prospecção
            continue
        tipo = linha.get("Tipo de entidade (BCB)") or ""
        if tipo in TIPOS_DE_SISTEMA_COOP or linha.get("Classe da cooperativa") in ("Central", "Confederação"):
            continue
        produto, pts, porque = melhor_produto(scores_por_cnpj.get(c, {}))
        if pts < PONTUACAO_MINIMA:
            continue
        recente = max(evs, key=lambda e: e["data"])
        ativo = _num(linha.get("Ativo total (R$ mi)")) or 0
        candidatas.append((recente["data"], pts, len({e["categoria"] for e in evs}), ativo,
                           linha, produto, porque, evs, recente))
    # desempate por número de sinais e porte (antes era a ordem alfabética)
    candidatas.sort(key=lambda x: x[:4], reverse=True)

    saida = []
    for data, pts, _n_sinais, _ativo, linha, produto, porque, evs, recente in candidatas[:n]:
        quando = "; ".join(f"{e['categoria']} ({e['data'].strftime('%d/%m')})"
                           for e in sorted(evs, key=lambda e: e["data"], reverse=True))
        saida.append({
            "Conta": linha.get("Nome", ""),
            "CNPJ raiz": linha.get("CNPJ raiz", ""),
            "Tipo": linha.get("Tipo de entidade (BCB)", ""),
            "UF": linha.get("UF", ""),
            "Produto sugerido": produto,
            "Pontuação": pts,
            "Por que agora": quando,
            "Gancho de abordagem": GANCHOS.get(recente["categoria"], recente["categoria"]),
            "Por que este produto": porque,
            "Site": linha.get("Site", ""),
        })
    return saida
