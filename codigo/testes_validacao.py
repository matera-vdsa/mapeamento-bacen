# -*- coding: utf-8 -*-
"""
Bateria de validação do Radar BACEN
====================================
Roda contra a planilha mais recente e valida em 7 camadas:
  A. Integridade   — CNPJs com dígito verificador válido, sem duplicatas, domínios corretos
  B. Consistência  — cruzamentos entre abas batem (Pix, Open Finance, coops, conglomerados, visão geral)
  C. Fonte ao vivo — amostra re-baixada das APIs do BCB e comparada campo a campo
  D. Âncoras       — fatos conhecidos do mercado (Itaú S1, CNPJ do Nubank, 6 conglomerados S1...)
  E. Caça a erros  — regressões de bugs já vistos (zeros à esquerda, nome de PF, eventos duplos)
  F. Abas e pisos  — Novidades, resumo, fila, dicionário, Leia-me e preenchimento das colunas
  G. Priorização   — pontuação, contas da semana, série histórica e os módulos de dados novos
  H. Gatilhos      — gatilhos para o SDR, fichas e calendário regulatório
  I. E-mail        — o que mudou desde o último e-mail: contas, gatilhos, prazos, memória, anexos
  J. Normas        — normas novas do BCB conferidas na busca de normas ao vivo
  K. Salesforce    — clientes e negociações fora da prospecção, alertas e faxina (pasta crm, relida aqui)
  L. Funil         — contas que o e-mail mostrou x oportunidades no Salesforce

Uso: python testes_validacao.py
Saída: relatório PASS/FAIL por teste + detalhes de cada divergência encontrada.
"""

import collections
import datetime as dt
import json
import random
import sys
from pathlib import Path

import requests
from openpyxl import load_workbook

# console do Windows costuma ser cp1252 — não deixa um caractere derrubar o relatório
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

PASTA = Path(__file__).resolve().parent
if PASTA.name == "codigo":
    PASTA = PASTA.parent
OLINDA = "https://olinda.bcb.gov.br/olinda/servico"
HEADERS = {"User-Agent": "matera-radar-bacen-testes/1.0"}

RESULTADOS = []


def teste(nome, ok, detalhe=""):
    RESULTADOS.append((nome, ok, detalhe))
    status = "PASS" if ok else "FAIL"
    print(f"[{status}] {nome}" + (f" — {detalhe}" if detalhe and not ok else ""))


def fetch(url, params):
    r = requests.get(url, params=params, timeout=300, headers=HEADERS)
    r.raise_for_status()
    return r.json()


def le_aba(wb, nome):
    ws = wb[nome]
    linhas = list(ws.values)
    cols = list(linhas[0])
    return [dict(zip(cols, l)) for l in linhas[1:]]


def dv_cnpj_ok(cnpj14):
    """Valida os 2 dígitos verificadores de um CNPJ de 14 dígitos."""
    c = [int(x) for x in cnpj14]
    for n_dig, pesos in ((12, [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]),
                         (13, [6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2])):
        s = sum(a * b for a, b in zip(c[:n_dig], pesos))
        dv = 0 if s % 11 < 2 else 11 - s % 11
        if c[n_dig] != dv:
            return False
    return True


def main():
    xlsxs = sorted((PASTA / "relatorios").glob("mapeamento-bacen-*.xlsx"))
    if not xlsxs:
        raise SystemExit("Nenhuma planilha encontrada em relatorios\\ — rode o radar primeiro.")
    arq = xlsxs[-1]
    print(f"Validando: {arq.name}\n")
    wb = load_workbook(arq, read_only=False, data_only=True)

    aut = le_aba(wb, "Autorizadas")
    pix = le_aba(wb, "Participantes do Pix")
    of = le_aba(wb, "Open Finance")
    coops = le_aba(wb, "Cooperativas")
    congl = le_aba(wb, "Conglomerados")
    mig = le_aba(wb, "Migrações de segmento")
    regimes = le_aba(wb, "Regimes especiais")
    visao = le_aba(wb, "Visão geral")
    proc = le_aba(wb, "Em autorização")

    # ================= A. INTEGRIDADE =================
    print("--- A. Integridade dos dados")

    cnpjs14 = [str(a["CNPJ"] or "").replace(".", "").replace("/", "").replace("-", "")
               for a in aut]
    com14 = [c for c in cnpjs14 if len(c) == 14 and c.isdigit()]
    invalidos = [c for c in com14 if not dv_cnpj_ok(c)]
    teste("A1 dígito verificador de CNPJ válido em todas as linhas",
          not invalidos, f"{len(invalidos)} inválidos: {invalidos[:5]}")

    err = [a["Nome"] for a, c in zip(aut, cnpjs14)
           if len(c) == 14 and str(a["CNPJ raiz"] or "") != c[:8]]
    teste("A2 CNPJ raiz == 8 primeiros dígitos do CNPJ", not err, str(err[:5]))

    dup = len(com14) - len(set(com14))
    teste("A3 nenhum CNPJ duplicado na aba Autorizadas", dup == 0, f"{dup} duplicatas")

    segs_validos = {"S1", "S2", "S3", "S4", "S5", None, ""}
    err = [(a["Nome"], a[c]) for a in aut
           for c in ("Segmento individual (lista oficial)", "Segmento do conglomerado (IF.data)")
           if a[c] not in segs_validos]
    teste("A4 segmentos só contêm S1–S5 ou vazio", not err, str(err[:5]))

    tcb_validos = {"B1", "B2", "B3S", "B3C", "B4", "N1", "N2", "N3", "N4", None, ""}
    err = [(a["Nome"], a["Tipo consolidado (Tcb)"]) for a in aut
           if a["Tipo consolidado (Tcb)"] not in tcb_validos]
    teste("A5 Tcb só contém códigos conhecidos", not err, str(err[:5]))

    sit_ok = {"Autorizada em Atividade", "Autorizada sem Atividade"}
    err = [a["Nome"] for a in aut if a["Situação"] not in sit_ok]
    teste("A6 aba Autorizadas só tem situações autorizadas", not err, str(err[:5]))

    err = [a["Nome"] for a in aut
           if isinstance(a["Ativo total (R$ mi)"], (int, float)) and a["Ativo total (R$ mi)"] < 0]
    teste("A7 nenhum ativo total negativo", not err, str(err[:5]))

    err = [m for m in mig if m["De"] == m["Para"] or m["De"] not in segs_validos
           or m["Para"] not in segs_validos]
    teste("A8 migrações: De != Para e valores válidos", not err, str(err[:3]))
    err = [m["Trimestre"] for m in mig
           if not (len(str(m["Trimestre"])) == 7 and str(m["Trimestre"])[5:] in ("03", "06", "09", "12"))]
    teste("A9 migrações: trimestres no formato AAAA-MM válido", not err, str(err[:5]))

    # ================= B. CONSISTÊNCIA ENTRE ABAS =================
    print("--- B. Consistência entre abas")

    pix_cnpjs = {str(p["CNPJ raiz"]).zfill(8) for p in pix}
    aut_por_cnpj = {str(a["CNPJ raiz"] or "").zfill(8): a for a in aut if a["CNPJ raiz"]}
    # nota: linhas sem CNPJ raiz (raríssimo — entidade sem CNPJ na base BCB) ficam
    # fora dos cruzamentos por definição, então ficam fora destes checks também
    # a coluna vale "Sim" ou "Agendado (dd/mm/aaaa)" — as duas significam "consta no SPI"
    err = [a["Nome"] for a in aut if a["CNPJ raiz"]
           and bool(a["Participa do Pix"]) != (str(a["CNPJ raiz"]).zfill(8) in pix_cnpjs)]
    teste("B1 flag 'Participa do Pix' bate com a aba do Pix (ida e volta)", not err, str(err[:5]))

    err = []
    for p in pix:
        c = str(p["CNPJ raiz"]).zfill(8)
        if c in aut_por_cnpj:
            a = aut_por_cnpj[c]
            va, vp = a["Chaves Pix (qtd)"], p["Chaves Pix (qtd)"]
            if (va or 0) != (vp or 0):
                err.append((p["Nome"], va, vp))
    teste("B2 chaves Pix idênticas nas duas abas", not err, str(err[:3]))

    # B3 confronta o diretório OFICIAL (fonte independente), derivando a raiz do
    # RegistrationNumber — comparar a flag com a própria coluna da aba seria vácuo:
    # as duas saem do mesmo campo, então o teste passaria mesmo com o join errado.
    try:
        of_live = requests.get("https://data.directory.openbankingbrasil.org.br/participants",
                               timeout=300, headers=HEADERS).json()
    except (requests.RequestException, ValueError):
        of_live = None
    if not of_live:
        teste("B3 flag 'Open Finance' == diretório oficial", False, "diretório indisponível agora")
    else:
        import re as _re
        raizes_live = {_re.sub(r"\D", "", str(o.get("RegistrationNumber") or ""))[:8]
                       for o in of_live}
        raizes_live = {r for r in raizes_live if len(r) == 8}
        esperado = {c for c in raizes_live if c in aut_por_cnpj}
        marcado = {str(a["CNPJ raiz"]).zfill(8) for a in aut
                   if a["CNPJ raiz"] and a["Open Finance"] == "Sim"}
        faltando = sorted(esperado - marcado)
        sobrando = sorted(marcado - raizes_live)
        teste("B3 flag 'Open Finance' == diretório oficial (por RegistrationNumber)",
              not faltando and not sobrando,
              f"{len(faltando)} sem marcar: {[aut_por_cnpj[c]['Nome'][:28] for c in faltando[:4]]} | "
              f"{len(sobrando)} marcados a mais: {sobrando[:4]}")
        # e a aba não pode ter CNPJ raiz colapsado no do Banco do Brasil
        colapsadas = [o["Organização"] for o in of
                      if str(o["CNPJ raiz"]).zfill(8) == "00000000"
                      and "BANCO DO BRASIL" not in str(o["Organização"]).upper()]
        teste("B3b nenhuma organização do Open Finance com CNPJ raiz colapsado em 00000000",
              not colapsadas, f"{len(colapsadas)}: {colapsadas[:4]}")

    coops_aut = [a for a in aut if a["Tipo de entidade (BCB)"] == "Cooperativa de Crédito"]
    teste("B4 nº de cooperativas: aba Cooperativas == Autorizadas filtrada",
          len(coops) == len(coops_aut), f"aba={len(coops)} vs filtro={len(coops_aut)}")

    # conglomerados: ativo somado == soma dos membros na Autorizadas
    err = []
    for g in congl[:40]:  # top 40 por ativo
        cod = g["Código"]
        soma = sum(a["Ativo total (R$ mi)"] for a in aut
                   if a["Conglomerado prudencial"] == cod
                   and isinstance(a["Ativo total (R$ mi)"], (int, float)))
        declarado = g["Ativo somado dos membros (R$ mi)"] or 0
        if abs(soma - declarado) > max(1.0, declarado * 0.001):
            err.append((g["Conglomerado (IF.data)"], round(soma, 1), declarado))
    teste("B5 ativo dos conglomerados == soma dos membros (top 40)", not err, str(err[:3]))

    kv = {v["Indicador"]: v["Valor"] for v in visao if v["Bloco"] == "Números-chave"}
    checks = [("Instituições autorizadas", len(aut)),
              ("Pedidos de autorização em análise", len(proc)),
              ("Participantes do Pix", len(pix)),
              ("Organizações no Open Finance", len(of)),
              ("Instituições em regime especial", len(regimes))]
    err = [(k, kv.get(k), real) for k, real in checks if kv.get(k) != real]
    teste("B6 números-chave da Visão geral == contagens reais", not err, str(err))

    reg_ok = {"Em Intervenção", "Em Liquidação Extrajudicial", "Em Liquidação Ordinária",
              "Em Administração Especial Temporária", "Em Falência", "Paralisada"}
    err = [r["Nome"] for r in regimes if r["Situação"] not in reg_ok]
    teste("B7 aba Regimes especiais só tem situações de regime", not err, str(err[:5]))
    inter = {str(r["CNPJ raiz"]).zfill(8) for r in regimes} & set(aut_por_cnpj)
    teste("B8 nenhuma instituição ao mesmo tempo autorizada e em regime especial",
          not inter, str(list(inter)[:5]))

    # singulares recebem o fit de cooperativa; centrais e confederações decidem a
    # plataforma das singulares do sistema e não podem sair como alvo de Core
    err = [(a["Nome"], a.get("Classe da cooperativa")) for a in coops_aut
           if not a.get("Classe da cooperativa")
           or (a["Classe da cooperativa"] == "Singular"
               and a["Fit Matera (heurística)"] != "Core (coop) / Crédito / Pagamentos")
           or (a["Classe da cooperativa"] in ("Central", "Confederação")
               and not str(a["Fit Matera (heurística)"]).startswith("Avaliar caso a caso"))]
    bancos_sistema = [a["Nome"] for a in aut if a["Tipo de entidade (BCB)"] == "Banco Múltiplo Cooperativo"
                      and "Core" in str(a["Fit Matera (heurística)"])]
    teste("B9 fit respeita a classe da cooperativa e não aponta Core para entidades de sistema",
          not err and not bancos_sistema, f"cooperativas: {err[:4]} | bancos de sistema: {bancos_sistema}")

    # ================= C. REVERIFICAÇÃO CONTRA AS APIs (AO VIVO) =================
    print("--- C. Reverificação contra as fontes ao vivo (aguarde ~1 min)")

    hoje = dt.date.today()
    ent = fetch(f"{OLINDA}/BcBase/versao/v2/odata/EntidadesSupervisionadas(dataBase=@dataBase)",
                {"@dataBase": f"'{hoje.strftime('%m-%d-%Y')}'", "$format": "json",
                 "$top": 200000})["value"]
    ent_por_cnpj8 = {}
    for e in ent:
        b = str(e.get("codigoCNPJ8") or "").strip()
        if b.isdigit():
            ent_por_cnpj8[b.zfill(8)] = e

    anomes = None
    with open(PASTA / "historico" / "ifdata-sr-cache.json", encoding="utf-8") as f:
        anomes = max(json.load(f)["quarters"])
    ifd = fetch(f"{OLINDA}/IFDATA/versao/v1/odata/IfDataCadastro(AnoMes=@AnoMes)",
                {"@AnoMes": anomes, "$format": "json", "$top": 200000})["value"]
    sys.path.insert(0, str(PASTA / "codigo"))
    import atualizar_mapeamento_bacen as _ger
    _ger.HIST_DIR = PASTA / "historico"
    _ger.REL_DIR = PASTA / "relatorios"
    n_td_c_fonte = sum(1 for r in ifd if r.get("Td") == "C")
    ifd, _n_recon, _ = _ger.completa_conglomerados(ifd, dict(_ger.carrega_nomes_conglomerados()))
    ifd_por_cnpj8 = {str(r["CodInst"]).zfill(8): r for r in ifd
                     if r.get("Td") == "I" and str(r["CodInst"]).isdigit()}
    ifd_por_cod = {r["CodInst"]: r for r in ifd}

    val = fetch(f"{OLINDA}/IFDATA/versao/v1/odata/IfDataValores(AnoMes=@AnoMes,"
                f"TipoInstituicao=@TipoInstituicao,Relatorio=@Relatorio)",
                {"@AnoMes": anomes, "@TipoInstituicao": 3, "@Relatorio": "'1'",
                 "$format": "json", "$top": 200000})["value"]
    val_por_cnpj8 = {}
    for r in val:
        c = str(r.get("CodInst") or "")
        if r.get("Saldo") is not None and c.isdigit():
            val_por_cnpj8.setdefault(c.zfill(8), {})[r["NomeColuna"]] = r["Saldo"]

    # Amostra ESTRATIFICADA. Uma amostra uniforme de 30 sobre 1.775 linhas (1,7%) numa
    # população em que 46% são S5 nunca sorteava instituição grande: Itaú, BB e Caixa —
    # justamente as que vão para o dashboard e para as apresentações — nunca tinham
    # ativo, carteira, PL e YoY reverificados contra a fonte.
    com_cnpj = [a for a in aut if a["CNPJ raiz"]]
    com_ativo_ord = sorted((a for a in com_cnpj
                            if isinstance(a["Ativo total (R$ mi)"], (int, float))),
                           key=lambda x: -x["Ativo total (R$ mi)"])
    amostra, vistos = [], set()

    def _junta(linhas):
        for a in linhas:
            chave = str(a["CNPJ raiz"])
            if chave not in vistos:
                vistos.add(chave)
                amostra.append(a)

    _junta(com_ativo_ord[:15])                                    # as 15 maiores por ativo
    for seg in ("S1", "S2", "S3", "S4", "S5"):                    # 3 de cada segmento
        _junta([a for a in com_cnpj
                if a["Segmento do conglomerado (IF.data)"] == seg][:3])
    # seed ROTATIVO pela data da planilha: ao longo das semanas a cobertura aleatória
    # varre a base inteira em vez de repetir sempre as mesmas 30 linhas
    random.seed(arq.stem)
    resto = [a for a in com_cnpj if str(a["CNPJ raiz"]) not in vistos]
    _junta(random.sample(resto, min(10, len(resto))))
    print(f"    (amostra estratificada: {len(amostra)} instituições — 15 maiores + "
          f"3 por segmento + 10 rotativas)")

    err = []
    for a in amostra:
        c = str(a["CNPJ raiz"]).zfill(8)
        e = ent_por_cnpj8.get(c)
        if not e:
            err.append((a["Nome"], "não achado na BcBase"))
            continue
        if (e.get("nomeEntidadeInteresse") or "") != a["Nome"]:
            err.append((a["Nome"], f"nome difere: {e.get('nomeEntidadeInteresse')}"))
        if (e.get("nomeDaUnidadeFederativa") or "") != (a["UF"] or ""):
            err.append((a["Nome"], f"UF difere: {e.get('nomeDaUnidadeFederativa')} vs {a['UF']}"))
        if (e.get("descricaoTipoEntidadeSupervisionada") or "") != (a["Tipo de entidade (BCB)"] or ""):
            err.append((a["Nome"], "tipo difere"))
    teste("C1 amostra de 30: nome/UF/tipo == BcBase ao vivo", not err, str(err[:3]))

    err = []
    for a in amostra:
        c = str(a["CNPJ raiz"]).zfill(8)
        row = ifd_por_cnpj8.get(c)
        sr_esperado = ""
        if row:
            sr_esperado = row.get("Sr") or ""
            if not sr_esperado and row.get("CodConglomeradoPrudencial"):
                cong = ifd_por_cod.get(row["CodConglomeradoPrudencial"])
                sr_esperado = (cong.get("Sr") if cong else "") or ""
        if (a["Segmento do conglomerado (IF.data)"] or "") != sr_esperado:
            err.append((a["Nome"], a["Segmento do conglomerado (IF.data)"], sr_esperado))
    teste("C2 amostra de 30: segmento IF.data == fonte ao vivo", not err, str(err[:3]))

    err = []
    for a in amostra:
        c = str(a["CNPJ raiz"]).zfill(8)
        v = val_por_cnpj8.get(c, {})
        for col_xlsx, col_api in (("Ativo total (R$ mi)", "Ativo Total"),
                                  ("Carteira de crédito (R$ mi)", "Carteira de Crédito"),
                                  ("Patrimônio líquido (R$ mi)", "Patrimônio Líquido"),
                                  ("Lucro líquido (R$ mi)", "Lucro Líquido")):
            xl, api = a[col_xlsx], v.get(col_api)
            api_mi = round(api / 1e6, 1) if isinstance(api, (int, float)) else None
            xl_norm = xl if isinstance(xl, (int, float)) else None
            if xl_norm != api_mi:
                err.append((a["Nome"], col_xlsx, xl, api_mi))
    teste("C3 amostra de 30: as 4 colunas financeiras == IF.data ao vivo (sem troca de colunas)",
          not err, str(err[:3]))

    # YoY recomputado do cache (valida que ativo/carteira não estão trocados)
    with open(PASTA / "historico" / "ifdata-valores-cache.json", encoding="utf-8") as f:
        vcache = json.load(f)
    ano_ant = str(int(anomes) - 100)
    err = []
    for a in amostra:
        c = str(a["CNPJ raiz"]).zfill(8)
        ant = vcache.get(ano_ant, {}).get(c)
        atu = val_por_cnpj8.get(c, {})
        for col, idx, col_api in (("Ativo YoY (%)", 0, "Ativo Total"),
                                  ("Carteira YoY (%)", 1, "Carteira de Crédito")):
            esperado = ""
            if ant and isinstance(atu.get(col_api), (int, float)) \
                    and isinstance(ant[idx], (int, float)) and ant[idx] > 1e6:
                esperado = round((atu[col_api] / ant[idx] - 1) * 100, 1)
            obtido = a[col] if a[col] is not None else ""
            if obtido != esperado:
                err.append((a["Nome"], col, obtido, esperado))
    teste("C4 amostra de 30: YoY recomputado == colunas (ativo e carteira não trocados)",
          not err, str(err[:3]))

    # SPI: ISPB == CNPJ[:8] (valida o join das chaves Pix)
    csv_ok = False
    for i in range(8):
        d = (hoje - dt.timedelta(days=i)).strftime("%Y%m%d")
        r = requests.get("https://www.bcb.gov.br/content/estabilidadefinanceira/spi/"
                         f"participantes-spi-{d}.csv", timeout=120, headers=HEADERS)
        if r.ok and ";" in r.text[:200]:
            import csv as csvmod, io
            rows = list(csvmod.DictReader(io.StringIO(r.text), delimiter=";"))
            err = [x["nomeParticipante"] for x in rows
                   if str(x["cnpj"])[:8] != str(x["participante"]).zfill(8)]
            teste("C5 SPI: ISPB == CNPJ raiz em 100% dos participantes (join de chaves seguro)",
                  not err, f"{len(err)} divergentes: {err[:3]}")
            csv_ok = True
            break
    if not csv_ok:
        teste("C5 SPI: ISPB == CNPJ raiz", False, "CSV indisponível agora")

    # ================= D. ÂNCORAS DE VERDADE CONHECIDA =================
    print("--- D. Âncoras de mercado")

    ancoras = {  # CNPJ raiz -> (nome contém, segmento IF.data esperado)
        "60701190": ("ITAÚ UNIBANCO S.A.", "S1"),
        "00000000": ("BANCO DO BRASIL", "S1"),
        "60746948": ("BRADESCO", "S1"),
        "90400888": ("SANTANDER", "S1"),
        "00360305": ("CAIXA", "S1"),
        "30306294": ("BTG PACTUAL", "S1"),
        "18236120": ("NU PAGAMENTOS", "S2"),
    }
    err = []
    for c, (nome, seg) in ancoras.items():
        a = aut_por_cnpj.get(c)
        if not a:
            err.append((nome, "não encontrado"))
        elif nome.split()[0] not in a["Nome"].upper():
            err.append((c, f"nome inesperado: {a['Nome']}"))
        elif a["Segmento do conglomerado (IF.data)"] != seg:
            err.append((a["Nome"], a["Segmento do conglomerado (IF.data)"], f"esperado {seg}"))
    teste("D1 âncoras: 6 grandes = S1, Nubank IP = S2, CNPJs corretos", not err, str(err))

    # conglomerados PRUDENCIAIS com Sr=S1 devem ser exatamente os 6 grandes. Desde
    # out-nov/2026 o BCB não publica os registros de grupo (Td='C'); o teste usa os
    # registros reconstruídos a partir dos membros — a mesma regra do gerador, validada
    # 131/131 contra o último gabarito oficial (segmento, nome e líder).
    cods_prudenciais = {r.get("CodConglomeradoPrudencial") for r in ifd
                        if r.get("CodConglomeradoPrudencial")}
    congl_s1 = sorted((r["NomeInstituicao"] or "").replace(" - PRUDENCIAL", "")
                      for r in ifd if r.get("Td") == "C" and r.get("Sr") == "S1"
                      and r["CodInst"] in cods_prudenciais)
    esperados = ["BB", "BRADESCO", "BTG PACTUAL", "CAIXA ECONÔMICA FEDERAL", "ITAU", "SANTANDER"]
    teste(f"D2 conglomerados prudenciais S1 == os 6 grandes "
          f"({'publicados pelo BCB' if n_td_c_fonte else 'reconstruídos dos membros'})",
          congl_s1 == esperados, f"encontrados: {congl_s1}")

    # D2b — a aba Conglomerados não pode PERDER informação que existe na fonte (foi o
    # sintoma visível quando o BCB tirou os registros de grupo: 130 linhas de "None").
    # Nome: sempre. Segmento: sempre que algum membro tem segmento — há grupos de
    # instituições de pagamento para os quais o próprio BCB não publica segmento.
    seg_dos_membros = {}
    for a in aut:
        cod = a.get("Conglomerado prudencial")
        if cod and a.get("Segmento do conglomerado (IF.data)"):
            seg_dos_membros[cod] = a["Segmento do conglomerado (IF.data)"]
    sem_nome = [c["Código"] for c in congl if not c["Conglomerado (IF.data)"]]
    perdeu_seg = [c["Código"] for c in congl
                  if not c["Segmento"] and c["Código"] in seg_dos_membros]
    sem_seg_na_fonte = sum(1 for c in congl if not c["Segmento"]
                           and c["Código"] not in seg_dos_membros)
    teste(f"D2b aba Conglomerados não perde nome nem segmento que existem na fonte "
          f"({sem_seg_na_fonte} grupo(s) sem segmento publicado pelo BCB)",
          not sem_nome and not perdeu_seg,
          f"sem nome: {sem_nome[:5]} | segmento perdido: {perdeu_seg[:5]}")

    grandes_pix = [a for c, a in aut_por_cnpj.items()
                   if c in ("60701190", "00000000", "60746948") and a["Participa do Pix"] != "Sim"]
    teste("D3 Itaú, BB e Bradesco participam do Pix", not grandes_pix,
          str([a["Nome"] for a in grandes_pix]))

    # D4 era um fato de mercado chumbado (Avenue: S4 individual, S1 conglomerado) e
    # envelheceu: na lista oficial de jun/2026 a Avenue já não aparece em separado.
    # A propriedade que importa é estrutural: as duas colunas vêm de fontes independentes,
    # então devem CONCORDAR quase sempre (se caírem, o cruzamento por nome está atribuindo
    # segmento errado) e DIVERGIR às vezes (se nunca divergirem, uma copia a outra).
    ambos = [a for a in aut if a["Segmento individual (lista oficial)"]
             and a["Segmento do conglomerado (IF.data)"]]
    iguais = sum(1 for a in ambos if a["Segmento individual (lista oficial)"]
                 == a["Segmento do conglomerado (IF.data)"])
    concord = iguais / max(1, len(ambos))
    teste(f"D4 as duas visões de segmento são independentes e coerentes "
          f"({concord * 100:.1f}% de concordância em {len(ambos)}, {len(ambos) - iguais} divergências)",
          len(ambos) >= 500 and concord >= 0.95 and iguais < len(ambos),
          "concordância baixa = cruzamento atribuindo segmento errado; 100% = uma coluna copia a outra")

    # D5: regressão total do cruzamento por nome — recomputa o algoritmo a partir
    # das abas e exige que a coluna da planilha seja idêntica ao recomputado.
    from atualizar_mapeamento_bacen import cruza_segmentacao, _normaliza_nome
    seg_of = le_aba(wb, "Segmentação oficial (site)")
    ativas_min = [{"cnpj8": str(a["CNPJ raiz"] or "").zfill(8) if a["CNPJ raiz"] else "",
                   "nome": a["Nome"], "sigla": a["Sigla"] or "",
                   "fantasia": a["Nome fantasia"] or ""} for a in aut]
    mapa, _ = cruza_segmentacao(
        [{"Nome (como publicado)": s["Nome (como publicado)"], "Segmento": s["Segmento"]}
         for s in seg_of], ativas_min, ifd_por_cod)
    err = [(a["Nome"], a["Segmento individual (lista oficial)"], mapa.get(str(a["CNPJ raiz"] or "").zfill(8), ""))
           for a in aut if a["CNPJ raiz"]
           and (a["Segmento individual (lista oficial)"] or "") !=
               mapa.get(str(a["CNPJ raiz"]).zfill(8), "")]
    teste("D5 cruzamento por nome: coluna da planilha == algoritmo recomputado", not err, str(err[:3]))

    # D6: partição sem perda — todo nome oficial ou gerou match ou está em Não cruzados
    nc = le_aba(wb, "Não cruzados")
    nomes_nc = {n["Nome (como publicado)"] for n in nc}
    _, nc_recalc = cruza_segmentacao(
        [{"Nome (como publicado)": s["Nome (como publicado)"], "Segmento": s["Segmento"]}
         for s in seg_of], ativas_min, ifd_por_cod)
    teste("D6 partição: nomes oficiais não cruzados == aba Não cruzados (nenhum nome sumiu)",
          {n["Nome (como publicado)"] for n in nc_recalc} == nomes_nc,
          f"aba={len(nomes_nc)} recalc={len(nc_recalc)}")

    # D7 — o histórico de migrações tem de refletir a fonte ATUAL. O BCB revisa trimestres
    # antigos: em nov/2026 um terço das migrações do cache de julho não existia mais na
    # fonte. Confere 2 trimestres antigos sorteados (rotativo pela data da planilha).
    sr_cache = json.loads((PASTA / "historico" / "ifdata-sr-cache.json").read_text(encoding="utf-8"))
    antigos = sorted(sr_cache["quarters"])[:-2]
    sorteados = random.Random(arq.stem).sample(antigos, min(2, len(antigos)))
    divergencias = []
    for q in sorteados:
        rows_q = fetch(f"{OLINDA}/IFDATA/versao/v1/odata/IfDataCadastro(AnoMes=@AnoMes)",
                       {"@AnoMes": q, "$format": "json", "$top": 200000})["value"]
        vivo_q, cache_q = _ger._resolve_sr_trimestre(rows_q), sr_cache["quarters"][q]
        chaves_q = set(vivo_q) | set(cache_q)
        dif = sum(1 for k in chaves_q if vivo_q.get(k) != cache_q.get(k))
        divergencias.append((q, dif, len(chaves_q)))
    # estrito: uma revisão em massa do BCB dá ~0,2% de diferença por trimestre, então
    # qualquer limiar de tolerância deixaria passar exatamente o caso que importa
    total_dif = sum(d for _, d, _ in divergencias)
    teste(f"D7 histórico de migrações == fonte atual (cache versão {sr_cache.get('versao_em')}, "
          f"trimestres {', '.join(sorteados)})",
          bool(sr_cache.get("versao_em")) and total_dif == 0,
          f"divergência (trimestre, registros diferentes, total): {divergencias} — "
          f"apague historico\\ifdata-sr-cache.json para forçar a revalidação")

    # ================= E. CAÇA A ERROS NOVOS =================
    print("--- E. Caça a erros novos")

    bb = aut_por_cnpj.get("00000000")
    teste("E1 zeros à esquerda preservados (CNPJ raiz do BB == '00000000' como texto)",
          bb is not None and str(bb["CNPJ raiz"]) == "00000000",
          f"valor lido: {bb and bb['CNPJ raiz']!r}")

    import re as re_mod
    mojibake = []
    for a in aut:
        for c in ("Nome", "Município", "Tipo de entidade (BCB)"):
            v = str(a[c] or "")
            if re_mod.search(r"Ã[£§©ª¡]|Â[°º]|�", v):
                mojibake.append((c, v))
    teste("E2 nenhum texto com encoding quebrado (mojibake) nas colunas principais",
          not mojibake, str(mojibake[:3]))

    dash = (PASTA / "dashboard-bacen.html")
    if dash.exists():
        html = dash.read_text(encoding="utf-8")
        kpis_html = re_mod.findall(r"<div class='kpi-num'>(\d+)</div>", html)
        esperado = [len(aut), len(proc), len(pix), len(of), len(regimes)]
        ok = [int(x) for x in kpis_html[:5]] == esperado
        teste("E3 KPIs do dashboard == contagens da planilha", ok,
              f"html={kpis_html[:5]} vs xlsx={esperado}")
    else:
        teste("E3 KPIs do dashboard", False, "dashboard-bacen.html não encontrado")

    top15 = [v for v in visao if v["Bloco"] == "Top 15 por ativo total (R$ mi)"]
    reais = sorted((a for a in aut if isinstance(a["Ativo total (R$ mi)"], (int, float))),
                   key=lambda x: -x["Ativo total (R$ mi)"])[:15]
    ok = [t["Indicador"] for t in top15] == [r["Nome"] for r in reais]
    teste("E4 Visão geral: top 15 por ativo é realmente o top 15", ok)

    pes = [p["Nº do processo (PE)"] for p in proc]
    teste("E5 números de processo (PE) únicos na aba Em autorização",
          len(pes) == len(set(pes)), f"{len(pes)-len(set(pes))} duplicados")

    err = [p["Interessado"] for p in proc
           if p["Segmento pretendido"] == "Instituição de Pagamento"
           and "Pagamentos" not in str(p["Fit Matera (heurística)"] or "")]
    teste("E6 fit Matera coerente na aba Em autorização (IPs → Pagamentos)", not err, str(err[:3]))

    err, agendados = [], []
    for px in pix:
        d = str(px["Início da operação"] or "")
        if not d:
            continue
        try:
            dtx = dt.date.fromisoformat(d)
        except ValueError:
            err.append((px["Nome"], d, "não é data"))
            continue
        if dtx < dt.date(2020, 11, 1):
            err.append((px["Nome"], d, "anterior ao lançamento do Pix"))
        elif dtx > hoje + dt.timedelta(days=365):
            err.append((px["Nome"], d, "mais de 1 ano no futuro"))
        elif dtx > hoje:
            agendados.append((px["Nome"], d))   # início agendado: legítimo na fonte
    teste("E7 datas de início no Pix plausíveis (nov/2020 até 1 ano à frente)", not err, str(err[:3]))
    # quem tem início agendado NÃO pode aparecer como "Sim" na coluna de participação
    cnpjs_agendados = {str(px["CNPJ raiz"]).zfill(8) for px in pix
                       if str(px["Início da operação"] or "") > hoje.isoformat()}
    err2 = [a["Nome"] for a in aut if a["CNPJ raiz"]
            and str(a["CNPJ raiz"]).zfill(8) in cnpjs_agendados
            and a["Participa do Pix"] == "Sim"]
    teste(f"E7b participante com início agendado sai como 'Agendado', não 'Sim' "
          f"({len(cnpjs_agendados)} agendado(s) hoje)", not err2, str(err2[:3]))

    coop_seg = {str(c["CNPJ raiz"]).zfill(8): c["Segmento do conglomerado (IF.data)"] for c in coops}
    err = [a["Nome"] for a in aut if a["CNPJ raiz"]
           and str(a["CNPJ raiz"]).zfill(8) in coop_seg
           and (a["Segmento do conglomerado (IF.data)"] or None) != (coop_seg[str(a["CNPJ raiz"]).zfill(8)] or None)]
    teste("E8 segmento das cooperativas idêntico nas abas Cooperativas e Autorizadas",
          not err, str(err[:3]))

    # E9 — a mesma instituição não pode ser publicada como "Nova autorizada" e "Deixou de
    # ser autorizada" na mesma execução (acontecia quando o BCB preenchia o CNPJ de um
    # registro antes identificado por código interno: Onstar, Lifetime, Trindade)
    nov_e = le_aba(wb, "Novidades")
    from atualizar_mapeamento_bacen import _normaliza_nome as _nn
    novas_n = {_nn(str(n["Item"])) for n in nov_e if str(n["Categoria"]).startswith("Nova autorizada")}
    sairam_n = {_nn(str(n["Item"])) for n in nov_e if n["Categoria"] == "Deixou de ser autorizada"}
    teste("E9 nenhuma instituição publicada ao mesmo tempo como nova e como saída",
          not (novas_n & sairam_n), str(sorted(novas_n & sairam_n)[:3]))

    # E10 — evento por instituição não sai só como número de CNPJ quando o nome é conhecido
    # (24 de 29 "Saiu do Pix" em 30/11 eram só o número)
    import re as _re10
    conhecidos = {}
    for p_est in sorted((PASTA / "historico").glob("estado-*.json")):
        e_j = json.loads(p_est.read_text(encoding="utf-8"))
        for k, v in e_j.get("autorizadas", {}).items():
            conhecidos[k] = v.get("nome")
        conhecidos.update({k: v for k, v in (e_j.get("nomes_participantes") or {}).items() if v})
    so_numero = [n["Item"] for n in nov_e
                 if (m10 := _re10.fullmatch(r"(?:CNPJ raiz )?(\d{8})", str(n["Item"]).strip()))
                 and conhecidos.get(m10.group(1))]
    teste("E10 nenhum evento publicado só com o número quando o nome é conhecido",
          not so_numero, f"{len(so_numero)}: {so_numero[:4]}")

    # E11 — pedido de autorização feito por pessoa física não expõe o nome (regra de dados
    # pessoais da Matera), mesmo sendo publicado pelo BCB
    procs_vivos = fetch(f"{OLINDA}/Processos_Autorizacao/versao/v1/odata/"
                        f"ProcessosAutorizacaoFuncionamentoEmAberto(dataBase=@dataBase)",
                        {"@dataBase": f"'{hoje.strftime('%Y-%m')}'", "$format": "json",
                         "$top": 10000})["value"]
    pe_pf = {str(p["NumeroPE"]) for p in procs_vivos if str(p.get("CPFInteressado") or "").strip()}
    nomes_pf = {str(p.get("NomeInteressado") or "") for p in procs_vivos
                if str(p.get("CPFInteressado") or "").strip()}
    expostos = [str(p["Nº do processo (PE)"]) for p in proc
                if str(p["Nº do processo (PE)"]) in pe_pf
                and p["Interessado"] != "Pessoa física (nome omitido)"]
    corpo_txt = (sorted((PASTA / "relatorios").glob("novidades-*.txt"))[-1]
                 .read_text(encoding="utf-8"))
    vazou_txt = [n for n in nomes_pf if n and n in corpo_txt]
    teste(f"E11 nenhum nome de pessoa física nas saídas ({len(pe_pf)} pedido(s) de PF hoje)",
          not expostos and not vazou_txt, f"planilha: {expostos} | resumo: {len(vazou_txt)} nome(s)")

    # ================= F. ABAS SEM COBERTURA + PISO DE PREENCHIMENTO =================
    print("--- F. Abas antes descobertas e piso de preenchimento")

    # F1 — a aba Novidades e o .txt que vai para o Teams: recomputa o diff dos estados
    estados = sorted((PASTA / "historico").glob("estado-*.json"))
    nov = le_aba(wb, "Novidades")
    if len(estados) >= 2:
        e_hoje = json.loads(estados[-1].read_text(encoding="utf-8"))
        e_ant = json.loads(estados[-2].read_text(encoding="utf-8"))
        sys.path.insert(0, str(PASTA / "codigo"))
        import atualizar_mapeamento_bacen as ger
        ger.CONFIG = dict(ger.CONFIG_PADRAO)
        # o fontes_ok REAL da execução: forçar tudo True fazia o recálculo inventar
        # eventos que a execução (corretamente) suprimiu por fonte degradada
        fontes_reais = e_hoje.get("fontes_ok") or {
            "seg_oficial": True, "ifdata": True, "processos": True,
            "pix": True, "openfinance": True}
        ja_aut = set()
        for p_est in estados[:-1]:
            ja_aut |= set(json.loads(p_est.read_text(encoding="utf-8")).get("autorizadas") or {})
        recalc, _ = ger.monta_novidades(e_hoje, e_ant, ent, fontes_reais,
                                        dt.date.fromisoformat(e_hoje["data"]),
                                        ja_autorizadas=ja_aut)
        IGNORAR = ("Referência", "Fonte com problema")
        # par (categoria, item): antes só as CONTAGENS por categoria eram comparadas, então
        # um evento trocado por outro dentro da mesma categoria passava
        # a aba cobre desde o último e-mail: aqui só as linhas DESTA execução (as de
        # execuções que não foram enviadas são conferidas no I5, contra o replay)
        data_hoje_br = dt.date.fromisoformat(e_hoje["data"]).strftime("%d/%m/%Y")
        nov_hoje = [n for n in nov if n.get("Detectado em", data_hoje_br) in (data_hoje_br, "", None)]
        par_aba = collections.Counter((n["Categoria"], str(n["Item"])) for n in nov_hoje
                                      if n["Categoria"] not in IGNORAR)
        par_rec = collections.Counter((n["Categoria"], str(n["Item"])) for n in recalc
                                      if n["Categoria"] not in IGNORAR)
        so_aba = sorted(set(par_aba) - set(par_rec))[:3]
        so_rec = sorted(set(par_rec) - set(par_aba))[:3]
        teste("F1 aba Novidades == diff recomputado, evento por evento (categoria + instituição)",
              par_aba == par_rec, f"só na aba={so_aba} | só no recálculo={so_rec}")
    else:
        teste("F1 aba Novidades == diff recomputado", True, "só 1 estado — nada a comparar")

    # F2 — o resumo do Teams é um ÍNDICE da planilha. Cada número e cada nome dele é
    # confrontado com as abas; regex que não casa é FALHA (não pulo silencioso). Antes, trocar
    # "Core 85" por "Core 99", inventar uma 11ª conta ou mudar a fila de 288 para 999 passava.
    txts = sorted((PASTA / "relatorios").glob("novidades-*.txt"))
    if txts:
        import re as _re2
        corpo = txts[-1].read_text(encoding="utf-8")
        eventos_aba = [n for n in nov if n["Categoria"] not in
                       ("Referência", "Primeira execução", "Sem novidades")]
        err2 = []

        def numero(rx, rotulo):
            m = _re2.search(rx, corpo, _re2.M)
            if not m:
                err2.append(f"{rotulo}: não encontrado no resumo")
                return None
            return int(m.group(1).replace(".", ""))

        def confere(valor, esperado, rotulo):
            if valor is not None and valor != esperado:
                err2.append(f"{rotulo}: resumo {valor} != planilha {esperado}")

        confere(numero(r"Na planilha: (\d+) eventos", "rodapé"), len(eventos_aba), "eventos")
        spsav = "Sociedade Prestadora de Serviços de Ativos Virtuais"
        if "EM NÚMEROS" in corpo:
            confere(numero(r"^\s+Autorizadas ([\d.]+)", "autorizadas"), len(aut), "autorizadas")
            confere(numero(r"Fila de autorização ([\d.]+)", "fila"), len(proc), "fila")
            confere(numero(r"sem ativos virtuais ([\d.]+)", "fila sem SPSAV"),
                    sum(1 for p in proc if p["Segmento pretendido"] != spsav), "fila sem SPSAV")
            confere(numero(r"Participantes do Pix ([\d.]+)", "Pix"),
                    len({str(x["CNPJ raiz"]) for x in pix if x["CNPJ raiz"]}), "Pix")
            confere(numero(r"Open Finance ([\d.]+)", "Open Finance"),
                    len({str(x["CNPJ raiz"]) for x in of if x["CNPJ raiz"]}), "Open Finance")
        # contas: mesma ordem, nome, produto e pontuação, nos DOIS sentidos
        contas_aba = [c for c in le_aba(wb, "Contas da semana") if c.get("CNPJ raiz")] \
            if "Contas da semana" in wb.sheetnames else []
        # com a memória do e-mail, o resumo traz só as marcadas "sim" (a aba tem todas)
        col_mail = "No e-mail desta semana"
        com_memoria = any(col_mail in c for c in contas_aba)
        if com_memoria:
            ocultas_aba = [c for c in contas_aba if not str(c.get(col_mail) or "").startswith("sim")]
            contas_aba = [c for c in contas_aba if str(c.get(col_mail) or "").startswith("sim")]
            m_oc = _re2.search(r"\((\d+) conta\(s\) da lista sem sinal novo", corpo)
            if (int(m_oc.group(1)) if m_oc else 0) != len(ocultas_aba):
                err2.append(f"contas fora do e-mail: resumo {m_oc and m_oc.group(1)}, aba {len(ocultas_aba)}")
        contas_txt = _re2.findall(r"^\s+(\d+)\. (★ |\[\d+ª semana\] )?(.+?) \(.+\) — (.+) (\d+)$",
                                  corpo, _re2.M)
        if len(contas_txt) != len(contas_aba):
            err2.append(f"contas: {len(contas_txt)} no resumo, {len(contas_aba)} na aba")
        for (pos, marca, nome, prod, pts), c in zip(contas_txt, contas_aba):
            if com_memoria:
                rot = str(c.get(col_mail) or "")
                m_sem = _re2.search(r"(\d+)ª semana", rot)
                esperada = ("★ " if rot == "sim — sinal novo"
                            else f"[{m_sem.group(1)}ª semana] " if m_sem else "")
                if marca != esperada:
                    err2.append(f"conta {pos}: marca '{marca}' no resumo, aba diz '{rot}'")
            if (nome, prod, int(pts)) != (_ger._curto(str(c["Conta"])), c["Produto sugerido"], c["Pontuação"]):
                err2.append(f"conta {pos}: resumo '{nome} {prod} {pts}' != aba "
                            f"'{_ger._curto(str(c['Conta']))} {c['Produto sugerido']} {c['Pontuação']}'")
        # tendência e consolidação: números de volta à aba Novidades
        pedidos_n = [n for n in eventos_aba if n["Categoria"] == "Novo pedido em análise"]
        k_sp = sum(1 for n in pedidos_n if spsav in str(n["Detalhe"] or ""))
        m = _re2.search(r"O único pedido novo de autorização é de prestadora|Os (\d+) pedidos novos de "
                        r"autorização são de prestadoras|(\d+) dos (\d+) pedidos novos de autorização "
                        r"(?:é de prestadora|são de prestadoras)", corpo)
        lido = None if not m else ((1, 1) if m.group(0).startswith("O único") else
                                   (int(m.group(1)), int(m.group(1))) if m.group(1) else
                                   (int(m.group(2)), int(m.group(3))))
        if lido != ((k_sp, len(pedidos_n)) if k_sp else None):
            err2.append(f"tendência: resumo {lido}, aba {(k_sp, len(pedidos_n))}")
        m = _re2.search(r"(\d+) cooperativas? (?:deixaram|deixou) de ser autorizadas?", corpo)
        coops_saida = sum(1 for n in eventos_aba if n["Categoria"] == "Deixou de ser autorizada"
                          and "COOPERATIVA" in _nn(str(n["Item"])))
        if (m and int(m.group(1)) != coops_saida) or (coops_saida and not m):
            err2.append(f"consolidação: resumo {m and m.group(1)} cooperativas, aba {coops_saida}")
        # PARA AÇÃO: cada instituição e CADA movimento citado existem na aba Novidades
        inverso = {v: k for k, v in _ger.EVENTOS_PARA_ACAO.items()}
        cats_por_nome = collections.defaultdict(set)
        for n in eventos_aba:
            cats_por_nome[_ger._curto(str(n["Item"]))].add(n["Categoria"])
        bloco = corpo.split("PARA AÇÃO", 1)[1].split("\n\n", 1)[0] if "PARA AÇÃO" in corpo else ""
        for linha in bloco.splitlines():
            m = _re2.match(r"\s+• (.+?) — (.+?)(?: \(\d+ pts\))?$", linha)
            if not m:
                continue
            nome, textos = m.group(1), m.group(2)
            if nome not in cats_por_nome:
                err2.append(f"PARA AÇÃO cita sem evento: {nome}")
                continue
            for tx in textos.split("; "):
                tx = tx.replace(" (pedido aprovado)", "")
                cat = ("Mudou de tipo de licença" if tx.startswith("licença ")
                       else "Novo pedido em análise" if tx.startswith("pediu licença de ")
                       else inverso.get(tx))
                if cat not in cats_por_nome[nome]:
                    err2.append(f"PARA AÇÃO: '{nome} — {tx}' sem esse evento na aba")
        teste("F2 resumo .txt é índice fiel da planilha (números, contas em ordem, tendência, "
              "consolidação e cada movimento citado)", not err2, f"{len(err2)}: {err2[:3]}")
    else:
        teste("F2 resumo .txt", False, "arquivo de novidades não encontrado")

    # F3 — aba Fila de autorização: os números têm de fechar com a aba Em autorização
    fila = le_aba(wb, "Fila de autorização")
    total_fila = next((f for f in fila if f["Segmento pretendido"] == "TOTAL"), None)
    por_seg = collections.Counter(p["Segmento pretendido"] or "(não informado)" for p in proc)
    linhas_seg = {f["Segmento pretendido"]: f["Em análise (qtd)"] for f in fila
                  if f["Segmento pretendido"] != "TOTAL"}
    erros_fila = [(s, q, por_seg.get(s)) for s, q in linhas_seg.items() if por_seg.get(s) != q]
    # exige as duas direções: segmento que existe na aba Em autorização e desapareceu da
    # Fila não era detectado (o TOTAL fecha por construção e escondia a omissão)
    ausentes = sorted(set(por_seg) - set(linhas_seg))
    teste("F3 aba Fila: um a um, nos dois sentidos, == aba Em autorização",
          not erros_fila and not ausentes and total_fila
          and total_fila["Em análise (qtd)"] == len(proc),
          f"divergências={erros_fila[:3]} | segmentos ausentes na Fila={ausentes[:3]}")
    teste("F4 aba Fila: idade média só é publicada quando há data de protocolo",
          all(not (f["Idade média (dias, só c/ data)"] not in (None, "")
                   and not f["Com data de protocolo"]) for f in fila),
          "há idade média sem nenhuma data de protocolo por trás")

    # F5 — Dicionário precisa explicar todo código que aparece nas abas
    dic = le_aba(wb, "Dicionário")
    codigos_dic = " | ".join(str(d["Código"]) for d in dic)
    usados = {str(a["Tipo consolidado (Tcb)"]) for a in aut if a["Tipo consolidado (Tcb)"]}
    usados |= {str(a["Segmento do conglomerado (IF.data)"]) for a in aut
               if a["Segmento do conglomerado (IF.data)"]}
    usados |= {str(p["Modalidade"]) for p in pix if p["Modalidade"]}
    nao_explicados = sorted(u for u in usados if u not in codigos_dic)
    teste("F5 Dicionário explica todos os códigos que aparecem nas abas",
          not nao_explicados, f"sem explicação: {nao_explicados}")

    # F6 — Leia-me tem de carregar as datas-base e TODOS os avisos da execução
    leia = [str(r[0] or "") for r in wb["Leia-me"].iter_rows(values_only=True)]
    corpo_leia = "\n".join(leia)
    faltam_datas = [rot for rot in ("Cadastro de entidades", "IF.data", "site BCB",
                                    "Processos em autorização", "Participantes do Pix",
                                    "Chaves Pix")
                    if rot not in corpo_leia]
    # os rótulos são literais fixos do gerador: passariam mesmo com a data-base vazia.
    # O que prova que a defasagem foi medida é a IDADE aparecer em cada linha.
    import re as _re6
    PADRAO_IDADE = _re6.compile(r"(de hoje|de ontem|\d+ dias atrás|à frente de hoje|indisponível)")
    sem_idade = []
    for rot in ("IF.data", "site BCB", "Processos em autorização", "Participantes do Pix",
                "Chaves Pix"):
        linha = next((l for l in leia if rot in l), "")
        if linha and not PADRAO_IDADE.search(linha):
            sem_idade.append(rot)
    teste("F6 Leia-me publica a data-base E a idade de cada fonte",
          not faltam_datas and not sem_idade,
          f"sem rótulo={faltam_datas} | sem idade medida={sem_idade}")
    # F7 era vácuo em semana sadia (AVISOS vazio dos dois lados). Agora prova o canal:
    # ou existem avisos e eles aparecem nos DOIS lugares, ou o Leia-me declara que não há.
    avisos_aba = [str(n["Item"]) for n in nov if n["Categoria"] == "Fonte com problema"]
    faltam_avisos = [a for a in avisos_aba if a[:60] not in corpo_leia]
    tem_secao = "AVISOS DESTA EXECUÇÃO" in corpo_leia
    coerente = (not faltam_avisos) and (tem_secao == bool(avisos_aba))
    teste(f"F7 canal de avisos coerente entre aba e Leia-me "
          f"({len(avisos_aba)} aviso(s) nesta execução)", coerente,
          f"faltando no Leia-me={faltam_avisos[:2]} | seção presente={tem_secao} "
          f"para {len(avisos_aba)} avisos")

    # F8 — piso de preenchimento: coluna que esvazia sem quebrar nada é o risco silencioso
    #      mais difícil de notar. Compara com a planilha ANTERIOR, não com um número fixo.
    def preenchimento(linhas, col):
        def cheio(v):
            # "Nenhum grande sistema identificado" é ausência de dado, não preenchimento
            return v not in (None, "") and not (col == "Sistema cooperativo"
                                                and str(v).startswith("Nenhum"))
        return sum(1 for l in linhas if cheio(l.get(col))) / max(1, len(linhas))

    # inclui as colunas produzidas por heurística frágil — são as que podem esvaziar
    # sem quebrar nada: 'Segmento individual' vem de cruzamento de nome contra HTML
    # raspado do site do BCB, e D5/D6 não a protegem (recomputam com a mesma função)
    COLS_CRITICAS = ["CNPJ", "Nome", "Tipo de entidade (BCB)", "Situação",
                     "Segmento do conglomerado (IF.data)", "Segmento individual (lista oficial)",
                     "Tipo consolidado (Tcb)", "Ativo total (R$ mi)",
                     "Ativo YoY (%)", "Carteira YoY (%)", "Chaves Pix (qtd)",
                     "Participa do Pix", "Open Finance", "Fit Matera (heurística)", "UF",
                     "Sistema cooperativo", "Produto mais aderente", "Nível dos indicadores",
                     "Índice de Basileia (%)", "Clientes de crédito (qtd)",
                     "Modalidades de crédito (BCB)", "OF APIs-chave"]
    PISOS = {"CNPJ": 0.98, "Nome": 1.0, "Tipo de entidade (BCB)": 0.95, "Situação": 1.0,
             "Segmento do conglomerado (IF.data)": 0.70,
             "Segmento individual (lista oficial)": 0.50,
             "Tipo consolidado (Tcb)": 0.85, "Ativo total (R$ mi)": 0.70,
             "Ativo YoY (%)": 0.60, "Carteira YoY (%)": 0.45, "Chaves Pix (qtd)": 0.30,
             "Participa do Pix": 0.30, "Open Finance": 0.03,
             "Fit Matera (heurística)": 0.90, "UF": 0.95,
             # medidos em 30/11/2026: 30% (sem o rótulo "Nenhum"), 90%, 92%, 88%, 74%, 9% e 5%
             "Sistema cooperativo": 0.25, "Produto mais aderente": 0.80,
             "Nível dos indicadores": 0.80, "Índice de Basileia (%)": 0.75,
             "Clientes de crédito (qtd)": 0.60, "Modalidades de crédito (BCB)": 0.07,
             "OF APIs-chave": 0.03}
    abaixo = [(c, round(preenchimento(aut, c), 3), PISOS[c]) for c in COLS_CRITICAS
              if c not in aut[0] or preenchimento(aut, c) < PISOS[c]]
    teste("F8 nenhuma coluna crítica abaixo do piso de preenchimento", not abaixo, str(abaixo))

    anteriores_xlsx = sorted((PASTA / "relatorios").glob("mapeamento-bacen-*.xlsx"))[:-1]
    if anteriores_xlsx:
        wb_ant = load_workbook(anteriores_xlsx[-1], read_only=True, data_only=True)
        aut_ant = le_aba(wb_ant, "Autorizadas")
        quedas = []
        for c in COLS_CRITICAS:
            if c in (aut_ant[0].keys() if aut_ant else []):
                agora, antes = preenchimento(aut, c), preenchimento(aut_ant, c)
                if antes - agora > 0.10:
                    quedas.append((c, round(antes, 2), round(agora, 2)))
        teste(f"F9 nenhuma coluna perdeu >10 pontos de preenchimento vs "
              f"{anteriores_xlsx[-1].stem[-10:]}", not quedas, str(quedas))
    else:
        teste("F9 comparação de preenchimento com a planilha anterior", True,
              "primeira planilha — nada a comparar")

    nc_todos = le_aba(wb, "Não cruzados")
    seg_of_todos = le_aba(wb, "Segmentação oficial (site)")
    prop = len(nc_todos) / max(1, len(seg_of_todos))
    teste(f"F10 proporção de nomes oficiais sem cruzamento dentro do normal "
          f"({prop * 100:.1f}%, limite 20%)", prop <= 0.20,
          f"{len(nc_todos)} de {len(seg_of_todos)} nomes não cruzaram — o cruzamento por "
          f"nome pode ter degradado (mudança de layout ou de grafia no site do BCB)")

    # F11 — o resumo vai para o time: nada de "1 dias", "1 novos pedidos", "1 dos 1"
    txts_11 = sorted((PASTA / "relatorios").glob("novidades-*.txt"))
    corpo_11 = txts_11[-1].read_text(encoding="utf-8") if txts_11 else ""
    import re as _re11
    errados_11 = _re11.findall(
        r"(?<![\d.,+])1 (?:dias|contas|eventos|pedidos|novos|novas|normas|prazos|cooperativas|instituições"
        r"|trocas|saídas|registros|correções|avisos|virar|viraram|estavam)\b|\b1 dos 1\b|\+1 novos\b", corpo_11)
    teste("F11 resumo sem plural errado ('1 dias', '1 novos pedidos', '1 dos 1')",
          bool(corpo_11) and not errados_11, str(errados_11[:5]) or "resumo não encontrado")

    # ================= G. PRIORIZAÇÃO E MÓDULOS NOVOS =================
    print("--- G. Pontuação, contas da semana, série histórica e módulos novos")
    PRODS = ["Core", "Crédito", "Digital Twin", "Pagamentos", "RegTech", "Cash Management"]
    TIPOS_SIS = ("Banco Múltiplo Cooperativo", "Confederação de Serviços")

    def seg_de(a):
        # o mais alto das duas fontes (S1 > S5) — a mesma regra de pontuacao.segmento_do_perfil
        segs = [s for s in (a["Segmento individual (lista oficial)"],
                            a["Segmento do conglomerado (IF.data)"]) if s in ("S1", "S2", "S3", "S4", "S5")]
        return min(segs) if segs else ""

    def eh_entidade_de_sistema(a):
        return (a["Tipo de entidade (BCB)"] in TIPOS_SIS
                or a["Classe da cooperativa"] in ("Central", "Confederação"))

    import re as _reg
    data_planilha = dt.date.fromisoformat(arq.stem[-10:])
    # execução com IF.data fora do ar: a pontuação sai SUSPENSA de propósito (G13 confere)
    suspensa = bool(aut) and all(str(a.get("Porquê") or "").startswith("pontuação suspensa")
                                 for a in aut)
    if suspensa:
        print("    (pontuação suspensa nesta execução — G1 a G3 conferem só a suspensão)")

    def data_ddmm(s):
        """'14/10' -> date no ano certo (a janela é de 180 dias, então no máximo 1 virada)."""
        d = dt.date(data_planilha.year, int(s[3:5]), int(s[:2]))
        return d if d <= data_planilha else d.replace(year=d.year - 1)

    def ult_evento(a):
        datas = [data_ddmm(x) for x in _reg.findall(r"\((\d\d/\d\d)\)", str(a.get("Eventos recentes (180 d)") or ""))]
        return max(datas) if datas else None

    # G1 — scores inteiros 0-100, produto publicado = maior score, e TODA afirmação do
    #      "Porquê" confere com as colunas da própria linha (antes, trocar o porquê entre duas
    #      contas, ou dizer "recém-autorizada" para conta parada desde julho, passava)
    err = []
    for a in ([] if suspensa else aut):
        sc = {p: a.get(f"Score {p}") for p in PRODS}
        if any(not isinstance(v, int) or not 0 <= v <= 100 for v in sc.values()):
            err.append((a["Nome"][:30], "score fora de 0-100"))
            continue
        mx = max(sc.values())
        if mx == 0:
            if a.get("Produto mais aderente"):
                err.append((a["Nome"][:30], "produto publicado sem nenhum ponto"))
            continue
        if a.get("Pontuação") != mx or sc.get(a.get("Produto mais aderente")) != mx:
            err.append((a["Nome"][:30], f"{a.get('Produto mais aderente')} {a.get('Pontuação')} != máx {mx}"))
            continue
        # o "Porquê" INTEIRO: uma afirmação depois de "| redutor:" também tem de ser verdade
        # (os textos dos redutores não colidem com os padrões conferidos abaixo)
        q = str(a.get("Porquê") or "")
        if not q:
            err.append((a["Nome"][:30], "pontuação sem porquê"))
            continue
        ev_a = str(a.get("Eventos recentes (180 d)") or "")
        nivel = str(a.get("Nível dos indicadores") or "")
        do_grupo_esperado = bool(nivel) and not (nivel.startswith("Instituição") or "só esta instituição" in nivel)
        checks = []
        # "subiu de segmento S5->S4" cita a migração, não o segmento atual
        for m in _reg.finditer(r"(?<!de )segmento (S\d)(?!-)", q):
            checks.append((m.group(1) == seg_de(a), f"segmento {m.group(1)} vs {seg_de(a)}"))
        for m in _reg.finditer(r"(?<!carteira )(?<!crédito )ativo R\$ ([\d.]+) mi", q):
            v = a["Ativo total (R$ mi)"]
            checks.append((isinstance(v, (int, float)) and int(m.group(1).replace(".", "")) == round(v),
                           f"ativo {m.group(1)} vs {v}"))
        for m in _reg.finditer(r"carteira R\$ ([\d.]+) mi", q):
            v = a["Carteira de crédito (R$ mi)"]
            checks.append((isinstance(v, (int, float)) and int(m.group(1).replace(".", "")) == round(v),
                           f"carteira {m.group(1)} vs {v}"))
        for m in _reg.finditer(r"carteira ([+-]?\d+)% a/a", q):
            v = a["Carteira YoY (%)"]
            checks.append((isinstance(v, (int, float)) and abs(int(m.group(1)) - v) < 0.51,
                           f"carteira {m.group(1)}% vs {v}"))
        for m in _reg.finditer(r"ativo \+(\d+)% a/a", q):
            v = a["Ativo YoY (%)"]
            checks.append((isinstance(v, (int, float)) and abs(int(m.group(1)) - v) < 0.51,
                           f"ativo {m.group(1)}% vs {v}"))
        for m in _reg.finditer(r"clientes de crédito \+(\d+)% a/a", q):
            v = a["Clientes de crédito YoY (%)"]
            checks.append((isinstance(v, (int, float)) and abs(int(m.group(1)) - v) < 0.51,
                           f"clientes {m.group(1)}% vs {v}"))
        for m in _reg.finditer(r"Basileia (-?[\d.]+)%", q):
            v = a["Índice de Basileia (%)"]
            checks.append((isinstance(v, (int, float)) and abs(float(m.group(1)) - v) < 0.051,
                           f"Basileia {m.group(1)} vs {v}"))
        for m in _reg.finditer(r"([\d.]+) chaves Pix", q):
            v = a["Chaves Pix (qtd)"] or 0
            checks.append((int(m.group(1).replace(".", "")) == round(v), f"chaves {m.group(1)} vs {v}"))
        if "(do grupo)" in q or any(k in q for k in ("Basileia", "clientes de crédito", "carteira PJ")):
            checks.append((("(do grupo)" in q) == do_grupo_esperado, f"'(do grupo)' vs nível '{nivel[:25]}'"))
        if "recém-autorizada" in q:
            checks.append((bool(_reg.search(r"Nova autorizada \(\d\d/\d\d\)|Começou a operar", ev_a)),
                           "recém-autorizada sem evento"))
        if "fora do Pix" in q and "sem varejo no Pix" not in q:
            checks.append((not a["Participa do Pix"], "fora do Pix mas participa"))
        if "sem varejo no Pix" in q:
            checks.append((not a["Participa do Pix"] or (a["Chaves Pix (qtd)"] or 0) < 10000,
                           "'sem varejo no Pix' mas tem varejo"))
        if "entrou no Pix" in q:
            checks.append(("Novo participante do Pix" in ev_a, "entrou no Pix sem evento"))
        if "mudou de licença" in q:
            checks.append(("Mudou de tipo de licença" in ev_a, "mudou de licença sem evento"))
        for ok_c, msg in checks:
            if not ok_c:
                err.append((a["Nome"][:30], msg))
    teste("G1 pontuação: scores 0-100, produto = maior score e cada afirmação do 'Porquê' "
          "confere com a linha", not err, f"{len(err)}: {err[:3]}")

    # G2 — o redutor esperado é calculado das COLUNAS da linha (segmento, sistema, líder,
    #      porte e tipo da cooperativa): a pontuação não pode passar de 100 x fator e o
    #      "Porquê" tem de declarar cada redutor (antes S2 e "não líder" não eram testados)
    err = []
    for a in ([] if suspensa else aut):
        mx = max((a.get(f"Score {p}") or 0) for p in PRODS)
        sis = a.get("Sistema cooperativo") or ""
        singular = a["Classe da cooperativa"] == "Singular"
        fator, rotulos = 1.0, []
        if seg_de(a) == "S1":
            fator, rotulos = fator * 0.2, rotulos + ["S1 (x0,2)"]
        elif seg_de(a) == "S2":
            fator, rotulos = fator * 0.5, rotulos + ["S2 (x0,5)"]
        if (singular and sis and not sis.startswith("Nenhum")) or eh_entidade_de_sistema(a):
            fator, rotulos = fator * 0.25, rotulos + ["(x0,25)"]
        lider = str(a.get("CNPJ raiz do líder") or "")
        if lider and lider != str(a["CNPJ raiz"] or ""):
            fator, rotulos = fator * 0.5, rotulos + ["membro não líder de conglomerado (x0,5)"]
        if a["Tipo de entidade (BCB)"] == "Cooperativa de Crédito" and singular:
            atv = a["Ativo total (R$ mi)"]
            if not isinstance(atv, (int, float)) or atv < 50:
                fator, rotulos = fator * 0.6, rotulos + ["cooperativa pequena"]
            if "Empregados" in str(a.get("Tipo da cooperativa") or ""):
                fator, rotulos = fator * 0.8, rotulos + ["cooperativa de empregados"]
        if mx > round(100 * fator):
            err.append((a["Nome"][:30], f"pontuação {mx} > teto {round(100 * fator)} com redutores {rotulos}"))
        q = str(a.get("Porquê") or "")
        if mx > 0:
            faltam = [r for r in rotulos if r not in q]
            if faltam:
                err.append((a["Nome"][:30], f"porquê não declara {faltam}"))
            if not rotulos and "redutor:" in q:
                err.append((a["Nome"][:30], "redutor declarado sem motivo nas colunas"))
    teste("G2 redutores (S1, S2, sistema, não líder, cooperativa pequena/de empregados) "
          "aplicados e declarados", not err, f"{len(err)}: {err[:3]}")

    # G3 — Contas da semana: coerentes com a Autorizadas, evento em até 90 dias, ORDEM
    #      (evento mais recente, depois pontuação) e nenhuma conta elegível melhor deixada de fora
    contas_g = [c for c in le_aba(wb, "Contas da semana") if c.get("CNPJ raiz")] \
        if "Contas da semana" in wb.sheetnames else None
    if contas_g is None:
        teste("G3 aba Contas da semana", False, "aba ausente")
    elif suspensa:
        teste("G13 pontuação suspensa por inteiro (nenhum score, nenhuma conta da semana)",
              not contas_g and all(a.get("Pontuação") in (None, "") for a in aut),
              f"{len(contas_g)} contas publicadas com a pontuação suspensa")
    else:
        err = []
        chaves_ordem = []
        for c in contas_g:
            a = aut_por_cnpj.get(str(c["CNPJ raiz"]).zfill(8))
            if not a:
                err.append((c["Conta"][:30], "não está na aba Autorizadas"))
                continue
            if seg_de(a) in ("S1", "S2"):
                err.append((c["Conta"][:30], f"segmento {seg_de(a)}"))
            if eh_entidade_de_sistema(a):
                err.append((c["Conta"][:30], "entidade de sistema cooperativo"))
            if a.get("Salesforce"):
                err.append((c["Conta"][:30], f"Salesforce: {a['Salesforce']}"))
            if c["Pontuação"] != a["Pontuação"] or c["Produto sugerido"] != a["Produto mais aderente"]:
                err.append((c["Conta"][:30], "pontuação/produto diferente da aba Autorizadas"))
            if (c["Pontuação"] or 0) < 40:
                err.append((c["Conta"][:30], f"pontuação {c['Pontuação']} < 40"))
            datas = [data_ddmm(x) for x in _reg.findall(r"\((\d\d/\d\d)\)", str(c["Por que agora"] or ""))]
            if not datas or any((data_planilha - d).days >= 90 for d in datas):
                err.append((c["Conta"][:30], f"evento fora dos 90 dias: {c['Por que agora']}"))
            chaves_ordem.append((max(datas) if datas else dt.date.min, c["Pontuação"] or 0))
        if chaves_ordem != sorted(chaves_ordem, reverse=True):
            err.append(("ordem", "não está por evento mais recente e depois pontuação"))
        nas_contas = {str(c["CNPJ raiz"]).zfill(8) for c in contas_g}
        elegiveis = []
        for a in aut:
            u = ult_evento(a)
            if (a["CNPJ raiz"] and u and (data_planilha - u).days < 90
                    and seg_de(a) not in ("S1", "S2") and not eh_entidade_de_sistema(a)
                    and not a.get("Salesforce")
                    and isinstance(a["Pontuação"], int) and a["Pontuação"] >= 40):
                elegiveis.append(((u, a["Pontuação"]), str(a["CNPJ raiz"]).zfill(8), a["Nome"]))
        corte = chaves_ordem[-1] if len(contas_g) >= 10 and chaves_ordem else (dt.date.min, -1)
        esquecidas = [nome[:30] for k, c, nome in elegiveis if c not in nas_contas and k > corte]
        if esquecidas:
            err.append(("faltando", f"elegíveis melhores que a última da lista: {esquecidas[:3]}"))
        teste(f"G3 Contas da semana ({len(contas_g)}): coerentes, em ordem, eventos em até 90 dias "
              f"e nenhuma melhor de fora ({len(elegiveis)} elegíveis)", not err, f"{len(err)}: {err[:3]}")

    # G4 — Série histórica: a última linha é esta execução e fecha com as abas; as contagens
    #      do período batem com a aba Novidades (prova que o replay usa a MESMA lógica)
    serie_g = le_aba(wb, "Série histórica") if "Série histórica" in wb.sheetnames else []
    if not serie_g:
        teste("G4 Série histórica", False, "aba ausente ou vazia")
    else:
        ult = serie_g[-1]
        datas_s = [s["Execução"] for s in serie_g]
        cont_nov = collections.Counter(n["Categoria"] for n in nov)
        err = []
        if ult["Execução"] != arq.stem[-10:]:
            err.append(f"última execução {ult['Execução']} != planilha {arq.stem[-10:]}")
        if ult["Autorizadas"] != len(aut):
            err.append(f"autorizadas {ult['Autorizadas']} != {len(aut)}")
        if ult["Fila de autorização"] != len(proc):
            err.append(f"fila {ult['Fila de autorização']} != {len(proc)}")
        if datas_s != sorted(set(datas_s)):
            err.append("execuções fora de ordem ou repetidas")
        for col, cats in (("Novas autorizadas no período",
                           ("Nova autorizada", "Nova autorizada (já operava no Pix)")),
                          ("Saíram do cadastro de autorizadas no período",
                           ("Deixou de ser autorizada", "A confirmar: cadastro do BCB inconsistente")),
                          ("Novos pedidos no período", ("Novo pedido em análise",))):
            esperado = sum(cont_nov.get(cat, 0) for cat in cats)
            if len(datas_s) > 1 and ult.get(col) != esperado:
                err.append(f"{col}: série {ult.get(col)} != aba Novidades {esperado}")
        teste(f"G4 Série histórica ({len(serie_g)} execuções) fecha com as abas e com a Novidades",
              not err, str(err[:3]))

    # G5 — sistema cooperativo: só em cooperativa/entidade de sistema; âncoras pelo nome
    err = []
    for a in aut:
        s = a.get("Sistema cooperativo") or ""
        tp = a["Tipo de entidade (BCB)"]
        eh = tp == "Cooperativa de Crédito" or tp in TIPOS_SIS
        if bool(s) != eh:
            err.append((a["Nome"][:30], f"'{s}' para {tp}"))
        palavras = _nn(str(a["Nome"])).split()
        for marca, sis in (("SICOOB", "Sicoob"), ("SICREDI", "Sicredi"), ("CRESOL", "Cresol"),
                           ("UNICRED", "Unicred"), ("AILOS", "Ailos")):
            outras = [mm for mm in ("SICOOB", "SICREDI", "CRESOL", "UNICRED", "AILOS")
                      if mm != marca and mm in palavras]
            # com UMA marca no nome, a coluna tem de dizer esse sistema (antes "Nenhum"
            # passava: a Sicoob Conexão, R$ 14 bi, iria de Pagamentos 8 para Core 70)
            if eh and marca in palavras and not outras and s != sis:
                err.append((a["Nome"][:30], f"nome diz {sis}, coluna diz {s}"))
    singulares = [a for a in aut if a["Classe da cooperativa"] == "Singular"]
    com_sis = sum(1 for a in singulares
                  if a["Sistema cooperativo"] and not a["Sistema cooperativo"].startswith("Nenhum"))
    if singulares and com_sis / len(singulares) < 0.65:       # medido 70,3% em 30/11/2026
        err.append(f"só {com_sis} de {len(singulares)} singulares com sistema (esperado >= 65%)")
    teste(f"G5 sistema cooperativo coerente ({com_sis} de {len(singulares)} singulares com sistema)",
          not err, f"{len(err)}: {err[:3]}")

    # G6 — "Via sistema X": só em singular do sistema X, e o sistema X tem de ter entidade
    #      própria (central/confederação/banco) marcada "Sim" no Open Finance
    sis_no_of = {a["Sistema cooperativo"] for a in aut
                 if a["Open Finance"] == "Sim" and eh_entidade_de_sistema(a) and a["Sistema cooperativo"]}
    err, n_via = [], 0
    for a in aut:
        v = str(a["Open Finance"] or "")
        if v.startswith("Via sistema"):
            n_via += 1
            sis = v.replace("Via sistema", "").strip()
            if a["Classe da cooperativa"] != "Singular":
                err.append((a["Nome"][:30], "não é singular"))
            if a["Sistema cooperativo"] != sis:
                err.append((a["Nome"][:30], f"coluna sistema '{a['Sistema cooperativo']}' != {sis}"))
            if sis not in sis_no_of:
                err.append((a["Nome"][:30], f"{sis} sem entidade no diretório"))
        if (a.get("OF papéis") or a.get("OF APIs-chave")) and a["Open Finance"] != "Sim":
            err.append((a["Nome"][:30], "papéis/APIs no OF sem estar no diretório"))
    teste(f"G6 Open Finance 'Via sistema' coerente ({n_via} singulares)", not err,
          f"{len(err)}: {err[:3]}")

    # G7 — indicadores do IF.data reverificados AO VIVO, linha a linha, no nível declarado
    #      (código da instituição ou do conglomerado): pega troca de linha e de nível
    def _rel(rel):
        return fetch(f"{OLINDA}/IFDATA/versao/v1/odata/IfDataValores(AnoMes=@AnoMes,"
                     f"TipoInstituicao=@TipoInstituicao,Relatorio=@Relatorio)",
                     {"@AnoMes": anomes, "@TipoInstituicao": 1, "@Relatorio": f"'{rel}'",
                      "$format": "json", "$top": 200000})["value"]

    def _cod(v):
        s = str(v or "")
        return s.zfill(8) if s.isdigit() else s

    def _rot(v):
        return " ".join(str(v or "").split())
    try:
        cli_vivo = {_cod(r["CodInst"]): r["Saldo"] for r in _rel("10")
                    if _rot(r.get("NomeColuna")) == "Quantidade de clientes com operações ativas"}
        bas_vivo = {_cod(r["CodInst"]): r["Saldo"] for r in _rel("5")
                    if _rot(r.get("NomeColuna")).startswith("Índice de Basileia")}
        _anomes_atual = anomes
        anomes = str(int(anomes) - 100)
        cli_base = {_cod(r["CodInst"]): r["Saldo"] for r in _rel("10")
                    if _rot(r.get("NomeColuna")) == "Quantidade de clientes com operações ativas"}
        anomes = _anomes_atual
        pj_vivo = collections.defaultdict(dict)
        for r in _rel("14"):
            pj_vivo[_cod(r["CodInst"])][_rot(r.get("NomeColuna"))] = r["Saldo"]
    except (requests.RequestException, KeyError, ValueError) as e:
        cli_vivo = bas_vivo = None
        teste("G7 indicadores do IF.data == fonte ao vivo", False, f"fonte indisponível: {e}")
    if cli_vivo is not None:
        err, conferidos = [], 0
        for a in aut:
            nivel = str(a.get("Nível dos indicadores") or "")
            tem = any(a.get(c) not in (None, "") for c in
                      ("Clientes de crédito (qtd)", "Índice de Basileia (%)",
                       "PJ micro e pequena (% da carteira PJ)"))
            if tem and not nivel:
                err.append((a["Nome"][:30], "indicador sem nível"))
                continue
            if not nivel:
                continue
            cod = (str(a["CNPJ raiz"]).zfill(8) if nivel.startswith("Instituição")
                   else str(a["Conglomerado prudencial"] or ""))
            cl = a.get("Clientes de crédito (qtd)")
            if cl not in (None, ""):
                conferidos += 1
                if cli_vivo.get(cod) is None or int(cli_vivo[cod]) != cl:
                    err.append((a["Nome"][:30], f"clientes {cl} vs fonte {cli_vivo.get(cod)} ({cod})"))
            ba = a.get("Índice de Basileia (%)")
            if ba not in (None, ""):
                vivo = bas_vivo.get(cod)
                if vivo is None or abs(round(vivo * 100, 2) - ba) > 0.011:
                    err.append((a["Nome"][:30], f"Basileia {ba} vs fonte {vivo} ({cod})"))
            yoy = a.get("Clientes de crédito YoY (%)")
            if yoy not in (None, ""):
                b0, b1 = cli_base.get(cod), cli_vivo.get(cod)
                if not b0 or not b1 or abs(round((b1 / b0 - 1) * 100, 1) - yoy) > 0.051:
                    err.append((a["Nome"][:30], f"clientes YoY {yoy} vs fonte {b0}->{b1} ({cod})"))
            pj = a.get("PJ micro e pequena (% da carteira PJ)")
            if pj not in (None, ""):
                d = pj_vivo.get(cod) or {}
                tot = d.get("Total da Carteira de Pessoa Jurídica")
                if not tot or abs(round(((d.get("Micro") or 0) + (d.get("Pequena") or 0)) / tot * 100, 2) - pj) > 0.011:
                    err.append((a["Nome"][:30], f"PJ micro+pequena {pj} vs fonte ({cod})"))
        teste(f"G7 clientes de crédito (e YoY), PJ micro/pequena e Basileia == IF.data ao vivo, no nível declarado "
              f"({conferidos} linhas conferidas)", not err, f"{len(err)}: {err[:3]}")

    # G8 — modalidades de crédito: a nova está entre as atuais; só aparece para quem reporta
    #      ao ranking de juros (bancos e financeiras — cooperativa ou IP seria linha trocada)
    err = []
    for a in aut:
        atuais = {m.strip() for m in str(a.get("Modalidades de crédito (BCB)") or "").split(";") if m.strip()}
        novas = {m.strip() for m in str(a.get("Modalidade de crédito nova (12 meses)") or "").split(";") if m.strip()}
        if novas - atuais:
            err.append((a["Nome"][:30], f"nova fora das atuais: {sorted(novas - atuais)[:1]}"))
        if atuais and a["Tipo de entidade (BCB)"] in ("Cooperativa de Crédito", "Instituição de Pagamento"):
            err.append((a["Nome"][:30], f"{a['Tipo de entidade (BCB)']} com modalidade de juros"))
    # a fonte ao vivo: toda modalidade publicada para uma amostra de 25 instituições tem de
    # existir para AQUELE CNPJ nas 3 semanas mais recentes do ranking (antes, deslocar a
    # coluna 7 linhas entre bancos passava)
    try:
        import juros_modalidades as _jm

        def _fj(url, params):
            r = requests.get(url, params=params, timeout=300, headers=HEADERS)
            r.raise_for_status()
            return r.json()
        # as MESMAS 2 semanas disjuntas que o gerador usa (as janelas do BCB são móveis)
        periodos = _jm._periodos_publicados(_fj, hoje) or []
        brutos_j = []
        for ini_p, _fim in (_jm._cadeia_semanal(periodos, hoje, 2) or []):
            linhas_p, _motivo = _jm._baixa_periodo(_fj, ini_p)
            brutos_j += linhas_p or []
        por_cnpj_j = collections.defaultdict(set)
        for r in brutos_j:
            por_cnpj_j[_jm.cnpj8_de(r.get("cnpj8"))].add(
                _jm._sem_acento(_jm.rotulo_modalidade(r.get("Segmento"), r.get("Modalidade"))))
        com_mod = [a for a in aut if a.get("Modalidades de crédito (BCB)")]
        random.seed(arq.stem + "juros")
        for a in random.sample(com_mod, min(25, len(com_mod))):
            c = str(a["CNPJ raiz"]).zfill(8)
            for mod in str(a["Modalidades de crédito (BCB)"]).split("; "):
                if _jm._sem_acento(mod) not in por_cnpj_j.get(c, set()):
                    err.append((a["Nome"][:30], f"'{mod[:40]}' não está na fonte para {c}"))
        fonte_ok_j = bool(brutos_j)
    except Exception as e:                                   # noqa: BLE001
        fonte_ok_j = False
        err.append(("fonte", f"ranking de juros indisponível: {e.__class__.__name__}"))
    teste(f"G8 modalidades de crédito: nova ⊆ atuais, só quem reporta e amostra == ranking do "
          f"BCB ao vivo{'' if fonte_ok_j else ' (fonte indisponível)'}", not err, f"{len(err)}: {err[:3]}")

    # G12 — APIs-chave do Open Finance conferidas contra o diretório ao vivo (B3 já baixou):
    #       cada API publicada na linha existe na organização daquele CNPJ
    import openfinance_detalhe as _ofd
    fam_por_rotulo = {v: k for k, v in _ofd.APIS_CHAVE.items()}
    if of_live:
        fam_vivo = collections.defaultdict(set)
        for o in of_live:
            raiz = _re.sub(r"\D", "", str(o.get("RegistrationId") or ""))[:8] or \
                _re.sub(r"\D", "", str(o.get("RegistrationNumber") or ""))[:8]
            for srv in o.get("AuthorisationServers") or []:
                for res in srv.get("ApiResources") or []:
                    fam_vivo[raiz.zfill(8) if raiz else ""].add(res.get("ApiFamilyType"))
        err = []
        n_apis = 0
        for a in aut:
            for rot in [x for x in str(a.get("OF APIs-chave") or "").split("; ") if x]:
                n_apis += 1
                fam = fam_por_rotulo.get(rot)
                if fam not in fam_vivo.get(str(a["CNPJ raiz"]).zfill(8), set()):
                    err.append((a["Nome"][:30], f"{rot[:40]} não está no diretório"))
        teste(f"G12 APIs-chave do Open Finance == diretório ao vivo ({n_apis} APIs conferidas)",
              not err, f"{len(err)}: {err[:3]}")
    else:
        teste("G12 APIs-chave do Open Finance == diretório ao vivo", False, "diretório indisponível agora")

    # G9 — pedido de nova licença: existe na aba Em autorização e é OUTRA licença
    proc_por_cnpj = collections.defaultdict(set)
    for pr in proc:
        if pr["CNPJ raiz"]:
            proc_por_cnpj[str(pr["CNPJ raiz"]).zfill(8)].add(pr["Segmento pretendido"])
    err = []
    for a in aut:
        ped = a.get("Pedido de nova licença em análise")
        if not ped:
            continue
        c = str(a["CNPJ raiz"]).zfill(8)
        if ped not in proc_por_cnpj.get(c, set()):
            err.append((a["Nome"][:30], f"pedido '{ped}' não está na aba Em autorização"))
        if _nn(ped) == _nn(a["Tipo de entidade (BCB)"]):
            err.append((a["Nome"][:30], "pedido da mesma licença que já tem"))
    teste("G9 'Pedido de nova licença' existe na fila e é outra licença", not err, str(err[:3]))

    # G10 — eventos da janela ainda descrevem a conta hoje
    err = []
    for a in aut:
        ev = str(a.get("Eventos recentes (180 d)") or "")
        if "Novo participante do Pix" in ev and not a["Participa do Pix"]:
            err.append((a["Nome"][:30], "entrou no Pix mas não participa"))
        if ("Entrou no Open Finance" in ev or "Publicou API" in ev) and a["Open Finance"] != "Sim":
            err.append((a["Nome"][:30], "evento de Open Finance sem estar no diretório"))
        if "Novo pedido em análise" in ev and not a.get("Pedido de nova licença em análise"):
            err.append((a["Nome"][:30], "evento de pedido sem pedido de nova licença"))
        if "Começou a operar" in ev and a["Situação"] != "Autorizada em Atividade":
            err.append((a["Nome"][:30], "começou a operar mas está sem atividade"))
    teste("G10 eventos recentes coerentes com a situação atual da conta", not err, str(err[:3]))

    # G11 — contratos das fontes: nenhum alarme grave nesta execução (alarme = mudança de
    #       formato na fonte; investigar antes de usar a planilha)
    graves = [l for l in leia if l.strip().startswith("- Contrato —")
              and "novo normal" not in l and "não sabe tratar" not in l]
    teste("G11 contratos das fontes sem alarme grave nesta execução", not graves,
          f"{len(graves)}: {[g[:120] for g in graves[:2]]}")

    # ================= H. GATILHOS PARA O SDR E CALENDÁRIO =================
    print("--- H. Gatilhos para o SDR, fichas e calendário regulatório")
    gat = le_aba(wb, "Gatilhos SDR") if "Gatilhos SDR" in wb.sheetnames else []
    gat = [g for g in gat if g.get("Gatilho")]
    import re as _reh
    sistema_tipos = ("Banco Múltiplo Cooperativo", "Confederação de Serviços")

    def fora_perfil(a):
        sis = str(a.get("Sistema cooperativo") or "")
        return (seg_de(a) in ("S1", "S2") or a["Tipo de entidade (BCB)"] in sistema_tipos
                or a["Classe da cooperativa"] in ("Central", "Confederação")
                or (a["Classe da cooperativa"] == "Singular" and sis and not sis.startswith("Nenhum")))

    def numeros(txt):
        return set(_reh.findall(r"\d[\d.]*\d|\d", str(txt or "")))

    de_conta = [g for g in gat if g["Gatilho"] not in ("Pedido de licença em análise",
                                                        "Consolidação de cooperativas (180 d)")]
    # H1 — gatilho de conta aponta para a conta certa, no perfil, com a pontuação do produto
    err = []
    for g in de_conta:
        a = aut_por_cnpj.get(str(g["CNPJ raiz"] or "").zfill(8))
        if not a:
            err.append((g["Conta"][:28], "fora da aba Autorizadas"))
            continue
        if (g["Conta"], g["Tipo"]) != (a["Nome"], a["Tipo de entidade (BCB)"]) or (g["UF"] or "") != (a["UF"] or ""):
            err.append((g["Conta"][:28], "nome/tipo/UF diferente da aba Autorizadas"))
        if fora_perfil(a):
            err.append((g["Conta"][:28], "S1/S2 ou sistema cooperativo"))
        if g["Pontuação"] != a.get(f"Score {g['Produto']}"):
            err.append((g["Conta"][:28], f"pontuação {g['Pontuação']} != Score {g['Produto']}"))
    teste(f"H1 gatilhos de conta ({len(de_conta)}) coerentes com a aba Autorizadas e no perfil",
          not err, f"{len(err)}: {err[:3]}")

    # H2 — Pix indireto: tipo no SPI e nº de chaves conferidos nas abas
    tipo_spi = {str(p["CNPJ raiz"]).zfill(8): p["Tipo no SPI"] for p in pix if p["CNPJ raiz"]}
    err = []
    for g in [g for g in gat if g["Gatilho"] == "Pix indireto com base grande"]:
        c = str(g["CNPJ raiz"]).zfill(8)
        a = aut_por_cnpj.get(c) or {}
        ch = a.get("Chaves Pix (qtd)") or 0
        if tipo_spi.get(c) != "Indireto" or ch < 100000 or f"{ch:,.0f}".replace(",", ".") not in g["Fato"]:
            err.append((g["Conta"][:28], f"SPI {tipo_spi.get(c)}, {ch} chaves"))
    teste("H2 'Pix indireto com base grande' == aba do Pix (indireto, >= 100 mil chaves)", not err, str(err[:3]))

    # H3 — subiu de segmento: é a migração MAIS RECENTE da conta, em até 12 meses, e é subida
    mais_recente = {}
    for m in sorted(mig, key=lambda m: m["Trimestre"], reverse=True):
        mais_recente.setdefault(str(m["CNPJ raiz"]).zfill(8), m)
    corte_12m = (data_planilha - dt.timedelta(days=365)).strftime("%Y-%m")
    ordem_s = {"S1": 1, "S2": 2, "S3": 3, "S4": 4, "S5": 5}
    err = []
    for g in [g for g in gat if g["Gatilho"] == "Subiu de segmento"]:
        m = _reh.search(r"passou de (S\d) para (S\d) no IF\.data \((\d{4}-\d{2})\)", g["Fato"])
        mr = mais_recente.get(str(g["CNPJ raiz"]).zfill(8))
        if not m or not mr or (mr["De"], mr["Para"], mr["Trimestre"]) != m.groups():
            err.append((g["Conta"][:28], f"fato {m and m.groups()} vs migração {mr and (mr['De'], mr['Para'], mr['Trimestre'])}"))
        elif m.group(3) < corte_12m or ordem_s[m.group(2)] >= ordem_s[m.group(1)]:
            err.append((g["Conta"][:28], "não é subida nos últimos 12 meses"))
    teste("H3 'Subiu de segmento' == migração mais recente da aba Migrações (12 meses)", not err, str(err[:3]))

    # H4 — pedidos: existem na aba Em autorização, sem pessoa física e sem ativos virtuais
    por_pe = {str(p["Nº do processo (PE)"]): p for p in proc}
    err = []
    for g in [g for g in gat if g["Gatilho"] == "Pedido de licença em análise"]:
        pe = (_reh.search(r"\(PE (\d+)\)", g["Fato"]) or [None, None])[1]
        p = por_pe.get(pe)
        if (not p or p["Interessado"] != g["Conta"] or g["Conta"] == "Pessoa física (nome omitido)"
                or "Ativos Virtuais" in str(p["Segmento pretendido"])):
            err.append((str(g["Conta"])[:28], f"PE {pe}"))
    teste("H4 pedidos em análise == aba Em autorização (sem PF, sem ativos virtuais)", not err, str(err[:3]))

    # H5 — cooperativas de porte: singular, sem grande sistema, ativo >= R$ 300 mi (valor no fato)
    err = []
    for g in [g for g in gat if g["Gatilho"] == "Cooperativa independente de porte"]:
        a = aut_por_cnpj.get(str(g["CNPJ raiz"]).zfill(8)) or {}
        at = a.get("Ativo total (R$ mi)")
        if (a.get("Classe da cooperativa") != "Singular" or not str(a.get("Sistema cooperativo") or "").startswith("Nenhum")
                or not isinstance(at, (int, float)) or at < 300 or f"{at:,.0f}".replace(",", ".") not in g["Fato"]):
            err.append((g["Conta"][:28], f"ativo {at}, sistema {a.get('Sistema cooperativo')}"))
    teste("H5 cooperativas independentes de porte == colunas da aba Autorizadas", not err, str(err[:3]))

    # H6 — ondas de crédito: quem 'começou' tem a modalidade como nova; quem tem 'perfil' não a
    #      opera e opera a irmã citada
    import unicodedata as _ud

    def sem_acento(s):
        return "".join(c for c in _ud.normalize("NFKD", str(s or "")) if not _ud.combining(c)).lower()
    err = []
    for g in [g for g in gat if g["Gatilho"].startswith("Onda de crédito")]:
        trecho = _reh.match(r"Onda de crédito: (.+) \((começou|perfil para começar)\)", g["Gatilho"])
        a = aut_por_cnpj.get(str(g["CNPJ raiz"]).zfill(8)) or {}
        atuais = sem_acento(a.get("Modalidades de crédito (BCB)"))
        novas = sem_acento(a.get("Modalidade de crédito nova (12 meses)"))
        if not trecho:
            err.append((g["Conta"][:28], "rótulo")); continue
        alvo, tipo_o = trecho.groups()
        if tipo_o == "começou" and alvo not in novas:
            err.append((g["Conta"][:28], f"não tem {alvo} como nova"))
        if tipo_o != "começou":
            irma = (_reh.search(r"opera (.+?) mas não", g["Fato"]) or [None, ""])[1].split(", ")[0]
            if alvo in atuais or not irma or irma not in atuais:
                err.append((g["Conta"][:28], f"perfil: opera {alvo}? {alvo in atuais}; irmã '{irma}'? {irma in atuais}"))
    teste("H6 ondas de crédito == modalidades da aba Autorizadas", not err, f"{len(err)}: {err[:3]}")

    # H7 — mudança de grupo conferida AO VIVO nos dois trimestres do IF.data
    grupo_g = [g for g in gat if g["Gatilho"] == "Mudou de grupo (IF.data)"]
    if grupo_g:
        a_, m_ = int(anomes[:4]), int(anomes[4:])
        anterior_q = f"{a_ - 1}12" if m_ <= 3 else f"{a_}{m_ - 3:02d}"
        try:
            ant_q = {str(r["CodInst"]).zfill(8): r for r in fetch(
                f"{OLINDA}/IFDATA/versao/v1/odata/IfDataCadastro(AnoMes=@AnoMes)",
                {"@AnoMes": anterior_q, "$format": "json", "$top": 200000})["value"]
                if r.get("Td") == "I" and str(r.get("CodInst") or "").isdigit()}
            err = []
            for g in grupo_g:
                c = str(g["CNPJ raiz"]).zfill(8)
                x, y = ant_q.get(c) or {}, ifd_por_cnpj8.get(c) or {}
                if ((x.get("CodConglomeradoPrudencial") or "") == (y.get("CodConglomeradoPrudencial") or "")
                        and (x.get("CnpjInstituicaoLider") or "") == (y.get("CnpjInstituicaoLider") or "")):
                    err.append((g["Conta"][:28], "IF.data não mostra troca de grupo/líder"))
            teste(f"H7 'Mudou de grupo' == IF.data ao vivo ({anterior_q} e {anomes})", not err, str(err[:3]))
        except Exception as e:                              # noqa: BLE001
            teste("H7 'Mudou de grupo' == IF.data ao vivo", False, f"fonte indisponível: {e.__class__.__name__}")
    else:
        teste("H7 'Mudou de grupo' == IF.data ao vivo", True, "nenhuma troca de grupo nesta execução")

    # H8 — razão social e consolidação conferidas no histórico de estados gravados
    nomes_hist = collections.defaultdict(set)
    for p_est in sorted((PASTA / "historico").glob("estado-*.json")):
        for k, v in json.loads(p_est.read_text(encoding="utf-8")).get("autorizadas", {}).items():
            nomes_hist[k].add(v.get("nome"))
    err = []
    for g in [g for g in gat if g["Gatilho"] == "Mudou de razão social (180 d)"]:
        antes = (_reh.search(r"\(antes: (.+)\)$", g["Fato"]) or [None, ""])[1]
        if antes not in nomes_hist.get(str(g["CNPJ raiz"]).zfill(8), set()):
            err.append((g["Conta"][:28], f"nome anterior '{antes[:25]}' não está no histórico"))
    for g in [g for g in gat if g["Gatilho"] == "Consolidação de cooperativas (180 d)"]:
        n = int(_reh.match(r"(\d+)", g["Conta"]).group(1))
        if g["Fato"].count("(") != n:
            err.append((g["Conta"][:28], "contagem diferente da lista de nomes"))
    teste("H8 troca de razão social e consolidação conferidas no histórico do radar", not err, str(err[:3]))

    # H9 — aberturas: começam com o fato ('Vi ...'), terminam em pergunta, não falam da Matera
    #      nem de clientes, e todo número citado está no fato (gatilho) ou na conta (Contas)
    contas_h = [c for c in le_aba(wb, "Contas da semana") if c.get("CNPJ raiz")] \
        if "Contas da semana" in wb.sheetnames else []
    err = []
    for g in gat:
        ab = str(g.get("Abertura sugerida") or "")
        if not ab:
            continue
        if not ab.startswith("Vi ") or not ab.endswith("?") or _reh.search(r"Matera|cliente", ab):
            err.append((str(g["Conta"])[:28], "formato da abertura"))
        sobra = numeros(ab) - numeros(g["Fato"]) - numeros(g["Conta"])
        if sobra:
            err.append((str(g["Conta"])[:28], f"número(s) fora do fato: {sorted(sobra)}"))
    for c in contas_h:
        ab = str(c.get("Abertura sugerida") or "")
        a = aut_por_cnpj.get(str(c["CNPJ raiz"]).zfill(8)) or {}
        m = _reh.search(r"cresceu (\d+)% em 12 meses", ab)
        if m and (not isinstance(a.get("Carteira YoY (%)"), (int, float)) or abs(a["Carteira YoY (%)"] - int(m.group(1))) > 0.51):
            err.append((c["Conta"][:28], f"crescimento {m.group(1)}% vs {a.get('Carteira YoY (%)')}"))
        f = str(c.get("Ficha") or "")
        for rx, col in ((r"ativo R\$ ([\d.]+) mi", "Ativo total (R$ mi)"), (r"carteira R\$ ([\d.]+) mi", "Carteira de crédito (R$ mi)"),
                        (r"([\d.]+) chaves", "Chaves Pix (qtd)")):
            mm = _reh.search(rx, f)
            if mm and (not isinstance(a.get(col), (int, float)) or int(mm.group(1).replace(".", "")) != round(a[col])):
                err.append((c["Conta"][:28], f"ficha: {mm.group(0)} vs {a.get(col)}"))
    teste(f"H9 aberturas e fichas só com fatos da planilha ({sum(1 for g in gat if g.get('Abertura sugerida'))} aberturas)",
          not err, f"{len(err)}: {err[:3]}")

    # H10 — calendário: prazo futuro, fonte oficial e público afetado recalculado aqui
    cal = le_aba(wb, "Calendário regulatório") if "Calendário regulatório" in wb.sheetnames else []
    cal = [c for c in cal if c.get("Prazo")]
    reg_json = PASTA / "codigo" / "regulatorio.json"
    if cal:
        regras = {(r["tema"], r["obrigacao"]): r for r in json.loads(reg_json.read_text(encoding="utf-8-sig"))["calendario"]}
        oficiais = ("bcb.gov.br", "planalto.gov.br", "gov.br", "openfinancebrasil.org.br")
        err = []
        for c in cal:
            prazo = dt.datetime.strptime(c["Prazo"], "%d/%m/%Y").date()
            dominio = _reh.sub(r"^https://(www\.)?", "", str(c["Fonte"])).split("/")[0]
            if prazo < data_planilha:
                err.append((c["Tema"], "prazo vencido"))
            if not any(dominio == d or dominio.endswith("." + d) for d in oficiais):
                err.append((c["Tema"], f"fonte não oficial: {dominio}"))
            r = regras.get((c["Tema"], c["Obrigação"]))
            if not r:
                err.append((c["Tema"], "não está no regulatorio.json")); continue
            if (r.get("alcance") == "total") != (c["Alcance"] == "todas do recorte"):
                err.append((c["Tema"], "alcance diferente do regulatorio.json"))
            ap = r.get("aplica_a") or {}

            def vale(a):
                return ((not ap.get("tipos") or a["Tipo de entidade (BCB)"] in ap["tipos"])
                        and (not ap.get("segmentos") or seg_de(a) in ap["segmentos"])
                        and (ap.get("condicao") != "participa_pix" or bool(a["Participa do Pix"]))
                        and (ap.get("condicao") != "open_finance" or a["Open Finance"] == "Sim"))
            if sum(1 for a in aut if vale(a)) != c["Instituições no recorte"]:
                err.append((c["Tema"], "público afetado não fecha com a aba Autorizadas"))
        teste(f"H10 calendário regulatório ({len(cal)} prazos): futuro, fonte oficial, público recalculado",
              not err, str(err[:3]))
    else:
        futuros = 0
        if reg_json.exists():
            futuros = sum(1 for r in json.loads(reg_json.read_text(encoding="utf-8-sig")).get("calendario", [])
                          if str(r.get("prazo", "")) >= data_planilha.isoformat())
        teste("H10 calendário regulatório: nenhum prazo futuro do regulatorio.json sumiu da aba",
              futuros == 0, f"{futuros} prazo(s) futuro(s) no regulatorio.json não apareceram na aba")

    # H11 — a cópia congelada do IF.data (insumo do ensaio com a API fora) está na mesma
    #       data-base da planilha: o gerador a renova sozinho quando chega trimestre novo
    man = PASTA / "historico" / "copia-ifdata" / "manifesto.json"
    db_copia = json.loads(man.read_text(encoding="utf-8")).get("data_base") if man.exists() else None
    teste(f"H11 cópia congelada do IF.data em dia (cópia {db_copia}, planilha {anomes})",
          db_copia == anomes, "rode: python codigo/ferramentas/ensaio_ifdata.py congelar")


    # ================= I. E-MAIL: SÓ O QUE MUDOU DESDE O ÚLTIMO E-MAIL =================
    print("--- I. E-mail: o que mudou desde o último e-mail")
    sys.path.insert(0, str(PASTA / "codigo"))
    import memoria_email as _me
    import re as _rei
    txt_i = sorted((PASTA / "relatorios").glob("novidades-*.txt"))[-1]
    corpo_i = txt_i.read_text(encoding="utf-8")
    plano_i = _me.le_plano(txt_i)
    base_i = _me.le_ultimo_envio(PASTA, data_planilha)
    contas_i = [c for c in le_aba(wb, "Contas da semana") if c.get("CNPJ raiz")] \
        if "Contas da semana" in wb.sheetnames else []

    # I1 — o .json da memória está ao lado do resumo e é desta execução, com a mesma base
    teste("I1 memória do e-mail gravada ao lado do resumo, desta execução e com a mesma base",
          bool(plano_i) and plano_i.get("data") == data_planilha.isoformat()
          and plano_i.get("base") == (base_i or {}).get("data")
          and txt_i.stem[-10:] == data_planilha.isoformat(),
          f"plano={plano_i and (plano_i.get('data'), plano_i.get('base'))} | base atual="
          f"{(base_i or {}).get('data')} | resumo {txt_i.name}")

    # I2 — cada conta tem o rótulo que os eventos e a memória mandam (recalculado aqui)
    def datas_do_porque(txt):
        out = []
        for m in _rei.finditer(r"\((\d{2})/(\d{2})\)", str(txt or "")):
            dia, mes = int(m.group(1)), int(m.group(2))
            ano = data_planilha.year if mes <= data_planilha.month else data_planilha.year - 1
            out.append(dt.date(ano, mes, dia))
        return out
    err = []
    base_d = dt.date.fromisoformat(base_i["data"]) if base_i else None
    mem_c = (base_i or {}).get("contas") or {}
    for c in contas_i:
        rot = str(c.get(_me.COL_CONTA) or "")
        novo = base_d is not None and any(d > base_d for d in datas_do_porque(c.get("Por que agora")))
        vezes_ant = (mem_c.get(c["CNPJ raiz"]) or {}).get("vezes")
        if base_d is None:
            esperado = _me.PRIMEIRO
        elif novo:
            esperado = _me.NOVO
        elif vezes_ant:
            esperado = (_me.rotulo_semana(vezes_ant + 1) if vezes_ant + 1 <= _me.SEMANAS_NO_EMAIL
                        else _me.FORA)
        else:
            esperado = _me.ENTROU
        if rot != esperado:
            err.append((c["Conta"], rot, esperado))
    teste(f"I2 contas: rótulo do e-mail bate com eventos e memória ({len(contas_i)} contas, base "
          f"{base_i and base_i['data']})", not err, str(err[:3]))

    # I3 — gatilhos: 'novo' = fora de todo e-mail dos últimos 180 dias; o resumo cita
    #      exatamente esses, com o total e a contagem certos por tipo
    gat_i = [g for g in (le_aba(wb, "Gatilhos SDR") if "Gatilhos SDR" in wb.sheetnames else [])
             if g.get("Gatilho")]
    corte_i = (data_planilha - dt.timedelta(days=_me.DIAS_MEMORIA)).isoformat()
    mem_g = {k for k, v in ((base_i or {}).get("gatilhos") or {}).items() if str(v) >= corte_i}
    tem_mem_g = bool(base_i) and isinstance(base_i.get("gatilhos"), dict)
    err = []
    for g in gat_i:
        g2 = dict(g, **{"CNPJ raiz": g.get("CNPJ raiz") or ""})
        esperado = "sim" if tem_mem_g and _me.chave_gatilho(g2) not in mem_g else ""
        if (g.get(_me.COL_NOVO) or "") != esperado:
            err.append((g["Gatilho"], g["Conta"], g.get(_me.COL_NOVO), esperado))
    por_tipo = collections.OrderedDict()
    for g in gat_i:
        if not g.get("Salesforce"):
            por_tipo.setdefault(g["Gatilho"], []).append(g)
    if base_i and "GATILHOS PARA PROSPECÇÃO" in corpo_i:
        bloco = corpo_i.split("GATILHOS PARA PROSPECÇÃO", 1)[1].split("\n\n", 1)[0]
        citados = {}
        for m in _rei.finditer(r"^\s+• (.+?): (\d+) \(\+(\d+) novos?: (.+?)( …)?\)$", bloco, _rei.M):
            citados[m.group(1)] = (int(m.group(2)), int(m.group(3)), m.group(4))
        for tipo_g, itens in por_tipo.items():
            novos = [i for i in itens if i.get(_me.COL_NOVO) == "sim"]
            if not novos:
                if tipo_g in citados:
                    err.append((tipo_g, "citado no resumo sem entrada nova"))
                elif f"{tipo_g} ({len(itens)})" not in bloco and "nenhuma entrada nova" not in bloco:
                    err.append((tipo_g, "sumiu do resumo (nem na linha 'sem entrada nova')"))
                continue
            if tipo_g not in citados:
                err.append((tipo_g, f"{len(novos)} novo(s) na aba, nada no resumo"))
                continue
            total, n_novos, nomes = citados[tipo_g]
            if (total, n_novos) != (len(itens), len(novos)):
                err.append((tipo_g, f"resumo {total}/+{n_novos}, aba {len(itens)}/+{len(novos)}"))
            # nome pode ter vírgula ("Crédito, Financiamento E Investimento"): compara a linha
            if nomes != ", ".join(_ger._curto(str(i["Conta"])) for i in novos[:4]):
                err.append((tipo_g, f"nomes do resumo '{nomes[:60]}' != aba"))
        if set(citados) - set(por_tipo):
            err.append(("resumo cita tipo que não está na aba", sorted(set(citados) - set(por_tipo))))
    teste(f"I3 gatilhos novos: marca da aba e linhas do resumo ({sum(1 for g in gat_i if g.get(_me.COL_NOVO) == 'sim')} novos de {len(gat_i)})",
          not err, str(err[:3]))

    # I4 — prazos do resumo = seleção da regra (alta, com instituição no perfil, até 60 dias
    #      ou novo no calendário), sem faltar nem sobrar data
    cal_i = [c for c in (le_aba(wb, "Calendário regulatório") if "Calendário regulatório" in wb.sheetnames else [])
             if c.get("Prazo")]
    sel = _me.prazos_do_email(cal_i)
    datas_sel = collections.Counter(c["Prazo"] for c in sel)
    bloco = (corpo_i.split("PRÓXIMOS PRAZOS REGULATÓRIOS", 1)[1].split("\n\n", 1)[0]
             if "PRÓXIMOS PRAZOS REGULATÓRIOS" in corpo_i else "")
    err = []
    datas_txt = {}
    for m in _rei.finditer(r"^\s+• (\d{2}/\d{2}/\d{4}) — (?:(\d+) prazos: )?", bloco, _rei.M):
        datas_txt[m.group(1)] = int(m.group(2) or 1)
    if datas_txt != dict(datas_sel):
        err.append(f"resumo {datas_txt} != regra {dict(datas_sel)}")
    if any(c.get("Confiança") != "alta" or not c.get(_me.COL_RECORTE) for c in sel):
        err.append("prazo de confiança não alta ou sem instituição no perfil no e-mail")
    mem_p = {k for k, v in ((base_i or {}).get("prazos") or {}).items() if str(v) >= corte_i}
    for c in cal_i:
        esperado = "sim" if base_i and mem_p and _me.chave_prazo(c) not in mem_p else ""
        if (c.get(_me.COL_NOVO) or "") != esperado:
            err.append(f"marca 'novo' do prazo {c['Prazo']} {c['Tema']}: aba '{c.get(_me.COL_NOVO)}', esperado '{esperado}'")
            break
    teste(f"I4 prazos do resumo seguem a regra ({len(sel)} prazo(s) em {len(datas_sel)} data(s))",
          not err, str(err[:2]))

    # I5 — Novidades: linhas de execuções não enviadas = replay daquelas execuções; sem
    #      execução intermediária, toda linha de evento é desta execução
    inter_i = (plano_i or {}).get("intermediarias") or []
    nov_i = le_aba(wb, "Novidades")
    hoje_br = data_planilha.strftime("%d/%m/%Y")
    err = []
    datas_linhas = collections.Counter(n.get("Detectado em") for n in nov_i
                                       if n["Categoria"] not in ("Referência", "Primeira execução", "Sem novidades"))
    esperadas = {hoje_br} | {dt.date.fromisoformat(d).strftime("%d/%m/%Y") for d in inter_i}
    if set(datas_linhas) - esperadas:
        err.append(f"linhas com data fora desta execução e das intermediárias: {sorted(set(datas_linhas) - esperadas)}")
    if inter_i:
        estados_i = [json.loads(p.read_text(encoding="utf-8"))
                     for p in sorted((PASTA / "historico").glob("estado-*.json"))]
        rep = dict(_ger.replay_novidades(estados_i))
        for d in inter_i:
            d_br = dt.date.fromisoformat(d).strftime("%d/%m/%Y")
            ab = collections.Counter((n["Categoria"], str(n["Item"])) for n in nov_i
                                     if n.get("Detectado em") == d_br)
            re_ = collections.Counter((n["Categoria"], str(n["Item"])) for n in rep.get(d, [])
                                      if n["Categoria"] not in ("Referência", "Primeira execução", "Sem novidades"))
            if ab != re_:
                err.append(f"{d_br}: aba {sum(ab.values())} linhas, replay {sum(re_.values())}")
    teste(f"I5 Novidades cobrem desde o último e-mail (execuções intermediárias: {inter_i or 'nenhuma'})",
          not err, str(err[:2]))

    # I6 — dashboard anexável: é desta execução (o e-mail só anexa se for) e não manda
    #      procurar a planilha numa pasta que quem recebe não tem
    dash_i = PASTA / "dashboard-bacen.html"
    html_i = dash_i.read_text(encoding="utf-8") if dash_i.exists() else ""
    m = _rei.search(r'<meta name="radar-data" content="([\d-]+)">', html_i)
    teste("I6 dashboard desta execução, sem script e sem 'nesta mesma pasta' (vai anexo ao e-mail)",
          bool(m) and m.group(1) == data_planilha.isoformat() and "<script" not in html_i.lower()
          and "nesta mesma pasta" not in html_i,
          f"radar-data={m and m.group(1)} | planilha {data_planilha}")

    # I7 — regras da memória do e-mail em cenários fixos (sem rede, pasta temporária)
    import tempfile
    err = []
    D = dt.date

    def ev(*datas):
        return [{"data": x} for x in datas]
    conta = {"Conta": "X", "CNPJ raiz": "11111111", "Pontuação": 50, "Por que agora": ""}
    with tempfile.TemporaryDirectory() as tmp:
        p1 = _me.planeja([conta], {"11111111": ev(D(2027, 1, 4))}, [], [], None, D(2027, 1, 4))
        if p1["contas"][0][_me.COL_CONTA] != _me.PRIMEIRO:
            err.append("1º e-mail sem 'sim'")
        _me.promove(tmp, dict(p1, data="2027-01-04"), "t")
        b = _me.le_ultimo_envio(tmp, D(2027, 1, 11))
        p2 = _me.planeja([conta], {"11111111": ev(D(2027, 1, 4))}, [], [], b, D(2027, 1, 11))
        if p2["contas"][0][_me.COL_CONTA] != _me.rotulo_semana(2):
            err.append(f"2º e-mail sem sinal novo deveria ser 2ª semana: {p2['contas'][0][_me.COL_CONTA]}")
        _me.promove(tmp, dict(p2, data="2027-01-11"), "t")
        b = _me.le_ultimo_envio(tmp, D(2027, 1, 18))
        p3 = _me.planeja([conta], {"11111111": ev(D(2027, 1, 4))}, [], [], b, D(2027, 1, 18))
        if p3["contas"][0][_me.COL_CONTA] != _me.FORA:
            err.append("3º e-mail sem sinal novo deveria sair do e-mail")
        p3b = _me.planeja([conta], {"11111111": ev(D(2027, 1, 4), D(2027, 1, 15))}, [], [], b, D(2027, 1, 18))
        if p3b["contas"][0][_me.COL_CONTA] != _me.NOVO:
            err.append("evento de execução intermediária (15/01) deveria ser sinal novo")
        outra = dict(conta, **{"CNPJ raiz": "22222222"})
        p3c = _me.planeja([outra], {"22222222": ev(D(2027, 1, 2))}, [], [], b, D(2027, 1, 18))
        if p3c["contas"][0][_me.COL_CONTA] != _me.ENTROU:
            err.append("conta nova na lista com sinal antigo deveria ser 'entrou na lista'")
        # reenvio no mesmo dia: a base continua a do envio anterior
        if (_me.le_ultimo_envio(tmp, D(2027, 1, 11)) or {}).get("data") != "2027-01-04":
            err.append("rodada no dia do envio deveria comparar com o envio anterior")
        _me.promove(tmp, dict(p2, data="2027-01-11"), "t2")
        if (_me.le_ultimo_envio(tmp, D(2027, 1, 11)) or {}).get("data") != "2027-01-04":
            err.append("reenvio no mesmo dia perdeu a base anterior")
        ok_velho, _ = _me.promove(tmp, dict(p1, data="2027-01-04"), "t")
        if ok_velho:
            err.append("promoveu e-mail mais velho por cima do mais novo")
        # gatilho que sai por uma semana e volta não é novo; o que nunca foi a e-mail é
        g = {"Gatilho": "Subiu de segmento", "CNPJ raiz": "33333333", "Conta": "Y"}
        g_novo = {"Gatilho": "Subiu de segmento", "CNPJ raiz": "44444444", "Conta": "Z"}
        q1 = _me.planeja([], {}, [g], [], b, D(2027, 1, 18))
        _me.promove(tmp, dict(q1, data="2027-01-18"), "t")
        q2 = _me.planeja([], {}, [], [], _me.le_ultimo_envio(tmp, D(2027, 1, 25)), D(2027, 1, 25))
        _me.promove(tmp, dict(q2, data="2027-01-25"), "t")
        q3 = _me.planeja([], {}, [g, g_novo], [], _me.le_ultimo_envio(tmp, D(2027, 2, 1)), D(2027, 2, 1))
        marcas = [x[_me.COL_NOVO] for x in q3["gatilhos"]]
        if marcas != ["", "sim"]:
            err.append(f"gatilho que voltou / gatilho novo: {marcas}")
    # prazos: só alta, com instituição no perfil, até 60 dias ou novo no calendário até 1 ano
    def pz(dias, conf="alta", rec=10, novo=""):
        return {"Prazo": "x", "Dias até o prazo": dias, "Confiança": conf, _me.COL_RECORTE: rec, _me.COL_NOVO: novo}
    sel_t = _me.prazos_do_email([pz(10), pz(10, conf="media"), pz(10, rec=0), pz(90), pz(90, novo="sim"),
                                 pz(400, novo="sim"), pz(-1)])
    if [(c["Dias até o prazo"], c[_me.COL_NOVO]) for c in sel_t] != [(10, ""), (90, "sim")]:
        err.append(f"seleção de prazos: {[(c['Dias até o prazo'], c[_me.COL_NOVO]) for c in sel_t]}")
    inter_t = _me.execucoes_intermediarias([("2027-01-04", 1), ("2027-01-06", 2), ("2027-01-11", 3)],
                                           {"data": "2027-01-04"}, D(2027, 1, 11))
    if [d for d, _ in inter_t] != ["2027-01-06"]:
        err.append(f"execuções intermediárias: {inter_t}")
    teste("I7 regras da memória do e-mail (2 semanas, sinal novo, reenvio, gatilho que volta, prazos)",
          not err, str(err[:3]))

    # I8 — resposta do time vai para o Operador (Reply-To), não para a caixa do remetente
    import envio_email as _ee
    from email.utils import formataddr as _fa
    err = []
    lista_i8, _ = _ee.le_destinatarios(PASTA / "destinatarios.xlsx")
    ops_i8 = lista_i8["Operador"]
    msg_i8 = _ee.monta_mensagem("t", "<p>t</p>", "t", "radar@exemplo.com",
                                {"Para": [("Fulano", "fulano@exemplo.com")]}, responder_para=ops_i8)
    if (msg_i8["Reply-To"] or "") != ", ".join(_fa(o) for o in ops_i8):
        err.append(f"Reply-To montado: {msg_i8['Reply-To']!r}")
    if _ee.monta_mensagem("t", "<p>t</p>", "t", "radar@exemplo.com", {"Para": [("F", "f@exemplo.com")]})["Reply-To"]:
        err.append("Reply-To sem pedido")
    _cfg_i8 = json.loads((PASTA / "config.json").read_text(encoding="utf-8")) if (PASTA / "config.json").exists() else {}
    _conta_i8 = (_cfg_i8.get("conta_ses") or "").strip() or _ee.conta_ses_padrao()
    ok_sim, msg_sim = _ee.envia_radar(PASTA, _conta_i8, simular=True)
    if ok_sim and (("respostas para: " in msg_sim) != bool(ops_i8)
                   or any(e not in msg_sim.split("respostas para: ")[-1] for _, e in ops_i8)):
        err.append("envio para a lista não leva o Operador como 'responder para'")
    ok_t, msg_t = _ee.envia_radar(PASTA, _conta_i8, so_operador=True, teste=True, simular=True)
    if ok_t and "respostas para" in msg_t:
        err.append("e-mail só para o Operador não precisa de 'responder para'")
    teste(f"I8 respostas do time vão para o Operador ({len(ops_i8)} operador(es)), nunca para o remetente",
          not err and bool(ops_i8), str(err[:3]) or "sem Operador em destinatarios.xlsx")

    # I9 — corpo HTML do e-mail: cada conta em bloco (cabe no celular), com o nome curto do resumo,
    #      o produto, o porquê e a abertura da aba, na ordem da aba; rodapé com as fontes certas
    import html as _h9
    err = []
    xl9 = sorted((PASTA / "relatorios").glob("mapeamento-bacen-*.xlsx"))
    tx9 = sorted((PASTA / "relatorios").glob("novidades-*.txt"))
    if xl9 and tx9:
        contas_9 = _ee.le_contas(xl9[-1])
        texto_9 = tx9[-1].read_text(encoding="utf-8")
        corpo_9 = _ee.html_resumo(texto_9, contas_9, data_ref=xl9[-1].stem[-5:][3:] + "/" + xl9[-1].stem[-5:][:2],
                                  responder=True)
        if "<th" in corpo_9 or "white-space:nowrap" in corpo_9:
            err.append("tabela larga de contas voltou (não cabe no celular)")
        pos_9 = -1
        for c in _ee.contas_do_email(contas_9):
            nome_9 = _h9.escape(_ger._curto(str(c["Conta"])))
            i9 = corpo_9.find(f"<b>{nome_9}</b>")
            if i9 < 0:
                err.append(f"conta sem o nome curto no e-mail: {nome_9}")
                continue
            if i9 < pos_9:
                err.append(f"conta fora da ordem da aba: {nome_9}")
            pos_9 = i9
            for campo in ("Produto sugerido", "Por que agora", "Abertura sugerida"):
                if c.get(campo) and _h9.escape(str(c[campo])) not in corpo_9:
                    err.append(f"{nome_9}: '{campo}' da aba não está no e-mail")
        rod_9 = corpo_9[corpo_9.rfind("Enviado automaticamente"):]
        tem_sf = "CLIENTES E NEGOCIAÇÕES" in texto_9 or "O RADAR NO FUNIL" in texto_9
        if ("Salesforce" in rod_9) != tem_sf:
            err.append("rodapé não diz as fontes certas (Salesforce)")
        if "responder este e-mail" not in rod_9:
            err.append("rodapé sem o convite a responder")
        if "responder este e-mail" in _ee.html_resumo(texto_9, contas_9):
            err.append("convite a responder sem 'responder para'")
    else:
        err.append("planilha/resumo não encontrados")
    teste("I9 corpo do e-mail: contas em blocos com nome curto, produto, porquê e abertura da aba; rodapé com as fontes",
          not err, str(err[:3]))

    # I10 — portão de qualidade: teste que só olha os arquivos e falha segura o e-mail; falha de
    #       conferência ao vivo não segura; bateria que não terminou segura; a segunda-feira passa
    #       pelo portão antes de enviar
    import inspect as _insp
    import re as _re10
    err = []
    casos_10 = [("[PASS] A1 x\n[PASS] I9 y\nRESULTADO: 2/2 testes passaram", True, []),
                ("[FAIL] C1 amostra — detalhe\n[PASS] F2 y\nRESULTADO: 1/2 testes passaram", True, []),
                ("[PASS] C1 x\n[FAIL] F2 resumo — detalhe\n[FAIL] J5 z — d\nRESULTADO: 1/3 testes passaram",
                 False, ["F2"]),
                ("Traceback (most recent call last):\nrequests.exceptions.ConnectionError: ...", False, [])]
    for saida_10, ok_esp, seguram_esp in casos_10:
        ok_10, motivo_10, seguram_10, _ = _ger.avalia_bateria(saida_10)
        if ok_10 != ok_esp or seguram_10 != seguram_esp:
            err.append(f"avalia_bateria({saida_10[:30]!r}…) = {ok_10}, {seguram_10}")
    ids_10 = set(_re10.findall(r'teste\(\s*f?"([A-L]\d+[a-z]?)\b', Path(__file__).read_text(encoding="utf-8")))
    if not _ger.TESTES_QUE_USAM_INTERNET <= ids_10:
        err.append(f"códigos que não existem na bateria: {sorted(_ger.TESTES_QUE_USAM_INTERNET - ids_10)}")
    fonte_10 = _insp.getsource(_ger.executa_agendado)
    if not (0 <= fonte_10.find("portao_de_qualidade()") < fonte_10.find("envia_radar(")):
        err.append("a execução agendada não passa pelo portão antes de enviar")
    teste("I10 portão de qualidade: falha nos arquivos segura o e-mail, falha ao vivo não, bateria incompleta segura",
          not err, str(err[:3]))

    # ================= J. NORMAS NOVAS DO BCB =================
    print("--- J. Normas novas do BCB (busca de normas ao vivo)")
    import normas_bcb as _nb
    import re
    import unicodedata as _ud
    normas_j = [n for n in (le_aba(wb, "Normas do BCB") if "Normas do BCB" in wb.sheetnames else [])
                if n.get("Norma")]
    TIPOS_J = ("Resolução CMN", "Resolução BCB", "Resolução Conjunta", "Instrução Normativa BCB",
               "Circular", "Carta Circular")
    ABREV_J = {"Resolução CMN": "Res. CMN", "Resolução BCB": "Res. BCB", "Resolução Conjunta": "Res. Conjunta",
               "Instrução Normativa BCB": "IN BCB", "Circular": "Circular", "Carta Circular": "Carta Circular"}

    def nt(s):          # 'Resolução CMN N° 5.354' == 'Resolução CMN nº 5.354'
        s = "".join(c for c in _ud.normalize("NFKD", str(s or "")) if not _ud.combining(c)).lower()
        return re.sub(r"\bn[o°]\b\.?|\bn[o°](?=\s)", "n", s.replace("°", "o")).replace(" ", "")

    # J1 — leitor próprio da busca de normas (não usa normas_bcb): toda norma da aba existe lá,
    #      com a mesma data; e nenhuma norma acompanhada, publicada antes do dia da planilha e
    #      dentro da janela, ficou fora da aba
    inicio_j = data_planilha - dt.timedelta(days=_nb.DIAS_JANELA - 1)
    vivas, pagina, falhou = {}, 0, ""
    while pagina < 6:
        try:
            r = requests.get("https://www.bcb.gov.br/api/search/app/normativos/buscanormativos",
                             params={"querytext": "ContentType:normativo AND contentSource:normativos",
                                     "rowlimit": 200, "startrow": 200 * pagina,
                                     "sortlist": "Data1OWSDATE:descending"}, headers=HEADERS, timeout=120)
            linhas_j = r.json()["Rows"]
        except Exception as e:                                   # noqa: BLE001
            falhou = f"{e.__class__.__name__}"
            break
        for x in linhas_j:
            m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(x.get("RefinableString01") or ""))
            if not m:
                continue
            d = dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            if (x.get("TipodoNormativoOWSCHCS") in TIPOS_J and str(x.get("RevogadoOWSBOOL")) != "1"
                    and str(x.get("CanceladoOWSBOOL")) != "1"):
                vivas[nt(x["title"])] = d
        if len(linhas_j) < 200 or (m and d < inicio_j):
            break
        pagina += 1
    err = []
    if falhou:
        err.append(f"busca de normas fora do ar no teste: {falhou}")
    else:
        for n in normas_j:
            d_aba = dt.datetime.strptime(str(n["Publicada em"]), "%d/%m/%Y").date()
            if vivas.get(nt(n["Norma"])) != d_aba:
                err.append(f"{n['Norma']}: aba {d_aba}, busca {vivas.get(nt(n['Norma']))}")
            if not str(n.get("Link") or "").startswith("https://www.bcb.gov.br/estabilidadefinanceira/exibenormativo?"):
                err.append(f"{n['Norma']}: link fora do site do BCB")
        na_aba = {nt(n["Norma"]) for n in normas_j}
        faltando = [t for t, d in vivas.items() if inicio_j < d < data_planilha and t not in na_aba]
        if faltando:
            err.append(f"{len(faltando)} norma(s) da busca fora da aba: {faltando[:3]}")
    teste(f"J1 aba Normas do BCB = busca de normas ao vivo ({len(normas_j)} normas, janela de "
          f"{_nb.DIAS_JANELA} dias)", not err, str(err[:3]))

    # J2 — o e-mail cita exatamente as marcadas 'sim', novas desde o último e-mail, com
    #      produto Matera e não internas, no máximo 8, na mesma ordem da aba
    col_e = "No e-mail desta semana"
    sim_j = [n for n in normas_j if n.get(col_e) == "sim"]
    mem_n = (base_i or {}).get("normas")
    base_dj = dt.date.fromisoformat(base_i["data"]) if base_i else None
    err = []
    for n in normas_j:
        d_aba = dt.datetime.strptime(str(n["Publicada em"]), "%d/%m/%Y").date()
        tipo, numero = str(n["Norma"]).split(" nº ")
        chave_j = f"{tipo}|{int(numero.replace('.', ''))}"
        if base_dj is None:
            novo = (data_planilha - d_aba).days <= 7
        elif isinstance(mem_n, dict):
            novo = chave_j not in {k for k, v in mem_n.items() if str(v) >= corte_i}
        else:
            novo = d_aba >= base_dj
        if (n.get("Novo desde o último e-mail") == "sim") != novo:
            err.append(f"{n['Norma']}: marca 'novo' errada")
        relevante = not str(n["Produto Matera provável"]).startswith("—")
        if n.get(col_e) == "sim" and not (novo and relevante):
            err.append(f"{n['Norma']}: no e-mail sem ser nova e com produto")
    if len(sim_j) > _nb.MAX_NO_EMAIL:
        err.append(f"{len(sim_j)} normas no e-mail (máximo {_nb.MAX_NO_EMAIL})")
    bloco = (corpo_i.split("NORMAS NOVAS DO BCB", 1)[1].split("\n\n", 1)[0]
             if "NORMAS NOVAS DO BCB" in corpo_i else "")
    citadas = re.findall(r"^\s+• \d{2}/\d{2} — (.+?) \(", bloco, re.M)
    esperadas = [f"{ABREV_J[str(n['Norma']).split(' nº ')[0]]} {str(n['Norma']).split(' nº ')[1]}" for n in sim_j]
    if citadas != esperadas:
        err.append(f"resumo cita {citadas[:3]}, aba marca {esperadas[:3]}")
    teste(f"J2 normas do e-mail: novas, com produto Matera e iguais à aba ({len(sim_j)} no e-mail)",
          not err, str(err[:3]))

    # J3 — regras fixas: classificação, tipos, revogada, norma interna e norma alterada
    err = []
    casos = [("Altera o leiaute do Documento 6209 para remessa de informações relativas a pagamentos de varejo",
              {"Pagamentos", "RegTech"}, False),
             ("Institui a Política de Gestão da Continuidade de Negócios do Banco Central do Brasil – PGCN-BCB.",
              set(), True),
             ("Altera o Regulamento do Programa de Assistência à Saúde dos Servidores do Banco Central do Brasil.",
              set(), True),
             ("Dispõe sobre os critérios gerais para elaboração e remessa de documentos contábeis", {"RegTech"}, False),
             ("Autoriza a utilização de Conta de Liquidação no Proagro.", set(), False),
             # "instituições de pagamento" e "pagamento de principal e juros" não são o tema pagamentos
             ("Dispõe sobre os critérios contábeis aplicáveis a instrumentos financeiros pelas instituições "
              "de pagamento e sobre fluxos de caixa como somente pagamento de principal e juros", {"RegTech"}, False),
             ("Dispõe sobre arranjos de pagamento e instituições de pagamento", {"Pagamentos"}, False)]
    for ementa, esperado, interna in casos:
        p, i = _nb.classifica(ementa)
        if set(p) != esperado or i != interna:
            err.append(f"classifica({ementa[:40]}…) = {p}, {i}")

    def fake_fetch(url, params):
        q = params.get("querytext", "")
        if "title:" in q:
            return {"Rows": [{"title": "Resolução CMN N° 4.995", "AssuntoNormativoOWSMTXT":
                              "Limite das operações de crédito com o setor público."}]}
        hoje_br = data_planilha.strftime("%d/%m/%Y")
        base_row = {"RevogadoOWSBOOL": "0", "CanceladoOWSBOOL": "0", "RefinableString01": f"string;#{hoje_br} 10:00",
                    "data": data_planilha.isoformat() + "T13:00:00Z"}
        return {"Rows": [
            dict(base_row, title="Resolução CMN N° 5.354", TipodoNormativoOWSCHCS="Resolução CMN",
                 NumeroOWSNMBR="5354.0", AssuntoNormativoOWSMTXT="Altera a Resolução CMN nº 4.995, de 24 de março de 2022."),
            dict(base_row, title="Comunicado N° 1", TipodoNormativoOWSCHCS="Comunicado", NumeroOWSNMBR="1.0",
                 AssuntoNormativoOWSMTXT="Divulga pedido de autorização de pagamento"),
            dict(base_row, title="Resolução BCB N° 9", TipodoNormativoOWSCHCS="Resolução BCB", NumeroOWSNMBR="9.0",
                 AssuntoNormativoOWSMTXT="Pix revogado", RevogadoOWSBOOL="1")]}
    linhas_t, prob_t = _nb.busca(fake_fetch, data_planilha)
    if prob_t or [l["Norma"] for l in linhas_t] != ["Resolução CMN nº 5.354"]:
        err.append(f"busca sintética: {prob_t} {[l['Norma'] for l in linhas_t]}")
    elif linhas_t[0]["Produto Matera provável"] != "Crédito" or "4.995" not in linhas_t[0]["Base da classificação"]:
        err.append(f"norma alterada não classificou: {linhas_t[0]['Produto Matera provável']}")
    _, prob_fora = _nb.busca(lambda u, p: None, data_planilha)
    if not prob_fora:
        err.append("busca fora do ar sem problema declarado")
    teste("J3 normas: classificação, tipos, revogada, interna do BCB e ementa da norma alterada",
          not err, str(err[:3]))

    # ================= K. SALESFORCE: CLIENTES E NEGOCIAÇÕES FORA DA PROSPECÇÃO =================
    print("--- K. Salesforce: clientes e negociações fora da prospecção")
    import crm_salesforce as _crm
    import csv as _csv
    import io as _io
    import tempfile as _tf

    def dv_k(c14):
        if len(c14) != 14 or c14 == "0" * 14:
            return False
        return dv_cnpj_ok(c14)

    def raiz_k(v):                       # leitor próprio, não usa crm_salesforce
        if v is None or isinstance(v, bool):
            return None
        if isinstance(v, (int, float)):
            d = str(int(v)).zfill(14) if v == int(v) and v > 0 else ""
            return d[:8] if dv_k(d) else None
        s = str(v).strip()
        d = re.sub(r"\D", "", s)
        if len(d) == 14:
            return d[:8] if dv_k(d) else None
        return d if len(d) == 8 and re.fullmatch(r"[\d.\s]+", s) else None

    def le_k(arq):
        if arq.suffix.lower() == ".xlsx":
            wbk = load_workbook(arq, read_only=True, data_only=True)
            linhas = [list(r) for r in wbk.worksheets[0].iter_rows(values_only=True)]
        else:
            b = arq.read_bytes()
            try:
                t = b.decode("utf-8-sig")
            except UnicodeDecodeError:
                t = b.decode("cp1252")
            delim = max((";", ",", "\t"), key=t[:4000].count)
            linhas = list(_csv.reader(_io.StringIO(t), delimiter=delim))
        for i, l in enumerate(linhas[:30]):
            js = [j for j, c in enumerate(l) if "cnpj" in str(c or "").lower()]
            if js:
                return {r for x in linhas[i + 1:] if js[0] < len(x) and (r := raiz_k(x[js[0]]))}
        return set()

    pasta_k = PASTA / "crm"
    situ_k = {}
    if pasta_k.is_dir():
        por = {}
        for pref in ("clientes", "oportunidades"):
            arqs = [p for p in pasta_k.iterdir() if p.name.lower().startswith(pref)
                    and p.suffix.lower() in (".csv", ".xlsx")]
            por[pref] = le_k(max(arqs, key=lambda p: p.stat().st_mtime)) if arqs else set()
        for c in por["clientes"] | por["oportunidades"]:
            situ_k[c] = ("Cliente com oportunidade aberta" if c in por["clientes"] and c in por["oportunidades"]
                         else "Cliente" if c in por["clientes"] else "Oportunidade aberta")
        lider_k = {str(a["CNPJ raiz"]).zfill(8): str(a.get("CNPJ raiz do líder") or a["CNPJ raiz"]).zfill(8)
                   for a in aut if a["CNPJ raiz"]}
        g_cli = {lider_k.get(c, c) for c, s in situ_k.items() if s.startswith("Cliente")}
        g_neg = {lider_k.get(c, c) for c, s in situ_k.items() if "oportunidade" in s.lower()}
        for c, ld in lider_k.items():
            if c not in situ_k and ld in g_cli:
                situ_k[c] = "Grupo de cliente"
            elif c not in situ_k and ld in g_neg:
                situ_k[c] = "Grupo em negociação"

    # K1 — a coluna Salesforce da aba Autorizadas é a releitura da pasta crm (só CNPJ nos erros)
    diverg = [str(a["CNPJ raiz"]).zfill(8) for a in aut if a["CNPJ raiz"]
              and (a.get("Salesforce") or "") != situ_k.get(str(a["CNPJ raiz"]).zfill(8), "")]
    teste(f"K1 coluna Salesforce = releitura da pasta crm ({'pasta presente' if pasta_k.is_dir() else 'sem pasta crm'}; "
          f"{sum(1 for a in aut if a.get('Salesforce'))} instituições marcadas)",
          not diverg, f"{len(diverg)} divergência(s), CNPJ raiz: {diverg[:5]}")

    # K2 — cliente/negociação fora da prospecção: Contas, gatilhos citados e PARA AÇÃO; e a
    #      seção própria só com quem tem situação
    marcados = {str(a["CNPJ raiz"]).zfill(8): a["Nome"] for a in aut if a["CNPJ raiz"] and a.get("Salesforce")}
    nomes_marcados = {_ger._curto(str(n)) for n in marcados.values()}
    err = []
    for c in contas_i:
        if str(c["CNPJ raiz"]).zfill(8) in marcados:
            err.append(f"conta da semana com Salesforce: {str(c['CNPJ raiz']).zfill(8)}")
    blocos_prosp = [corpo_i.split(s, 1)[1].split("\n\n", 1)[0] for s in ("GATILHOS PARA PROSPECÇÃO", "PARA AÇÃO")
                    if s in corpo_i]
    for b in blocos_prosp:
        for nome in nomes_marcados:
            if nome and len(nome) > 8 and re.search(r"(?:: |, |• )" + re.escape(nome) + r"(?:,| —| …|\)|$)", b, re.M):
                err.append("instituição com Salesforce citada na prospecção")
                break
    secao = (corpo_i.split("CLIENTES E NEGOCIAÇÕES", 1)[1].split("\n\n", 1)[0]
             if "CLIENTES E NEGOCIAÇÕES" in corpo_i else "")
    for linha in secao.splitlines()[1:]:
        m = re.match(r"\s+• (?:⚠ )?(.+?) \((.+?)\) — ", linha)
        if m and m.group(1) not in nomes_marcados | {_ger._curto(str(g.get("Conta"))) for g in gat_i if g.get("Salesforce")}:
            err.append("seção de clientes cita quem não tem situação no Salesforce")
    teste(f"K2 clientes e negociações fora da prospecção ({len(marcados)} marcados)", not err, str(err[:3]))

    # K3 — leitor do Salesforce em cenários fixos (pasta temporária, dados fictícios)
    err = []
    from openpyxl import Workbook as _Wb
    with _tf.TemporaryDirectory() as tmp:
        base_t = Path(tmp)
        if _crm.le_crm(base_t, data_planilha)["ativo"]:
            err.append("sem pasta crm deveria ficar inativo")
        (base_t / "crm").mkdir()
        bb, itau, nubank = "00.000.000/0001-91", "60.701.190/0001-04", "18.236.120/0001-58"
        (base_t / "crm" / "clientes-dez.csv").write_bytes(
            ("Relatório: Clientes Matera;;\nFiltros: Tipo = Cliente;;\n;;\nNome da conta;CNPJ;Dono\n"
             f"Banco Um;{bb};x\nBanco Dois;{itau};y\nCPF;123.456.789-09;z\nZero;0;z\nDV ruim;60.701.190/0001-05;z\n"
             "Raiz texto;12.345.678;z\n").encode("cp1252"))
        wbx = _Wb()
        wsx = wbx.active
        wsx.append(["Oportunidades abertas"])
        wsx.append([])
        wsx.append(["Conta", "CNPJ da conta", "Fase"])
        wsx.append(["Nu", 18236120000158, "Proposta"])        # número do Excel
        wsx.append(["Itaú", itau, "Negociação"])
        wbx.save(base_t / "crm" / "oportunidades.xlsx")
        r = _crm.le_crm(base_t, data_planilha)
        esperado = {"00000000": "Cliente", "60701190": "Cliente com oportunidade aberta",
                    "18236120": "Oportunidade aberta", "12345678": "Cliente"}
        if r["situacao"] != esperado:
            err.append(f"situações: {r['situacao']}")
        if r["problemas"]:
            err.append(f"problemas inesperados: {r['problemas']}")
        aut_t = [{"CNPJ raiz": "60701190", "CNPJ raiz do líder": ""},
                 {"CNPJ raiz": "11111111", "CNPJ raiz do líder": "60701190"},
                 {"CNPJ raiz": "22222222", "CNPJ raiz do líder": "18236120"},
                 {"CNPJ raiz": "33333333", "CNPJ raiz do líder": ""}]
        s_t = _crm.situacoes(r["situacao"], aut_t)
        if (s_t.get("11111111"), s_t.get("22222222"), s_t.get("33333333")) != ("Grupo de cliente", "Grupo em negociação", None):
            err.append(f"grupos: {s_t}")
        import os as _os
        velho = (dt.datetime.now() - dt.timedelta(days=20)).timestamp()
        _os.utime(base_t / "crm" / "clientes-dez.csv", (velho, velho))
        if not any("exporte de novo" in p for p in _crm.le_crm(base_t, data_planilha)["problemas"]):
            err.append("arquivo de 20 dias sem aviso")
    for v, esp in ((None, None), (0, None), (191, "00000000"), ("00000000", "00000000"), ("123.456.789-09", None),
                   ("60.701.190/0001-04", "60701190"), ("60701190000104", "60701190"), (True, None)):
        if _crm.cnpj_raiz(v) != esp:
            err.append(f"cnpj_raiz({v!r}) = {_crm.cnpj_raiz(v)!r}, esperado {esp!r}")
    teste("K3 leitor do Salesforce: CSV/xlsx com cabeçalho do relatório, CPF/zero/DV recusados, "
          "grupos e arquivo velho", not err, str(err[:3]))

    # J4 — extração de prazos do texto da norma, em frases fixas (inclusive o "entre em vigor"
    #      da IN BCB 793, a data passada de norma citada e a data-base que não é início)
    hoje_t = dt.date(2026, 12, 15)
    casos_p = [("Art. 7º Esta Resolução entra em vigor em 1º de janeiro de 2027.", [(dt.date(2027, 1, 1), "vigência")]),
               ("Art. 4º Esta Instrução Normativa entre em vigor em 4 de janeiro de 2027.", [(dt.date(2027, 1, 4), "vigência")]),
               ("O prazo de adequação das informações é fixado em 1o de abril de 2027 para recebimento dos dados.",
                [(dt.date(2027, 4, 1), "prazo")]),
               ("devem ser remetidas a partir da data-base de janeiro de 2027 ou da primeira data-base",
                [(dt.date(2027, 1, 1), "a partir da data-base")]),
               ("tendo em vista a Resolução CMN nº 5.296, de 23 de abril de 2026, e a Lei", []),
               ("g) as sociedades prestadoras de serviços de ativos virtuais, em relação às datas-bases anteriores a janeiro de 2027", [])]
    err = []
    for texto, esperado in casos_p:
        obtido = [(p["data"], p["tipo"]) for p in _nb.prazos_no_texto(texto, hoje_t)]
        if obtido != esperado:
            err.append(f"{texto[:40]}… -> {obtido}")
    teste("J4 prazos no texto da norma: vigência, prazo, data-base; sem data passada nem 'anteriores a'",
          not err, str(err[:3]))

    # J5 — cada prazo sugerido: o trecho está no texto oficial (baixado aqui) e a marca 'já no
    #      calendário' bate com o regulatorio.json
    sug_j = [s for s in (le_aba(wb, "Prazos sugeridos") if "Prazos sugeridos" in wb.sheetnames else [])
             if s.get("Norma")]
    import html as _html
    reg_txt = " || ".join(f"{c.get('norma', '')} {c.get('nota', '')}" for c in
                          json.loads((PASTA / "codigo" / "regulatorio.json").read_text(encoding="utf-8-sig"))["calendario"])
    err, textos_j = [], {}
    for s in sug_j:
        tipo, numero = str(s["Norma"]).split(" nº ")
        chave_t = (tipo, numero)
        if chave_t not in textos_j and len(textos_j) < 8:
            try:
                jt = requests.get("https://www.bcb.gov.br/api/conteudo/app/normativos/exibenormativo",
                                  params={"p1": tipo, "p2": int(numero.replace(".", ""))}, headers=HEADERS,
                                  timeout=120).json()
                bruto = jt["conteudo"][0]["Texto"]
                textos_j[chave_t] = re.sub(r"\s+", " ", _html.unescape(re.sub(r"<[^>]+>", " ", bruto)))
            except Exception as e:                               # noqa: BLE001
                textos_j[chave_t] = None
                err.append(f"{s['Norma']}: texto indisponível no teste ({e.__class__.__name__})")
        texto_n = textos_j.get(chave_t)
        if texto_n:
            trecho = re.sub(r"\s+", " ", str(s["Trecho"]).strip("…").strip())
            if trecho[:120] not in texto_n:
                err.append(f"{s['Norma']}: trecho não está no texto oficial")
        abrev = ABREV_J[tipo]
        ja = (re.search(re.escape(f"{abrev} nº {numero}") + r"\b", reg_txt) is not None
              or ("." in numero and re.search(r"(?<![\d.])" + re.escape(numero) + r"/20\d\d", reg_txt) is not None))
        if (s.get("Já no calendário") == "sim") != ja:
            err.append(f"{s['Norma']}: 'já no calendário' errado")
    teste(f"J5 prazos sugeridos conferidos no texto oficial ({len(sug_j)} sugestões, {len(textos_j)} normas lidas)",
          not err, str(err[:3]))

    # K4 — alertas em clientes: todo ⚠ é de quem tem situação no Salesforce e tem evento de
    #      risco na aba Novidades (ou mudança de grupo nova); e nenhum risco ficou sem alerta
    RISCO_K = ("Deixou de ser autorizada", "Mudou de situação", "Mudou de razão social",
               "Mudou de tipo de licença", "Saiu do Pix", "Saiu do Open Finance")
    nov_k = le_aba(wb, "Novidades")
    situ_tab = {str(a["CNPJ raiz"]).zfill(8): a.get("Salesforce") for a in aut if a["CNPJ raiz"]}
    situ_tab.update({c: s for c, s in situ_k.items() if c not in situ_tab})
    com_risco = {_ger._curto(str(n["Item"])) for n in nov_k if n["Categoria"] in RISCO_K
                 and situ_tab.get(str(n.get("CNPJ raiz") or "").zfill(8) if n.get("CNPJ raiz") else "")}
    com_risco |= {_ger._curto(str(g["Conta"])) for g in gat_i if g["Gatilho"] == "Mudou de grupo (IF.data)"
                  and g.get("Novo desde o último e-mail") == "sim" and g.get("Salesforce")}
    alertados = set(re.findall(r"^\s+• ⚠ (.+?) \(", secao, re.M))
    err = []
    if alertados - com_risco:
        err.append(f"{len(alertados - com_risco)} alerta(s) sem evento de risco")
    if com_risco - alertados and len(alertados) < 10:
        err.append(f"{len(com_risco - alertados)} risco(s) sem alerta")
    # cenário fixo: o caminho do alerta é exercitado mesmo na semana sem risco real
    sint = _crm.alertas_em_clientes(
        [{"Categoria": "Deixou de ser autorizada", "Item": "BANCO X", "CNPJ raiz": "11111111", "Detalhe": "Cancelada | Banco Múltiplo"},
         {"Categoria": "Nova autorizada", "Item": "BANCO Y", "CNPJ raiz": "22222222", "Detalhe": ""},
         {"Categoria": "Saiu do Pix", "Item": "IP Z", "CNPJ raiz": "33333333", "Detalhe": ""}],
        [{"Gatilho": "Mudou de grupo (IF.data)", "Conta": "BANCO X", "CNPJ raiz": "11111111", "Novo desde o último e-mail": "sim"}],
        {"11111111": "Cliente", "22222222": "Cliente"}, {"11111111": "Fulano"}, "Novo desde o último e-mail")
    if [(a["CNPJ raiz"], a["Dono"], a["Alertas"]) for a in sint] != [
            ("11111111", "Fulano", ["deixou de ser autorizada (Cancelada)", "mudou de grupo no IF.data"])]:
        err.append(f"cenário fixo: {[(a['CNPJ raiz'], a['Alertas']) for a in sint]}")
    teste(f"K4 alertas em clientes = eventos de risco de quem está no Salesforce ({len(alertados)} alerta(s))",
          not err, str(err))

    # K5 — faxina do Salesforce: arquivo desta execução, com os recusados e os clientes fora do
    #      cadastro recalculados aqui (só contagens no relatório)
    err = []
    fax = pasta_k / "faxina-salesforce.xlsx"
    if pasta_k.is_dir() and situ_k:
        if not fax.exists() or dt.date.fromtimestamp(fax.stat().st_mtime) < data_planilha:
            err.append("faxina-salesforce.xlsx ausente ou de outra execução")
        else:
            wbf = load_workbook(fax, read_only=True, data_only=True)
            qtd = {r[0]: r[1] for r in wbf["Resumo"].iter_rows(min_row=2, values_only=True) if r[0]}
            recusados = 0
            for pref in ("clientes", "oportunidades"):
                arqs = [p for p in pasta_k.iterdir() if p.name.lower().startswith(pref) and p.suffix.lower() in (".csv", ".xlsx")]
                if not arqs or max(arqs, key=lambda p: p.stat().st_mtime).suffix.lower() != ".xlsx":
                    continue                     # releitura própria só de .xlsx (o .csv fica com o K1)
                wbk = load_workbook(max(arqs, key=lambda p: p.stat().st_mtime), read_only=True, data_only=True)
                linhas_k = [list(r) for r in wbk.worksheets[0].iter_rows(values_only=True)]
                for i, l in enumerate(linhas_k[:30]):
                    js = [j for j, c in enumerate(l) if "cnpj" in str(c or "").lower()]
                    if js:
                        jc = next((j for j, c in enumerate(l) if "cliente matera" in str(c or "").lower()), None)
                        recusados += sum(1 for x in linhas_k[i + 1:] if any(v not in (None, "") for v in x)
                                         and not (jc is not None and str(x[jc]).strip().lower() in ("false", "não", "nao", "0"))
                                         and not raiz_k(x[js[0]] if js[0] < len(x) else None))
                        break
            clientes_k = {c for c, s in situ_k.items() if s in ("Cliente", "Cliente com oportunidade aberta")}
            fora_k = len(clientes_k - set(aut_por_cnpj))
            if qtd.get("CNPJ inválido") != recusados:
                err.append(f"CNPJ inválido: faxina {qtd.get('CNPJ inválido')}, recalculado {recusados}")
            if qtd.get("Cliente fora do cadastro") != fora_k:
                err.append(f"Cliente fora do cadastro: faxina {qtd.get('Cliente fora do cadastro')}, recalculado {fora_k}")
    teste(f"K5 faxina do Salesforce recalculada ({'pasta crm presente' if pasta_k.is_dir() else 'sem pasta crm'})",
          not err, str(err))

    # ================= L. O RADAR NO FUNIL =================
    print("--- L. O radar no funil (contas mostradas x Salesforce)")
    import funil_radar as _fr
    hist_l = _fr.le(PASTA)
    funil_aba = [f for f in (le_aba(wb, "Radar no funil") if "Radar no funil" in wb.sheetnames else []) if f.get("CNPJ raiz")]
    err = []
    if pasta_k.is_dir() and hist_l["contas"] and situ_k:
        # leitor próprio das datas de criação das oportunidades abertas
        criacao_l = collections.defaultdict(list)
        arqs = [p for p in pasta_k.iterdir() if p.name.lower().startswith("oportunidades") and p.suffix.lower() == ".xlsx"]
        if arqs:
            wbo = load_workbook(max(arqs, key=lambda p: p.stat().st_mtime), read_only=True, data_only=True)
            lo = [list(r) for r in wbo.worksheets[0].iter_rows(values_only=True)]
            jc = next(j for j, c in enumerate(lo[0]) if "cnpj" in str(c or "").lower())
            jd = next((j for j, c in enumerate(lo[0]) if "data de cria" in str(c or "").lower()), None)
            for x in lo[1:]:
                r = raiz_k(x[jc] if jc < len(x) else None)
                m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", str(x[jd]).strip()) if jd is not None else None
                if r and m:
                    criacao_l[r].append(dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1))))
        clientes_l = {c for c, s in situ_k.items() if s.startswith("Cliente")}
        if {str(f["CNPJ raiz"]).zfill(8) for f in funil_aba} != set(hist_l["contas"]):
            err.append("aba Radar no funil ≠ histórico do funil")
        for f in funil_aba:
            c = str(f["CNPJ raiz"]).zfill(8)
            h = hist_l["contas"][c]
            p = dt.date.fromisoformat(h["primeiro_email"])
            cr = sorted(criacao_l.get(c, []))
            depois = [d for d in cr if p <= d <= p + dt.timedelta(days=180)]
            if depois or c in hist_l["conversoes"]:
                esp = "Virou oportunidade"
            elif cr and cr[0] < p:
                esp = "Já estava em negociação"
            elif c in clientes_l:
                esp = "É cliente da Matera"
            else:
                esp = "Sem oportunidade"
            if f["Resultado"] != esp:
                err.append(f"{c}: aba '{f['Resultado']}', recalculado '{esp}'")
        m = re.search(r"(\d+) contas? mostradas? · (\d+) (?:virou|viraram) oportunidade.*?· (\d+) já "
                      r"(?:estava|estavam) em negociação · (\d+) (?:é cliente|são clientes)", corpo_i)
        cont = collections.Counter(f["Resultado"] for f in funil_aba)
        if not m or (int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4))) != (
                len(funil_aba), cont["Virou oportunidade"], cont["Já estava em negociação"], cont["É cliente da Matera"]):
            err.append(f"resumo do funil no e-mail não bate com a aba ({m and m.group(0)[:60]})")
    teste(f"L1 radar no funil recalculado com as datas de criação do Salesforce ({len(funil_aba)} contas)",
          not err, str(err[:3]))

    # L2 — regras do funil em cenários fixos (pasta temporária, dados fictícios)
    err = []
    with _tf.TemporaryDirectory() as tmp:
        m1 = [{"cnpj": "11111111", "conta": "A", "produto": "Core", "origem": "Conta da semana"},
              {"cnpj": "22222222", "conta": "B", "produto": "Crédito", "origem": "Gatilho: X"},
              {"cnpj": "33333333", "conta": "C", "produto": "Core", "origem": "Conta da semana"},
              {"cnpj": "44444444", "conta": "D", "produto": "Core", "origem": "Conta da semana"}]
        _fr.registra_envio(tmp, m1, "2027-01-04")
        _fr.registra_envio(tmp, m1[:1], "2027-01-04")             # reenvio no mesmo dia
        _fr.registra_envio(tmp, m1[:1], "2027-01-11")
        if _fr.le(tmp)["contas"]["11111111"]["emails"] != 2:
            err.append("reenvio no mesmo dia contou duas vezes")
        crm_t = {"ativo": True, "meta": {"Oportunidade aberta": {
                    "11111111": {"criacao": [dt.date(2027, 1, 20)]},       # depois do 1º e-mail
                    "22222222": {"criacao": [dt.date(2026, 11, 1)]}},     # antes: já em negociação
                 "Cliente": {"33333333": {"criacao": []}}}}
        linhas_t, res_t = _fr.avalia(tmp, crm_t, {}, dt.date(2027, 2, 1), "Cliente", "Oportunidade aberta")
        r_t = {l["CNPJ raiz"]: l["Resultado"] for l in linhas_t}
        if r_t != {"11111111": "Virou oportunidade", "22222222": "Já estava em negociação",
                   "33333333": "É cliente da Matera", "44444444": "Sem oportunidade"}:
            err.append(f"classificação: {r_t}")
        if not res_t or res_t["viraram"] != 1 or res_t["mediana_dias"] != 16:
            err.append(f"resumo: {res_t}")
        crm_t["meta"]["Oportunidade aberta"].pop("11111111")       # oportunidade fechou
        r2 = {l["CNPJ raiz"]: l["Resultado"] for l in _fr.avalia(tmp, crm_t, {}, dt.date(2027, 3, 1), "Cliente", "Oportunidade aberta")[0]}
        if r2["11111111"] != "Virou oportunidade":
            err.append("conversão se perdeu quando a oportunidade fechou")
        nomeados = _fr.gatilhos_nomeados(
            [{"Gatilho": "T", "Conta": f"X{i}", "CNPJ raiz": f"9999999{i}", "Novo desde o último e-mail": "sim"} for i in range(6)]
            + [{"Gatilho": "T", "Conta": "Cli", "CNPJ raiz": "88888888", "Novo desde o último e-mail": "sim", "Salesforce": "Cliente"}],
            True, "Novo desde o último e-mail")
        if [g["Conta"] for g in nomeados] != ["X0", "X1", "X2", "X3"]:
            err.append(f"gatilhos nomeados: {[g['Conta'] for g in nomeados]}")
    teste("L2 regras do funil: reenvio, conversão depois do e-mail, já em negociação, cliente e "
          "conversão que sobrevive ao fechamento", not err, str(err[:3]))

    # ================= RESUMO =================
    total = len(RESULTADOS)
    falhas = [r for r in RESULTADOS if not r[1]]
    print(f"\n{'='*60}")
    print(f"RESULTADO: {total - len(falhas)}/{total} testes passaram")
    for nome, _, det in falhas:
        print(f"  FALHOU: {nome} — {det}")
    sys.exit(1 if falhas else 0)


if __name__ == "__main__":
    main()
