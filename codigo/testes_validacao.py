# -*- coding: utf-8 -*-
"""
Bateria de validação do Radar BACEN
====================================
Roda contra a planilha mais recente e valida em 4 camadas:
  A. Integridade   — CNPJs com dígito verificador válido, sem duplicatas, domínios corretos
  B. Consistência  — cruzamentos entre abas batem (Pix, Open Finance, coops, conglomerados, visão geral)
  C. Fonte ao vivo — amostra re-baixada das APIs do BCB e comparada campo a campo
  D. Âncoras       — fatos conhecidos do mercado (Itaú S1, CNPJ do Nubank, 6 conglomerados S1...)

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
    novas_n = {_nn(str(n["Item"])) for n in nov_e if n["Categoria"] == "Nova autorizada"}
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
        recalc, _ = ger.monta_novidades(e_hoje, e_ant, ent, fontes_reais,
                                        dt.date.fromisoformat(e_hoje["data"]))
        IGNORAR = ("Referência", "Fonte com problema")
        # par (categoria, item): antes só as CONTAGENS por categoria eram comparadas, então
        # um evento trocado por outro dentro da mesma categoria passava
        par_aba = collections.Counter((n["Categoria"], str(n["Item"])) for n in nov
                                      if n["Categoria"] not in IGNORAR)
        par_rec = collections.Counter((n["Categoria"], str(n["Item"])) for n in recalc
                                      if n["Categoria"] not in IGNORAR)
        so_aba = sorted(set(par_aba) - set(par_rec))[:3]
        so_rec = sorted(set(par_rec) - set(par_aba))[:3]
        teste("F1 aba Novidades == diff recomputado, evento por evento (categoria + instituição)",
              par_aba == par_rec, f"só na aba={so_aba} | só no recálculo={so_rec}")
    else:
        teste("F1 aba Novidades == diff recomputado", True, "só 1 estado — nada a comparar")

    txts = sorted((PASTA / "relatorios").glob("novidades-*.txt"))
    if txts:
        corpo = txts[-1].read_text(encoding="utf-8")
        itens_aba = [str(n["Item"]) for n in nov
                     if n["Categoria"] not in ("Referência", "Primeira execução",
                                               "Sem novidades", "Comparação suspensa")]
        # item COMPLETO, não prefixo: 480 das 1.774 instituições compartilham os primeiros
        # 38 caracteres (139 começam com "COOPERATIVA DE ECONOMIA E CRÉDITO MÚTU"), então
        # a checagem por prefixo passava mesmo com um item perdido no caminho do Teams
        corpo_norm = " ".join(corpo.split())
        faltando = [i for i in itens_aba if " ".join(i.split()) not in corpo_norm]
        teste("F2 resumo .txt contém o texto completo de cada item da aba Novidades",
              not faltando, f"{len(faltando)} ausentes: {faltando[:3]}")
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
        return sum(1 for l in linhas if l.get(col) not in (None, "")) / max(1, len(linhas))

    # inclui as colunas produzidas por heurística frágil — são as que podem esvaziar
    # sem quebrar nada: 'Segmento individual' vem de cruzamento de nome contra HTML
    # raspado do site do BCB, e D5/D6 não a protegem (recomputam com a mesma função)
    COLS_CRITICAS = ["CNPJ", "Nome", "Tipo de entidade (BCB)", "Situação",
                     "Segmento do conglomerado (IF.data)", "Segmento individual (lista oficial)",
                     "Tipo consolidado (Tcb)", "Ativo total (R$ mi)",
                     "Ativo YoY (%)", "Carteira YoY (%)", "Chaves Pix (qtd)",
                     "Participa do Pix", "Open Finance", "Fit Matera (heurística)", "UF"]
    PISOS = {"CNPJ": 0.98, "Nome": 1.0, "Tipo de entidade (BCB)": 0.95, "Situação": 1.0,
             "Segmento do conglomerado (IF.data)": 0.70,
             "Segmento individual (lista oficial)": 0.50,
             "Tipo consolidado (Tcb)": 0.85, "Ativo total (R$ mi)": 0.70,
             "Ativo YoY (%)": 0.60, "Carteira YoY (%)": 0.45, "Chaves Pix (qtd)": 0.30,
             "Participa do Pix": 0.30, "Open Finance": 0.03,
             "Fit Matera (heurística)": 0.90, "UF": 0.95}
    abaixo = [(c, round(preenchimento(aut, c), 3), PISOS[c]) for c in COLS_CRITICAS
              if preenchimento(aut, c) < PISOS[c]]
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
