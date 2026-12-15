# -*- coding: utf-8 -*-
"""Prova que a bateria de testes pega adulteração — o teste dos testes.

Por que existe: na revisão de 30/11/2026, os testes do resumo (F2) e das Contas da semana
(G3) passavam com o resumo e a lista ADULTERADOS de propósito. Teste que não falha quando o
dado está errado dá falsa confiança. Este utilitário copia a ferramenta para uma pasta
temporária, adultera a planilha/resumo mais recentes (10 rodadas) e roda a bateria inteira em
cada cópia. Cada adulteração tem de derrubar o teste que diz protegê-la.

Uso, a partir da pasta da ferramenta, depois de rodar o radar:
  python codigo/ferramentas/verifica_mutacoes.py               (fontes ao vivo)
  python codigo/ferramentas/verifica_mutacoes.py --congelado   (IF.data congelado; ver ensaio_ifdata.py)
Rode depois de mexer nos testes (testes_validacao.py). Leva de 10 a 20 minutos.
Saída 0 = todas as adulterações foram pegas.
"""
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

AQUI = Path(__file__).resolve().parent
BASE = AQUI.parent.parent


def _prepara(raiz, nome):
    dst = raiz / nome
    (dst / "relatorios").mkdir(parents=True)
    shutil.copytree(BASE / "codigo", dst / "codigo", ignore=shutil.ignore_patterns("__pycache__"))
    shutil.copytree(BASE / "historico", dst / "historico")
    for arq in ("config.json", "dashboard-bacen.html", "destinatarios.xlsx"):   # I8 (Operador); apagada no fim
        if (BASE / arq).exists():
            shutil.copy2(BASE / arq, dst / arq)
    rel = BASE / "relatorios"
    xlsx = sorted(rel.glob("mapeamento-bacen-*.xlsx"))
    txt = sorted(rel.glob("novidades-*.txt"))
    if not xlsx or not txt:
        raise SystemExit("Rode o radar antes: não há planilha/resumo em relatorios\\.")
    for x in xlsx[-2:]:
        shutil.copy2(x, dst / "relatorios" / x.name)
    shutil.copy2(txt[-1], dst / "relatorios" / txt[-1].name)
    if (BASE / "crm").is_dir():               # Salesforce (K, L): a cópia é apagada no fim
        shutil.copytree(BASE / "crm", dst / "crm")
    if txt[-1].with_suffix(".json").exists():              # memória do e-mail (I1)
        shutil.copy2(txt[-1].with_suffix(".json"), dst / "relatorios" / txt[-1].with_suffix(".json").name)
    return dst, dst / "relatorios" / xlsx[-1].name, dst / "relatorios" / txt[-1].name


def _muda_txt(caminho, funcao):
    s = caminho.read_text(encoding="utf-8")
    novo = funcao(s)
    if novo == s:
        raise RuntimeError("a adulteração do resumo não se aplicou (formato mudou?)")
    caminho.write_text(novo, encoding="utf-8")


def _adultera(rodada, xlsx, txt):
    """Aplica as adulterações da rodada; devolve [(teste-alvo, descrição)]."""
    wb = load_workbook(xlsx)
    aut = wb["Autorizadas"]
    col = {c.value: i for i, c in enumerate(aut[1])}
    linhas = list(aut.iter_rows(min_row=2))

    def v(row, nome):
        return row[col[nome]].value

    if rodada == 1:
        _muda_txt(txt, lambda s: re.sub(r"(^\s+1\. .+ )(\d+)$",
                                        lambda m: m.group(1) + str(int(m.group(2)) + 14),
                                        s, count=1, flags=re.M))
        for row in linhas:                     # S2 com 95 pontos (redutor ignorado)
            segs = [s for s in (v(row, "Segmento individual (lista oficial)"),
                                v(row, "Segmento do conglomerado (IF.data)")) if s]
            seg = min(segs) if segs else ""
            if seg == "S2" and v(row, "Produto mais aderente"):
                row[col["Pontuação"]].value = 95
                row[col[f"Score {v(row, 'Produto mais aderente')}"]].value = 95
                break
        cs = wb["Contas da semana"]           # ordem das contas invertida
        contas = [[c.value for c in r] for r in cs.iter_rows(min_row=2)]
        for i, l in enumerate(reversed(contas), 2):
            for j, x in enumerate(l, 1):
                cs.cell(row=i, column=j, value=x)
        for row in linhas:                     # APIs para quem não está no diretório
            if not v(row, "Open Finance"):
                row[col["OF APIs-chave"]].value = "Pix via Open Finance (detentora de conta)"
                break
        alvos = [("F2", "pontuação da conta nº 1 no resumo +14"), ("G2", "conta S2 com 95"),
                 ("G3", "Contas da semana em ordem invertida"),
                 ("G6", "API publicada fora do diretório"), ("G12", "API publicada fora do diretório")]
    elif rodada == 2:
        _muda_txt(txt, lambda s: re.sub(r"Autorizadas [\d.]+", "Autorizadas: 9.999", s, count=1))
        com = [r for r in linhas if v(r, "Produto mais aderente")]
        a, b = com[3][col["Porquê"]], com[len(com) // 2][col["Porquê"]]
        a.value, b.value = b.value, a.value
        alvos = [("F2", "'Autorizadas: 9.999' no resumo"), ("G1", "'Porquê' trocado entre duas contas")]
    elif rodada == 3:
        _muda_txt(txt, lambda s: re.sub(r"Fila de autorização [\d.]+", "Fila de autorização 999", s, count=1))
        for row in linhas:
            if v(row, "Produto mais aderente") and not v(row, "Eventos recentes (180 d)"):
                row[col["Porquê"]].value = str(v(row, "Porquê")) + "; recém-autorizada ou começando a operar"
                break
        alvos = [("F2", "fila de autorização 999 no resumo"), ("G1", "'recém-autorizada' sem evento")]
    elif rodada == 5:                          # gatilhos para o SDR
        gs = wb["Gatilhos SDR"]
        gcol = {c.value: i for i, c in enumerate(gs[1])}
        feitos = set()
        for row in gs.iter_rows(min_row=2):
            g, fato = row[gcol["Gatilho"]].value, str(row[gcol["Fato"]].value or "")
            if g == "Pix indireto com base grande" and "pix" not in feitos:
                row[gcol["Fato"]].value = re.sub(r"com [\d.]+ chaves", "com 1.234.567 chaves", fato)
                feitos.add("pix")
            elif g == "Subiu de segmento" and "seg" not in feitos:
                row[gcol["Fato"]].value = re.sub(r"passou de S\d para S\d", "passou de S5 para S3", fato)
                feitos.add("seg")
            elif g == "Pedido de licença em análise" and "pe" not in feitos:
                row[gcol["Fato"]].value = re.sub(r"\(PE \d+\)", "(PE 1)", fato)
                feitos.add("pe")
            elif row[gcol["Abertura sugerida"]].value and "ab" not in feitos and g.startswith("Onda"):
                row[gcol["Abertura sugerida"]].value = str(row[gcol["Abertura sugerida"]].value).replace(
                    "Vi ", "Vi que vocês têm 987 mil clientes e ", 1)
                feitos.add("ab")
        alvos = [("H2", "chaves Pix trocadas no fato"), ("H3", "segmento trocado no fato"),
                 ("H4", "pedido com PE inexistente"), ("H9", "número inventado na abertura")]
    elif rodada == 6:                          # memória do e-mail: contas, prazos, anexo, plano
        cs = wb["Contas da semana"]
        ccol = {c.value: i for i, c in enumerate(cs[1])}
        linhas_c = list(cs.iter_rows(min_row=2))
        fora = [r for r in linhas_c if str(r[ccol["No e-mail desta semana"]].value or "").startswith("não")]
        if fora:                               # conta que já foi 2x ao e-mail volta como ★
            fora[0][ccol["No e-mail desta semana"]].value = "sim — sinal novo"
        else:                                  # ou conta com sinal novo some do e-mail
            linhas_c[0][ccol["No e-mail desta semana"]].value = "não — já esteve em 2 e-mails sem sinal novo"
        _muda_txt(txt, lambda s: re.sub(r"(PRÓXIMOS PRAZOS REGULATÓRIOS[^\n]*\n)  • [^\n]*\n", r"\1",
                                        s, count=1))
        dash = xlsx.parent.parent / "dashboard-bacen.html"
        dash.write_text(re.sub(r'(<meta name="radar-data" content=")[\d-]+', r"\g<1>2000-01-01",
                               dash.read_text(encoding="utf-8"), count=1), encoding="utf-8")
        plano = txt.with_suffix(".json")
        bruto_plano = plano.read_text(encoding="utf-8")       # base de verdade ou null (1ª edição)
        adulterado = re.sub(r'"base": (?:"[\d-]+"|null)', '"base": "2000-01-01"', bruto_plano, count=1)
        if adulterado == bruto_plano:
            raise RuntimeError("a adulteração da base do plano não se aplicou (formato mudou?)")
        plano.write_text(adulterado, encoding="utf-8")
        alvos = [("I2", "conta com rótulo do e-mail trocado"), ("I4", "prazo de 60 dias sumiu do resumo"),
                 ("I6", "dashboard de outra execução"), ("I1", "memória com outra base")]
    elif rodada == 7:                          # memória do e-mail: gatilhos e Novidades
        gs = wb["Gatilhos SDR"]
        gcol = {c.value: i for i, c in enumerate(gs[1])}
        linhas_g = list(gs.iter_rows(min_row=2))
        novos = [r for r in linhas_g if r[gcol["Novo desde o último e-mail"]].value == "sim"]
        if novos:                              # gatilho novo desmarcado
            novos[0][gcol["Novo desde o último e-mail"]].value = None
        else:                                  # ou gatilho antigo marcado como novo
            linhas_g[0][gcol["Novo desde o último e-mail"]].value = "sim"
        nv = wb["Novidades"]
        ncol = [c.value for c in nv[1]]
        nv.append([{"Categoria": "Nova autorizada", "Item": "INSTITUICAO INVENTADA S.A.",
                    "Detalhe": "Banco Múltiplo", "Detectado em": "01/01/2000"}.get(c) for c in ncol])
        cal = wb["Calendário regulatório"]       # prazo antigo marcado como novo (ou o contrário)
        kcol = {c.value: i for i, c in enumerate(cal[1])}
        primeira = next(cal.iter_rows(min_row=2))
        marca = primeira[kcol["Novo desde o último e-mail"]]
        marca.value = None if marca.value == "sim" else "sim"
        alvos = [("I3", "marca de gatilho novo trocada na aba"),
                 ("I5", "linha de Novidades de execução que não existe"),
                 ("I4", "marca 'novo no calendário' trocada na aba")]
    elif rodada == 8:                          # normas novas do BCB
        ns = wb["Normas do BCB"]
        ncol = {c.value: i for i, c in enumerate(ns[1])}
        linhas_n = list(ns.iter_rows(min_row=2))
        if not linhas_n:
            raise RuntimeError("aba Normas do BCB vazia — nada a adulterar")
        linhas_n[0][ncol["Publicada em"]].value = "01/01/2020"          # data trocada
        sem_produto = [r for r in linhas_n[1:] if str(r[ncol["Produto Matera provável"]].value).startswith("—")]
        if sem_produto:                        # norma interna/sem produto empurrada para o e-mail
            sem_produto[0][ncol["No e-mail desta semana"]].value = "sim"
        else:
            raise RuntimeError("nenhuma norma sem produto Matera para adulterar")
        alvos = [("J1", "data de norma trocada na aba"),
                 ("J2", "norma sem produto Matera marcada para o e-mail")]
    elif rodada == 9:                          # Salesforce
        ccab = [c.value for c in wb["Contas da semana"][1]]
        alvo_cnpj = [r[ccab.index("CNPJ raiz")].value for r in wb["Contas da semana"].iter_rows(min_row=2)][0]
        for row in linhas:                     # conta da semana marcada como cliente
            if v(row, "CNPJ raiz") == alvo_cnpj:
                row[col["Salesforce"]].value = "Cliente"
                break
        else:
            raise RuntimeError("conta da semana não achada na aba Autorizadas")
        alvos = [("K1", "conta marcada como cliente sem estar no Salesforce"),
                 ("K2", "cliente na lista de Contas da semana"), ("G3", "conta da semana com Salesforce")]
    elif rodada == 10:                         # funil, alertas, prazos sugeridos e faxina
        alvos = []
        if "Radar no funil" in wb.sheetnames:
            fs = wb["Radar no funil"]
            fcol = {c.value: i for i, c in enumerate(fs[1])}
            linha_f = next(iter(fs.iter_rows(min_row=2)), None)
            if linha_f is not None:
                atual = linha_f[fcol["Resultado"]].value
                linha_f[fcol["Resultado"]].value = "Sem oportunidade" if atual != "Sem oportunidade" else "Virou oportunidade"
                alvos.append(("L1", "resultado do funil trocado na aba"))
        ps = wb["Prazos sugeridos"]
        pcol = {c.value: i for i, c in enumerate(ps[1])}
        linha_p = next(iter(ps.iter_rows(min_row=2)), None)
        if linha_p is not None:
            linha_p[pcol["Trecho"]].value = "Esta norma entra em vigor em 1º de janeiro de 2099, texto inventado."
            alvos.append(("J5", "trecho de prazo sugerido que não está na norma"))
        def alerta_falso(s):
            linha = "  • ⚠ Banco Inventado (Cliente) — saiu do Pix"
            if "CLIENTES E NEGOCIAÇÕES" in s:
                fim_cab = s.index("\n", s.index("CLIENTES E NEGOCIAÇÕES"))
                return s[:fim_cab + 1] + linha + "\n" + s[fim_cab + 1:]
            return s.replace("Na planilha:", "CLIENTES E NEGOCIAÇÕES — alertas\n" + linha + "\n\nNa planilha:", 1)
        _muda_txt(txt, alerta_falso)
        alvos.append(("K4", "alerta inventado na seção de clientes"))
        fax = xlsx.parent.parent / "crm" / "faxina-salesforce.xlsx"
        if fax.exists():
            wbf = load_workbook(fax)
            for r in wbf["Resumo"].iter_rows(min_row=2):
                if r[0].value == "CNPJ inválido":
                    r[1].value = (r[1].value or 0) + 5
            wbf.save(fax)
            alvos.append(("K5", "contagem da faxina alterada"))
    else:
        def extra(s):
            i = s.index("PARA AÇÃO") if "PARA AÇÃO" in s else s.index("Na planilha")
            return s[:i] + "  11. Conta Inventada (Banco Múltiplo, São Paulo) — Core 90\n\n" + s[i:]
        _muda_txt(txt, extra)
        wb["Contas da semana"].delete_rows(2)
        alvos = [("F2", "11ª conta inventada no resumo"), ("G3", "conta elegível apagada da aba")]
    wb.save(xlsx)
    return alvos


def _comando_testes(dst, congelado):
    if congelado:
        return [sys.executable, "-I", str(AQUI / "ensaio_ifdata.py"), "testes", str(dst)]
    return [sys.executable, "-I", str(dst / "codigo" / "testes_validacao.py")]


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    congelado = "--congelado" in sys.argv
    raiz = Path(tempfile.mkdtemp(prefix="mutacoes-radar-"))
    escapou = []
    try:
        resultados = []
        for par in ((1, 2), (3, 4), (5, 6), (7, 8), (9, 10)):   # 2 de cada vez: não sobrecarregar as APIs do BCB
            procs = []
            for rodada in par:
                dst, xlsx, txt = _prepara(raiz, f"r{rodada}")
                alvos = _adultera(rodada, xlsx, txt)
                procs.append((rodada, alvos, subprocess.Popen(
                    _comando_testes(dst, congelado), stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace")))
            resultados += [(r, a, p.communicate()[0]) for r, a, p in procs]
        for rodada, alvos, saida in resultados:
            if "RESULTADO:" not in saida:
                print(f"Rodada {rodada}: a bateria não terminou —\n{saida[-800:]}")
                escapou.append((rodada, "bateria não terminou"))
                continue
            falharam = set(re.findall(r"^\[FAIL\] (\S+)", saida, re.M))
            print(f"Rodada {rodada}: falharam {sorted(falharam)}")
            for alvo, desc in alvos:
                pegou = alvo in falharam
                print(f"   {'PEGOU ' if pegou else 'ESCAPOU'}  {alvo:4s} <- {desc}")
                if not pegou:
                    escapou.append((rodada, f"{alvo}: {desc}"))
    finally:
        shutil.rmtree(raiz, ignore_errors=True)
    print("\nTodas as adulterações foram pegas." if not escapou else
          f"\nATENÇÃO: {len(escapou)} adulteração(ões) passaram: {escapou}")
    sys.exit(1 if escapou else 0)


if __name__ == "__main__":
    main()
