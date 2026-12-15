# -*- coding: utf-8 -*-
"""Envio do Radar BACEN por e-mail (Amazon SES), na mesma estrutura do clipping.

Usa a conta do SES que o clipping já configurou: o remetente/host/usuário vêm do
ses_conta.txt do clipping e a senha SMTP do Cofre de Credenciais do Windows (keyring),
onde o `configurar-ses` do clipping a guardou. Nenhuma credencial mora no radar.

Destinatários: destinatarios.xlsx na pasta da ferramenta (fora do git), colunas
Nome | E-mail | Campo, com Campo = Para, Cc, Cco ou Operador. O Operador recebe os avisos
(semana com fonte com problema, execução que falhou) e o e-mail de teste.

Nenhuma função daqui levanta exceção para quem chama: falha vira (False, mensagem), como
no clipping — a execução agendada registra no log e segue.
"""
import datetime as dt
import html
import re
import smtplib
import ssl
from email.message import EmailMessage
from email.utils import formataddr, make_msgid
from pathlib import Path

import funil_radar
import gatilhos
import memoria_email

SERVICO_KEYRING = "matera-clipping-ses"   # a senha que o configurar-ses do clipping guardou
NOME_REMETENTE = "Radar BACEN"
CAMPOS = ("Para", "Cc", "Cco", "Operador")
TIMEOUT_SMTP = 60
ROXO, VERDE, PRETO, CINZA, FUNDO = "#461CDC", "#6BFF50", "#000023", "#5f6470", "#f4f5f9"
_EMAIL = re.compile(r"^[^@\s<>\"',;]+@[^@\s<>\"',;]+\.[A-Za-z]{2,}$")
SECOES = ("EM NÚMEROS", "CONTAS DA SEMANA", "GATILHOS PARA PROSPECÇÃO",
          "PRÓXIMOS PRAZOS REGULATÓRIOS", "NORMAS NOVAS DO BCB", "PARA AÇÃO",
          "CLIENTES E NEGOCIAÇÕES", "O RADAR NO FUNIL", "TENDÊNCIA E PAUTA", "CONSOLIDAÇÃO E SAÍDAS")
LINK_BCB = "https://www.bcb.gov.br/"       # o e-mail só põe link para o site do BCB


# ---------------------------------------------------------------------------- conta e lista
def conta_ses_padrao():
    return Path.home() / "Documents" / "matera-clipping" / "ses_conta.txt"


def le_conta(caminho):
    """ses_conta.txt do clipping: remetente, host SMTP, usuário SMTP, porta (opcional)."""
    caminho = Path(caminho)
    if not caminho.exists():
        return None
    linhas = [l.strip() for l in caminho.read_text(encoding="utf-8").splitlines() if l.strip()]
    if len(linhas) < 3:
        return None
    porta = int(linhas[3]) if len(linhas) > 3 and linhas[3].isdigit() else 465
    return {"remetente": linhas[0], "host": linhas[1], "usuario": linhas[2], "porta": porta}


def cria_lista_vazia(caminho):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    wb = Workbook()
    ws = wb.active
    ws.title = "Destinatários"
    ws.append(["Nome", "E-mail", "Campo"])
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 32, 38
    ajuda = wb.create_sheet("Como usar")
    for linha in (
        "Uma pessoa por linha. Campo: Para, Cc, Cco ou Operador.",
        "Operador recebe os avisos (semana com fonte com problema, execução que falhou) e o",
        "e-mail de teste. A mesma pessoa pode estar em duas linhas (ex.: Para e Operador).",
        "Esta planilha fica fora do git: tem contatos.",
    ):
        ajuda.append([linha])
    ajuda.column_dimensions["A"].width = 95
    wb.save(caminho)


def le_destinatarios(caminho):
    """-> ({campo: [(nome, email)]}, [problemas]). Cria a planilha vazia se não existir."""
    caminho = Path(caminho)
    if not caminho.exists():
        cria_lista_vazia(caminho)
        return {c: [] for c in CAMPOS}, [f"{caminho.name} criada vazia — preencha os destinatários."]
    from openpyxl import load_workbook
    lista, problemas, vistos = {c: [] for c in CAMPOS}, [], set()
    try:
        ws = load_workbook(caminho, read_only=True, data_only=True).worksheets[0]
        linhas = list(ws.iter_rows(min_row=2, values_only=True))
    except Exception as e:                               # noqa: BLE001
        return lista, [f"{caminho.name} não pôde ser lida ({e.__class__.__name__})."]
    for i, linha in enumerate(linhas, 2):
        nome, email, campo = (list(linha) + [None, None, None])[:3]
        if not email and not nome:
            continue
        email = str(email or "").strip()
        campo = str(campo or "Para").strip().capitalize()
        campo = {"Bcc": "Cco", "Cco": "Cco"}.get(campo, campo)
        if campo not in CAMPOS:
            problemas.append(f"linha {i}: campo '{campo}' inválido (use Para, Cc, Cco ou Operador)")
            continue
        if not _EMAIL.match(email):
            problemas.append(f"linha {i}: e-mail inválido")
            continue
        if (campo, email.lower()) in vistos:
            continue
        vistos.add((campo, email.lower()))
        lista[campo].append((str(nome or "").strip(), email))
    return lista, problemas


# ---------------------------------------------------------------------------- conteúdo
def le_aba(xlsx, nome, chave):
    """Linhas de uma aba da planilha como dicts (só as que têm a coluna `chave` preenchida)."""
    from openpyxl import load_workbook
    try:
        ws = load_workbook(xlsx, read_only=True, data_only=True)[nome]
        linhas = list(ws.values)
    except Exception:                                    # noqa: BLE001
        return []
    if not linhas or chave not in (linhas[0] or ()):
        return []
    cab = linhas[0]
    return [dict(zip(cab, l)) for l in linhas[1:] if l and l[cab.index(chave)]]


def le_contas(xlsx):
    return le_aba(xlsx, "Contas da semana", "CNPJ raiz")


def contas_do_email(contas):
    """As contas que vão ao e-mail: decide a coluna da memória do e-mail (planilha antiga,
    sem a coluna: todas)."""
    if not any(memoria_email.COL_CONTA in c for c in contas):
        return list(contas)
    return [c for c in contas if memoria_email.no_email(c.get(memoria_email.COL_CONTA))]


def dashboard_da_execucao(base, data_iso):
    """O dashboard vai junto só se for da MESMA execução da planilha (marca radar-data):
    planilha de hoje com dashboard da semana passada seria informação trocada."""
    p = Path(base) / "dashboard-bacen.html"
    try:
        cabeca = p.read_text(encoding="utf-8")[:3000]
    except OSError:
        return None
    m = re.search(r'<meta name="radar-data" content="(\d{4}-\d{2}-\d{2})">', cabeca)
    return p if m and m.group(1) == data_iso else None


def _qtd(n, singular, plural):
    return f"{n} {singular if n == 1 else plural}"


def assunto_semana(data_br, contas, gatilhos, normas=()):
    """Assunto com o que MUDOU (antes: '10 contas da semana' toda segunda, igual)."""
    if not any(memoria_email.COL_CONTA in c for c in contas):
        return f"Radar BACEN — {data_br}: {len(contas)} contas da semana" if contas \
            else f"Radar BACEN — {data_br}"
    vis = contas_do_email(contas)
    partes = []
    n_novas = sum(1 for c in vis if c.get(memoria_email.COL_CONTA) == memoria_email.NOVO)
    if n_novas:
        partes.append(_qtd(n_novas, "conta com sinal novo", "contas com sinal novo"))
    elif vis:
        partes.append(_qtd(len(vis), "conta da semana", "contas da semana"))
    # cliente/negociação no Salesforce não é prospecção: não conta como gatilho novo
    n_gat = sum(1 for g in gatilhos if g.get(memoria_email.COL_NOVO) == "sim" and not g.get("Salesforce"))
    if n_gat:
        partes.append(_qtd(n_gat, "gatilho novo", "gatilhos novos"))
    n_normas = sum(1 for n in normas if n.get("No e-mail desta semana") == "sim")
    if n_normas:
        partes.append(_qtd(n_normas, "norma nova do BCB", "normas novas do BCB"))
    return f"Radar BACEN — {data_br}: " + (", ".join(partes) if partes else "sem sinal novo")


def _e(x):
    return html.escape(str(x if x is not None else ""))


def nome_da_conta(c):
    """O mesmo nome curto do resumo e das aberturas: 'Banco do Estado de Sergipe', não a razão
    social em maiúsculas."""
    return gatilhos._curto(str(c.get("Conta") or ""))[:55]


def _contas_em_blocos(contas, data_ref):
    """Uma conta por bloco, campos um embaixo do outro: cabe na tela do celular (a tabela de 5
    colunas ficava mais larga que a tela e cortava 'Por que agora' e a abertura)."""
    if not contas:
        return f"<p style='color:{CINZA}'>Nenhuma conta com sinal recente e pontuação mínima.</p>"
    corpo = []
    com_plano = any(memoria_email.COL_CONTA in c for c in contas)
    for i, c in enumerate(contas, 1):
        rotulo = str(c.get(memoria_email.COL_CONTA) or "")
        if com_plano:
            novo = rotulo == memoria_email.NOVO
        else:
            novo = data_ref and data_ref in str(c.get("Por que agora") or "")
        estrela = f"<span style='color:{ROXO}'>★ </span>" if novo else ""
        semana = re.search(r"(\d+)ª semana", rotulo) if com_plano else None
        tag = (f" <span style='color:{CINZA};font-size:11px'>({semana.group(1)}ª semana no "
               f"e-mail)</span>" if semana else "")
        abertura = c.get("Abertura sugerida") or c.get("Gancho de abordagem")
        corpo.append(
            f"<div style='padding:12px 0;border-bottom:1px solid #e3e5ee'>"
            f"<div style='font-size:14px;line-height:1.4'><span style='color:{CINZA}'>{i}.</span> "
            f"{estrela}<b>{_e(nome_da_conta(c))}</b>{tag}</div>"
            f"<div style='color:{CINZA};font-size:12px;margin-top:2px'>{_e(c.get('Tipo'))} · "
            f"{_e(c.get('UF') or '-')}</div>"
            f"<div style='font-size:13px;margin-top:6px'><b style='color:{ROXO}'>{_e(c.get('Produto sugerido'))}"
            f"</b> <span style='color:{CINZA}'>· {_e(c.get('Pontuação'))} pontos</span></div>"
            f"<div style='font-size:13px;margin-top:4px;line-height:1.4'><span style='color:{CINZA}'>Por que "
            f"agora:</span> {_e(c.get('Por que agora'))}</div>"
            + (f"<div style='font-size:13px;margin-top:6px;padding:8px 10px;background:{FUNDO};"
               f"border-left:3px solid {ROXO};line-height:1.4'>{_e(abertura)}</div>" if abertura else "")
            + "</div>")
    return (f"<div>{''.join(corpo)}</div>"
            f"<p style='color:{CINZA};font-size:12px'>★ = sinal novo desde "
            f"{'o último e-mail' if com_plano else 'a última execução'}. "
            f"Pontuação é heurística de marketing, não dado do BCB — o porquê de cada conta "
            f"está na aba Contas da semana da planilha anexa.</p>")


def _lista_normas(normas):
    """As normas do e-mail com link para a norma no site do BCB (só link do bcb.gov.br)."""
    itens = []
    for n in normas:
        nome, link = _e(n.get("Norma")), str(n.get("Link") or "")
        nome_html = (f"<a href='{_e(link)}' style='color:{ROXO}'>{nome}</a>"
                     if link.startswith(LINK_BCB) else nome)
        ementa = str(n.get("Ementa") or "")
        ementa = ementa if len(ementa) <= 240 else ementa[:237].rstrip() + "…"
        itens.append(f"<li style='margin:4px 0;font-size:13px'>{_e(str(n.get('Publicada em') or '')[:5])} — "
                     f"{nome_html} <span style='color:{CINZA}'>({_e(n.get('Produto Matera provável'))})</span>"
                     f": {_e(ementa)}</li>")
    return "<ul style='margin:4px 0 10px;padding-left:20px'>" + "".join(itens) + "</ul>"


def html_resumo(texto, contas, data_ref="", aviso_topo="", tem_logo=False, tem_dashboard=False,
                normas=None, responder=False):
    """O resumo de 2 minutos (novidades-<data>.txt) em HTML de e-mail. As Contas da semana
    vêm da PLANILHA (mesma fonte do resumo), como tabela; o resto vem do texto."""
    linhas = texto.splitlines()
    blocos, atual = [], []
    for l in linhas:
        if l.strip():
            atual.append(l)
        elif atual:
            blocos.append(atual)
            atual = []
    if atual:
        blocos.append(atual)
    if not blocos:
        blocos = [["Radar BACEN"]]
    titulo, *intro = blocos[0]
    h2 = f"margin:26px 0 10px;font-size:15px;color:{ROXO};text-transform:uppercase;letter-spacing:.3px"
    partes = []
    if aviso_topo:
        partes.append(f"<div style='background:#fff4e5;border-left:4px solid #e08a00;padding:12px 14px;"
                      f"margin:0 0 14px;font-size:13px'>{_e(aviso_topo)}</div>")
    for l in intro:
        estilo = ("background:#fff4e5;border-left:4px solid #e08a00;padding:10px 12px;"
                  if l.startswith("ATENÇÃO") else f"color:{CINZA};")
        partes.append(f"<p style='{estilo}margin:6px 0;font-size:13px'>{_e(l)}</p>")
    for bloco in blocos[1:]:
        cab = bloco[0]
        if cab.startswith("CONTAS DA SEMANA"):
            partes.append(f"<h2 style='{h2}'>Contas da semana — por onde começar</h2>")
            vis = contas_do_email(contas)
            if vis or not contas:
                partes.append(_contas_em_blocos(vis, data_ref))
            else:                       # todas já foram 2 vezes ao e-mail sem sinal novo
                frase = cab.split(" — ", 1)[-1]
                partes.append(f"<p style='margin:4px 0;font-size:13px'>"
                              f"{_e(frase[:1].upper() + frase[1:])}.</p>")
            for l in bloco[1:]:
                if l.strip().startswith("("):
                    partes.append(f"<p style='color:{CINZA};font-size:12px;margin:6px 0'>"
                                  f"{_e(l.strip())}</p>")
            continue
        sel_normas = [n for n in (normas or []) if n.get("No e-mail desta semana") == "sim"]
        if cab.startswith("NORMAS NOVAS DO BCB") and sel_normas:
            partes.append(f"<h2 style='{h2}'>{_e(cab)}</h2>")
            partes.append(_lista_normas(sel_normas))
            for l in bloco[1:]:
                if l.strip().startswith("("):
                    partes.append(f"<p style='color:{CINZA};font-size:12px;margin:6px 0'>"
                                  f"{_e(l.strip())}</p>")
            continue
        if any(cab.startswith(s) for s in SECOES):
            partes.append(f"<h2 style='{h2}'>{_e(cab.rstrip(':'))}</h2>")
            resto = bloco[1:]
        else:
            resto = bloco
        lista = []

        def fecha_lista():
            if lista:
                partes.append("<ul style='margin:4px 0 10px;padding-left:20px'>" + "".join(lista) + "</ul>")
                lista.clear()
        for l in resto:
            s = l.strip()
            if s.startswith("•"):
                lista.append(f"<li style='margin:3px 0;font-size:13px'>{_e(s[1:].strip())}</li>")
                continue
            fecha_lista()
            if re.match(r"^\S.*\(\d+\):$", s) and l.startswith("  "):     # "Pagamentos (3):"
                partes.append(f"<h3 style='margin:12px 0 2px;font-size:13px;color:{PRETO}'>{_e(s[:-1])}</h3>")
            elif s.startswith(("Na planilha:", "Fonte:", "(")):
                partes.append(f"<p style='color:{CINZA};font-size:12px;margin:6px 0'>{_e(s)}</p>")
            else:
                partes.append(f"<p style='margin:4px 0;font-size:13px'>{_e(s)}</p>")
        fecha_lista()
    logo = (f"<img src='cid:logo' alt='Matera' height='22' style='display:block;margin-bottom:10px'>"
            if tem_logo else "")
    salesforce = any(b[0].startswith(("CLIENTES E NEGOCIAÇÕES", "O RADAR NO FUNIL")) for b in blocos)
    return (
        f"<!DOCTYPE html><html lang='pt-BR'><head><meta charset='utf-8'>"
        f"<meta name='viewport' content='width=device-width,initial-scale=1'></head>"
        f"<body style='margin:0;padding:0;background:{FUNDO}'>"
        f"<table role='presentation' width='100%' cellspacing='0' cellpadding='0' style='background:{FUNDO}'>"
        f"<tr><td align='center' style='padding:20px 10px'>"
        f"<table role='presentation' width='100%' cellspacing='0' cellpadding='0' "
        f"style='max-width:720px;background:#ffffff;font-family:Arial,Helvetica,sans-serif;color:{PRETO}'>"
        f"<tr><td style='background:{ROXO};padding:20px 24px;border-bottom:4px solid {VERDE}'>{logo}"
        f"<div style='color:#ffffff;font-size:20px;font-weight:bold'>Radar BACEN</div>"
        f"<div style='color:#e6e0ff;font-size:13px;margin-top:4px'>{_e(titulo.replace('RADAR BACEN — ', ''))}</div>"
        f"</td></tr><tr><td style='padding:18px 24px 24px'>{''.join(partes)}"
        f"<p style='color:{CINZA};font-size:11px;margin-top:24px;border-top:1px solid #e3e5ee;padding-top:10px'>"
        f"Enviado automaticamente pelo Radar BACEN · dados abertos do Banco Central do Brasil"
        f"{' e, na parte de clientes e negociações, Salesforce' if salesforce else ''} · uso interno Matera. "
        f"{'Planilha completa e dashboard em anexo (abra o .html no navegador).' if tem_dashboard else 'Planilha completa em anexo.'}"
        f"{' Dúvidas ou sugestões: é só responder este e-mail.' if responder else ''}</p>"
        f"</td></tr></table></td></tr></table></body></html>")


# ---------------------------------------------------------------------------- mensagem e envio
def monta_mensagem(assunto, corpo_html, corpo_texto, remetente, destinatarios, anexos=(), logo=None,
                   responder_para=()):
    msg = EmailMessage()
    msg["Subject"] = assunto
    msg["From"] = formataddr((NOME_REMETENTE, remetente))
    if responder_para:            # resposta do time vai para quem cuida do radar, não para o remetente
        msg["Reply-To"] = ", ".join(formataddr((n, e)) for n, e in responder_para)
    msg["Message-ID"] = make_msgid(domain=remetente.split("@")[-1])
    for campo, cabecalho in (("Para", "To"), ("Cc", "Cc"), ("Cco", "Bcc")):
        if destinatarios.get(campo):
            msg[cabecalho] = ", ".join(formataddr((n, e)) for n, e in destinatarios[campo])
    msg.set_content(corpo_texto)
    msg.add_alternative(corpo_html, subtype="html")
    if logo and Path(logo).exists():
        msg.get_payload()[1].add_related(Path(logo).read_bytes(), "image", "png", cid="<logo>")
    for anexo in anexos:
        anexo, nome = (anexo if isinstance(anexo, tuple) else (anexo, None))
        anexo = Path(anexo)
        nome = nome or anexo.name
        if anexo.suffix.lower() in (".html", ".htm"):
            msg.add_attachment(anexo.read_text(encoding="utf-8"), subtype="html",
                               charset="utf-8", filename=nome)
        else:
            msg.add_attachment(anexo.read_bytes(), maintype="application",
                               subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               filename=nome)
    return msg


def envia(mensagem, conta_ses_txt):
    """Envia pelo SES. -> (ok, mensagem). Nunca levanta."""
    try:
        conta = le_conta(conta_ses_txt)
        if conta is None:
            return False, (f"Conta do SES não encontrada em {conta_ses_txt} — configure o SES no "
                           f"clipping (python clipping.py configurar-ses) ou ajuste 'conta_ses' no config.json.")
        import keyring
        senha = keyring.get_password(SERVICO_KEYRING, conta["usuario"])
        if not senha:
            return False, "Senha do SES não está no Cofre de Credenciais — reconfigure o SES no clipping."
        if mensagem.get("From") is None:
            mensagem["From"] = formataddr((NOME_REMETENTE, conta["remetente"]))
        contexto = ssl.create_default_context()
        if conta["porta"] == 465:
            smtp = smtplib.SMTP_SSL(conta["host"], conta["porta"], timeout=TIMEOUT_SMTP, context=contexto)
        else:
            smtp = smtplib.SMTP(conta["host"], conta["porta"], timeout=TIMEOUT_SMTP)
            smtp.starttls(context=contexto)           # a senha nunca trafega antes do TLS
        with smtp:
            smtp.login(conta["usuario"], senha)
            recusados = smtp.send_message(mensagem)  # Bcc não é transmitido no cabeçalho
    except Exception as e:                            # noqa: BLE001
        return False, f"Envio pelo SES falhou: {e.__class__.__name__}: {e}"
    if recusados:
        return False, f"O SES recusou {len(recusados)} destinatário(s): {', '.join(recusados)}"
    return True, "enviado"


def _total(dest):
    return sum(len(dest.get(c, [])) for c in ("Para", "Cc", "Cco"))


def envia_radar(base, conta_ses_txt, *, so_operador=False, motivo="", teste=False, simular=False):
    """Envia a planilha e o resumo MAIS RECENTES de relatorios\\. so_operador=True: só os
    Operadores recebem (semana com problema ou teste). -> (ok, mensagem para o log)."""
    base = Path(base)
    rel = base / "relatorios"
    xlsx = sorted(rel.glob("mapeamento-bacen-*.xlsx"))
    txt = sorted(rel.glob("novidades-*.txt"))
    if not xlsx or not txt:
        return False, "Não há planilha/resumo em relatorios\\ para enviar."
    xlsx, txt = xlsx[-1], txt[-1]
    data_iso = xlsx.stem[-10:]
    data_br = f"{data_iso[8:10]}/{data_iso[5:7]}/{data_iso[:4]}"
    lista, problemas = le_destinatarios(base / "destinatarios.xlsx")
    if so_operador:
        dest = {"Para": lista["Operador"]}
    else:
        dest = {c: lista[c] for c in ("Para", "Cc", "Cco")}
    if not _total(dest):
        quem = "Operador" if so_operador else "Para/Cc/Cco"
        return False, (f"Nenhum destinatário ({quem}) em destinatarios.xlsx — nada enviado."
                       + (f" Problemas na planilha: {'; '.join(problemas)}" if problemas else ""))
    contas = le_contas(xlsx)
    gatilhos_aba = le_aba(xlsx, "Gatilhos SDR", "Gatilho")
    normas_aba = le_aba(xlsx, "Normas do BCB", "Norma")
    texto = txt.read_text(encoding="utf-8")
    if teste:
        assunto = f"[Teste] Radar BACEN — {data_br}"
        aviso = "E-mail de TESTE: só o Operador recebe. É exatamente o que o time receberia."
    elif so_operador:
        assunto = f"[Só para você] Radar BACEN — {data_br}: não enviado ao time"
        aviso = (f"Este e-mail NÃO foi enviado ao time: {motivo}. Confira e, se estiver tudo "
                 f"certo, reenvie com: python codigo\\atualizar_mapeamento_bacen.py --enviar")
    else:
        assunto = assunto_semana(data_br, contas, gatilhos_aba, normas_aba)
        aviso = ""
    logo = base / "assets" / "logo_white.png"
    dashboard = dashboard_da_execucao(base, data_iso)
    responder = [] if (so_operador or teste) else lista["Operador"]
    corpo = html_resumo(texto, contas, data_ref=data_br[:5], aviso_topo=aviso,
                        tem_logo=logo.exists(), tem_dashboard=bool(dashboard), normas=normas_aba,
                        responder=bool(responder))
    conta = le_conta(conta_ses_txt)
    remetente = (conta or {}).get("remetente") or "radar@invalido"
    anexos = [xlsx] + ([(dashboard, f"dashboard-bacen-{data_iso}.html")] if dashboard else [])
    msg = monta_mensagem(assunto, corpo, (aviso + "\n\n" if aviso else "") + texto, remetente, dest,
                         anexos=anexos, logo=logo if logo.exists() else None, responder_para=responder)
    destino = ", ".join(e for c in dest.values() for _, e in c)
    nomes_anexos = ", ".join(a[1] if isinstance(a, tuple) else Path(a).name for a in anexos)
    if simular:
        return True, (f"SIMULAÇÃO — '{assunto}' para {destino} ({len(msg.as_bytes()) / 1e6:.1f} MB; "
                      f"anexos: {nomes_anexos}"
                      + (f"; respostas para: {', '.join(e for _, e in responder)}" if responder else "") + ")")
    ok, info = envia(msg, conta_ses_txt)
    if ok and not (so_operador or teste):
        # só o e-mail que foi para a LISTA vira a base do próximo "o que mudou" — e só se o
        # resumo for da mesma execução da planilha anexada
        plano = memoria_email.le_plano(txt)
        if plano and plano.get("data") != data_iso:
            msg_mem = (f"memória do e-mail NÃO atualizada: o resumo ({plano.get('data')}) e a "
                       f"planilha ({data_iso}) são de execuções diferentes")
        else:
            _ok_mem, msg_mem = memoria_email.promove(base, plano,
                                                     dt.datetime.now().strftime("%d/%m/%Y %H:%M"))
            if _ok_mem:              # o funil soma o que este e-mail mostrou ao time
                try:
                    funil_radar.registra_envio(base, plano.get("mostradas"), plano["data"])
                except OSError as e:
                    msg_mem += f"; histórico do funil não gravado ({e.__class__.__name__})"
        info = f"{msg_mem[:1].upper()}{msg_mem[1:]}."
    else:
        info = info if not ok else ""
    return ok, (f"'{assunto}' enviado para {_total(dest)} destinatário(s) (anexos: {nomes_anexos})."
                + (f" {info}" if info else "") if ok else info) \
        + (f" Atenção à planilha de destinatários: {'; '.join(problemas)}" if problemas else "")


def alerta_operador(base, conta_ses_txt, titulo, linhas):
    """E-mail curto só para os Operadores (execução que falhou). -> (ok, mensagem)."""
    lista, _ = le_destinatarios(Path(base) / "destinatarios.xlsx")
    if not lista["Operador"]:
        return False, "Sem Operador em destinatarios.xlsx — alerta não enviado (veja o log)."
    corpo = (f"<div style='font-family:Arial,sans-serif;color:{PRETO}'>"
             f"<h2 style='color:{ROXO};font-size:16px'>{_e(titulo)}</h2>"
             + "".join(f"<p style='font-size:13px'>{_e(l)}</p>" for l in linhas)
             + f"<p style='color:{CINZA};font-size:12px'>Detalhes em historico\\execucoes-agendadas.log "
               f"na pasta do Radar BACEN.</p></div>")
    conta = le_conta(conta_ses_txt)
    msg = monta_mensagem(f"[Radar BACEN] {titulo}", corpo, titulo + "\n\n" + "\n".join(linhas),
                         (conta or {}).get("remetente") or "radar@invalido", {"Para": lista["Operador"]})
    ok, info = envia(msg, conta_ses_txt)
    return ok, ("alerta enviado ao Operador." if ok else info)
