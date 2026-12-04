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
import html
import re
import smtplib
import ssl
from email.message import EmailMessage
from email.utils import formataddr, make_msgid
from pathlib import Path

SERVICO_KEYRING = "matera-clipping-ses"   # a senha que o configurar-ses do clipping guardou
NOME_REMETENTE = "Radar BACEN"
CAMPOS = ("Para", "Cc", "Cco", "Operador")
TIMEOUT_SMTP = 60
ROXO, VERDE, PRETO, CINZA, FUNDO = "#461CDC", "#6BFF50", "#000023", "#5f6470", "#f4f5f9"
_EMAIL = re.compile(r"^[^@\s<>\"',;]+@[^@\s<>\"',;]+\.[A-Za-z]{2,}$")
SECOES = ("EM NÚMEROS", "CONTAS DA SEMANA", "GATILHOS PARA PROSPECÇÃO",
          "PRÓXIMOS PRAZOS REGULATÓRIOS", "PARA AÇÃO", "TENDÊNCIA E PAUTA", "CONSOLIDAÇÃO E SAÍDAS")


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
def le_contas(xlsx):
    from openpyxl import load_workbook
    try:
        ws = load_workbook(xlsx, read_only=True, data_only=True)["Contas da semana"]
        linhas = list(ws.values)
    except Exception:                                    # noqa: BLE001
        return []
    if not linhas or "CNPJ raiz" not in (linhas[0] or ()):
        return []
    cab = linhas[0]
    return [dict(zip(cab, l)) for l in linhas[1:] if l and l[cab.index("CNPJ raiz")]]


def _e(x):
    return html.escape(str(x if x is not None else ""))


def _tabela_contas(contas, data_ref):
    if not contas:
        return f"<p style='color:{CINZA}'>Nenhuma conta com sinal recente e pontuação mínima.</p>"
    cel = f"padding:8px 10px;border-bottom:1px solid #e3e5ee;vertical-align:top;font-size:13px"
    cab = "".join(f"<th style='{cel};text-align:left;color:{ROXO};font-size:11px;"
                  f"text-transform:uppercase'>{t}</th>"
                  for t in ("#", "Conta", "Produto", "Por que agora", "Abertura sugerida"))
    corpo = []
    for i, c in enumerate(contas, 1):
        novo = data_ref and data_ref in str(c.get("Por que agora") or "")
        estrela = f"<span style='color:{ROXO}'>★ </span>" if novo else ""
        corpo.append(
            f"<tr><td style='{cel};color:{CINZA}'>{i}</td>"
            f"<td style='{cel}'>{estrela}<b>{_e(c.get('Conta'))}</b><br>"
            f"<span style='color:{CINZA};font-size:12px'>{_e(c.get('Tipo'))} · {_e(c.get('UF') or '-')}</span></td>"
            f"<td style='{cel};white-space:nowrap'><b>{_e(c.get('Produto sugerido'))}</b><br>"
            f"<span style='color:{CINZA};font-size:12px'>{_e(c.get('Pontuação'))} pontos</span></td>"
            f"<td style='{cel}'>{_e(c.get('Por que agora'))}</td>"
            f"<td style='{cel}'>{_e(c.get('Abertura sugerida') or c.get('Gancho de abordagem'))}</td></tr>")
    return (f"<table role='presentation' cellspacing='0' cellpadding='0' width='100%' "
            f"style='border-collapse:collapse'><tr>{cab}</tr>{''.join(corpo)}</table>"
            f"<p style='color:{CINZA};font-size:12px'>★ = sinal novo desde a última execução. "
            f"Pontuação é heurística de marketing, não dado do BCB — o porquê de cada conta "
            f"está na aba Contas da semana da planilha anexa.</p>")


def html_resumo(texto, contas, data_ref="", aviso_topo="", tem_logo=False):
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
            partes.append(_tabela_contas(contas, data_ref))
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
        f"Enviado automaticamente pelo Radar BACEN · dados abertos do Banco Central do Brasil · "
        f"uso interno Matera. Planilha completa em anexo.</p>"
        f"</td></tr></table></td></tr></table></body></html>")


# ---------------------------------------------------------------------------- mensagem e envio
def monta_mensagem(assunto, corpo_html, corpo_texto, remetente, destinatarios, anexos=(), logo=None):
    msg = EmailMessage()
    msg["Subject"] = assunto
    msg["From"] = formataddr((NOME_REMETENTE, remetente))
    msg["Message-ID"] = make_msgid(domain=remetente.split("@")[-1])
    for campo, cabecalho in (("Para", "To"), ("Cc", "Cc"), ("Cco", "Bcc")):
        if destinatarios.get(campo):
            msg[cabecalho] = ", ".join(formataddr((n, e)) for n, e in destinatarios[campo])
    msg.set_content(corpo_texto)
    msg.add_alternative(corpo_html, subtype="html")
    if logo and Path(logo).exists():
        msg.get_payload()[1].add_related(Path(logo).read_bytes(), "image", "png", cid="<logo>")
    for anexo in anexos:
        anexo = Path(anexo)
        msg.add_attachment(anexo.read_bytes(), maintype="application",
                           subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           filename=anexo.name)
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
    texto = txt.read_text(encoding="utf-8")
    if teste:
        assunto = f"[Teste] Radar BACEN — {data_br}"
        aviso = "E-mail de TESTE: só o Operador recebe. É exatamente o que o time receberia."
    elif so_operador:
        assunto = f"[Só para você] Radar BACEN — {data_br}: não enviado ao time"
        aviso = (f"Este e-mail NÃO foi enviado ao time: {motivo}. Confira e, se estiver tudo "
                 f"certo, reenvie com: python codigo\\atualizar_mapeamento_bacen.py --enviar")
    else:
        assunto = (f"Radar BACEN — {data_br}: {len(contas)} contas da semana" if contas
                   else f"Radar BACEN — {data_br}")
        aviso = ""
    logo = base / "assets" / "logo_white.png"
    corpo = html_resumo(texto, contas, data_ref=data_br[:5], aviso_topo=aviso,
                        tem_logo=logo.exists())
    conta = le_conta(conta_ses_txt)
    remetente = (conta or {}).get("remetente") or "radar@invalido"
    msg = monta_mensagem(assunto, corpo, (aviso + "\n\n" if aviso else "") + texto, remetente, dest,
                         anexos=[xlsx], logo=logo if logo.exists() else None)
    destino = ", ".join(e for c in dest.values() for _, e in c)
    if simular:
        return True, f"SIMULAÇÃO — '{assunto}' para {destino} ({len(msg.as_bytes()) / 1e6:.1f} MB)"
    ok, info = envia(msg, conta_ses_txt)
    return ok, (f"'{assunto}' enviado para {_total(dest)} destinatário(s)." if ok else info) \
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
