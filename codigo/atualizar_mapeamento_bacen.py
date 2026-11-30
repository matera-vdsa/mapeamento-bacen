# -*- coding: utf-8 -*-
"""
Mapeamento de mercado BACEN — gerador de planilha (v3)
=======================================================
Baixa dados abertos oficiais do Banco Central (em paralelo) e gera um Excel com:
  - Autorizadas            : entidades autorizadas (CNPJ, nome, tipo, situação, segmento
                             individual + do conglomerado, porte financeiro, chaves Pix,
                             Pix, Open Finance, fit Matera, UF/município, site, e-mail)
  - Novidades              : o que mudou desde a última execução (radar de mercado)
  - Em autorização         : processos de autorização em aberto (com fit Matera)
  - Migrações de segmento  : histórico completo de mudanças S1-S5 desde 2018 (IF.data)
  - Participantes do Pix   : lista diária do SPI + volume de chaves
  - Open Finance           : participantes do diretório oficial
  - Regimes especiais      : intervenção, liquidação, falência (sinal de consolidação)
  - Cooperativas           : detalhe das cooperativas (classe, tipo, categoria)
  - Segmentação oficial    : lista S1-S5 publicada no site do BCB
  - Não cruzados           : nomes da lista oficial sem par identificado (com candidatos)
  - Dicionário / Leia-me   : legendas, fontes, datas-base

Também gera novidades-AAAA-MM-DD.txt (resumo em texto pronto pra colar no Teams).

Uso:  python atualizar_mapeamento_bacen.py   (ou duplo clique no .bat)
"""

import csv
import datetime as dt
import difflib
import html as html_mod
import io
import json
import re
import os
import shutil
import sys
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import requests

# O console do Windows (cp1252/cp850) não sabe imprimir todo caractere. Sem isto, um aviso
# com "→" num ramo raro — ou um texto digitado pela pessoa no config.json — derrubava a
# execução inteira com UnicodeEncodeError, sem gerar planilha. Caractere impossível vira "?".
for _fluxo in (sys.stdout, sys.stderr):
    try:
        _fluxo.reconfigure(errors="replace")
    except (AttributeError, ValueError):
        pass

# Rede da Matera: proxy Netskope com inspeção TLS. O bcb.gov.br passa direto, mas outros
# hosts podem ser interceptados e o Python (bundle do certifi) recusaria o certificado
# corporativo. O truststore valida pelo repositório de certificados do Windows — a
# verificação continua ATIVA. Nunca usar verify=False.
try:
    import truststore as _truststore
    _truststore.inject_into_ssl()
except Exception:      # noqa: BLE001 - sem truststore, segue com o bundle padrão
    pass

# Estrutura de pastas:
#   <base>\                    .exe/.bat, dashboard, manual (raiz da ferramenta)
#   <base>\relatorios\         planilhas e novidades datadas
#   <base>\codigo\             este script e os testes
#   <base>\historico\          caches e estados internos do radar
# Quando empacotado como .exe (PyInstaller), a base é a pasta do executável;
# rodando o .py de dentro de codigo\, a base é a pasta acima.
if getattr(sys, "frozen", False):
    OUT_DIR = Path(sys.executable).resolve().parent
else:
    OUT_DIR = Path(__file__).resolve().parent
    if OUT_DIR.name == "codigo":
        OUT_DIR = OUT_DIR.parent
HIST_DIR = OUT_DIR / "historico"
REL_DIR = OUT_DIR / "relatorios"

# ---------------------------------------------------------------- configuração
# As opções ajustáveis moram em <base>\config.json, NÃO no código: editar o .py não
# tem efeito nenhum para quem roda pelo .exe (que é um pacote fechado). O arquivo é
# criado com os valores padrão na primeira execução.
CONFIG_PADRAO = {
    "_ajuda": "Edite os valores abaixo e salve. Vale para o .exe e para o .py. "
              "Apague o arquivo para voltar ao padrão.",
    "pasta_compartilhada": "",
    "_ajuda_pasta_compartilhada": "Caminho de uma pasta OneDrive/Teams sincronizada. "
                                  "Se preenchido, cada execução copia planilha, resumo e "
                                  "dashboard para lá. Vazio = desligado. "
                                  "Ex.: C:\\Users\\voce\\OneDrive - Matera\\MI\\radar-bacen",
    "queda_tolerada_pct": 10,
    "_ajuda_queda_tolerada_pct": "Queda de volume (%) em relação à última execução sadia "
                                 "que ainda é considerada normal. Acima disso a fonte é "
                                 "tratada como degradada.",
    "crescimento_maximo_plausivel_pct": 300,
    "_ajuda_crescimento_maximo_plausivel_pct": "No ranking de crescimento, variação acima "
                                               "deste valor é tratada como reorganização "
                                               "societária e sai do ranking (fica contada "
                                               "numa linha à parte).",
    "dias_defasagem_alerta": {"pix": 7, "chaves": 45, "processos": 62,
                              "seg_oficial": 400, "ifdata": 200},
    "_ajuda_dias_defasagem_alerta": "Defasagem máxima aceitável, em dias, entre a data-base "
                                    "de cada fonte e hoje. Acima disso o radar avisa que o "
                                    "dado está velho.",
}


def carrega_config():
    """Lê <base>\\config.json, criando-o com os padrões se não existir."""
    caminho = OUT_DIR / "config.json"
    cfg = dict(CONFIG_PADRAO)
    if caminho.exists():
        try:
            # utf-8-sig, não utf-8: o Bloco de Notas do Windows — o editor que o manual
            # manda usar — grava BOM, e json.loads recusa BOM. Sem isso a edição da
            # pessoa seria descartada e ela veria a ferramenta ignorar o que configurou.
            do_usuario = json.loads(caminho.read_text(encoding="utf-8-sig"))
            if not isinstance(do_usuario, dict):
                raise json.JSONDecodeError("o arquivo não é um conjunto de opções", "", 0)
            for chave, valor in do_usuario.items():
                if chave.startswith("_"):
                    continue
                if chave not in cfg:
                    proximas = difflib.get_close_matches(
                        chave, [k for k in cfg if not k.startswith("_")], n=1)
                    aviso(f"config.json: a opção '{chave}' não existe e foi ignorada."
                          + (f" Você quis dizer '{proximas[0]}'?" if proximas else ""))
                    continue
                padrao_da_chave = CONFIG_PADRAO[chave]
                if isinstance(padrao_da_chave, dict):
                    # merge por chave interna: apagar uma linha de dentro do bloco tem de
                    # voltar ao padrão daquela linha, não desligar o resto em silêncio
                    if not isinstance(valor, dict):
                        aviso(f"config.json: '{chave}' precisa ser um bloco entre chaves "
                              f"{{...}}, e veio {type(valor).__name__} — usando os padrões. "
                              f"Ex.: \"{chave}\": {{\"pix\": 7}}")
                        continue
                    desconhecidas = [k for k in valor if k not in padrao_da_chave]
                    if desconhecidas:
                        aviso(f"config.json: em '{chave}', nome(s) não reconhecido(s) e "
                              f"ignorado(s): {', '.join(map(str, desconhecidas))}. "
                              f"Válidos: {', '.join(padrao_da_chave)}.")
                    limpo = {}
                    for k, v in valor.items():
                        if k not in padrao_da_chave:
                            continue
                        if isinstance(v, (int, float)) and not isinstance(v, bool) and v >= 0:
                            limpo[k] = v
                        else:
                            aviso(f"config.json: '{chave}.{k}' = {v!r} não é um número de "
                                  f"dias válido — usando o padrão {padrao_da_chave[k]}.")
                    cfg[chave] = {**padrao_da_chave, **limpo}
                else:
                    cfg[chave] = valor
        except (json.JSONDecodeError, OSError, UnicodeDecodeError) as e:
            aviso(f"config.json não pôde ser lido ({e}) — SUAS EDIÇÕES FORAM IGNORADAS "
                  f"nesta execução e os valores padrão estão em uso. Verifique se faltou "
                  f"vírgula ou aspas; ou apague o arquivo para recriá-lo do zero.")
    else:
        try:
            caminho.write_text(json.dumps(CONFIG_PADRAO, ensure_ascii=False, indent=2),
                               encoding="utf-8")
            print(f"  config.json criado em {caminho.name} (valores padrão).")
        except OSError:
            pass
    return cfg


CONFIG = {}          # preenchido no início de main()
_CFG_AVISADO = set()


def cfg_num(chave, minimo, maximo):
    """Valor numérico do config dentro de uma faixa válida, ou o padrão com aviso.

    Sem a faixa, um valor absurdo digitado por engano (ex.: teto de crescimento
    negativo) esvaziaria um ranking inteiro sem nenhum sinal para quem lê a planilha.
    """
    padrao = float(CONFIG_PADRAO[chave])
    bruto = CONFIG.get(chave, padrao)
    try:
        valor = float(bruto)
    except (TypeError, ValueError):
        valor = None
    if valor is None or not (minimo <= valor <= maximo):
        if chave not in _CFG_AVISADO:
            _CFG_AVISADO.add(chave)
            aviso(f"config.json: '{chave}' = {bruto!r} está fora da faixa aceitável "
                  f"({minimo:g} a {maximo:g}) — usando o padrão {padrao:g}.")
        return padrao
    return valor
OLINDA = "https://olinda.bcb.gov.br/olinda/servico"
TIMEOUT = 300
HEADERS = {"User-Agent": "matera-mapeamento-bacen/3.0"}
GUID_SEGMENTACAO_FALLBACK = "bd076394-4786-4aeb-83f0-9c6d526c44f6"
PRIMEIRO_TRI_SEGMENTACAO = "201803"  # Res. CMN 4.553/2017 passou a valer em 2018

# ------------------------------------------------------------------ fit Matera
# Heurística CONFIGURÁVEL: tipo de entidade (ou segmento pretendido) -> produtos
# com melhor encaixe. Edite à vontade — é regra de marketing, não dado do BCB.
FIT_MATERA = [
    ("Cooperativa de Crédito",            "Core (coop) / Crédito / Pagamentos"),
    ("Confederação",                      "Core (coop) / Digital Twin"),
    ("Banco Múltiplo",                    "Core / Digital Twin / Pagamentos / RegTech"),
    ("Banco Comercial",                   "Core / Digital Twin / Pagamentos / RegTech"),
    ("Banco de Investimento",             "Digital Twin / Riscos / RegTech"),
    ("Banco de Desenvolvimento",          "Core / RegTech"),
    ("Banco de Câmbio",                   "Digital Twin / RegTech"),
    ("Caixa Econômica",                   "Core / Pagamentos"),
    ("Instituição de Pagamento",          "Pagamentos / Digital Twin"),
    ("Sociedade de Crédito Direto",       "Crédito / Digital Twin"),
    ("Sociedade de Crédito, Financiamento", "Crédito / Digital Twin"),
    ("Sociedade de Crédito ao Microempreendedor", "Crédito"),
    ("Sociedade de Empréstimo entre Pessoas", "Crédito"),
    ("Sociedade de Crédito Imobiliário",  "Crédito"),
    ("Companhia Hipotecária",             "Crédito"),
    ("Agência de Fomento",                "Crédito / RegTech"),
    ("Administradora de Consórcio",       "Pagamentos (Pix)"),
    ("Sociedade Prestadora de Serviços de Ativos Virtuais", "Digital Twin / Pagamentos"),
    # tipos de mercado de capitais: menos aderentes ao core bancário, mas consomem
    # tesouraria, risco e conformidade regulatória
    ("Sociedade Distribuidora de TVM",    "Tesouraria Avançada / Riscos / RegTech"),
    ("Sociedade Corretora de TVM",        "Tesouraria Avançada / Riscos / RegTech"),
    ("Sociedade Corretora de Câmbio",     "Tesouraria Avançada / RegTech"),
    ("Sociedade de Arrendamento Mercantil", "Crédito / RegTech"),
    ("Associação de Poupança e Empréstimo", "Core / Crédito"),
    ("BNDES",                             "Crédito / RegTech"),
    # bancos e entidades DOS sistemas cooperativos operam a plataforma do próprio sistema:
    # não são alvo de Core como uma singular (antes, "Banco Múltiplo Cooperativo" casava por
    # substring com "Banco Múltiplo" e o Banco Sicoob/Sicredi saíam como alvo de Core)
    ("Banco Múltiplo Cooperativo",        "Avaliar caso a caso: banco de sistema cooperativo"),
    ("Confederação de Serviços",          "Avaliar caso a caso: confederação de sistema cooperativo"),
]

# Centrais e confederações de crédito vêm com o tipo "Cooperativa de Crédito" no cadastro;
# só a classe (cadastro de cooperativas do BcBase) as separa das singulares.
FIT_COOP_CLASSE = {
    "Central": "Avaliar caso a caso: central de sistema cooperativo "
               "(decide a plataforma das singulares)",
    "Confederação": "Avaliar caso a caso: confederação de sistema cooperativo "
                    "(decide a plataforma das singulares)",
}


def fit_matera(tipo, classe_coop=None):
    if classe_coop in FIT_COOP_CLASSE:
        return FIT_COOP_CLASSE[classe_coop]
    tipo = (tipo or "").lower()
    # chave mais longa primeiro: "Banco Múltiplo Cooperativo" antes de "Banco Múltiplo"
    for chave, produtos in sorted(FIT_MATERA, key=lambda kv: -len(kv[0])):
        if chave.lower() in tipo:
            return produtos
    return ""


# validação de sanidade: mínimo de registros esperado por fonte
MINIMOS = {
    "entidades": 4000, "ifdata": 4000, "seg_oficial": 1000, "processos": 50,
    "contatos": 1000, "pix": 500, "valores": 10000, "openfinance": 50, "chaves": 300,
    "ativas": 1500,   # autorizadas após o filtro de situação (hoje ~1775)
}
AVISOS = []


def aviso(msg):
    AVISOS.append(msg)                                     # versão completa: vai ao Excel
    print(f"  AVISO: {msg.replace('→', '->')}")            # versão legível em qualquer console


FALHAS_REDE = {}      # host -> causa da última falha definitiva (diagnóstico)


def _causa_legivel(exc=None, resposta=None):
    """Traduz a falha para algo que oriente a ação. Antes, qualquer erro virava
    'fonte instável ou mudou', fosse o BCB fora do ar, o proxy ou um endereço novo."""
    if exc is not None:
        if isinstance(exc, requests.exceptions.SSLError):
            return "certificado recusado (proxy da rede interceptando TLS?)"
        if isinstance(exc, requests.exceptions.Timeout):
            return "tempo esgotado"
        if isinstance(exc, requests.exceptions.ConnectionError):
            return "sem conexão com o servidor"
        return type(exc).__name__
    if resposta is not None and not resposta.ok:
        return f"HTTP {resposta.status_code}"
    return "resposta não é JSON (página de erro ou de bloqueio)"


def fetch_json(url, params, tentativas=3, timeout=TIMEOUT):
    causa = None
    for i in range(tentativas):
        try:
            r = requests.get(url, params=params, timeout=timeout, headers=HEADERS)
            if r.ok and r.text.lstrip().startswith(("{", "[")):
                return r.json()
            causa = _causa_legivel(resposta=r)
        except requests.RequestException as e:
            causa = _causa_legivel(exc=e)
        time.sleep(3 * (i + 1))
    FALHAS_REDE[re.sub(r"^https?://([^/]+).*$", r"\1", url)] = causa
    return None


def odata(servico, recurso, param_nome, param_valor, top=200000, quote=True):
    url = f"{OLINDA}/{servico}/odata/{recurso}({param_nome}=@{param_nome})"
    valor = f"'{param_valor}'" if quote else str(param_valor)
    data = fetch_json(url, {f"@{param_nome}": valor, "$format": "json", "$top": top})
    return data["value"] if data else None


def odata_simples(servico, recurso, top=200000):
    data = fetch_json(f"{OLINDA}/{servico}/odata/{recurso}",
                      {"$format": "json", "$top": top})
    return data["value"] if data else None


SAUDE = {}                     # nome_fonte -> True/False desta execução
PENDENTES = {}                 # nome_fonte -> volume novo aguardando confirmação


def queda_tolerada():
    return cfg_num("queda_tolerada_pct", 1, 90) / 100


def _volumes_path():
    return HIST_DIR / "volumes-fontes.json"


def carrega_volumes():
    """Contagens da última execução sadia, por fonte."""
    try:
        return json.loads(_volumes_path().read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        return {}


def salva_volumes(volumes):
    HIST_DIR.mkdir(exist_ok=True)
    _volumes_path().write_text(json.dumps(volumes, ensure_ascii=False), encoding="utf-8")


VOLUMES_ANTERIORES = {}        # preenchido no início de main()


def checa(nome_fonte, rows, rotulo):
    """Valida o volume da fonte por DOIS critérios e marca a saúde dela.

    O mínimo absoluto (MINIMOS) só pega colapso total: a fonte real tem 873 participantes
    do Pix contra um mínimo de 500, ou seja, poderia perder 43% dos registros em silêncio.
    Por isso o critério que de fato protege é o RELATIVO: comparar com a contagem da
    última execução sadia, que o próprio radar já guarda.
    """
    rows = rows or []
    n = len(rows)
    saudavel = True
    minimo = MINIMOS.get(nome_fonte, 0)
    if n < minimo:
        aviso(f"{rotulo}: veio com {n} registros (mínimo esperado {minimo}) — "
              f"fonte instável ou mudou; a aba correspondente sai incompleta.")
        saudavel = False
    anterior = VOLUMES_ANTERIORES.get(nome_fonte)
    if saudavel and isinstance(anterior, int) and anterior > 0:
        if n < anterior * (1 - queda_tolerada()):
            # Uma queda pode ser falha OU mudança legítima de patamar na fonte (o BCB já
            # removeu registros de uma vez). Sem uma regra de aceite, a fonte ficaria
            # "degradada" para sempre e as comparações dela nunca voltariam. Regra: se a
            # execução ANTERIOR já viu o mesmo novo patamar (±2%), é mudança confirmada.
            pendente = (VOLUMES_ANTERIORES.get("_pendente") or {}).get(nome_fonte)
            if isinstance(pendente, int) and pendente > 0 and abs(n - pendente) <= pendente * 0.02:
                aviso(f"{rotulo}: a fonte mudou de patamar — {anterior} → {n} registros, "
                      f"confirmado em duas execuções seguidas. Aceito como o novo normal; as "
                      f"comparações desta fonte voltam na próxima execução.")
            else:
                PENDENTES[nome_fonte] = n
                aviso(f"{rotulo}: {n} registros contra {anterior} na última execução sadia "
                      f"(queda de {(1 - n / anterior) * 100:.0f}%) — tratada como fonte "
                      f"degradada; as comparações desta fonte ficam suspensas. Se o mesmo "
                      f"patamar se repetir na próxima execução, ele é aceito como novo normal.")
                saudavel = False
    SAUDE[nome_fonte] = saudavel
    return rows


def _data_de(texto):
    """Interpreta as várias formas de data-base que as fontes do BCB publicam."""
    s = str(texto or "").strip()
    if not s or s == "indisponível":
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y-%m"):
        try:
            # "%Y-%m" é um PERÍODO (mês de referência), não uma data: usar o primeiro
            # dia dele. Usar o último tornava o mês corrente uma data futura, e o Leia-me
            # passava a afirmar "de hoje" para dado com até 30 dias.
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    if len(s) == 6 and s.isdigit():          # AAAAMM (trimestre do IF.data)
        ano, mes = int(s[:4]), int(s[4:])
        prox = dt.date(ano + (mes == 12), 1 if mes == 12 else mes + 1, 1)
        return prox - dt.timedelta(days=1)
    m = re.match(r"([a-zç]+)[/\s]+(?:de\s+)?(\d{4})", s.lower())   # "dezembro de 2025", "dez/2025"
    if m:
        meses = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho",
                 "agosto", "setembro", "outubro", "novembro", "dezembro"]
        nome = m.group(1).replace("marco", "março")
        achado = [i for i, mes_nome in enumerate(meses)
                  if mes_nome == nome or (len(nome) >= 3 and mes_nome.startswith(nome))]
        if achado:
            return dt.date(int(m.group(2)), achado[0] + 1, 1)   # mês = período
    m = re.match(r"(\d{1,2})[/-](\d{4})$", s)                     # "12/2025"
    if m:
        mes = int(m.group(1))
        if 1 <= mes <= 12:
            return dt.date(int(m.group(2)), mes, 1)
    return None


def checa_defasagem(hoje, datas_base):
    """Avisa quando a data-base de uma fonte está mais velha que o normal.

    Sem isso o radar aceita em silêncio um snapshot de chaves Pix de 45 dias ou um
    IF.data de 6 trimestres atrás: a planilha sai completa, com aparência de atual,
    e a defasagem só aparece enterrada no Leia-me.
    """
    limites = CONFIG.get("dias_defasagem_alerta")
    if not isinstance(limites, dict):
        limites = dict(CONFIG_PADRAO["dias_defasagem_alerta"])
    rotulos = {"pix": "participantes do Pix", "chaves": "chaves Pix por participante",
               "processos": "processos em autorização", "seg_oficial": "segmentação oficial",
               "ifdata": "IF.data (segmento e porte)"}
    idades = {}
    for fonte, texto in datas_base.items():
        d = _data_de(texto)
        if not d:
            # sem interpretar a data não há como medir defasagem: se ficasse calado, o
            # BCB poderia mudar o formato e o alerta de dado velho morreria sem aviso
            if str(texto or "").strip() not in ("", "indisponível"):
                aviso(f"não consegui interpretar a data-base '{texto}' de "
                      f"{rotulos.get(fonte, fonte)} — o alerta de dado velho fica "
                      f"desligado para esta fonte nesta execução.")
            continue
        dias = (hoje - d).days
        idades[fonte] = dias
        limite = limites.get(fonte)
        if isinstance(limite, (int, float)) and dias > limite:
            aviso(f"{rotulos.get(fonte, fonte)}: data-base {texto} tem {dias} dias "
                  f"(normal até {int(limite)}) — o dado publicado está mais velho que o "
                  f"habitual; confira se é atraso do BCB antes de usar em decisão.")
    return idades


# ---------------------------------------------------------------- coleta

def coleta_entidades(hoje):
    rows = odata("BcBase/versao/v2", "EntidadesSupervisionadas",
                 "dataBase", hoje.strftime("%m-%d-%Y")) or []
    print(f"  Entidades supervisionadas: {len(rows)}")
    # sem checagem relativa, uma resposta parcial (ex.: 13% a menos, ainda acima do piso
    # absoluto) publicaria centenas de "Deixou de ser autorizada" falsos no Teams
    return checa("entidades", rows, "Cadastro de entidades (BcBase)")


def coleta_cooperativas(hoje):
    rows = odata("BcBase/versao/v2", "Cooperativas", "dataBase",
                 hoje.strftime("%m-%d-%Y")) or []
    print(f"  Cooperativas: {len(rows)}")
    return rows


def _quarters_desde(inicio, hoje):
    """Todos os AnoMes trimestrais de `inicio` até o trimestre corrente."""
    out, ano, mes = [], int(inicio[:4]), int(inicio[4:])
    lim = hoje.year * 100 + hoje.month
    while ano * 100 + mes <= lim:
        out.append(f"{ano}{mes:02d}")
        mes += 3
        if mes > 12:
            mes, ano = 3, ano + 1
    return out


def _fetch_ifdata_cadastro(anomes):
    url = f"{OLINDA}/IFDATA/versao/v1/odata/IfDataCadastro(AnoMes=@AnoMes)"
    data = fetch_json(url, {"@AnoMes": anomes, "$format": "json", "$top": 200000},
                      tentativas=2)
    return data["value"] if data else None


def coleta_ifdata(hoje):
    """Cadastro IF.data do trimestre mais recente disponível."""
    quarters = _quarters_desde(PRIMEIRO_TRI_SEGMENTACAO, hoje)
    for anomes in reversed(quarters[-6:]):
        rows = _fetch_ifdata_cadastro(anomes)
        if rows:
            print(f"  IF.data cadastro: {len(rows)} registros (data-base {anomes})")
            # se o trimestre resolvido for anterior ao melhor já usado, o porte financeiro e
            # o segmento voltam no tempo — precisa ser explícito, nunca silencioso
            melhor = str(VOLUMES_ANTERIORES.get("_db_ifdata") or "")
            if melhor and anomes < melhor:
                aviso(f"IF.data recuou de {melhor} para {anomes} (o trimestre mais recente "
                      f"não respondeu) — segmento, porte e YoY refletem um trimestre "
                      f"anterior nesta execução.")
            return checa("ifdata", rows, "IF.data cadastro"), anomes
    aviso("IF.data indisponível — sem segmento do conglomerado nesta execução.")
    return [], "indisponível"


def coleta_valores(anomes):
    if anomes == "indisponível":
        return {}
    url = (f"{OLINDA}/IFDATA/versao/v1/odata/IfDataValores("
           f"AnoMes=@AnoMes,TipoInstituicao=@TipoInstituicao,Relatorio=@Relatorio)")
    data = fetch_json(url, {"@AnoMes": anomes, "@TipoInstituicao": 3,
                            "@Relatorio": "'1'", "$format": "json", "$top": 200000})
    rows = checa("valores", data["value"] if data else [], "IF.data valores (Resumo)")
    por_inst = {}
    for r in rows:
        cod = str(r.get("CodInst") or "")
        if r.get("Saldo") is not None and cod.isdigit():
            por_inst.setdefault(cod.zfill(8), {})[r.get("NomeColuna")] = r["Saldo"]
    print(f"  IF.data valores: porte financeiro de {len(por_inst)} instituições")
    return por_inst


def coleta_crescimento(db_ifdata, valores_atuais):
    """Crescimento YoY de ativo e carteira: compara com o mesmo trimestre do ano
    anterior. Cache incremental em historico/ifdata-valores-cache.json."""
    if db_ifdata == "indisponível" or not valores_atuais:
        return {}
    HIST_DIR.mkdir(exist_ok=True)
    cache_path = HIST_DIR / "ifdata-valores-cache.json"
    cache = {}
    if cache_path.exists():
        try:
            cache = json.loads(cache_path.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, OSError):
            pass

    def slim(por_inst):
        return {c: [v.get("Ativo Total"), v.get("Carteira de Crédito")]
                for c, v in por_inst.items()}

    cache[db_ifdata] = slim(valores_atuais)
    anomes_yoy = str(int(db_ifdata) - 100)
    # `not cache.get(...)` e não `not in`: um trimestre que ficou vazio por falha de rede
    # seria tratado como "já baixado" e apagaria as colunas de YoY para sempre.
    if not cache.get(anomes_yoy):
        novo = slim(coleta_valores(anomes_yoy))
        if novo:
            cache[anomes_yoy] = novo
        else:
            aviso(f"IF.data valores do trimestre-base {anomes_yoy} não baixou — colunas de "
                  f"crescimento YoY saem vazias nesta execução (tenta de novo na próxima).")
    cache_path.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")

    anterior = cache.get(anomes_yoy, {})
    cresc = {}
    for cnpj8, (ativo, carteira) in ((c, v) for c, v in cache[db_ifdata].items()):
        ant = anterior.get(cnpj8)
        if not ant:
            continue

        def pct(atual, antes):
            # exige base > R$ 1 mi pra não gerar percentuais absurdos sobre base ínfima
            if isinstance(atual, (int, float)) and isinstance(antes, (int, float)) and antes > 1e6:
                return round((atual / antes - 1) * 100, 1)
            return ""
        cresc[cnpj8] = {"ativo_yoy": pct(ativo, ant[0]),
                        "carteira_yoy": pct(carteira, ant[1]),
                        # guardado para o ranking em R$: reconstruir a base a partir do
                        # percentual já arredondado errava bilhões nos bancos grandes
                        "ativo_base_mi": milhoes(ant[0]) if isinstance(ant[0], (int, float)) else ""}
    print(f"  Crescimento YoY ({anomes_yoy} -> {db_ifdata}): {len(cresc)} instituições")
    return cresc


def _nomes_conglomerados_path():
    return HIST_DIR / "conglomerados-nomes.json"


def carrega_nomes_conglomerados():
    """Nome oficial de cada conglomerado prudencial, por código (ex.: C0080099 -> ITAU).

    O BCB parou de publicar esses nomes no IF.data (ver completa_conglomerados). Eles
    importam porque a lista oficial de segmentação usa exatamente esses nomes curtos
    ("ITAU", "BB", "BRADESCO", "XP"), e é por eles que os grandes grupos recebem o
    segmento individual. Na primeira vez, o cache é semeado com os nomes que o próprio
    radar gravou nas planilhas enquanto o BCB ainda os publicava.
    """
    caminho = _nomes_conglomerados_path()
    try:
        nomes = json.loads(caminho.read_text(encoding="utf-8"))
        if isinstance(nomes, dict) and nomes:
            return nomes
    except (json.JSONDecodeError, OSError):
        pass
    # semente versionada (instalação nova, sem histórico nem planilhas antigas — ex.: alguém
    # do time rodando o .exe numa pasta vazia); as planilhas locais, se houver, completam
    try:
        from conglomerados_semente import NOMES as _SEMENTE
        nomes = dict(_SEMENTE)
    except ImportError:
        nomes = {}
    try:
        from openpyxl import load_workbook
        for arq in sorted(REL_DIR.glob("mapeamento-bacen-*.xlsx")):   # mais nova por último
            try:
                wb = load_workbook(arq, read_only=True)
                if "Conglomerados" not in wb.sheetnames:
                    continue
                linhas = list(wb["Conglomerados"].values)
                cols = list(linhas[0])
                for l in linhas[1:]:
                    d = dict(zip(cols, l))
                    cod, nome = d.get("Código"), d.get("Conglomerado (IF.data)")
                    if cod and nome and str(nome).strip() not in ("", "None"):
                        nomes[str(cod)] = str(nome).strip()
                wb.close()
            except Exception:      # noqa: BLE001 - planilha antiga ilegível não impede nada
                continue
    except ImportError:
        pass
    if nomes:
        salva_nomes_conglomerados(nomes)
        print(f"  Nomes de conglomerado recuperados das planilhas anteriores: {len(nomes)}")
    return nomes


def salva_nomes_conglomerados(nomes):
    HIST_DIR.mkdir(exist_ok=True)
    _nomes_conglomerados_path().write_text(json.dumps(nomes, ensure_ascii=False, indent=0),
                                           encoding="utf-8")


def completa_conglomerados(rows, nomes_cache=None):
    """Reconstrói um registro por conglomerado prudencial a partir dos seus membros.

    Entre set/2026 e nov/2026 o BCB deixou de publicar os registros de conglomerado
    (Td='C') no IfDataCadastro — em todos os trimestres, inclusive os antigos. Os códigos
    continuam nos registros individuais (CodConglomeradoPrudencial) e o segmento (Sr)
    passou a vir direto neles. Sem esta reconstrução, a herança de segmento, a aba
    Conglomerados e o cruzamento da lista oficial pelos nomes de grupo deixam de funcionar.

    Regras: se o BCB voltar a publicar o registro oficial, ele prevalece (e o nome vai para
    o cache). Senão: segmento e Tcb = o valor mais frequente entre os membros; líder = o
    mais frequente entre os membros; nome = o último publicado pelo BCB (cache) ou, para
    grupo novo, o nome da instituição líder.
    Devolve (rows + registros reconstruídos, quantos foram reconstruídos, divergências).
    """
    from collections import Counter
    nomes_cache = nomes_cache if nomes_cache is not None else {}
    oficiais = {r["CodInst"]: r for r in rows if r.get("Td") == "C"}
    for cod, r in oficiais.items():
        nome = (r.get("NomeInstituicao") or "").replace(" - PRUDENCIAL", "").strip()
        if nome:
            nomes_cache[cod] = nome
    membros = {}
    nome_por_raiz = {}
    for r in rows:
        if r.get("Td") != "I":
            continue
        if str(r.get("CodInst") or "").isdigit():
            nome_por_raiz[str(r["CodInst"]).zfill(8)] = r.get("NomeInstituicao") or ""
        cod = r.get("CodConglomeradoPrudencial")
        if cod:
            membros.setdefault(cod, []).append(r)

    reconstruidos, divergentes = [], []
    for cod, ms in membros.items():
        if cod in oficiais:
            continue

        def moda(campo):
            c = Counter(m.get(campo) for m in ms if m.get(campo))
            return c.most_common(1)[0][0] if c else None

        segmentos = {m.get("Sr") for m in ms if m.get("Sr")}
        if len(segmentos) > 1:
            divergentes.append((cod, sorted(segmentos)))
        lider = moda("CnpjInstituicaoLider")
        nome = nomes_cache.get(cod) or nome_por_raiz.get(str(lider or "").zfill(8), "")
        reconstruidos.append({
            "CodInst": cod, "Td": "C", "NomeInstituicao": nome,
            "Sr": moda("Sr"), "Tcb": moda("Tcb"), "CnpjInstituicaoLider": lider,
            "CodConglomeradoPrudencial": cod, "_reconstruido": True,
        })
    return rows + reconstruidos, len(reconstruidos), divergentes


def _resolve_sr_trimestre(rows):
    """De um cadastro trimestral, resolve {cnpj8: segmento} (herdando do conglomerado)."""
    rows, _, _ = completa_conglomerados(rows)
    por_cod = {r["CodInst"]: r for r in rows}
    out = {}
    for r in rows:
        if r.get("Td") != "I" or not str(r["CodInst"]).isdigit():
            continue
        sr = r.get("Sr")
        if not sr and r.get("CodConglomeradoPrudencial"):
            cong = por_cod.get(r["CodConglomeradoPrudencial"])
            sr = cong.get("Sr") if cong else None
        if sr:
            out[str(r["CodInst"]).zfill(8)] = sr
    return out


def coleta_migracoes(hoje, db_ifdata):
    """Histórico de segmento por trimestre desde 2018, com cache incremental em
    historico/ifdata-sr-cache.json. Trimestres fechados vêm do cache; os DOIS mais
    recentes são sempre rebaixados, porque o BCB revisa o cadastro por semanas depois
    de publicar — sem isso a aba Migrações passa a contradizer a coluna de segmento
    da mesma planilha (e chega a inverter o sentido de uma migração)."""
    HIST_DIR.mkdir(exist_ok=True)
    cache_path = HIST_DIR / "ifdata-sr-cache.json"
    cache = {"quarters": {}, "nomes": {}}
    if cache_path.exists():
        try:
            cache = json.loads(cache_path.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, OSError):
            pass

    alvo = [q for q in _quarters_desde(PRIMEIRO_TRI_SEGMENTACAO, hoje)
            if q <= db_ifdata] if db_ifdata != "indisponível" else []

    # Revalidação COMPLETA a cada 30 dias. Em nov/2026 ficou claro que o BCB revisa
    # trimestres antigos, não só os recentes: um terço das migrações do cache de julho
    # não existia mais na fonte (segmento revisto ou instituição retirada). A troca é
    # atômica — ou todos os trimestres vêm juntos, ou o histórico anterior fica inteiro —
    # porque misturar trimestres de versões diferentes cria migrações falsas na fronteira.
    try:
        idade_cache = (hoje - dt.date.fromisoformat(cache.get("versao_em") or "")).days
    except ValueError:
        idade_cache = None
    # Detecção de deriva: confere 2 trimestres antigos sorteados contra a fonte. Uma
    # revisão em massa do BCB espalha ~0,2% de diferença por trimestre — invisível para
    # qualquer limiar de tolerância, mas basta UMA diferença para provar que o cache envelheceu.
    deriva = None
    antigos = [q for q in alvo[:-2] if q in cache["quarters"]]
    if antigos and idade_cache is not None and idade_cache <= 30:
        import random as _random
        sorteio = _random.Random(hoje.isoformat()).sample(antigos, min(2, len(antigos)))
        with ThreadPoolExecutor(max_workers=2) as ex:
            amostras = list(ex.map(_fetch_ifdata_cadastro, sorteio))
        for q, rows in zip(sorteio, amostras):
            if rows and _resolve_sr_trimestre(rows) != cache["quarters"][q]:
                deriva = q
                break
    if alvo and (idade_cache is None or idade_cache > 30 or deriva):
        motivo = ("primeira execução" if not cache["quarters"] else
                  "cache sem data de versão" if idade_cache is None else
                  f"o BCB revisou o trimestre {deriva[:4]}-{deriva[4:]}" if deriva else
                  f"cache com {idade_cache} dias")
        print(f"  Histórico de segmentação: revalidando os {len(alvo)} trimestres "
              f"({motivo}) — leva 1 a 3 minutos...")
        with ThreadPoolExecutor(max_workers=6) as ex:
            resultados = list(ex.map(_fetch_ifdata_cadastro, alvo))
        if all(resultados):
            novo = {"quarters": {}, "nomes": dict(cache.get("nomes") or {}),
                    "versao_em": hoje.isoformat()}
            for anomes, rows in zip(alvo, resultados):
                novo["quarters"][anomes] = _resolve_sr_trimestre(rows)
                for r in rows:
                    if r.get("Td") == "I" and str(r["CodInst"]).isdigit():
                        novo["nomes"][str(r["CodInst"]).zfill(8)] = r.get("NomeInstituicao") or ""
            cache = novo
            cache_path.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")
        else:
            aviso(f"Histórico IF.data: {sum(1 for r in resultados if not r)} trimestre(s) não "
                  f"baixaram na revalidação completa — mantido o histórico anterior inteiro "
                  f"(a aba Migrações pode estar desatualizada); tenta de novo na próxima execução.")

    quentes = set(alvo[-2:])   # sujeitos a revisão pelo BCB -> sempre rebaixados
    faltam = [q for q in alvo if q not in cache["quarters"]
              or (q in quentes and cache.get("versao_em") != hoje.isoformat())]
    if faltam:
        novos = [q for q in faltam if q not in cache["quarters"]]
        print(f"  Histórico de segmentação: baixando {len(faltam)} trimestre(s) "
              f"({len(novos)} novo(s) + {len(faltam) - len(novos)} revalidado(s))...")
        with ThreadPoolExecutor(max_workers=6) as ex:
            resultados = list(ex.map(_fetch_ifdata_cadastro, faltam))
        for anomes, rows in zip(faltam, resultados):
            if rows:
                cache["quarters"][anomes] = _resolve_sr_trimestre(rows)
                for r in rows:
                    if r.get("Td") == "I" and str(r["CodInst"]).isdigit():
                        cache["nomes"][str(r["CodInst"]).zfill(8)] = r.get("NomeInstituicao") or ""
            else:
                aviso(f"Histórico IF.data: trimestre {anomes} não baixou (tenta de novo na próxima).")
        cache_path.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")

    quarters = sorted(cache["quarters"])
    migracoes = []
    for q1, q2 in zip(quarters, quarters[1:]):
        a, b = cache["quarters"][q1], cache["quarters"][q2]
        for cnpj8 in set(a) & set(b):
            if a[cnpj8] != b[cnpj8]:
                migracoes.append({
                    "Trimestre": f"{q2[:4]}-{q2[4:]}",
                    "CNPJ raiz": cnpj8,
                    "Nome": cache["nomes"].get(cnpj8, ""),
                    "De": a[cnpj8], "Para": b[cnpj8],
                })
    migracoes.sort(key=lambda m: (m["Trimestre"], m["Nome"]), reverse=True)
    print(f"  Migrações de segmento desde {PRIMEIRO_TRI_SEGMENTACAO}: {len(migracoes)}")
    return migracoes


def coleta_processos(hoje):
    ano, mes = hoje.year, hoje.month
    for _ in range(5):
        rows = odata("Processos_Autorizacao/versao/v1",
                     "ProcessosAutorizacaoFuncionamentoEmAberto",
                     "dataBase", f"{ano}-{mes:02d}")
        if rows:
            print(f"  Processos em aberto: {len(rows)} (base {ano}-{mes:02d})")
            return checa("processos", rows, "Processos em aberto"), f"{ano}-{mes:02d}"
        mes -= 1
        if mes == 0:
            mes, ano = 12, ano - 1
    aviso("Processos de autorização indisponíveis nesta execução.")
    return [], "indisponível"


def situacao_processo(numero_pe):
    rows = odata("Processos_Autorizacao/versao/v1", "SituacaoProcessosAutorizacao",
                 "numeroPE", numero_pe, quote=False)
    return (rows[0].get("Situacao") or "") if rows else ""


def coleta_contatos():
    contatos = {}
    for recurso in ("SedesBancoComMultCE", "SedesCooperativas",
                    "SedesSociedades", "SedesConsorcios"):
        for r in odata_simples("Instituicoes_em_funcionamento/versao/v1", recurso) or []:
            bruto = str(r.get("CNPJ") or "").strip()
            if bruto.isdigit():  # "00000000" é válido (Banco do Brasil)
                contatos[bruto.zfill(8)] = {"site": (r.get("SITIO_NA_INTERNET") or "").strip(),
                                            "email": (r.get("E_MAIL") or "").strip()}
    checa("contatos", list(contatos), "Contatos (site/e-mail)")
    print(f"  Contatos (site/e-mail): {len(contatos)} CNPJs")
    return contatos


def coleta_pix(hoje):
    for i in range(8):
        d = hoje - dt.timedelta(days=i)
        url = ("https://www.bcb.gov.br/content/estabilidadefinanceira/spi/"
               f"participantes-spi-{d.strftime('%Y%m%d')}.csv")
        try:
            r = requests.get(url, timeout=120, headers=HEADERS)
        except requests.RequestException:
            continue
        if r.ok and ";" in r.text[:200]:
            rows = list(csv.DictReader(io.StringIO(r.text), delimiter=";"))
            print(f"  Participantes do Pix: {len(rows)} (CSV de {d.strftime('%d/%m/%Y')})")
            return checa("pix", rows, "Participantes do Pix"), d.strftime("%d/%m/%Y")
    aviso("Lista de participantes do Pix indisponível nesta execução.")
    return [], "indisponível"


def coleta_chaves_pix(hoje):
    """Chaves Pix por participante (ISPB) — snapshot diário, costuma ter defasagem."""
    url = f"{OLINDA}/Pix_DadosAbertos/versao/v1/odata/ChavesPix(Data=@Data)"
    for i in range(1, 46):
        d = (hoje - dt.timedelta(days=i)).isoformat()
        data = fetch_json(url, {"@Data": f"'{d}'", "$format": "json", "$top": 200000},
                          tentativas=1, timeout=120)
        rows = data["value"] if data else None
        if rows:
            por_ispb = {}
            for r in rows:
                ispb = str(r.get("ISPB") or "").zfill(8)
                por_ispb[ispb] = por_ispb.get(ispb, 0) + (r.get("qtdChaves") or 0)
            checa("chaves", list(por_ispb), "Chaves Pix por participante")
            print(f"  Chaves Pix: {len(por_ispb)} participantes (snapshot {d})")
            return por_ispb, d
    aviso("Estatística de chaves Pix indisponível nesta execução.")
    return {}, "indisponível"


def coleta_openfinance():
    """Diretório oficial de participantes do Open Finance Brasil."""
    data = fetch_json("https://data.directory.openbankingbrasil.org.br/participants", {})
    rows = checa("openfinance", data if isinstance(data, list) else [],
                 "Participantes do Open Finance")
    print(f"  Open Finance: {len(rows)} organizações no diretório")
    return rows


def descobre_guid_segmentacao():
    """Descobre o guidLista da página de segmentação (com fallback fixo)."""
    data = fetch_json("https://www.bcb.gov.br/api/servico/sitebcb/todosConteudosSite", {})
    try:
        for item in data.get("conteudo", data) if isinstance(data, dict) else data:
            if (item.get("identificador") == "segmentacao_modais"
                    and item.get("tronco") == "estabilidadefinanceira"):
                return item["guidLista"]
    except (TypeError, AttributeError, KeyError):
        pass
    # estrutura pode variar: busca textual como segunda tentativa
    if data:
        m = re.search(r'"identificador"\s*:\s*"segmentacao_modais"[^}]*"guidLista"\s*:\s*"([0-9a-f-]{36})"',
                      json.dumps(data))
        if m:
            return m.group(1)
    return GUID_SEGMENTACAO_FALLBACK


def coleta_segmentacao_oficial():
    base = "https://www.bcb.gov.br/api/servico/sitebcb"
    guid = descobre_guid_segmentacao()
    linhas = []
    for seg in ("S1", "S2", "S3", "S4", "S5"):
        data = fetch_json(f"{base}/modaldados",
                          {"tronco": "estabilidadefinanceira", "guidLista": guid,
                           "identificador": f"mod_{seg}"})
        if not data or not data.get("conteudo"):
            continue
        html = data["conteudo"][0].get("Conteudo", "")
        for nome in re.findall(r"<td[^>]*>([^<]+)</td>", html):
            nome = nome.replace("&#58;", ":").replace("&nbsp;", " ").strip()
            if nome:
                linhas.append({"Segmento": seg, "Nome (como publicado)": nome})
    db = "ver página do BCB"
    pagina = fetch_json("https://www.bcb.gov.br/api/paginasite/sitebcb/"
                        "estabilidadefinanceira/regprudencialsegmentacao", {})
    if pagina:
        m = re.search(r"data-base de\s*(?:\\n)?\s*<strong>([^<]+)</strong>",
                      json.dumps(pagina, ensure_ascii=False))
        if m:
            db = m.group(1).replace("&nbsp;", " ").replace("​", "").strip()
    linhas = checa("seg_oficial", linhas, "Segmentação oficial (site BCB)")
    # um segmento inteiro pode sumir sem mexer no volume (S1+S2 são 16 de ~1.260 nomes) —
    # e são justamente os maiores bancos que perderiam o "Segmento individual"
    presentes = {l["Segmento"] for l in linhas}
    vazios = [s for s in ("S1", "S2", "S3", "S4", "S5") if s not in presentes]
    if vazios:
        aviso(f"Segmentação oficial (site BCB): segmento(s) {', '.join(vazios)} vazio(s) — a "
              f"página do BCB pode ter mudado; a coluna 'Segmento individual' fica incompleta e "
              f"as comparações desta fonte ficam suspensas.")
        SAUDE["seg_oficial"] = False
    print(f"  Segmentação oficial (site BCB): {len(linhas)} nomes (data-base {db})")
    return linhas, db


# ------------------------------------------------ cruzamento por nome

_UFS = {"AC": "ACRE", "AL": "ALAGOAS", "AP": "AMAPA", "AM": "AMAZONAS", "BA": "BAHIA",
        "CE": "CEARA", "DF": "DISTRITO FEDERAL", "ES": "ESPIRITO SANTO", "GO": "GOIAS",
        "MA": "MARANHAO", "MT": "MATO GROSSO", "MS": "MATO GROSSO SUL",
        "MG": "MINAS GERAIS", "PA": "PARA", "PB": "PARAIBA", "PR": "PARANA",
        "PE": "PERNAMBUCO", "PI": "PIAUI", "RJ": "RIO JANEIRO",
        "RN": "RIO GRANDE NORTE", "RS": "RIO GRANDE SUL", "RO": "RONDONIA",
        "RR": "RORAIMA", "SC": "SANTA CATARINA", "SP": "SAO PAULO",
        "SE": "SERGIPE", "TO": "TOCANTINS"}
_ABREV = {
    "BCO": "BANCO", "INTL": "INTERNATIONAL", "CIA": "COMPANHIA",
    "BD": "BANCO DESENVOLVIMENTO", "AG": "AGENCIA", "DES": "DESENVOLVIMENTO",
    "EST": "ESTADO", "ADM": "ADMINISTRADORA", "COOP": "COOPERATIVA",
    "CTV": "CORRETORA DE TITULOS E VALORES",
    "CTCV": "CORRETORA DE TITULOS CAMBIO E VALORES",
    "CTVC": "CORRETORA DE TITULOS E VALORES CAMBIO",
    "CCVM": "CORRETORA DE CAMBIO E VALORES MOBILIARIOS",
    "CCLA": "COOPERATIVA DE CREDITO DE LIVRE ADMISSAO",
    "CECM": "COOPERATIVA DE ECONOMIA E CREDITO MUTUO",
    "BI": "BANCO DE INVESTIMENTO", "BM": "BANCO MULTIPLO", "BC": "BANCO COMERCIAL",
    "AF": "AGENCIA DE FOMENTO", "CH": "COMPANHIA HIPOTECARIA",
    "CCTVM": "CORRETORA DE CAMBIO TITULOS E VALORES MOBILIARIOS",
    "CTVM": "CORRETORA DE TITULOS E VALORES MOBILIARIOS",
    "SCCVM": "SOCIEDADE CORRETORA DE CAMBIO E VALORES MOBILIARIOS",
    "SCTVM": "SOCIEDADE CORRETORA DE TITULOS E VALORES MOBILIARIOS",
    "DTVM": "DISTRIBUIDORA DE TITULOS E VALORES MOBILIARIOS",
    "SCFI": "SOCIEDADE DE CREDITO FINANCIAMENTO E INVESTIMENTO",
    "SCD": "SOCIEDADE DE CREDITO DIRETO",
    "SCM": "SOCIEDADE DE CREDITO AO MICROEMPREENDEDOR",
    "SCI": "SOCIEDADE DE CREDITO IMOBILIARIO",
    "SEP": "SOCIEDADE DE EMPRESTIMO ENTRE PESSOAS",
    "CC": "COOPERATIVA DE CREDITO", "IP": "INSTITUICAO DE PAGAMENTO",
    "APE": "ASSOCIACAO DE POUPANCA E EMPRESTIMO",
}
_SUFIXOS = re.compile(r"\b(S[./ ]?A[.]?|LTDA[.]?|EIRELI|ME)\b\.?")
_STOPWORDS = {"DE", "DO", "DA", "DOS", "DAS", "E"}


def _normaliza_nome(nome):
    n = unicodedata.normalize("NFKD", nome.upper()).encode("ascii", "ignore").decode()
    n = _SUFIXOS.sub(" ", n)
    n = re.sub(r"[^A-Z0-9 ]", " ", n)
    palavras = []
    for p in n.split():
        # siglas de UF expandem para o nome do estado (aplicado aos DOIS lados
        # do cruzamento, então "BCO DES. DE MG" casa com "BANCO DE DESENVOLVIMENTO
        # DE MINAS GERAIS" sem risco de assimetria)
        p = _UFS.get(p, p)
        for token in _ABREV.get(p, p).split():
            if token not in _STOPWORDS:
                palavras.append(token)
    return " ".join(palavras)


def cruza_segmentacao(seg_oficial, ativas, por_cod=None):
    """Cruza a lista oficial com o cadastro em 4 estágios, do mais ao menos preciso:
    1. nome exato (normalizado) com uma entidade;
    2. nome exato com um CONGLOMERADO do IF.data -> atribui ao CNPJ do LÍDER
       (a lista oficial enquadra a unidade prudencial; o líder é quem a carrega);
    3. sigla ou nome fantasia exato com entidade ÚNICA (ex.: AFAL, AFEAM);
    4. prefixo/subconjunto de tokens com candidato ÚNICO."""
    idx_exato, tokens_ent = {}, []
    idx_sigla_fantasia = {}
    for e in ativas:
        norm = _normaliza_nome(e["nome"])
        idx_exato.setdefault(norm, []).append(e)
        tokens_ent.append((set(norm.split()), norm, e))
        for campo in ("sigla", "fantasia"):
            n2 = _normaliza_nome(e.get(campo) or "")
            if n2:
                idx_sigla_fantasia.setdefault(n2, set()).add(id(e))
    obj_por_id = {id(e): e for e in ativas}

    ativas_por_cnpj8 = {e["cnpj8"]: e for e in ativas if e["cnpj8"]}
    lider_por_cod = {}      # fallback: líder descoberto pelos membros do conglomerado
    for row in (por_cod or {}).values():
        if row.get("Td") == "I":
            lid = str(row.get("CnpjInstituicaoLider") or "").strip()
            if lid.isdigit():
                for campo in ("CodConglomeradoPrudencial", "CodConglomeradoFinanceiro"):
                    if row.get(campo):
                        lider_por_cod.setdefault(row[campo], lid)
    idx_conglomerado = {}   # nome normalizado do conglomerado -> entidade líder ativa
    for row in (por_cod or {}).values():
        if row.get("Td") != "C":
            continue
        lider = str(row.get("CnpjInstituicaoLider") or "").strip()
        if not lider.isdigit():
            lider = lider_por_cod.get(row["CodInst"], "")
        e_lider = ativas_por_cnpj8.get(lider.zfill(8)) if lider else None
        if not e_lider:
            continue
        nome_c = (row.get("NomeInstituicao") or "").replace(" - PRUDENCIAL", "")
        norm_c = _normaliza_nome(nome_c)
        if norm_c:
            # dois registros (financeiro e prudencial) com mesmo nome -> mesmo líder
            idx_conglomerado[norm_c] = e_lider

    mapa, nao_cruzados = {}, []
    for item in seg_oficial:
        nome_of, seg = item["Nome (como publicado)"], item["Segmento"]
        alvo = _normaliza_nome(nome_of)
        alvo_tokens = set(alvo.split())
        casados = idx_exato.get(alvo, [])
        if not casados and alvo in idx_conglomerado:
            casados = [idx_conglomerado[alvo]]
        if not casados:
            ids = idx_sigla_fantasia.get(alvo) or set()
            if len(ids) == 1:
                casados = [obj_por_id[next(iter(ids))]]
        if not casados and len(alvo_tokens) >= 2:
            # match não-exato só quando existe UM único candidato considerando
            # prefixo e subconjunto de tokens JUNTOS — se o nome oficial também
            # "cabe" em outra entidade (ex.: nome de conglomerado que bate com
            # banco + DTVM + consórcio do grupo), ninguém recebe o segmento e o
            # nome vai para a aba Não cruzados. Precisão > cobertura.
            pref = [e for toks, norm, e in tokens_ent
                    if norm.startswith(alvo + " ") or alvo.startswith(norm + " ")]
            sub = [e for toks, norm, e in tokens_ent if alvo_tokens <= toks]
            nao_exatos = list({id(e): e for e in pref + sub}.values())
            if len(nao_exatos) == 1:
                casados = nao_exatos
        if casados:
            for e in casados:
                if e["cnpj8"]:
                    mapa.setdefault(e["cnpj8"], seg)
        else:
            candidatos = sorted(
                (e for toks, norm, e in tokens_ent if len(alvo_tokens & toks) >= 2),
                key=lambda e: -len(alvo_tokens & set(_normaliza_nome(e["nome"]).split())))[:3]
            nao_cruzados.append({
                "Segmento": seg,
                "Nome (como publicado)": nome_of,
                "Candidatos prováveis no cadastro":
                    " | ".join(f"{c['nome']} ({c['cnpj8']})" for c in candidatos) or "—",
                "Observação": "pode ser nome de conglomerado (não de entidade individual)"
                              if len(alvo_tokens) == 1 else "",
            })
    return mapa, nao_cruzados


# ---------------------------------------------------------------- transformações

def cnpj8_de(*valores):
    """CNPJ raiz de 8 dígitos a partir do primeiro valor utilizável, ou "" se não houver.

    NUNCA use zfill direto numa string possivelmente vazia: "".zfill(8) == "00000000",
    que é o CNPJ raiz REAL do Banco do Brasil — o valor vazio viraria um join falso com
    o BB. Aceita CNPJ de 14 dígitos (usa a raiz) e valores mascarados ("12.345.678").
    """
    for v in valores:
        so_digitos = re.sub(r"\D", "", str(v or ""))
        if not so_digitos:
            continue
        if len(so_digitos) >= 14:
            return so_digitos[:8]
        if len(so_digitos) <= 8:
            return so_digitos.zfill(8)
    return ""


def fmt_cnpj14(c):
    c = str(c or "").strip()
    if len(c) == 14 and c.isdigit():
        return f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}"
    return c


def milhoes(valor):
    return round(valor / 1e6, 1) if isinstance(valor, (int, float)) else ""


def indice_ifdata(ifdata_rows):
    por_cnpj8, por_cod = {}, {}
    for r in ifdata_rows:
        por_cod[r["CodInst"]] = r
        if r.get("Td") == "I" and str(r["CodInst"]).isdigit():
            por_cnpj8[str(r["CodInst"]).zfill(8)] = r
    return por_cnpj8, por_cod


def seg_prudencial(row_if, por_cod):
    if not row_if:
        return "", ""
    sr = row_if.get("Sr")
    if not sr and row_if.get("CodConglomeradoPrudencial"):
        cong = por_cod.get(row_if["CodConglomeradoPrudencial"])
        if cong:
            sr = cong.get("Sr")
    return sr or "", row_if.get("Tcb") or ""


SITUACOES_AUTORIZADAS = {"Autorizada em Atividade", "Autorizada sem Atividade"}
SITUACOES_REGIME_ESPECIAL = {
    "Em Intervenção", "Em Liquidação Extrajudicial", "Em Liquidação Ordinária",
    "Em Administração Especial Temporária", "Em Falência", "Paralisada",
}
MODALIDADE_PIX = {"PDCT": "Provedor de conta transacional",
                  "LESP": "Liquidante especial", "GOVE": "Ente governamental"}
TIPO_PIX = {"DRCT": "Direto", "IDRT": "Indireto"}


def entidades_ativas(entidades):
    """Filtra as autorizadas. O BCB descreve a situação por TEXTO; se a grafia mudar
    (já aconteceu com outras descrições), o filtro casaria zero e a planilha sairia
    quase vazia sem violar nenhum mínimo — por isso a checagem de cobertura no fim."""
    out = []
    for e in entidades:
        if e.get("descricaoTipoSituacaoPessoaJuridica") not in SITUACOES_AUTORIZADAS:
            continue
        bruto = str(e.get("codigoCNPJ8") or "").strip()
        # CNPJ8 vazio fica vazio: zfill viraria "00000000" e colidiria com o Banco do Brasil
        out.append({"cnpj8": cnpj8_de(bruto, e.get("codigoCNPJ14")),
                    "nome": e.get("nomeEntidadeInteresse") or "",
                    "sigla": e.get("siglaDaPessoaJuridica") or "",
                    "fantasia": e.get("nomeFantasia") or "", "raw": e})
    if entidades and len(out) < MINIMOS["ativas"]:
        situacoes = sorted({e.get("descricaoTipoSituacaoPessoaJuridica") or "(vazia)"
                            for e in entidades})
        raise SystemExit(
            f"ERRO CRÍTICO: só {len(out)} entidades passaram no filtro de situação "
            f"(esperado >= {MINIMOS['ativas']}) sobre {len(entidades)} registros do "
            f"cadastro. O BCB provavelmente mudou a descrição da situação.\n"
            f"Situações encontradas na fonte: " + " | ".join(situacoes) + "\n"
            "Ajuste SITUACOES_AUTORIZADAS no script. Planilha NÃO gerada.")
    return out


def _rotulo_pix(pix, hoje):
    """O CSV do SPI inclui participante com início AGENDADO (ex.: CACTVS em 24/08/2026).
    Dizer "Sim" para quem ainda não opera é afirmar o que não é verdade — e é justamente
    esse campo que orienta abordagem comercial."""
    if not pix:
        return ""
    inicio = str(pix.get("dataHoraInicioOperacaoSpi") or "")[:10]
    try:
        if inicio and dt.date.fromisoformat(inicio) > hoje:
            d = dt.date.fromisoformat(inicio)
            return f"Agendado ({d.strftime('%d/%m/%Y')})"
    except ValueError:
        pass
    return "Sim"


def monta_autorizadas(ativas, por_cnpj8, por_cod, contatos, mapa_oficial,
                      valores, pix_map, chaves, of_cnpjs, cresc, hoje_ref=None,
                      coops_info=None):
    hoje_ref = hoje_ref or dt.date.today()
    coops_info = coops_info or {}
    linhas = []
    for a in ativas:
        e, cnpj8 = a["raw"], a["cnpj8"]
        row_if = por_cnpj8.get(cnpj8)
        sr, tcb = seg_prudencial(row_if, por_cod)
        ct = contatos.get(cnpj8, {})
        val = valores.get(cnpj8, {})
        cr = cresc.get(cnpj8, {})
        pix = pix_map.get(cnpj8)
        tipo = e.get("descricaoTipoEntidadeSupervisionada") or ""
        coop = coops_info.get(cnpj8, {})
        linhas.append({
            "CNPJ": fmt_cnpj14(e.get("codigoCNPJ14")),
            "CNPJ raiz": cnpj8,
            "Nome": a["nome"],
            "Nome fantasia": e.get("nomeFantasia") or "",
            "Sigla": e.get("siglaDaPessoaJuridica") or "",
            "Tipo de entidade (BCB)": tipo,
            "Classe da cooperativa": coop.get("classe", ""),
            "Categoria da cooperativa": coop.get("categoria", ""),
            "Situação": e.get("descricaoTipoSituacaoPessoaJuridica") or "",
            "Segmento individual (lista oficial)": mapa_oficial.get(cnpj8, ""),
            "Segmento do conglomerado (IF.data)": sr,
            "Tipo consolidado (Tcb)": tcb,
            "Fit Matera (heurística)": fit_matera(tipo, coop.get("classe")),
            "Ativo total (R$ mi)": milhoes(val.get("Ativo Total")),
            "Ativo YoY (%)": cr.get("ativo_yoy", ""),
            "Ativo há 1 ano (R$ mi)": cr.get("ativo_base_mi", ""),
            "Carteira de crédito (R$ mi)": milhoes(val.get("Carteira de Crédito")),
            "Carteira YoY (%)": cr.get("carteira_yoy", ""),
            "Patrimônio líquido (R$ mi)": milhoes(val.get("Patrimônio Líquido")),
            "Lucro líquido (R$ mi)": milhoes(val.get("Lucro Líquido")),
            "Chaves Pix (qtd)": chaves.get(cnpj8, ""),
            "Participa do Pix": _rotulo_pix(pix, hoje_ref),
            "Modalidade Pix": MODALIDADE_PIX.get((pix or {}).get("modalidadeParticipacaoPix"),
                                                 (pix or {}).get("modalidadeParticipacaoPix", "")),
            "Open Finance": "Sim" if cnpj8 in of_cnpjs else "",
            "Atividade (IF.data)": (row_if or {}).get("Atividade") or "",
            "Conglomerado prudencial": (row_if or {}).get("CodConglomeradoPrudencial") or "",
            "CNPJ raiz do líder": (row_if or {}).get("CnpjInstituicaoLider") or "",
            "Natureza jurídica": e.get("descricaoNaturezaJuridica") or "",
            "UF": e.get("nomeDaUnidadeFederativa") or "",
            "Município": e.get("nomeDoMunicipio") or "",
            "Site": ct.get("site", ""),
            "E-mail": ct.get("email", ""),
        })
    linhas.sort(key=lambda x: (x["Segmento do conglomerado (IF.data)"] or "ZZ", x["Nome"]))
    return linhas


_TOKENS_PJ = {
    "LTDA", "SA", "INSTITUICAO", "SOCIEDADE", "BANCO", "COOPERATIVA", "CORRETORA",
    "DISTRIBUIDORA", "ADMINISTRADORA", "PAGAMENTO", "PAGAMENTOS", "CREDITO", "FINANCEIRA",
    "FINANCIAMENTO", "INVESTIMENTO", "INVESTIMENTOS", "CAPITAL", "TECNOLOGIA", "SERVICOS",
    "PARTICIPACOES", "HOLDING", "GESTAO", "FINANCE", "PAY", "BANK", "DIGITAL", "EIRELI",
    "EPP", "CONSORCIO", "CONSORCIOS", "ATIVOS", "VIRTUAIS", "ASSET", "GROUP", "BRASIL",
    "SOLUCOES", "TRUST", "CAMBIO", "VALORES", "TITULOS", "MOBILIARIOS", "FUNDO", "GRUPO",
    "EXCHANGE", "CRIPTO", "CRYPTO", "TECH", "FINTECH", "EMPRESA", "COMERCIO", "ASSOCIACAO",
}
PF_OMITIDO = "Pessoa física (nome omitido)"


def _eh_pessoa_fisica(p):
    return bool(str(p.get("CPFInteressado") or "").strip())


def _nome_interessado(p):
    """Pedido feito por pessoa física: o nome não sai do radar (regra de dados pessoais
    da Matera), mesmo sendo publicado pelo BCB."""
    return PF_OMITIDO if _eh_pessoa_fisica(p) else (p.get("NomeInteressado") or "")


def _parece_pessoa_fisica(nome):
    tokens = re.findall(r"[A-Z0-9]+", unicodedata.normalize("NFKD", (nome or "").upper())
                        .encode("ascii", "ignore").decode())
    return (2 <= len(tokens) <= 6 and not any(t in _TOKENS_PJ or t.isdigit() for t in tokens))


def _nome_pedido(p):
    """Nome de um pedido gravado no estado. Estados anteriores a 30/11/2026 não marcavam
    pessoa física; nesses, um nome sem nenhum termo de empresa é tratado como pessoa."""
    if p.get("pf"):
        return PF_OMITIDO
    nome = p.get("nome") or ""
    if "cnpj8" not in p and _parece_pessoa_fisica(nome):
        return PF_OMITIDO
    return nome


def _chave_razao(nome):
    """Razão social para comparação: o BCB padroniza "CORRETORA" -> "SOCIEDADE CORRETORA"
    e "CREDITO, FINANCIAMENTO" -> "SOCIEDADE DE CREDITO, FINANCIAMENTO", e isso não é
    troca de razão social (13 eventos falsos assim em 13 execuções)."""
    return " ".join(t for t in _normaliza_nome(nome).split() if t != "SOCIEDADE")


def monta_processos(processos):
    return [{
        "Nº do processo (PE)": p.get("NumeroPE"),
        "Interessado": _nome_interessado(p),
        "CNPJ raiz": cnpj8_de(p.get("CNPJInteressado")),
        "Segmento pretendido": p.get("SegmentoPretendido") or "",
        "Fit Matera (heurística)": fit_matera(p.get("SegmentoPretendido")),
        "Data do protocolo": p.get("DataProtocolo") or "",
        "Data-base": p.get("DataBase") or "",
    } for p in processos]


def monta_pix(pix_rows, cnpj8_autorizadas, chaves):
    linhas = []
    for r in pix_rows:
        cnpj8 = cnpj8_de(r.get("participante"), r.get("cnpj"))
        linhas.append({
            "CNPJ": fmt_cnpj14(r.get("cnpj")),
            "CNPJ raiz": cnpj8,
            "Nome": r.get("nomeParticipante") or "",
            "Modalidade": MODALIDADE_PIX.get(r.get("modalidadeParticipacaoPix"),
                                             r.get("modalidadeParticipacaoPix", "")),
            "Tipo no SPI": TIPO_PIX.get(r.get("tipoParticipanteSpi"),
                                        r.get("tipoParticipanteSpi", "")),
            "Chaves Pix (qtd)": chaves.get(cnpj8, ""),
            "Início da operação": (r.get("dataHoraInicioOperacaoSpi") or "")[:10],
            "Autorizada BCB?": "Sim" if cnpj8 in cnpj8_autorizadas else "Não localizada no cadastro",
        })
    linhas.sort(key=lambda x: (-(x["Chaves Pix (qtd)"] or 0)
                               if isinstance(x["Chaves Pix (qtd)"], (int, float)) else 0,
                               x["Nome"]))
    return linhas


def monta_openfinance(of_rows, cnpj8_autorizadas):
    linhas = []
    for r in of_rows:
        cnpj8 = cnpj8_de(r.get("RegistrationId"), r.get("RegistrationNumber"))
        linhas.append({
            "CNPJ": fmt_cnpj14(r.get("RegistrationNumber")),
            "CNPJ raiz": cnpj8,
            "Organização": r.get("OrganisationName") or "",
            "Status no diretório": r.get("Status") or "",
            "Autorizada BCB?": "Sim" if cnpj8 in cnpj8_autorizadas else "Não localizada no cadastro",
        })
    linhas.sort(key=lambda x: x["Organização"])
    return linhas


def monta_regimes_especiais(entidades):
    linhas = []
    for e in entidades:
        sit = e.get("descricaoTipoSituacaoPessoaJuridica") or ""
        if sit in SITUACOES_REGIME_ESPECIAL:
            linhas.append({
                "CNPJ": fmt_cnpj14(e.get("codigoCNPJ14")),
                "CNPJ raiz": cnpj8_de(e.get("codigoCNPJ8"), e.get("codigoCNPJ14")),
                "Nome": e.get("nomeEntidadeInteresse") or "",
                "Tipo de entidade (BCB)": e.get("descricaoTipoEntidadeSupervisionada") or "",
                "Situação": sit,
                "UF": e.get("nomeDaUnidadeFederativa") or "",
                "Município": e.get("nomeDoMunicipio") or "",
            })
    linhas.sort(key=lambda x: (x["Situação"], x["Nome"]))
    return linhas


def monta_cooperativas(coops, por_cnpj8, por_cod):
    linhas = []
    for c in coops:
        if c.get("descricaoTipoSituacaoPessoaJuridica") not in SITUACOES_AUTORIZADAS:
            continue
        cnpj8 = cnpj8_de(c.get("codigoCNPJ8"), c.get("codigoCNPJ14"))
        sr, tcb = seg_prudencial(por_cnpj8.get(cnpj8), por_cod)
        linhas.append({
            "CNPJ": fmt_cnpj14(c.get("codigoCNPJ14")),
            "CNPJ raiz": cnpj8,
            "Nome": c.get("nomeEntidadeInteresse") or "",
            "Nome fantasia": c.get("nomeFantasia") or "",
            "Classe": c.get("descricaoClasseCooperativa") or "",
            "Tipo": c.get("descricaoTipoCooperativa") or "",
            "Categoria": c.get("descricaoCategoriaCooperativa") or "",
            "Segmento do conglomerado (IF.data)": sr,
            "Tipo consolidado (Tcb)": tcb,
            "Situação": c.get("descricaoTipoSituacaoPessoaJuridica") or "",
            "UF": c.get("nomeDaUnidadeFederativa") or "",
            "Município": c.get("nomeDoMunicipio") or "",
        })
    linhas.sort(key=lambda x: x["Nome"])
    return linhas


def monta_conglomerados(ativas, por_cnpj8, por_cod, valores):
    """Visão agregada por conglomerado prudencial (grupos com 2+ instituições ativas)."""
    grupos = {}
    for a in ativas:
        row_if = por_cnpj8.get(a["cnpj8"])
        cod = (row_if or {}).get("CodConglomeradoPrudencial")
        if cod:
            grupos.setdefault(cod, []).append(a)
    linhas = []
    for cod, membros in grupos.items():
        if len(membros) < 2:
            continue
        cong = por_cod.get(cod, {})
        ativo = sum(v for m in membros
                    if isinstance((v := valores.get(m["cnpj8"], {}).get("Ativo Total")), (int, float)))
        nomes = sorted(m["nome"] for m in membros)
        lider_cnpj = ""
        for m in membros:
            lider_cnpj = (por_cnpj8.get(m["cnpj8"]) or {}).get("CnpjInstituicaoLider") or lider_cnpj
        linhas.append({
            "Conglomerado (IF.data)": (cong.get("NomeInstituicao") or "").replace(" - PRUDENCIAL", ""),
            "Código": cod,
            "Segmento": cong.get("Sr") or "",
            "Instituições ativas no grupo": len(membros),
            "Ativo somado dos membros (R$ mi)": milhoes(ativo) if ativo else "",
            "CNPJ raiz do líder": lider_cnpj,
            "Membros": "; ".join(nomes[:6]) + (f" (+{len(nomes)-6})" if len(nomes) > 6 else ""),
        })
    linhas.sort(key=lambda x: -(x["Ativo somado dos membros (R$ mi)"] or 0)
                if isinstance(x["Ativo somado dos membros (R$ mi)"], (int, float)) else 0)
    return linhas


def _dias_desde(data_str, hoje):
    """'DD/MM/AAAA' -> dias corridos até hoje (ou None)."""
    try:
        d = dt.datetime.strptime(data_str.strip(), "%d/%m/%Y").date()
        return (hoje - d).days
    except (ValueError, AttributeError):
        return None


def registra_encerrados(encerrados_novos):
    """Acumula processos que saíram da análise em historico/processos-encerrados.json."""
    path = HIST_DIR / "processos-encerrados.json"
    hist = []
    if path.exists():
        try:
            hist = json.loads(path.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, OSError):
            pass
    vistos = {h["pe"] for h in hist}
    hist += [e for e in encerrados_novos if e["pe"] not in vistos]
    path.write_text(json.dumps(hist, ensure_ascii=False), encoding="utf-8")
    return hist


def monta_fila(processos, encerrados, hoje):
    """Estatísticas da fila de autorização por segmento pretendido."""
    fila, desfecho = {}, {}
    for p in processos:
        seg = p.get("SegmentoPretendido") or "(não informado)"
        idade = _dias_desde(p.get("DataProtocolo") or "", hoje)
        fila.setdefault(seg, []).append(idade)
    for e in encerrados:
        seg = e.get("segmento") or "(não informado)"
        dias = None
        if e.get("protocolo") and e.get("saida"):
            try:
                d0 = dt.datetime.strptime(e["protocolo"], "%d/%m/%Y").date()
                d1 = dt.date.fromisoformat(e["saida"])
                dias = (d1 - d0).days
            except ValueError:
                pass
        desfecho.setdefault(seg, []).append(dias)

    # o BCB frequentemente omite a data de protocolo na base corrente — a idade
    # média só é publicada com a cobertura junto, pra ninguém ler estatística de
    # 1 processo como se fosse da fila inteira
    linhas = []
    for seg in sorted(set(fila) | set(desfecho)):
        idades = [i for i in fila.get(seg, []) if i is not None]
        tempos = [t for t in desfecho.get(seg, []) if t is not None]
        linhas.append({
            "Segmento pretendido": seg,
            "Em análise (qtd)": len(fila.get(seg, [])),
            "Com data de protocolo": len(idades),
            "Idade média (dias, só c/ data)": round(sum(idades) / len(idades)) if idades else "",
            "Desfechos monitorados (qtd)": len(desfecho.get(seg, [])),
            "Tempo médio até desfecho (dias)": round(sum(tempos) / len(tempos)) if tempos else "",
        })
    linhas.sort(key=lambda x: -x["Em análise (qtd)"])
    tot_idades = [i for v in fila.values() for i in v if i is not None]
    linhas.insert(0, {
        "Segmento pretendido": "TOTAL",
        "Em análise (qtd)": sum(len(v) for v in fila.values()),
        "Com data de protocolo": len(tot_idades),
        "Idade média (dias, só c/ data)": round(sum(tot_idades) / len(tot_idades)) if tot_idades else "",
        "Desfechos monitorados (qtd)": len(encerrados),
        "Tempo médio até desfecho (dias)": "",
    })
    return linhas


def monta_visao_geral(autorizadas, proc, pix_linhas, of_linhas, regimes,
                      migracoes, db_ifdata, hoje, por_cnpj8):
    """Aba-capa: números-síntese e rankings prontos."""
    v = []

    def bloco(nome, itens):
        v.extend({"Bloco": nome, "Indicador": i, "Valor": val} for i, val in itens)

    ult_tri = migracoes[0]["Trimestre"] if migracoes else ""
    bloco("Números-chave", [
        ("Instituições autorizadas", len(autorizadas)),
        ("Pedidos de autorização em análise", len(proc)),
        ("Participantes do Pix", len(pix_linhas)),
        ("Organizações no Open Finance", len(of_linhas)),
        ("Instituições em regime especial", len(regimes)),
        (f"Migrações de segmento no último tri ({ult_tri})",
         sum(1 for m in migracoes if m["Trimestre"] == ult_tri)),
    ])

    seg_count = {}
    for a in autorizadas:
        seg_count[a["Segmento do conglomerado (IF.data)"] or "(sem)"] = \
            seg_count.get(a["Segmento do conglomerado (IF.data)"] or "(sem)", 0) + 1
    bloco("Autorizadas por segmento (IF.data)",
          sorted(seg_count.items(), key=lambda x: x[0]))

    tipo_count = {}
    for a in autorizadas:
        t = a["Tipo de entidade (BCB)"] or "(sem tipo)"
        tipo_count[t] = tipo_count.get(t, 0) + 1
    bloco("Autorizadas por tipo (top 10)",
          sorted(tipo_count.items(), key=lambda x: -x[1])[:10])

    com_ativo = [a for a in autorizadas if isinstance(a["Ativo total (R$ mi)"], (int, float))]
    bloco("Top 15 por ativo total (R$ mi)",
          [(a["Nome"], a["Ativo total (R$ mi)"])
           for a in sorted(com_ativo, key=lambda x: -x["Ativo total (R$ mi)"])[:15]])

    com_chaves = [a for a in autorizadas if isinstance(a["Chaves Pix (qtd)"], (int, float))]
    bloco("Top 15 em chaves Pix",
          [(a["Nome"], int(a["Chaves Pix (qtd)"]))
           for a in sorted(com_chaves, key=lambda x: -x["Chaves Pix (qtd)"])[:15]])

    # Ranking de crescimento: variação de +7.000% é reorganização societária, não
    # crescimento — deixá-la no topo tornava o ranking inútil para priorizar conta.
    # Os outliers saem do ranking, mas o total omitido é declarado.
    teto = cfg_num("crescimento_maximo_plausivel_pct", 10, 100000)
    cresc = [a for a in autorizadas
             if isinstance(a["Ativo YoY (%)"], (int, float))
             and isinstance(a["Ativo total (R$ mi)"], (int, float))
             and a["Ativo total (R$ mi)"] >= 100]  # corte: ativo >= R$ 100 mi
    plausiveis = [a for a in cresc if a["Ativo YoY (%)"] <= teto]
    outliers = [a for a in cresc if a["Ativo YoY (%)"] > teto]
    bloco(f"Top 15 crescimento do ativo YoY % (ativo ≥ R$ 100 mi, até {teto:.0f}%)",
          [(a["Nome"], a["Ativo YoY (%)"])
           for a in sorted(plausiveis, key=lambda x: -x["Ativo YoY (%)"])[:15]])
    if outliers:
        bloco("Fora do ranking de crescimento %", [
            (f"instituições com variação acima de {teto:.0f}% (provável reorganização "
             f"societária, não crescimento orgânico) — ver aba Autorizadas", len(outliers))])

    # crescimento em REAIS: imune a base pequena, é o que dimensiona a oportunidade.
    # Mesmo piso e mesmo teto do ranking percentual, senão a reorganização societária
    # excluída de um card reaparece no card ao lado, sem ressalva.
    ganho, ganho_fora = [], 0
    for a in autorizadas:
        ativo, base = a["Ativo total (R$ mi)"], a["Ativo há 1 ano (R$ mi)"]
        yoy = a["Ativo YoY (%)"]
        if not (isinstance(ativo, (int, float)) and isinstance(base, (int, float)) and base > 0):
            continue
        if ativo < 100:
            continue
        if isinstance(yoy, (int, float)) and yoy > teto:
            ganho_fora += 1
            continue
        ganho.append((a["Nome"], round(ativo - base)))
    bloco("Top 15 crescimento do ativo em R$ mi (variação absoluta no ano)",
          sorted(ganho, key=lambda x: -x[1])[:15])
    if ganho_fora:
        bloco("Fora do ranking de crescimento em R$", [
            (f"instituições com variação acima de {teto:.0f}% também excluídas deste "
             f"ranking (provável reorganização societária)", ganho_fora)])

    inicio_ano = {}
    for a in autorizadas:
        row = por_cnpj8.get(a["CNPJ raiz"])
        di = (row or {}).get("DataInicioAtividade")
        if di and str(di)[:4].isdigit():
            ano = int(str(di)[:4])
            if ano >= hoje.year - 7:
                inicio_ano[ano] = inicio_ano.get(ano, 0) + 1
    bloco("Início de atividade por ano (últimos 8 anos, IF.data)",
          sorted(inicio_ano.items()))
    return v


# ---------------------------------------------------------------- histórico / novidades

def estado_atual(hoje, ativas, mapa_oficial, por_cnpj8, por_cod, processos,
                 pix_rows, of_rows, db_seg_oficial, fontes_ok=None, db_ifdata="",
                 db_processos=""):
    return {
        "data": hoje.isoformat(),
        "db_seg_oficial": db_seg_oficial,
        # a saúde das fontes e as datas-base ficam gravadas com o retrato: sem isso, uma
        # execução com fonte fora do ar viraria "verdade" e a execução seguinte publicaria
        # centenas de novidades falsas (entradas/saídas em massa) sem nenhum aviso
        "fontes_ok": fontes_ok or {},
        "db_ifdata": db_ifdata,
        "db_processos": db_processos,
        "autorizadas": {
            (a["cnpj8"] or f"id:{a['raw'].get('codigoIdentificadorBacen', a['nome'])}"): {
                "nome": a["nome"],
                "id_bcb": a["raw"].get("codigoIdentificadorBacen") or "",
                "inicio": (por_cnpj8.get(a["cnpj8"]) or {}).get("DataInicioAtividade"),
                "tipo": a["raw"].get("descricaoTipoEntidadeSupervisionada") or "",
                "situacao": a["raw"].get("descricaoTipoSituacaoPessoaJuridica") or "",
                "uf": a["raw"].get("nomeDaUnidadeFederativa") or "",
                "seg_oficial": mapa_oficial.get(a["cnpj8"], ""),
                "seg_ifdata": seg_prudencial(por_cnpj8.get(a["cnpj8"]), por_cod)[0],
            } for a in ativas},
        "processos": {str(p.get("NumeroPE")): {
            "nome": _nome_interessado(p),
            "pf": _eh_pessoa_fisica(p),
            "cnpj8": cnpj8_de(p.get("CNPJInteressado")),
            "segmento": p.get("SegmentoPretendido") or "",
            "protocolo": p.get("DataProtocolo") or "",
        } for p in processos},
        "pix": sorted({c for r in pix_rows
                       if (c := cnpj8_de(r.get("participante"), r.get("cnpj")))}),
        "openfinance": sorted({c for r in of_rows
                               if (c := cnpj8_de(r.get("RegistrationId"),
                                                 r.get("RegistrationNumber")))}),
        # quem SAI do Pix ou do Open Finance quase sempre saiu também do cadastro; sem os
        # nomes guardados, o resumo publicava só o número do CNPJ (24 de 29 em 30/11)
        "nomes_participantes": {
            **{c: r.get("OrganisationName") or "" for r in of_rows
               if (c := cnpj8_de(r.get("RegistrationId"), r.get("RegistrationNumber")))},
            **{c: r.get("nomeParticipante") or "" for r in pix_rows
               if (c := cnpj8_de(r.get("participante"), r.get("cnpj")))},
        },
    }


def carrega_estado_anterior(hoje):
    HIST_DIR.mkdir(exist_ok=True)
    anteriores = sorted(p for p in HIST_DIR.glob("estado-*.json")
                        if p.stem != f"estado-{hoje.isoformat()}")
    if not anteriores:
        return None
    try:
        return json.loads(anteriores[-1].read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        return None


def monta_novidades(estado, anterior, entidades, fontes_ok, hoje):
    """Devolve (linhas da aba, processos encerrados desde a execução anterior)."""
    if anterior is None:
        return [{"Categoria": "Primeira execução",
                 "Item": "Sem base de comparação", "CNPJ raiz": "",
                 "Detalhe": "A partir da próxima execução, esta aba mostra o que mudou: "
                            "novas autorizadas, cancelamentos, mudanças de segmento, novos "
                            "pedidos em análise, entradas/saídas do Pix e do Open Finance."}], []
    linhas, encerrados_novos = [], []
    ref = f"comparado com {anterior.get('data', '?')}"

    # Uma seção só é comparada quando a fonte estava sadia nas DUAS execuções. Se a fonte
    # estava fora do ar quando o estado anterior foi gravado, comparar contra ele produziria
    # uma enxurrada de novidades falsas — e sem aviso, porque hoje a fonte está bem.
    fontes_ant = anterior.get("fontes_ok")
    def comparavel(fonte):
        if not fontes_ok.get(fonte):
            return False
        if fontes_ant is None:      # estado gravado por versão antiga do radar
            return True
        return bool(fontes_ant.get(fonte, True))

    for fonte, rotulo in (("pix", "participantes do Pix"), ("openfinance", "Open Finance"),
                          ("ativas", "cadastro de autorizadas"),
                          ("processos", "processos de autorização"),
                          ("seg_oficial", "segmentação oficial"), ("ifdata", "IF.data")):
        if fontes_ok.get(fonte) and not comparavel(fonte):
            linhas.append({
                "Categoria": "Comparação suspensa",
                "Item": f"{rotulo}: a execução de {anterior.get('data', '?')} teve problema nesta fonte",
                "Detalhe": "Para não publicar novidade falsa, esta seção não foi comparada. "
                           "Volta ao normal na próxima execução."})

    # data-base comparada como DATA: uma falha de leitura (o texto vira "ver página do
    # BCB") não pode virar a manchete "lista oficial atualizada" no resumo do Teams
    d0, d1 = _data_de(anterior.get("db_seg_oficial")), _data_de(estado["db_seg_oficial"])
    if d0 and d1 and d1 > d0:
        linhas.append({"Categoria": "Lista oficial de segmentação ATUALIZADA",
                       "Item": f"data-base mudou: {anterior.get('db_seg_oficial')} → "
                               f"{estado['db_seg_oficial']}",
                       "Detalhe": "O BCB republicou a lista S1-S5 — confira mudanças de segmento abaixo."})
    for m in AVISOS:
        linhas.append({"Categoria": "Fonte com problema", "Item": m, "Detalhe": ""})

    def ev(categoria, item, detalhe="", cnpj=""):
        linhas.append({"Categoria": categoria, "Item": item,
                       "CNPJ raiz": cnpj if cnpj and not str(cnpj).startswith("id:") else "",
                       "Detalhe": detalhe})

    atu = estado["autorizadas"]
    ant = dict(anterior.get("autorizadas", {}))

    # Reconciliação de identidade. Instituição recém-autorizada entra no cadastro sem CNPJ e
    # fica gravada como "id:<código BCB>"; quando o BCB preenche o CNPJ, a chave muda e o
    # diff publicava "Nova autorizada" E "Deixou de ser autorizada" para a MESMA instituição
    # (Onstar, Lifetime e Trindade nas 13 execuções reais).
    def _id_bcb(chave, reg):
        return (reg or {}).get("id_bcb") or (chave[3:] if chave.startswith("id:") else "")
    atu_por_id = {}
    for k, v in atu.items():
        i = _id_bcb(k, v)
        if i:
            atu_por_id[i] = k
    for k in [k for k in ant if k not in atu]:
        destino = atu_por_id.get(_id_bcb(k, ant[k]))
        if destino and destino not in ant:
            ant[destino] = ant.pop(k)

    nomes_extra = {**(anterior.get("nomes_participantes") or {}),
                   **(estado.get("nomes_participantes") or {})}

    def nome_de(c):
        reg = atu.get(c) or ant.get(c)
        return (reg or {}).get("nome") or nomes_extra.get(c) or f"CNPJ raiz {c}"

    pix_atu, pix_ant = set(estado["pix"]), set(anterior.get("pix", []))
    of_atu = set(estado["openfinance"])
    of_ant = set(anterior.get("openfinance", of_atu))
    saiu_pix = (pix_ant - pix_atu) if comparavel("pix") else set()
    saiu_of = (of_ant - of_atu) if comparavel("openfinance") else set()
    compara_aut = comparavel("ativas") and comparavel("entidades")
    sairam_aut = (set(ant) - set(atu)) if compara_aut else set()

    # Desfecho dos pedidos que saíram da fila, ligado ao cadastro. A consulta de situação
    # por PE devolvia "Encerrado" para TUDO (49 de 49), inclusive aprovações: o leitor
    # entendia "pedido negado" justamente no melhor momento de abordar a conta.
    proc_atu, proc_ant = estado["processos"], anterior.get("processos", {})
    desfechos, pedido_aprovado = {}, {}
    if comparavel("processos"):
        por_nome = {}
        for k, v in atu.items():
            por_nome.setdefault(_normaliza_nome(v.get("nome", "")), []).append(k)
        for pe in sorted(set(proc_ant) - set(proc_atu)):
            p = proc_ant[pe]
            alvo = p.get("cnpj8") if p.get("cnpj8") in atu else None
            if not alvo and not p.get("pf"):
                cand = por_nome.get(_normaliza_nome(p.get("nome", "")), [])
                alvo = cand[0] if len(cand) == 1 else None
            if not compara_aut:
                desfechos[pe] = ("nao_verificado", None)
            elif alvo and alvo not in ant:
                desfechos[pe] = ("aprovado", alvo)
                pedido_aprovado[alvo] = pe
            elif alvo:
                desfechos[pe] = ("ja_autorizada", alvo)
            else:
                desfechos[pe] = ("sem_autorizacao", None)

    if compara_aut:
        situacao_hoje = {cnpj8_de(e.get("codigoCNPJ8"), e.get("codigoCNPJ14")):
                         e.get("descricaoTipoSituacaoPessoaJuridica") or "?" for e in entidades}
        for c in sorted(set(atu) - set(ant)):
            v = atu[c]
            pe = pedido_aprovado.get(c)
            inicio = v.get("inicio")
            # Entidade que já atuava havia mais de 12 meses (IF.data) e "entrou" no cadastro
            # de autorizadas é correção do cadastro, não licença nova — caso das confederações
            # Sicoob e Sicredi em 30/11/2026. IP fica de fora da regra: IP abaixo do teto já
            # reporta ao IF.data antes de ser autorizada, e a autorização dela É novidade.
            ja_atuava = False
            if (not pe and isinstance(inicio, int) and inicio > 190000
                    and "Pagamento" not in v.get("tipo", "")):
                meses = (hoje.year * 12 + hoje.month) - ((inicio // 100) * 12 + inicio % 100)
                ja_atuava = meses > 12
            if ja_atuava:
                ev("Entrou no cadastro de autorizadas (já atuava)", v["nome"],
                   f"{v.get('tipo', '')} — atividade desde {inicio % 100:02d}/{inicio // 100} "
                   f"segundo o IF.data; não é licença nova", c)
            else:
                ev("Nova autorizada", v["nome"],
                   v.get("tipo", "") + (f" — pedido PE {pe} aprovado (estava na fila de "
                                        f"autorização)" if pe else ""), c)
        for c in sorted(sairam_aut):
            v = ant[c]
            sit = situacao_hoje.get(c, "não consta mais no cadastro")
            ecos = (["também saiu do Pix"] if c in saiu_pix else []) + \
                   (["também saiu do Open Finance"] if c in saiu_of else [])
            det = f"situação atual: {sit}" + (f"; {'; '.join(ecos)}" if ecos else "")
            if sit == "Falta de integridade referencial na fonte":
                ev("A confirmar: cadastro do BCB inconsistente", v["nome"],
                   det + " — costuma ser falha temporária da fonte, não saída do mercado", c)
            else:
                ev("Deixou de ser autorizada", v["nome"], det, c)

        # mudanças na MESMA instituição: os eventos mais acionáveis para prospecção,
        # porque indicam movimento estratégico (upgrade de licença, início de operação)
        for c in sorted(set(atu) & set(ant)):
            de_tipo, para_tipo = ant[c].get("tipo", ""), atu[c].get("tipo", "")
            mudou_licenca = bool(de_tipo and para_tipo and de_tipo != para_tipo)
            if mudou_licenca:
                fit = fit_matera(para_tipo)
                ev("Mudou de tipo de licença", atu[c]["nome"],
                   f"{de_tipo} → {para_tipo}" + (f" | fit Matera agora: {fit}" if fit else ""), c)
            de_sit, para_sit = ant[c].get("situacao", ""), atu[c].get("situacao", "")
            if de_sit and para_sit and de_sit != para_sit:
                if para_sit == "Autorizada em Atividade":
                    ev("Começou a operar", atu[c]["nome"],
                       f"saiu de '{de_sit}' — autorizada e agora em atividade"
                       + (f" | {atu[c].get('tipo', '')}" if atu[c].get("tipo") else ""), c)
                else:
                    ev("Mudou de situação", atu[c]["nome"], f"{de_sit} → {para_sit}", c)
            # A razão social carrega o tipo de licença, então um upgrade de licença muda o
            # nome também (um fato, uma linha). E a padronização de grafia do BCB não é
            # troca de razão social (ver _chave_razao).
            de_nome, para_nome = ant[c].get("nome", ""), atu[c].get("nome", "")
            if (de_nome and para_nome and not mudou_licenca
                    and _chave_razao(de_nome) != _chave_razao(para_nome)):
                ev("Mudou de razão social", para_nome, f"antes: {de_nome}", c)

    if comparavel("seg_oficial"):
        for c in sorted(set(atu) & set(ant)):
            de, para = ant[c].get("seg_oficial", ""), atu[c]["seg_oficial"]
            if de and para and de != para:
                ev("Mudança de segmento (lista oficial)", atu[c]["nome"], f"{de} → {para}", c)
    if comparavel("ifdata"):
        # migração de segmento só existe quando o TRIMESTRE virou. Dentro do mesmo
        # trimestre, o que muda é o BCB revisando o próprio cadastro.
        mesmo_tri = (anterior.get("db_ifdata") or "") == (estado.get("db_ifdata") or "")
        categoria = ("Correção cadastral do BCB (mesmo trimestre)" if mesmo_tri
                     else "Mudança de segmento (IF.data)")
        for c in sorted(set(atu) & set(ant)):
            de, para = ant[c].get("seg_ifdata", ""), atu[c]["seg_ifdata"]
            if de and para and de != para:
                detalhe = f"{de} → {para}"
                if mesmo_tri and estado.get("db_ifdata"):
                    detalhe += (f" — o BCB revisou o dado do trimestre "
                                f"{estado['db_ifdata'][:4]}-{estado['db_ifdata'][4:]}, "
                                f"não é migração de porte")
                ev(categoria, atu[c]["nome"], detalhe, c)

    if comparavel("processos"):
        for pe in sorted(set(proc_atu) - set(proc_ant)):
            p = proc_atu[pe]
            ev("Novo pedido em análise", _nome_pedido(p),
               f"{p.get('segmento', '')} (PE {pe})", p.get("cnpj8", ""))
        rotulos_desfecho = {
            "aprovado": "Aprovado: virou instituição autorizada",
            "ja_autorizada": "Instituição já autorizada; desfecho do pedido não informado",
            "sem_autorizacao": "Saiu sem autorização correspondente no cadastro",
            "nao_verificado": "Não verificado (cadastro indisponível nesta execução)",
        }
        for pe, (tipo, alvo) in sorted(desfechos.items()):
            p = proc_ant[pe]
            if tipo == "ja_autorizada":
                ev("Pedido de instituição já autorizada saiu da análise", _nome_pedido(p),
                   f"{p.get('segmento', '')} (PE {pe}) — consta como "
                   f"{atu[alvo].get('tipo', '')} autorizada; o BCB não informa o desfecho", alvo)
            elif tipo == "sem_autorizacao":
                ev("Pedido saiu da análise sem autorização correspondente", _nome_pedido(p),
                   f"{p.get('segmento', '')} (PE {pe}) — nenhuma autorizada nova com este CNPJ "
                   f"ou nome; o BCB não informa o motivo", p.get("cnpj8", ""))
            elif tipo == "nao_verificado":
                ev("Pedido saiu da análise (desfecho não verificado)", _nome_pedido(p),
                   f"{p.get('segmento', '')} (PE {pe})", p.get("cnpj8", ""))
            # "aprovado" já saiu junto com a "Nova autorizada": um fato, uma linha
            encerrados_novos.append({"pe": pe, "nome": _nome_pedido(p),
                                     "segmento": p.get("segmento", ""),
                                     "protocolo": p.get("protocolo", ""),
                                     "saida": hoje.isoformat(), "desfecho": tipo,
                                     "situacao": rotulos_desfecho[tipo]})

    if comparavel("pix"):
        for c in sorted(pix_atu - pix_ant):
            ev("Novo participante do Pix", nome_de(c), "", c)
        for c in sorted(saiu_pix - sairam_aut):      # o eco do cancelamento já foi anotado
            ev("Saiu do Pix", nome_de(c), "", c)
    if comparavel("openfinance"):
        for c in sorted(of_atu - of_ant):
            ev("Entrou no Open Finance", nome_de(c), "", c)
        for c in sorted(saiu_of - sairam_aut):
            ev("Saiu do Open Finance", nome_de(c), "", c)

    for l in linhas:
        l.setdefault("CNPJ raiz", "")
    if not linhas:
        linhas.append({"Categoria": "Sem novidades", "Item": ref, "CNPJ raiz": "", "Detalhe": ""})
    else:
        linhas.insert(0, {"Categoria": "Referência", "Item": ref, "CNPJ raiz": "",
                          "Detalhe": f"{len(linhas)} mudanças detectadas"})
    return linhas, encerrados_novos


def escreve_resumo_txt(caminho, novidades, hoje):
    """Resumo em texto corrido, pronto pra colar no Teams / newsletter de MI."""
    grupos = {}
    ref = ""
    for n in novidades:
        cat = n["Categoria"]
        if cat == "Referência":
            ref = n["Item"]
            continue
        grupos.setdefault(cat, []).append(n)
    partes = [f"RADAR BACEN — {hoje.strftime('%d/%m/%Y')}" + (f" ({ref})" if ref else ""), ""]
    if not grupos or set(grupos) <= {"Primeira execução", "Sem novidades"}:
        partes.append("Sem novidades desde a última execução."
                      if "Sem novidades" in grupos else
                      "Primeira execução — o radar passa a comparar a partir da próxima.")
    for cat, itens in grupos.items():
        if cat in ("Primeira execução", "Sem novidades"):
            continue
        partes.append(f"{cat.upper()} ({len(itens)}):")
        for n in itens:
            det = f" — {n['Detalhe']}" if n.get("Detalhe") else ""
            partes.append(f"  • {n['Item']}{det}")
        partes.append("")
    partes.append("Fonte: dados abertos do Banco Central do Brasil. "
                  "Detalhes na planilha mapeamento-bacen.")
    caminho.write_text("\n".join(partes), encoding="utf-8")


# ---------------------------------------------------------------- dashboard HTML

def escreve_dashboard(caminho, autorizadas, proc, pix_linhas, of_linhas, regimes,
                      migracoes, novidades, fila, meta):
    """Dashboard estático auto-contido (sem internet, sem servidor) — abre no navegador."""
    esc = html_mod.escape

    def barras(pares, unidade="", cor="#2E75B6"):
        pares = [(n, v) for n, v in pares if isinstance(v, (int, float))]
        if not pares:
            return "<p class='vazio'>sem dados nesta execução</p>"
        mx = max(v for _, v in pares) or 1
        out = []
        for nome, valor in pares:
            w = max(1, round(valor / mx * 100))
            num = f"{valor:,.0f}".replace(",", ".") + unidade
            out.append(
                f"<div class='linha'><div class='rotulo' title='{esc(str(nome))}'>{esc(str(nome))}</div>"
                f"<div class='trilha'><div class='barra' style='width:{w}%;background:{cor}'></div></div>"
                f"<div class='num'>{num}</div></div>")
        return "".join(out)

    seg_count = {}
    for a in autorizadas:
        s = a["Segmento do conglomerado (IF.data)"] or "sem"
        seg_count[s] = seg_count.get(s, 0) + 1
    tipo_count = {}
    for a in autorizadas:
        t = a["Tipo de entidade (BCB)"] or "(sem tipo)"
        tipo_count[t] = tipo_count.get(t, 0) + 1
    com_ativo = sorted((a for a in autorizadas
                        if isinstance(a["Ativo total (R$ mi)"], (int, float))),
                       key=lambda x: -x["Ativo total (R$ mi)"])[:15]
    com_chaves = sorted((a for a in autorizadas
                         if isinstance(a["Chaves Pix (qtd)"], (int, float))),
                        key=lambda x: -x["Chaves Pix (qtd)"])[:15]
    teto_cresc = cfg_num("crescimento_maximo_plausivel_pct", 10, 100000)
    elegiveis = [a for a in autorizadas
                 if isinstance(a["Ativo YoY (%)"], (int, float))
                 and isinstance(a["Ativo total (R$ mi)"], (int, float))
                 and a["Ativo total (R$ mi)"] >= 100]
    n_outliers = sum(1 for a in elegiveis if a["Ativo YoY (%)"] > teto_cresc)
    cresc = sorted((a for a in elegiveis if a["Ativo YoY (%)"] <= teto_cresc),
                   key=lambda x: -x["Ativo YoY (%)"])[:15]
    ganho_abs = []
    for a in autorizadas:
        ativo, base, yoy = (a["Ativo total (R$ mi)"], a.get("Ativo há 1 ano (R$ mi)"),
                            a["Ativo YoY (%)"])
        if not (isinstance(ativo, (int, float)) and isinstance(base, (int, float)) and base > 0):
            continue
        if ativo < 100 or (isinstance(yoy, (int, float)) and yoy > teto_cresc):
            continue
        ganho_abs.append((a["Nome"], round(ativo - base)))
    ganho_abs = sorted(ganho_abs, key=lambda x: -x[1])[:15]

    ult_tri = migracoes[0]["Trimestre"] if migracoes else ""
    mig_tri = [m for m in migracoes if m["Trimestre"] == ult_tri][:15]
    novidades_reais = [n for n in novidades
                       if n["Categoria"] not in ("Referência", "Primeira execução", "Sem novidades")]

    kpis = [("Autorizadas", len(autorizadas)), ("Em autorização", len(proc)),
            ("Participantes Pix", len(pix_linhas)), ("Open Finance", len(of_linhas)),
            ("Regimes especiais", len(regimes)),
            ("Novidades", len(novidades_reais))]
    kpi_html = "".join(f"<div class='kpi'><div class='kpi-num'>{v}</div>"
                       f"<div class='kpi-rotulo'>{esc(n)}</div></div>" for n, v in kpis)

    mig_html = "".join(f"<tr><td>{esc(m['Nome'])}</td><td class='c'>{m['De']}</td>"
                       f"<td class='c'>→</td><td class='c'>{m['Para']}</td></tr>"
                       for m in mig_tri) or "<tr><td>sem migrações no último trimestre</td></tr>"
    nov_html = "".join(f"<tr><td>{esc(n['Categoria'])}</td><td>{esc(n['Item'])}</td>"
                       f"<td>{esc(n.get('Detalhe') or '')}</td></tr>"
                       for n in novidades_reais[:30]) or \
               "<tr><td colspan='3'>sem novidades desde a última execução</td></tr>"
    fila_html = "".join(
        f"<tr><td>{esc(str(f['Segmento pretendido']))}</td><td class='c'>{f['Em análise (qtd)']}</td>"
        f"<td class='c'>{f['Idade média (dias, só c/ data)']}"
        f"{' <small>(' + str(f['Com data de protocolo']) + ' c/ data)</small>' if f['Com data de protocolo'] else ''}</td>"
        f"<td class='c'>{f['Desfechos monitorados (qtd)']}</td>"
        f"<td class='c'>{f['Tempo médio até desfecho (dias)']}</td></tr>" for f in fila)

    css = """
    :root{color-scheme:light dark}
    body{font-family:'Segoe UI',system-ui,sans-serif;margin:0;background:#f4f6f9;color:#1a2733}
    @media (prefers-color-scheme:dark){body{background:#12181f;color:#dde5ec}
      .card{background:#1b232c!important;box-shadow:none!important}
      .kpi{background:#1b232c!important}.trilha{background:#2a3540!important}
      td,th{border-color:#2a3540!important}}
    header{background:#1F4E79;color:#fff;padding:18px 28px}
    header h1{margin:0;font-size:20px}header p{margin:4px 0 0;opacity:.85;font-size:12px}
    main{max-width:1180px;margin:20px auto;padding:0 16px;display:grid;
         grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:16px}
    .card{background:#fff;border-radius:10px;padding:16px 18px;box-shadow:0 1px 4px rgba(0,0,0,.08)}
    .card.full{grid-column:1/-1}
    h2{font-size:14px;margin:0 0 12px;color:#2E75B6;text-transform:uppercase;letter-spacing:.4px}
    .kpis{display:flex;flex-wrap:wrap;gap:12px;grid-column:1/-1}
    .kpi{flex:1;min-width:130px;background:#fff;border-radius:10px;padding:14px;text-align:center;
         box-shadow:0 1px 4px rgba(0,0,0,.08)}
    .kpi-num{font-size:26px;font-weight:700;color:#1F4E79}
    @media (prefers-color-scheme:dark){.kpi-num{color:#7fb3e3}}
    .kpi-rotulo{font-size:11px;opacity:.75;margin-top:2px}
    .linha{display:flex;align-items:center;gap:8px;margin:5px 0;font-size:12px}
    .rotulo{width:44%;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
    .trilha{flex:1;background:#e6ecf2;border-radius:4px;height:14px}
    .barra{height:14px;border-radius:4px}
    .num{width:84px;text-align:right;font-variant-numeric:tabular-nums}
    table{width:100%;border-collapse:collapse;font-size:12px}
    td,th{padding:5px 8px;border-bottom:1px solid #e6ecf2;text-align:left}
    th{color:#2E75B6;font-size:11px;text-transform:uppercase}
    td.c{text-align:center}.vazio{font-size:12px;opacity:.6}
    footer{max-width:1180px;margin:8px auto 28px;padding:0 16px;font-size:11px;opacity:.65}
    """
    seg_ordem = [("S1", seg_count.get("S1", 0)), ("S2", seg_count.get("S2", 0)),
                 ("S3", seg_count.get("S3", 0)), ("S4", seg_count.get("S4", 0)),
                 ("S5", seg_count.get("S5", 0)), ("sem", seg_count.get("sem", 0))]
    html = f"""<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Radar BACEN — {meta['gerado_em']}</title><style>{css}</style></head><body>
<header><h1>Radar BACEN — mapeamento de mercado</h1>
<p>Gerado em {meta['gerado_em']} · cadastro {meta['db_entidades']} · IF.data {meta['db_ifdata']} ·
lista oficial {esc(meta['db_seg_oficial'])} · participantes Pix {meta['db_pix']} ·
chaves Pix {meta['db_chaves']} · fonte: dados abertos BCB</p></header>
<main>
<div class="kpis">{kpi_html}</div>
<div class="card"><h2>Autorizadas por segmento (IF.data)</h2>{barras(seg_ordem)}</div>
<div class="card"><h2>Autorizadas por tipo (top 10)</h2>
{barras(sorted(tipo_count.items(), key=lambda x: -x[1])[:10], cor="#5B9BD5")}</div>
<div class="card"><h2>Top 15 — ativo total (R$ mi)</h2>
{barras([(a['Nome'], a['Ativo total (R$ mi)']) for a in com_ativo], cor="#1F4E79")}</div>
<div class="card"><h2>Top 15 — chaves Pix (snapshot {esc(str(meta['db_chaves']))})</h2>
{barras([(a['Nome'], a['Chaves Pix (qtd)']) for a in com_chaves], cor="#2aa876")}</div>
<div class="card"><h2>Top 15 — crescimento do ativo YoY % (ativo ≥ R$ 100 mi)</h2>
{barras([(a['Nome'], a['Ativo YoY (%)']) for a in cresc], unidade="%", cor="#c47f2a")}
{f"<p class='vazio'>+{n_outliers} instituições com variação acima de {teto_cresc:.0f}% ficaram fora: provável reorganização societária, não crescimento orgânico.</p>" if n_outliers else ""}</div>
<div class="card"><h2>Top 15 — crescimento do ativo em R$ mi (no ano)</h2>
{barras(ganho_abs, cor="#7b5ea7")}</div>
<div class="card"><h2>Migrações de segmento — {esc(ult_tri) or 'último tri'}</h2>
<table>{mig_html}</table></div>
<div class="card full"><h2>Fila de autorização por segmento pretendido</h2>
<table><tr><th>Segmento</th><th>Em análise</th><th>Idade média (dias)</th>
<th>Desfechos monitorados</th><th>Tempo médio (dias)</th></tr>{fila_html}</table></div>
<div class="card full"><h2>Novidades desde a última execução</h2>
<table><tr><th>Categoria</th><th>Instituição</th><th>Detalhe</th></tr>{nov_html}</table></div>
</main>
<footer>Uso interno Matera · dados declaratórios ao BCB (licença ODbL) · planilha completa:
mapeamento-bacen-*.xlsx nesta mesma pasta</footer></body></html>"""
    caminho.write_text(html, encoding="utf-8")


# ---------------------------------------------------------------- dicionário

TCB_LEGENDA = [
    ("B1", "Banco comercial / múltiplo com carteira comercial / caixa econômica"),
    ("B2", "Banco múltiplo sem carteira comercial / banco de investimento / banco de câmbio"),
    ("B3S", "Cooperativa de crédito singular"),
    ("B3C", "Central / confederação de cooperativas de crédito"),
    ("B4", "Banco de desenvolvimento"),
    ("N1", "Não bancária de crédito (SCFI, SCD, SEP, leasing, etc.)"),
    ("N2", "Não bancária de mercado de capitais (corretora, distribuidora)"),
    ("N3", "Administradora de consórcio (classificação IF.data)"),
    ("N4", "Instituição de pagamento"),
]

DICIONARIO = (
    [("Segmento S1-S5", "S1", "Porte ≥ 10% do PIB ou atividade internacional relevante (Res. CMN 4.553/2017)"),
     ("Segmento S1-S5", "S2", "Porte entre 1% e 10% do PIB"),
     ("Segmento S1-S5", "S3", "Porte entre 0,1% e 1% do PIB"),
     ("Segmento S1-S5", "S4", "Porte inferior a 0,1% do PIB"),
     ("Segmento S1-S5", "S5", "Porte inferior a 0,1% do PIB com perfil de risco simplificado"),
     ("Segmento — 2 colunas", "Segmento individual (lista oficial)",
      "Enquadramento publicado na página 'Regulação prudencial — segmentação' do site BCB; "
      "unidade prudencial individual, cruzado por nome (vazio = ver aba Não cruzados)"),
     ("Segmento — 2 colunas", "Segmento do conglomerado (IF.data)",
      "Segmento reportado no IF.data trimestral; instituição de conglomerado prudencial carrega "
      "o segmento DO CONGLOMERADO (ex.: controlada de banco S1 aparece S1)"),
     ("Segmento — 2 colunas", "(vazio)", "Fora do escopo da fonte ou sem enquadramento")]
    + [("Tipo consolidado", cod, desc) for cod, desc in TCB_LEGENDA]
    + [("Situação", "Autorizada em Atividade", "Autorizada pelo BCB e em operação"),
       ("Situação", "Autorizada sem Atividade", "Autorizada pelo BCB, ainda não iniciou operação"),
       ("Fit Matera", "coluna 'Fit Matera (heurística)'",
        "Sugestão de produtos Matera com melhor encaixe pelo tipo de entidade — heurística de "
        "marketing configurável no topo do script (lista FIT_MATERA), NÃO é dado do BCB"),
       ("Pix — modalidade", "Provedor de conta transacional", "Oferece Pix a usuários finais (código PDCT)"),
       ("Pix — modalidade", "Liquidante especial", "Só presta liquidação a outros participantes (LESP)"),
       ("Pix — modalidade", "Ente governamental", "Tesouro Nacional e afins (GOVE)"),
       ("Pix — tipo no SPI", "Direto / Indireto",
        "Direto: liquida na própria conta PI no BCB; Indireto: liquida via participante direto"),
       ("Chaves Pix (qtd)", "número", "Total de chaves registradas no DICT pelo participante "
        "(estatística aberta do BCB, snapshot com defasagem de dias)"),
       ("Open Finance", "Sim", "Consta no diretório oficial de participantes do Open Finance Brasil"),
       ("Porte financeiro", "Ativo total / Carteira / PL / Lucro (R$ mi)",
        "IF.data relatório Resumo, nível instituição individual; vazio = não reporta individualmente"),
       ("Migrações de segmento", "aba própria",
        "Mudanças de segmento (IF.data, com herança de conglomerado) trimestre a trimestre desde 2018"),
       ("Ativo/Carteira YoY (%)", "número",
        "Variação vs mesmo trimestre do ano anterior (IF.data); vazio = sem base comparável ou base < R$ 1 mi"),
       ("Conglomerados", "aba própria",
        "Grupos prudenciais com 2+ instituições ativas; ativo somado = soma dos ativos individuais dos membros"),
       ("Fila de autorização", "aba própria",
        "Idade da fila = dias desde o protocolo; tempo até desfecho acumula conforme o radar roda (historico/processos-encerrados.json)"),
       ("Classe da cooperativa", "Singular / Central / Confederação",
        "Do cadastro de cooperativas do BcBase. Centrais e confederações decidem a plataforma "
        "das singulares do sistema e recebem 'Avaliar caso a caso' no fit"),
       ("Novidades", "Nova autorizada",
        "Licença nova. '— pedido PE N aprovado' indica que o pedido estava na fila de autorização"),
       ("Novidades", "Entrou no cadastro de autorizadas (já atuava)",
        "A entidade passou a constar como autorizada, mas já atuava havia mais de 12 meses "
        "segundo o IF.data: correção do cadastro do BCB, não licença nova"),
       ("Novidades", "A confirmar: cadastro do BCB inconsistente",
        "Saiu do cadastro com a situação 'Falta de integridade referencial na fonte' — costuma "
        "ser falha temporária do BCB, não saída do mercado"),
       ("Novidades", "Pedido saiu da análise sem autorização correspondente",
        "Nenhuma autorizada nova com o mesmo CNPJ ou nome. O BCB não informa o motivo "
        "(arquivamento, desistência, indeferimento ou aprovação sob outro nome)"),
       ("Em autorização", "Pessoa física (nome omitido)",
        "Pedido feito por pessoa física: o nome não é reproduzido (regra de dados pessoais da Matera)")]
)


# ---------------------------------------------------------------- excel

SEG_CORES = {"S1": "1F4E79", "S2": "2E75B6", "S3": "9DC3E6", "S4": "DEEBF7", "S5": "F2F2F2"}
COLS_MOEDA = {"Ativo total (R$ mi)", "Carteira de crédito (R$ mi)",
              "Patrimônio líquido (R$ mi)", "Lucro líquido (R$ mi)",
              "Ativo somado dos membros (R$ mi)", "Ativo YoY (%)", "Carteira YoY (%)",
              "Ativo há 1 ano (R$ mi)"}
COLS_INTEIRO = {"Chaves Pix (qtd)"}
COLS_SEGMENTO = {"Segmento individual (lista oficial)", "Segmento do conglomerado (IF.data)",
                 "Segmento", "De", "Para"}


def _idade(meta, fonte):
    """' — 45 dias atrás' para a data-base ficar legível sem precisar fazer conta."""
    dias = (meta.get("idades") or {}).get(fonte)
    if not isinstance(dias, int):
        return ""
    if dias < 0:
        return " — data-base à frente de hoje (verificar na fonte)"
    if dias == 0:
        return " — de hoje"
    if dias == 1:
        return " — de ontem"
    return f" — {dias} dias atrás"


def escreve_excel(caminho, abas, metadados):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

    def limpa(v):
        return ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v

    wb = Workbook()
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    seg_fills = {s: PatternFill("solid", fgColor=c) for s, c in SEG_CORES.items()}
    seg_fonts = {s: Font(color="FFFFFF" if s in ("S1", "S2") else "000000")
                 for s in SEG_CORES}

    def aba(nome, linhas, larguras=None):
        ws = wb.create_sheet(nome)
        if not linhas:
            ws["A1"] = "Fonte indisponível nesta atualização — rode o script novamente mais tarde."
            return
        cols = list(linhas[0].keys())
        ws.append(cols)
        for cell in ws[1]:
            cell.fill, cell.font = header_fill, header_font
            cell.alignment = Alignment(vertical="center")
        for l in linhas:
            ws.append([limpa(l[c]) for c in cols])
        for j, c in enumerate(cols, 1):
            if c in COLS_MOEDA or c in COLS_INTEIRO:
                fmt = "#,##0" if c in COLS_INTEIRO else "#,##0.0"
                for i in range(2, ws.max_row + 1):
                    ws.cell(row=i, column=j).number_format = fmt
            elif c in COLS_SEGMENTO:
                for i in range(2, ws.max_row + 1):
                    cell = ws.cell(row=i, column=j)
                    if cell.value in seg_fills:
                        cell.fill = seg_fills[cell.value]
                        cell.font = seg_fonts[cell.value]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for i, c in enumerate(cols, 1):
            largura = (larguras or {}).get(c) or min(max(len(str(c)) + 2,
                       max((len(str(l[c])) for l in linhas[:200]), default=10) + 2), 55)
            ws.column_dimensions[get_column_letter(i)].width = largura

    aba("Visão geral", abas["visao"], {"Bloco": 45, "Indicador": 60, "Valor": 16})
    aba("Autorizadas", abas["autorizadas"], {"Nome": 55, "Site": 35, "E-mail": 32})
    aba("Novidades", abas["novidades"], {"Item": 60, "Detalhe": 70})
    aba("Em autorização", abas["processos"], {"Interessado": 55})
    aba("Fila de autorização", abas["fila"], {"Segmento pretendido": 50})
    aba("Conglomerados", abas["conglomerados"], {"Conglomerado (IF.data)": 45, "Membros": 90})
    aba("Migrações de segmento", abas["migracoes"], {"Nome": 60})
    aba("Participantes do Pix", abas["pix"], {"Nome": 60})
    aba("Open Finance", abas["openfinance"], {"Organização": 55})
    aba("Regimes especiais", abas["regimes"], {"Nome": 55})
    aba("Cooperativas", abas["coops"], {"Nome": 60})
    aba("Segmentação oficial (site)", abas["seg_oficial"], {"Nome (como publicado)": 60})
    aba("Não cruzados", abas["nao_cruzados"],
        {"Nome (como publicado)": 45, "Candidatos prováveis no cadastro": 90})
    aba("Dicionário", [{"Campo": a, "Código": b, "Significado": c} for a, b, c in DICIONARIO],
        {"Significado": 95})

    ws = wb.create_sheet("Leia-me")
    ws.column_dimensions["A"].width = 110
    m = metadados
    texto = [
        "MAPEAMENTO DE MERCADO BACEN — gerado automaticamente",
        "",
        f"Gerado em: {m['gerado_em']}",
        f"Cadastro de entidades (BcBase): data-base {m['db_entidades']} (diário)",
        f"Segmentação via IF.data + porte financeiro: data-base {m['db_ifdata']}"
        f" (trimestral){_idade(m, 'ifdata')}",
        f"Segmentação oficial do site BCB: data-base {m['db_seg_oficial']}"
        f"{_idade(m, 'seg_oficial')}",
        f"Processos em autorização: data-base {m['db_processos']} (mensal)"
        f"{_idade(m, 'processos')}",
        f"Participantes do Pix: CSV de {m['db_pix']} (diário){_idade(m, 'pix')}",
        f"Chaves Pix por participante: snapshot de {m['db_chaves']}{_idade(m, 'chaves')}",
        f"Migrações de segmento: histórico trimestral desde {PRIMEIRO_TRI_SEGMENTACAO}",
        "",
    ]
    if AVISOS:
        texto += ["*** AVISOS DESTA EXECUÇÃO ***"] + [f"  - {a}" for a in AVISOS] + [""]
    texto += [
        "Contagens: "
        f"{m['n_autorizadas']} autorizadas | {m['n_processos']} em autorização | "
        f"{m['n_pix']} participantes Pix | {m['n_of']} Open Finance | "
        f"{m['n_regimes']} em regime especial | {m['n_coops']} cooperativas",
        "",
        "Como atualizar: dê dois cliques em 'Atualizar mapeamento BACEN.exe' (ou no .bat) na",
        "pasta principal da ferramenta. Planilhas datadas e novidades-<data>.txt ficam em",
        "relatorios\\; o dashboard-bacen.html fica na pasta principal, sempre o mais recente.",
        "Cada execução compara com a anterior (aba Novidades; estados em historico\\).",
        "",
        "AJUSTES: edite o arquivo config.json na pasta principal (abre no Bloco de Notas).",
        "Vale tanto para o .exe quanto para o .py. Lá ficam: a pasta compartilhada para",
        "espelhar os arquivos (OneDrive/Teams), a tolerância de queda de volume das fontes,",
        "o teto de crescimento plausível do ranking e os limites de defasagem que disparam",
        "aviso. Apague o config.json para voltar aos padrões.",
        "",
        "COLUNA 'FIT MATERA': heurística de marketing (tipo de entidade -> produtos com",
        "melhor encaixe). É configurável no topo do script (lista FIT_MATERA) e NÃO é",
        "informação do BCB — use como filtro inicial de priorização, não como verdade.",
        "",
        "POR QUE HÁ DUAS COLUNAS DE SEGMENTO (e por que podem divergir):",
        "  - 'Segmento individual (lista oficial)': enquadramento publicado na página de",
        "    segmentação do site BCB, por unidade prudencial individual. Cruzado por nome",
        "    de forma automática e conservadora — o que não cruzou com segurança está na",
        "    aba 'Não cruzados' (nunca é chutado).",
        "  - 'Segmento do conglomerado (IF.data)': instituição que integra um conglomerado",
        "    prudencial carrega o segmento do conglomerado inteiro. Ex.: Avenue Securities BI",
        "    é S4 individualmente, mas aparece S1 no IF.data por integrar o conglomerado Itaú.",
        "  - As datas-base das duas fontes diferem; M&As recentes aparecem primeiro numa delas.",
        "",
        "Fontes oficiais: dados abertos BCB (BcBase v2, IF.data cadastro/valores, Processos_",
        "Autorizacao, Instituicoes_em_funcionamento, Pix_DadosAbertos, CSV do SPI, página de",
        "segmentação) e diretório oficial do Open Finance Brasil.",
        "Portal: https://dadosabertos.bcb.gov.br",
        "",
        "Notas: IF.data é trimestral (S1-S5, porte e migrações refletem trimestres publicados).",
        "Desde out-nov/2026 o BCB não publica mais os registros de conglomerado no IF.data. O radar",
        "os reconstrói a partir dos membros: segmento = o da maioria dos membros; nome = o último",
        "publicado pelo BCB (guardado em historico\\conglomerados-nomes.json) ou o da instituição líder.",
        "Teor das informações é declaratório das instituições ao BCB.",
    ]
    for i, t in enumerate(texto, 1):
        ws.cell(row=i, column=1, value=t)
        if t.startswith("***"):
            ws.cell(row=i, column=1).font = Font(bold=True, color="C00000")
    ws["A1"].font = Font(bold=True, size=13)

    del wb["Sheet"]
    wb.save(caminho)


# ---------------------------------------------------------------- main

def _pausa_se_console():
    """Rodando pelo .exe (duplo clique) a janela fecharia junto com o erro."""
    try:
        if sys.stdin and sys.stdin.isatty():
            input("\nPressione Enter para fechar...")
    except Exception:      # noqa: BLE001 - nunca deixar a pausa mascarar o erro real
        pass


def main():
    global VOLUMES_ANTERIORES
    hoje = dt.date.today()
    t0 = time.time()
    HIST_DIR.mkdir(exist_ok=True)
    VOLUMES_ANTERIORES = carrega_volumes()
    global CONFIG
    CONFIG = carrega_config()
    print("Baixando dados abertos do BCB em paralelo (1-3 min; 1ª vez ~5 min pelo histórico)...")

    with ThreadPoolExecutor(max_workers=8) as ex:
        f_entidades = ex.submit(coleta_entidades, hoje)
        f_coops = ex.submit(coleta_cooperativas, hoje)
        f_processos = ex.submit(coleta_processos, hoje)
        f_contatos = ex.submit(coleta_contatos)
        f_pix = ex.submit(coleta_pix, hoje)
        f_chaves = ex.submit(coleta_chaves_pix, hoje)
        f_of = ex.submit(coleta_openfinance)
        f_seg = ex.submit(coleta_segmentacao_oficial)
        f_ifdata = ex.submit(coleta_ifdata, hoje)

        entidades = f_entidades.result()
        if len(entidades) < MINIMOS["entidades"]:
            raise SystemExit(
                f"ERRO CRÍTICO: cadastro de entidades veio com {len(entidades)} registros "
                f"(esperado >= {MINIMOS['entidades']}). Planilha NÃO gerada. Tente mais tarde.")

        ifdata, db_ifdata = f_ifdata.result()
        nomes_congl = carrega_nomes_conglomerados()
        # a referência de volume é o dado CRU da fonte: se contasse os conglomerados
        # reconstruídos, a execução seguinte veria uma "queda" que não existe
        n_ifdata_bruto = len(ifdata)
        ifdata, n_reconstruidos, congl_divergentes = completa_conglomerados(ifdata, nomes_congl)
        if n_reconstruidos:
            salva_nomes_conglomerados(nomes_congl)
            print(f"  Conglomerados reconstruídos a partir dos membros: {n_reconstruidos} "
                  f"(o BCB deixou de publicá-los no IF.data)")
        if congl_divergentes:
            aviso(f"IF.data: {len(congl_divergentes)} conglomerado(s) com membros em segmentos "
                  f"diferentes — usado o segmento da maioria. Ex.: "
                  f"{', '.join(f'{c} {s}' for c, s in congl_divergentes[:3])}")
        f_valores = ex.submit(coleta_valores, db_ifdata)
        f_migracoes = ex.submit(coleta_migracoes, hoje, db_ifdata)

        coops = f_coops.result()
        processos, db_processos = f_processos.result()
        contatos = f_contatos.result()
        pix_rows, db_pix = f_pix.result()
        chaves, db_chaves = f_chaves.result()
        of_rows = f_of.result()
        seg_oficial, db_seg_oficial = f_seg.result()
        valores = f_valores.result()
        f_cresc = ex.submit(coleta_crescimento, db_ifdata, valores)
        migracoes = f_migracoes.result()
        cresc = f_cresc.result()

    ativas = checa("ativas", entidades_ativas(entidades),
                   "Autorizadas (após o filtro de situação)")
    coops_info = {}
    for c in coops:
        if c.get("descricaoTipoSituacaoPessoaJuridica") in SITUACOES_AUTORIZADAS:
            raiz = cnpj8_de(c.get("codigoCNPJ8"), c.get("codigoCNPJ14"))
            if raiz:
                coops_info[raiz] = {"classe": c.get("descricaoClasseCooperativa") or "",
                                    "categoria": c.get("descricaoCategoriaCooperativa") or ""}
    por_cnpj8, por_cod = indice_ifdata(ifdata)
    mapa_oficial, nao_cruzados = cruza_segmentacao(seg_oficial, ativas, por_cod)
    pix_map = {cnpj8_de(r.get("participante"), r.get("cnpj")): r for r in pix_rows}
    of_cnpjs = {c for r in of_rows
                if (c := cnpj8_de(r.get("RegistrationId"), r.get("RegistrationNumber")))}
    cnpjs_ativas = {a["cnpj8"] for a in ativas}

    autorizadas = monta_autorizadas(ativas, por_cnpj8, por_cod, contatos, mapa_oficial,
                                    valores, pix_map, chaves, of_cnpjs, cresc, hoje,
                                    coops_info)
    proc = monta_processos(processos)
    pix_linhas = monta_pix(pix_rows, cnpjs_ativas, chaves)
    of_linhas = monta_openfinance(of_rows, cnpjs_ativas)
    regimes = monta_regimes_especiais(entidades)
    coop_linhas = monta_cooperativas(coops, por_cnpj8, por_cod)

    # SAUDE é preenchido por checa() e cobre mínimo absoluto E queda relativa ao histórico
    if FALHAS_REDE and any(v is False for v in SAUDE.values()):
        aviso("Diagnóstico de rede desta execução: "
              + "; ".join(f"{h}: {c}" for h, c in sorted(FALHAS_REDE.items()))
              + ". Rode de novo mais tarde; se persistir, mostre esta linha a quem mantém o radar.")
    fontes_ok = {f: SAUDE.get(f, True) for f in
                 ("seg_oficial", "ifdata", "processos", "pix", "openfinance", "chaves",
                  "contatos", "valores", "entidades", "ativas")}
    volumes = dict(VOLUMES_ANTERIORES)
    for fonte, n in (("seg_oficial", len(seg_oficial)), ("ifdata", n_ifdata_bruto),
                     ("processos", len(processos)), ("pix", len(pix_rows)),
                     ("openfinance", len(of_rows)), ("chaves", len(chaves)),
                     ("contatos", len(contatos)), ("entidades", len(entidades)),
                     ("ativas", len(ativas))):
        if SAUDE.get(fonte, True):      # só a execução sadia atualiza a referência
            volumes[fonte] = n
    if db_ifdata != "indisponível":
        volumes["_db_ifdata"] = max(str(VOLUMES_ANTERIORES.get("_db_ifdata") or ""), db_ifdata)
    volumes["_pendente"] = dict(PENDENTES)     # só sobrevive se a queda se repetir
    salva_volumes(volumes)

    # dado velho é tão perigoso quanto dado errado: aqui a defasagem deixa de ficar
    # apenas enterrada no Leia-me e passa a virar aviso destacado
    idades = checa_defasagem(hoje, {"pix": db_pix, "chaves": db_chaves,
                                    "processos": db_processos, "ifdata": db_ifdata,
                                    "seg_oficial": db_seg_oficial})

    estado = estado_atual(hoje, ativas, mapa_oficial, por_cnpj8, por_cod,
                          processos, pix_rows, of_rows, db_seg_oficial,
                          fontes_ok=fontes_ok, db_ifdata=db_ifdata,
                          db_processos=db_processos)
    anterior = carrega_estado_anterior(hoje)
    novidades, encerrados_novos = monta_novidades(estado, anterior, entidades, fontes_ok, hoje)
    HIST_DIR.mkdir(exist_ok=True)
    (HIST_DIR / f"estado-{hoje.isoformat()}.json").write_text(
        json.dumps(estado, ensure_ascii=False), encoding="utf-8")
    encerrados = registra_encerrados(encerrados_novos)
    fila = monta_fila(processos, encerrados, hoje)
    conglomerados = monta_conglomerados(ativas, por_cnpj8, por_cod, valores)
    REL_DIR.mkdir(exist_ok=True)
    escreve_resumo_txt(REL_DIR / f"novidades-{hoje.isoformat()}.txt", novidades, hoje)

    meta = {
        "gerado_em": dt.datetime.now().strftime("%d/%m/%Y %H:%M"),
        "db_entidades": hoje.strftime("%d/%m/%Y"),
        "db_ifdata": db_ifdata, "db_seg_oficial": db_seg_oficial,
        "db_processos": db_processos, "db_pix": db_pix, "db_chaves": db_chaves,
        "idades": idades,
        "n_autorizadas": len(autorizadas), "n_processos": len(proc),
        "n_pix": len(pix_linhas), "n_of": len(of_linhas),
        "n_regimes": len(regimes), "n_coops": len(coop_linhas),
    }
    visao = monta_visao_geral(autorizadas, proc, pix_linhas, of_linhas, regimes,
                              migracoes, db_ifdata, hoje, por_cnpj8)
    saida = REL_DIR / f"mapeamento-bacen-{hoje.isoformat()}.xlsx"
    escreve_excel(saida, {
        "visao": visao, "autorizadas": autorizadas, "novidades": novidades,
        "processos": proc, "fila": fila, "conglomerados": conglomerados,
        "migracoes": migracoes, "pix": pix_linhas, "openfinance": of_linhas,
        "regimes": regimes, "coops": coop_linhas, "seg_oficial": seg_oficial,
        "nao_cruzados": nao_cruzados,
    }, meta)
    dash = OUT_DIR / "dashboard-bacen.html"
    escreve_dashboard(dash, autorizadas, proc, pix_linhas, of_linhas, regimes,
                      migracoes, novidades, fila, meta)

    pasta_compartilhada = CONFIG.get("pasta_compartilhada") or ""
    if not isinstance(pasta_compartilhada, str):
        aviso(f"config.json: 'pasta_compartilhada' precisa ser um texto entre aspas — "
              f"espelhamento desligado nesta execução.")
        pasta_compartilhada = ""
    pasta_compartilhada = pasta_compartilhada.strip()
    if pasta_compartilhada and any(ord(c) < 32 for c in pasta_compartilhada):
        # Caminho com barras SIMPLES é JSON válido, mas as sequências de escape viram
        # caracteres de controle: a cópia falha por um motivo que ninguém adivinha
        # olhando o config.
        aviso("config.json: o caminho de 'pasta_compartilhada' contém caracteres de "
              "controle — no JSON as barras precisam ser DUPLICADAS, assim: "
              'C:\\\\Users\\\\voce\\\\OneDrive - Matera\\\\MI\\\\radar' + ". Espelhamento desligado nesta execução.")
        pasta_compartilhada = ""
    if pasta_compartilhada:
        destino = Path(pasta_compartilhada)
        falhas = []
        try:
            destino.mkdir(parents=True, exist_ok=True)
        except OSError as e:
            falhas.append(f"criar a pasta ({e})")
        if not falhas:
            for arq in (saida, dash, REL_DIR / f"novidades-{hoje.isoformat()}.txt"):
                # arquivo por arquivo: uma falha (ex.: dashboard travado pelo OneDrive) não
                # pode abandonar os outros e deixar a pasta com mistura de execuções
                try:
                    tmp = destino / (arq.name + ".parcial")
                    shutil.copy2(arq, tmp)
                    os.replace(tmp, destino / arq.name)   # troca atômica no destino
                except OSError as e:
                    falhas.append(f"{arq.name} ({e.__class__.__name__})")
        if falhas:
            aviso(f"cópia para a pasta compartilhada falhou em: {', '.join(falhas)} — "
                  f"quem abrir a pasta compartilhada pode estar vendo arquivos da semana "
                  f"anterior. Os arquivos desta execução estão corretos em {OUT_DIR}.")
            print(f"   ATENCAO: copia para a pasta compartilhada falhou em: {', '.join(falhas)}")
        else:
            print(f"   Copia enviada para: {destino}")

    print(f"\nOK — gerado em {time.time()-t0:.0f}s:")
    print(f"   Planilha:  relatorios\\{saida.name} (comeca pela aba Visao geral)")
    print(f"   Dashboard: {dash.name} (abra no navegador)")
    print(f"   Resumo:    relatorios\\novidades-{hoje.isoformat()}.txt")
    print(f"   Autorizadas: {len(autorizadas)} | Em autorizacao: {len(proc)} | "
          f"Conglomerados: {len(conglomerados)} | Migracoes: {len(migracoes)}")
    if AVISOS:
        print(f"   ATENCAO: {len(AVISOS)} aviso(s) — ver aba Leia-me.")


if __name__ == "__main__":
    try:
        main()
    except SystemExit as e:
        print(e)
        _pausa_se_console()
        sys.exit(1)
    except KeyboardInterrupt:
        print("\nInterrompido pelo usuario. Nada foi gerado nesta execucao.")
        sys.exit(1)
    except Exception as e:                                    # noqa: BLE001
        print("\n" + "=" * 70)
        print("A EXECUCAO FALHOU e a planilha desta execucao NAO foi gerada.")
        print(f"Motivo: {e.__class__.__name__}: {e}")
        print("Se a planilha do dia estiver aberta no Excel, feche e rode de novo.")
        print("Se persistir, mande esta tela para quem mantem a ferramenta.")
        print("=" * 70)
        import traceback
        traceback.print_exc()
        _pausa_se_console()
        sys.exit(1)
