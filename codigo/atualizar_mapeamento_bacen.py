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
from contextlib import contextmanager
from pathlib import Path

import requests

# Módulos do próprio radar (mesma pasta). Import estático de propósito: o PyInstaller
# só embute no .exe o que enxerga como import.
import contratos
import copia_ifdata
import crm_salesforce
import envio_email
import funil_radar
import gatilhos
import regulatorio
import ifdata_indicadores
import juros_modalidades
import memoria_email
import normas_bcb
import openfinance_detalhe
import pontuacao
import sistemas_coop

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
    "conta_ses": "",
    "_ajuda_conta_ses": "Arquivo ses_conta.txt do clipping (conta do Amazon SES usada no envio "
                        "por e-mail). Vazio = Documents\\matera-clipping\\ses_conta.txt. A senha "
                        "fica no Cofre de Credenciais do Windows, nunca aqui.",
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
    "cooperativas": 2000,   # cadastro de cooperativas (BcBase), ~2.366 em 30/11/2026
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
ACEITOS = set()                # fontes cujo novo patamar foi aceito NESTA execução
BRUTOS = {}                    # nome_fonte -> linhas cruas, para os contratos das fontes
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
                # a execução que ACEITA continua sem comparar: rodando de novo no mesmo dia,
                # a base de comparação seria a da semana anterior, que nunca viu o patamar novo
                ACEITOS.add(nome_fonte)
                saudavel = False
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
    # sem esta checagem, fonte vazia apagava classe/tipo de todas as cooperativas em silêncio
    return checa("cooperativas", rows, "Cadastro de cooperativas (BcBase)")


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


def _tri_anterior(anomes):
    a, m = int(anomes[:4]), int(anomes[4:])
    return f"{a - 1}12" if m <= 3 else f"{a}{m - 3:02d}"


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
    SAUDE["ifdata"] = False
    return [], "indisponível"


def coleta_valores(anomes, principal=True):
    """`principal=False` é o trimestre-base do YoY: não passa pelo checa() (senão
    sobrescreveria a saúde do trimestre corrente) e, se vier parcial, é descartado —
    o cache guardaria a resposta parcial para sempre."""
    if anomes == "indisponível":
        return {}
    url = (f"{OLINDA}/IFDATA/versao/v1/odata/IfDataValores("
           f"AnoMes=@AnoMes,TipoInstituicao=@TipoInstituicao,Relatorio=@Relatorio)")
    data = fetch_json(url, {"@AnoMes": anomes, "@TipoInstituicao": 3,
                            "@Relatorio": "'1'", "$format": "json", "$top": 200000})
    bruto = data["value"] if data else []
    if principal:
        BRUTOS["valores"] = bruto
        rows = checa("valores", bruto, "IF.data valores (Resumo)")
    else:
        rows = bruto if len(bruto) >= MINIMOS["valores"] else []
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
        novo = slim(coleta_valores(anomes_yoy, principal=False))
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
    # sem isto a fonte fora do ar contava como sadia: 288 pedidos "saíam" da fila e
    # voltavam como "novos" na execução seguinte
    SAUDE["processos"] = False
    return [], "indisponível"


def situacao_processo(numero_pe):
    rows = odata("Processos_Autorizacao/versao/v1", "SituacaoProcessosAutorizacao",
                 "numeroPE", numero_pe, quote=False)
    return (rows[0].get("Situacao") or "") if rows else ""


def coleta_contatos():
    contatos, brutos = {}, []
    for recurso in ("SedesBancoComMultCE", "SedesCooperativas",
                    "SedesSociedades", "SedesConsorcios"):
        for r in odata_simples("Instituicoes_em_funcionamento/versao/v1", recurso) or []:
            brutos.append(dict(r, _recurso=recurso))
            bruto = str(r.get("CNPJ") or "").strip()
            if bruto.isdigit():  # "00000000" é válido (Banco do Brasil)
                contatos[bruto.zfill(8)] = {"site": (r.get("SITIO_NA_INTERNET") or "").strip(),
                                            "email": (r.get("E_MAIL") or "").strip()}
    BRUTOS["contatos"] = brutos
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
    SAUDE["pix"] = False     # senão 844 "Saiu do Pix" agora e 844 "Novo participante" depois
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
            BRUTOS["chaves"] = rows
            por_ispb = {}
            for r in rows:
                ispb = str(r.get("ISPB") or "").zfill(8)
                por_ispb[ispb] = por_ispb.get(ispb, 0) + (r.get("qtdChaves") or 0)
            checa("chaves", list(por_ispb), "Chaves Pix por participante")
            print(f"  Chaves Pix: {len(por_ispb)} participantes (snapshot {d})")
            return por_ispb, d
    aviso("Estatística de chaves Pix indisponível nesta execução.")
    SAUDE["chaves"] = False
    return {}, "indisponível"


def coleta_openfinance():
    """Diretório oficial de participantes do Open Finance Brasil."""
    data = fetch_json("https://data.directory.openbankingbrasil.org.br/participants", {})
    rows = checa("openfinance", data if isinstance(data, list) else [],
                 "Participantes do Open Finance")
    print(f"  Open Finance: {len(rows)} organizações no diretório")
    return rows


def coleta_indicadores_ifdata(db_ifdata):
    """Relatórios 10, 14 e 5 do IF.data (clientes de crédito, carteira PJ por porte do
    tomador, Basileia) do trimestre corrente e do mesmo trimestre um ano antes (YoY)."""
    if db_ifdata == "indisponível":
        SAUDE["indicadores"] = False
        return {}, {}
    rotulos = {"10": "clientes de crédito", "14": "carteira PJ por porte", "5": "Índice de Basileia"}
    diag, diag_ant = {}, {}
    atual = ifdata_indicadores.coleta_indicadores(db_ifdata, fetch_json, diag)
    base = str(int(db_ifdata) - 100)
    ano_ant = ifdata_indicadores.coleta_indicadores(base, fetch_json, diag_ant)
    falhou = False
    for rel, rot in rotulos.items():
        d = diag.get(rel) or {}
        if not d.get("ok"):
            falhou = True
            aviso(f"IF.data relatório {rel} ({rot}), data-base {db_ifdata}: "
                  f"{d.get('erro') or 'não veio'} — a coluna correspondente sai vazia nesta "
                  f"execução.")
    if not (diag_ant.get("10") or {}).get("ok"):
        aviso(f"IF.data relatório 10 da data-base {base} não veio — 'Clientes de crédito YoY' "
              f"sai vazio nesta execução.")
    desc = diag.get("descartes") or {}
    if desc.get("basileia_nao_confere"):
        aviso(f"IF.data: {desc['basileia_nao_confere']} Índice(s) de Basileia não conferem com "
              f"PR/RWA e saíram vazios — o BCB pode ter mudado a unidade da coluna.")
    SAUDE["indicadores"] = bool(atual) and not falhou
    print(f"  IF.data indicadores (rel. 10/14/5): {len(atual)} códigos ({db_ifdata}), "
          f"{len(ano_ant)} na base do YoY ({base})")
    return atual, ano_ant


def coleta_juros(hoje):
    """Modalidades de crédito em que cada instituição concedeu operação (ranking semanal de
    taxas de juros do BCB) e as que são novas contra a mesma época do ano anterior."""
    atuais, novas, info = juros_modalidades.coleta_modalidades(hoje, fetch_json)
    if info.get("erro"):
        aviso(f"Taxas de juros por modalidade (BCB): {info['erro']} — as colunas de "
              f"modalidade de crédito saem vazias e o evento 'Entrou em modalidade de crédito "
              f"nova' fica suspenso nesta execução.")
        SAUDE["juros"] = False
        return {}, {}, info
    for a in info.get("avisos") or []:
        aviso(f"Taxas de juros por modalidade: {a}")
    SAUDE["juros"] = True
    print(f"  Modalidades de crédito (taxas de juros): {info.get('instituicoes_atuais', len(atuais))} "
          f"instituições, {info.get('pares_novos', 0)} modalidade(s) nova(s) em "
          f"{info.get('instituicoes_com_novas', len(novas))}")
    return atuais, novas, info


def verifica_contratos(brutos):
    """Contrato declarativo por fonte (contratos.py): pega a mudança de FORMATO que a
    contagem de volume não pega — coluna renomeada, segmento que some, campo que deixa de
    vir. Problema grave suspende as comparações da fonte, como faz o checa()."""
    perfis_ant = VOLUMES_ANTERIORES.get("_perfis") or {}
    perfis = {}
    for fonte, rows in brutos.items():
        if not rows:            # fonte vazia: o checa() dela já avisou; a referência sadia fica
            if fonte in perfis_ant:
                perfis[fonte] = perfis_ant[fonte]
            continue
        try:
            avisos_c, perfil = contratos.verifica_contrato(fonte, rows, perfis_ant.get(fonte))
        except Exception as e:                      # noqa: BLE001 - nunca derruba a planilha
            aviso(f"Contrato da fonte '{fonte}' não pôde ser verificado "
                  f"({e.__class__.__name__}) — avise quem mantém o radar.")
            if fonte in perfis_ant:
                perfis[fonte] = perfis_ant[fonte]
            continue
        perfis[fonte] = perfil
        for a in avisos_c:
            aviso(f"Contrato — {a}")
        # valor novo num domínio é informativo. "Novo normal" também suspende a comparação
        # NESTA execução (a base de comparação pode nunca ter visto o formato novo — caso de
        # rodar duas vezes no mesmo dia); o resto significa coluna vazia ou errada
        if any("não sabe tratar" not in a for a in avisos_c):
            for f in {"entidades": ("entidades", "ativas")}.get(fonte, (fonte,)):
                SAUDE[f] = False
    return perfis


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
            "Tipo da cooperativa": coop.get("tipo", ""),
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


def _insere_apos(linha, ancora, novos):
    """Devolve a linha com `novos` logo depois da coluna `ancora` (a ordem das colunas
    da planilha é a ordem das chaves)."""
    out = {}
    for k, v in linha.items():
        out[k] = v
        if k == ancora:
            out.update(novos)
    if ancora not in linha:
        out.update(novos)
    return out


ROTULO_OF_VIA_SISTEMA = "Via sistema"


def pedidos_de_nova_licenca(processos, tipo_por_cnpj):
    """{cnpj8: segmento pretendido} dos pedidos em aberto de instituições JÁ autorizadas
    para uma licença DIFERENTE da que têm. Pedido para o mesmo tipo (5 em 30/11/2026, IPs
    já autorizadas com o processo ainda aberto) não é licença nova e fica de fora."""
    out = {}
    for p in processos:
        c = cnpj8_de(p.get("CNPJInteressado"))
        seg = (p.get("SegmentoPretendido") or "").strip()
        if (c and seg and c in tipo_por_cnpj and not _eh_pessoa_fisica(p)
                and _normaliza_nome(seg) != _normaliza_nome(tipo_por_cnpj[c])):
            out[c] = seg
    return out


def enriquece_autorizadas(linhas, *, of_cnpjs, of_det, indicadores, juros_atuais,
                          juros_novas, pedidos_licenca, juros_ok=True):
    """Colunas que vêm dos módulos novos. Devolve (linhas, sistema_por_cnpj)."""
    entidades_sis = sistemas_coop.entidades_de_sistema(linhas)
    sistema_por_cnpj = {}
    out = []
    for l in linhas:
        c = l["CNPJ raiz"]
        tipo = l["Tipo de entidade (BCB)"]
        # sistema cooperativo: só para cooperativa e entidade de sistema (a função não
        # confere o tipo, e "SICOOB DISTRIBUIDORA" não é cooperativa)
        if tipo == "Cooperativa de Crédito" or tipo in sistemas_coop.TIPOS_ENTIDADE_SISTEMA:
            s = sistemas_coop.sistema_cooperativo(l["Nome"], l["Nome fantasia"], l["Sigla"],
                                                  l["Site"], l["E-mail"])
            if c:
                sistema_por_cnpj[c] = s
            rotulo_sis = s or sistemas_coop.rotulo_sem_sistema(l["Nome"], l["Nome fantasia"],
                                                               l["Sigla"], l["Site"], l["E-mail"])
        else:
            s, rotulo_sis = "", ""
        l = _insere_apos(l, "Categoria da cooperativa", {"Sistema cooperativo": rotulo_sis})

        # Open Finance: a singular de sistema entra pelo servidor da confederação/central
        if (not l["Open Finance"] and s and tipo == "Cooperativa de Crédito"
                and l["Classe da cooperativa"] == "Singular"):
            l["Open Finance"] = sistemas_coop.open_finance_via_sistema(s, entidades_sis, of_cnpjs)
        det = of_det.get(c) or {}
        l = _insere_apos(l, "Open Finance", {
            "OF papéis": ", ".join(det.get("papeis") or []),
            "OF APIs-chave": "; ".join(det.get("apis_chave") or []),
        })

        ind = indicadores.get(c) or {}
        nivel = ind.get("nivel", "")
        if nivel == ifdata_indicadores.NIVEL_CONGLOMERADO:
            m = ind.get("membros_conglomerado")
            if isinstance(m, int):
                nivel += (f" ({m} membros no IF.data)" if m > 1
                          else " (só esta instituição no IF.data)")
        if ind.get("verificar"):
            nivel += " · clientes YoY acima de 500%: conferir (pode ser reorganização do grupo)"
        l = _insere_apos(l, "Lucro líquido (R$ mi)", {
            "Clientes de crédito (qtd)": ind.get("clientes", ""),
            "Clientes de crédito YoY (%)": ind.get("clientes_yoy_pct", ""),
            "PJ micro e pequena (% da carteira PJ)": ind.get("pj_micro_pequena_pct", ""),
            "Índice de Basileia (%)": ind.get("basileia_pct", ""),
            "Nível dos indicadores": nivel,
            "Modalidades de crédito (BCB)": "; ".join(sorted(juros_atuais.get(c) or [])),
            "Modalidade de crédito nova (12 meses)": "; ".join(sorted(juros_novas.get(c) or [])),
        })
        l = _insere_apos(l, "Situação", {
            "Pedido de nova licença em análise": pedidos_licenca.get(c, "")})
        out.append(l)
    return out, sistema_por_cnpj


def _evento_vale(e, linha, pedidos_licenca):
    """Evento da janela que ainda descreve a conta HOJE. Sem isto, quem entrou no Pix e
    saiu depois continuaria pontuando como 'entrou no Pix'."""
    cat = e["categoria"]
    if cat == "Novo participante do Pix":
        return bool(linha.get("Participa do Pix"))
    if cat in ("Entrou no Open Finance", "Publicou API no Open Finance"):
        return linha.get("Open Finance") == "Sim"
    if cat == "Novo pedido em análise":
        return linha.get("CNPJ raiz") in pedidos_licenca
    if cat == "Começou a operar":
        return linha.get("Situação") == "Autorizada em Atividade"
    return True


def pontua_autorizadas(linhas, *, janela, pedidos_licenca, migracoes, pix_map, juros_novas, hoje,
                       pix_ok=True, teto_crescimento=300, suspensa="", chaves_ok=True):
    """Pontuação 0-100 por produto + colunas de priorização. Devolve
    (linhas, scores_por_cnpj, eventos_por_cnpj)."""
    from collections import Counter
    lideres = Counter(l["CNPJ raiz do líder"] for l in linhas if l["CNPJ raiz do líder"])
    corte = (hoje - dt.timedelta(days=365)).strftime("%Y-%m")
    ordem = pontuacao.ORDEM_SEGMENTO
    subiu, vistos = {}, set()
    for m in migracoes:                          # mais recente primeiro
        c = m.get("CNPJ raiz")
        if not c or c in vistos or m.get("Trimestre", "") < corte:
            continue
        vistos.add(c)        # só a migração MAIS RECENTE vale: rebaixamento depois anula a subida
        if ordem.get(m.get("Para"), 9) < ordem.get(m.get("De"), 0):
            subiu[c] = f"{m['De']}->{m['Para']} em {m['Trimestre']}"
    scores, eventos_por_cnpj, out = {}, {}, []
    for l in linhas:
        c = l["CNPJ raiz"]
        evs = [e for e in janela.get(c, []) if _evento_vale(e, l, pedidos_licenca)] if c else []
        if evs:
            eventos_por_cnpj[c] = evs
        ctx = pontuacao.contexto_da_linha(
            l, eventos=evs, membros_do_grupo=lideres.get(c, 0) if c else 0,
            subiu_segmento=subiu.get(c, ""),
            pix_tipo=TIPO_PIX.get((pix_map.get(c) or {}).get("tipoParticipanteSpi"), ""),
            modalidades_novas=juros_novas.get(c), pedido_nova_licenca=pedidos_licenca.get(c, ""),
            pix_ok=pix_ok, teto_crescimento=teto_crescimento, chaves_ok=chaves_ok)
        if suspensa:
            # sem segmento, conglomerado e porte, os redutores de S1/S2 e de "não líder"
            # somem: em 30/11/2026 (IF.data com HTTP 500) a Getnet, S1 do Santander, entrava
            # nas Contas da semana. Melhor nenhuma pontuação que pontuação errada.
            l = _insere_apos(l, "Fit Matera (heurística)", {
                "Produto mais aderente": "", "Pontuação": "",
                "Porquê": f"pontuação suspensa nesta execução: {suspensa}",
                "Eventos recentes (180 d)": texto_eventos(evs)})
            for p in pontuacao.PRODUTOS:
                l[f"Score {p}"] = ""
            out.append(l)
            continue
        sc = pontuacao.pontua(l, ctx)
        if c:
            scores[c] = sc
        produto, pts, porque = pontuacao.melhor_produto(sc)
        l = _insere_apos(l, "Fit Matera (heurística)", {
            "Produto mais aderente": produto,
            "Pontuação": pts if produto else "",
            "Porquê": porque,
            "Eventos recentes (180 d)": texto_eventos(evs),
        })
        for p in pontuacao.PRODUTOS:
            l[f"Score {p}"] = sc[p][0]
        out.append(l)
    return out, scores, eventos_por_cnpj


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


def monta_openfinance(of_rows, cnpj8_autorizadas, of_det=None):
    of_det = of_det or {}
    linhas = []
    for r in of_rows:
        cnpj8 = cnpj8_de(r.get("RegistrationId"), r.get("RegistrationNumber"))
        det = of_det.get(cnpj8) or {}
        linhas.append({
            "CNPJ": fmt_cnpj14(r.get("RegistrationNumber")),
            "CNPJ raiz": cnpj8,
            "Organização": r.get("OrganisationName") or "",
            "Status no diretório": r.get("Status") or "",
            "Autorizada BCB?": "Sim" if cnpj8 in cnpj8_autorizadas else "Não localizada no cadastro",
            "Papéis (diretório)": ", ".join(det.get("papeis") or []),
            "APIs-chave publicadas": "; ".join(det.get("apis_chave") or []),
            "Famílias de API ativas (qtd)": len(det.get("familias") or []) if det else "",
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

    if autorizadas and "Produto mais aderente" in autorizadas[0]:
        prior = {}
        for a in autorizadas:
            if isinstance(a.get("Pontuação"), int) and a["Pontuação"] >= 55:
                prior[a["Produto mais aderente"]] = prior.get(a["Produto mais aderente"], 0) + 1
        bloco("Contas com pontuação >= 55, pelo produto mais aderente (heurística)",
              sorted(prior.items(), key=lambda x: -x[1]))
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


def monta_novidades(estado, anterior, entidades, fontes_ok, hoje, avisos=None,
                    ja_autorizadas=None):
    """Devolve (linhas da aba, processos encerrados desde a execução anterior).
    `ja_autorizadas`: chaves que constaram como autorizadas em QUALQUER execução anterior —
    quem volta ao cadastro não é "Nova autorizada".
    `avisos`: os avisos desta execução (padrão: AVISOS). O replay do histórico passa []."""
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
    for m in (AVISOS if avisos is None else avisos):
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
        # no replay do histórico não há cadastro: vale a situação gravada no próprio estado
        for c, s in (estado.get("situacao_saidas") or {}).items():
            situacao_hoje.setdefault(c, s)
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
            if c in (ja_autorizadas or ()):
                # some e volta: o BCB tira do cadastro por "falta de integridade" e repõe
                ev("Voltou ao cadastro de autorizadas", v["nome"],
                   f"{v.get('tipo', '')} — já constava como autorizada numa execução anterior "
                   f"do radar; costuma ser correção do cadastro do BCB, não licença nova", c)
            elif ja_atuava:
                ev("Entrou no cadastro de autorizadas (já atuava)", v["nome"],
                   f"{v.get('tipo', '')} — atividade desde {inicio % 100:02d}/{inicio // 100} "
                   f"segundo o IF.data; não é licença nova", c)
            elif c in pix_ant:
                # IP que operava abaixo do teto e se regularizou: a licença é nova, a operação
                # não (Atlas Brasil ARQ operava Pix desde 2023, com 382 mil chaves)
                ev("Nova autorizada (já operava no Pix)", v["nome"],
                   f"{v.get('tipo', '')} — já participava do Pix antes da autorização: "
                   f"regularização de licença, não operação nova"
                   + (f"; pedido PE {pe} aprovado" if pe else ""), c)
            elif not fontes_ok.get("ifdata", True) and "Pagamento" not in v.get("tipo", "") and not pe:
                # sem o IF.data não dá para saber se já atuava (é ele que traz o início de
                # atividade): as confederações Sicoob e Sicredi voltavam a sair como "Nova
                # autorizada". Fica fora da janela e da pontuação; nada é afirmado.
                ev("Nova autorizada (a confirmar)", v["nome"],
                   f"{v.get('tipo', '')} — não foi possível conferir se já atuava antes: o IF.data "
                   f"estava indisponível nesta execução", c)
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
            # "Falta de integridade referencial na fonte" no lugar do tipo é falha do cadastro
            # do BCB (TAG, SPC Grafeno em 30/11/2026); a correção não é troca de licença
            mudou_licenca = bool(de_tipo and para_tipo and de_tipo != para_tipo
                                 and "integridade" not in de_tipo + para_tipo)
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
        # API nova publicada por quem JÁ estava no diretório (quem acabou de entrar já
        # saiu acima). Compara os CÓDIGOS de família (ApiFamilyType) de todas as
        # organizações, inclusive as sem API: comparar rótulos fazia uma edição em
        # APIS_CHAVE virar 75 eventos falsos. Só entre duas execuções que gravaram as
        # famílias: na primeira, todas pareceriam novas.
        if "of_familias" in anterior and "of_familias" in estado:
            chave_api = openfinance_detalhe.APIS_CHAVE
            # API que sumiu numa semana (servidor em manutenção, certificação renovando) e
            # voltou na seguinte não é API nova: só conta se não foi vista nos últimos 90 dias
            mem = anterior.get("of_familias_vistas") or {}
            limite_mem = (hoje - dt.timedelta(days=90)).isoformat()
            for c in sorted(set(estado["of_familias"]) & set(anterior["of_familias"])):
                novas = {f for f in set(estado["of_familias"][c]) - set(anterior["of_familias"][c])
                         if (mem.get(c) or {}).get(f, "") < limite_mem}
                rotulos = sorted(chave_api[f] for f in novas if f in chave_api)
                if rotulos:
                    ev("Publicou API no Open Finance", nome_de(c), ", ".join(rotulos), c)
    # modalidade de crédito nova: a fonte já compara com 1 ano antes; aqui sai só o que
    # ainda não tinha saído. Compara pela chave normalizada (o rótulo é só exibição).
    if comparavel("juros") and "juros_novas" in anterior and "juros_novas" in estado:
        mn_ant = anterior["juros_novas"]
        # modalidade que saiu do ranking por uma semana e voltou não é linha nova
        mem = anterior.get("juros_vistas") or {}
        limite_mem = (hoje - dt.timedelta(days=90)).isoformat()
        for c in sorted(estado["juros_novas"]):
            atual_c = estado["juros_novas"][c]
            novas = sorted(k for k in set(atual_c) - set(mn_ant.get(c) or {})
                           if (mem.get(c) or {}).get(k, "") < limite_mem)
            if novas and c in atu:
                ev("Entrou em modalidade de crédito nova", nome_de(c),
                   ", ".join(atual_c[k] for k in novas), c)

    for l in linhas:
        l.setdefault("CNPJ raiz", "")
    if not linhas:
        linhas.append({"Categoria": "Sem novidades", "Item": ref, "CNPJ raiz": "", "Detalhe": ""})
    else:
        linhas.insert(0, {"Categoria": "Referência", "Item": ref, "CNPJ raiz": "",
                          "Detalhe": f"{len(linhas)} mudanças detectadas"})
    return linhas, encerrados_novos


# ---------------------------------------------------------------- histórico do radar

# Datas em que o PRÓPRIO radar mudou a forma de ler uma fonte. A comparação que atravessa
# uma dessas datas é suspensa para aquela fonte, senão a mudança de método vira enxurrada
# de eventos falsos (38 "Entrou no Open Finance" em 03/08/2026).
QUEBRAS_DE_METODO = {
    "openfinance": ["2026-08-03"],   # passou a ler as 38 organizações com RegistrationId nulo
}
NOTAS_DE_METODO = {
    "2026-08-03": "Open Finance passa a contar 38 organizações antes perdidas (RegistrationId "
                  "nulo): salto de método, não de mercado. Primeira execução com saúde das "
                  "fontes e situação das instituições gravadas.",
    "2026-11-30": "BCB deixou de publicar os conglomerados no IF.data; o radar os reconstrói "
                  "a partir dos membros (validado 131/131 contra o último dado oficial).",
}
FONTES_DO_DIFF = ("seg_oficial", "ifdata", "processos", "pix", "openfinance", "ativas",
                  "entidades", "juros")

# Eventos que dizem respeito a UMA conta e indicam movimento — os que alimentam a janela,
# a pontuação e as "Contas da semana". (Saídas, correções de cadastro e grafia ficam de fora.)
EVENTOS_DE_CONTA = (
    "Nova autorizada", "Nova autorizada (já operava no Pix)", "Começou a operar",
    "Mudou de tipo de licença",
    "Novo participante do Pix", "Entrou no Open Finance", "Mudança de segmento (IF.data)",
    "Mudança de segmento (lista oficial)", "Publicou API no Open Finance",
    "Entrou em modalidade de crédito nova",
    "Novo pedido em análise",     # quando vem de instituição JÁ autorizada: pedido de licença nova
)


def carrega_estados():
    estados = []
    for p in sorted(HIST_DIR.glob("estado-*.json")):
        try:
            estados.append(json.loads(p.read_text(encoding="utf-8")))
        except (json.JSONDecodeError, OSError):
            continue
    return estados


def replay_novidades(estados):
    """Roda a MESMA função de novidades sobre cada par de execuções gravadas: a janela de
    eventos herda todas as limpezas (reconciliação de identidade, pedido aprovado, ecos,
    quebras de método). Devolve [(data, linhas)] em ordem cronológica."""
    res, vistos = [], set()
    for ant, atu in zip(estados, estados[1:]):
        vistos |= set(ant.get("autorizadas") or {})
        fontes = {f: True for f in FONTES_DO_DIFF}
        fontes.update(atu.get("fontes_ok") or {})
        for fonte, datas in QUEBRAS_DE_METODO.items():
            if any(ant.get("data", "") < d <= atu.get("data", "") for d in datas):
                fontes[fonte] = False
        try:
            hoje_par = dt.date.fromisoformat(atu["data"])
        except (KeyError, ValueError):
            continue
        linhas, _ = monta_novidades(atu, ant, [], fontes, hoje_par, avisos=[],
                                    ja_autorizadas=vistos)
        res.append((atu["data"], linhas))
    return res


def eventos_janela(replay, hoje, dias, categorias=EVENTOS_DE_CONTA):
    """Eventos de conta detectados nos últimos `dias`, por CNPJ raiz. Com execução manual e
    irregular, comparar só com a última rodada apagava sinais: 39% dos eventos de prospecção
    desde julho não apareciam na execução seguinte. A data é a da execução que DETECTOU."""
    limite = hoje - dt.timedelta(days=dias)
    por_cnpj = {}
    for data, linhas in replay:
        try:
            quando = dt.date.fromisoformat(data)
        except ValueError:
            continue
        if quando <= limite:
            continue
        for l in linhas:
            c = l.get("CNPJ raiz")
            if c and l.get("Categoria") in categorias:
                por_cnpj.setdefault(c, []).append(
                    {"data": quando, "categoria": l["Categoria"], "detalhe": l.get("Detalhe", ""),
                     "item": l.get("Item", "")})
    for evs in por_cnpj.values():
        evs.sort(key=lambda e: e["data"])
    return por_cnpj


SEM_EVENTO = ("Referência", "Primeira execução", "Sem novidades")


def _qtd(n, singular, plural):
    """'1 dia' / '2 dias' — o resumo vai para o time, sem '1 dias'."""
    return f"{n} {singular if n == 1 else plural}"


def junta_novidades(novidades, intermediarias, hoje, base_data=""):
    """A aba Novidades e o resumo cobrem desde o ÚLTIMO E-MAIL ao time: aos eventos desta
    execução somam-se os das execuções que o time não recebeu (memoria_email). Sem isso, a
    segunda que ficou só com o Operador, reenviada depois, perdia os eventos dela. A coluna
    'Detectado em' diz de qual execução veio cada linha."""
    col = "Detectado em"
    hoje_br = hoje.strftime("%d/%m/%Y")

    def linha(l, quando):
        return {"Categoria": l.get("Categoria", ""), "Item": l.get("Item", ""),
                "CNPJ raiz": l.get("CNPJ raiz", ""), "Detalhe": l.get("Detalhe", ""), col: quando}
    if not intermediarias:
        return [linha(l, "" if l.get("Categoria") in SEM_EVENTO else hoje_br) for l in novidades]
    eventos = []
    for d, linhas in intermediarias:
        quando = dt.date.fromisoformat(d).strftime("%d/%m/%Y")
        eventos += [linha(l, quando) for l in linhas if l.get("Categoria") not in SEM_EVENTO]
    eventos += [linha(l, hoje_br) for l in novidades if l.get("Categoria") not in SEM_EVENTO]
    datas = ", ".join(dt.date.fromisoformat(d).strftime("%d/%m/%Y") for d, _ in intermediarias)
    ref = (f"comparado com o e-mail de {base_data} — inclui {'a execução' if len(intermediarias) == 1 else 'as execuções'} "
           f"de {datas}, não enviada(s) ao time")
    if not eventos:
        return [linha({"Categoria": "Sem novidades", "Item": ref}, "")]
    return [linha({"Categoria": "Referência", "Item": ref,
                   "Detalhe": f"{len(eventos)} mudanças detectadas"}, "")] + eventos


def texto_eventos(evs):
    """'Começou a operar (14/10); Novo participante do Pix (30/11)' — um evento por tipo,
    o mais recente."""
    ultimo = {}
    for e in evs:
        ultimo[e["categoria"]] = e["data"]
    return "; ".join(f"{cat} ({d.strftime('%d/%m')})"
                     for cat, d in sorted(ultimo.items(), key=lambda kv: kv[1], reverse=True))


SEGMENTO_SPSAV = "Sociedade Prestadora de Serviços de Ativos Virtuais"


def serie_historica(estados, replay, sistema_de=None):
    """Uma linha por execução gravada: o mercado em movimento. `sistema_de(nome) -> sistema`
    (opcional) separa as cooperativas por grande sistema."""
    from collections import Counter
    contagens = {data: Counter(l.get("Categoria") for l in linhas) for data, linhas in replay}
    linhas_serie = []
    for e in estados:
        aut = e.get("autorizadas", {})
        tipos = Counter(v.get("tipo", "") for v in aut.values())
        proc = e.get("processos", {})
        segs = Counter(p.get("segmento", "") for p in proc.values())
        spsav = segs.get(SEGMENTO_SPSAV, 0)
        c = contagens.get(e.get("data"), Counter())
        linha = {
            "Execução": e.get("data", ""),
            "Autorizadas": len(aut),
            "Cooperativas": tipos.get("Cooperativa de Crédito", 0),
            "Instituições de pagamento": tipos.get("Instituição de Pagamento", 0),
            "SCD": tipos.get("Sociedade de Crédito Direto", 0),
            "SCFI": tipos.get("Sociedade de Crédito, Financiamento e Investimento", 0),
            "Bancos múltiplos e comerciais": tipos.get("Banco Múltiplo", 0) + tipos.get("Banco Comercial", 0),
        }
        if sistema_de:
            # sistema_de(cnpj, nome): a MESMA classificação para todas as execuções, senão
            # o estado antigo (só nome) e o novo (nome+site+e-mail) dariam um salto falso
            sis = Counter((sistema_de(k, v.get("nome", "")) or "sem grande sistema")
                          for k, v in aut.items() if v.get("tipo") == "Cooperativa de Crédito")
            linha["Cooperativas Sicoob"] = sis.get("Sicoob", 0)
            linha["Cooperativas Sicredi"] = sis.get("Sicredi", 0)
            linha["Cooperativas sem grande sistema"] = sis.get("sem grande sistema", 0)
        linha.update({
            "Fila de autorização": len(proc),
            "Fila: ativos virtuais (SPSAV)": spsav,
            "Fila sem SPSAV": len(proc) - spsav,
            "Fila: IP": segs.get("Instituição de Pagamento", 0),
            "Fila: SCD": segs.get("Sociedade de Crédito Direto", 0),
            "Participantes do Pix": len(e.get("pix", [])),
            "Open Finance (organizações)": len(e.get("openfinance", [])),
            "Novas autorizadas no período": (c.get("Nova autorizada", 0)
                                             + c.get("Nova autorizada (já operava no Pix)", 0)),
            # as duas categorias juntas: execuções gravadas antes de 30/11/2026 não guardam
            # a situação de quem saiu e não distinguem "a confirmar" de saída
            "Saíram do cadastro de autorizadas no período": (
                c.get("Deixou de ser autorizada", 0)
                + c.get("A confirmar: cadastro do BCB inconsistente", 0)),
            "Novos pedidos no período": c.get("Novo pedido em análise", 0),
            # sem isto, "EM NÚMEROS" comparava contra uma execução com fonte parcial
            # ("Participantes do Pix 844 (+344)")
            "Fontes com problema na execução": ", ".join(
                sorted(f for f, ok in (e.get("fontes_ok") or {}).items() if not ok)),
            "Nota de método": NOTAS_DE_METODO.get(e.get("data", ""), ""),
        })
        linhas_serie.append(linha)
    return linhas_serie


# ---------------------------------------------------------------- resumo de 2 minutos

# Tipos que formam o ICP da Matera (bancos, cooperativas, fintechs de crédito, IPs). O resto
# (DTVM, corretora, consórcio, ativos virtuais) entra no resumo só como contagem/tendência.
TIPOS_ICP = ("Banco", "Caixa Econômica", "Cooperativa de Crédito", "Crédito Direto",
             "Empréstimo entre Pessoas", "Instituição de Pagamento", "Crédito, Financiamento",
             "Microempreendedor")
EVENTOS_PARA_ACAO = {
    "Nova autorizada": "recebeu autorização",
    "Nova autorizada (já operava no Pix)": "recebeu autorização (já operava no Pix)",
    "Começou a operar": "começou a operar",
    "Mudou de tipo de licença": "mudou de licença",
    "Novo participante do Pix": "entrou no Pix",
    "Entrou no Open Finance": "entrou no Open Finance",
    "Publicou API no Open Finance": "publicou API no Open Finance",
    "Entrou em modalidade de crédito nova": "começou a oferecer modalidade de crédito nova",
    "Mudança de segmento (IF.data)": "mudou de segmento",
    "Mudança de segmento (lista oficial)": "mudou de segmento na lista oficial",
    "Novo pedido em análise": "pediu licença",
}


def _situacao_curta(detalhe):
    """'situação atual: Em Liquidação Extrajudicial; também saiu do Pix' -> 'liquidação'."""
    s = (detalhe or "").split("situação atual: ", 1)[-1].split(";")[0].strip()
    for chave, curto in (("Liquida", "liquidação"), ("Falência", "falência"),
                         ("Intervenção", "intervenção"), ("Administração Especial", "RAET"),
                         ("Cancelad", "cancelada"), ("não consta", "saiu do cadastro"),
                         ("Paralisad", "paralisada")):
        if chave in s:
            return curto
    return s.lower() or "saiu do cadastro"


def _eh_icp(tipo):
    return any(k in (tipo or "") for k in TIPOS_ICP)


def _curto(nome):
    """Nome legível: corta a razão social no tipo jurídico ('S.A.', 'LTDA', ' - ')."""
    n = re.split(r" - | S\.?A\.?(?:\s|$)|\bS/A\b| LTDA", nome or "")[0]
    n = re.sub(r"\s+", " ", n).strip()
    return (gatilhos.titulo_pt(n) if n.isupper() else n)[:55]


def _br(n):
    return f"{n:,}".replace(",", ".")


def _delta(atual, antes):
    if not isinstance(antes, int):
        return ""
    d = atual - antes
    return f"{'+' if d > 0 else ''}{_br(d)}" if d else "="


def _marca_conta(c, hoje, com_plano):
    """★ = sinal novo desde o último e-mail; [2ª semana] = mesmo sinal do e-mail anterior."""
    if not com_plano:
        return "★ " if hoje.strftime("%d/%m") in str(c.get("Por que agora") or "") else ""
    r = str(c.get(memoria_email.COL_CONTA) or "")
    if r == memoria_email.NOVO:
        return "★ "
    m = re.search(r"(\d+)ª semana", r)
    return f"[{m.group(1)}ª semana] " if m else ""


def escreve_resumo(caminho, novidades, hoje, *, anterior_data="", serie=None, contas=None,
                   linhas_aut=None, melhor_por_cnpj=None, estado=None, anterior=None,
                   sistema_de=None, pontuacao_suspensa="", gatilhos_sdr=None, calendario=None,
                   ref_email=False, intermediarias=(), situacao_crm=None, clientes_sinal=None,
                   crm_aviso="", normas=None, normas_problema="", alertas_crm=None,
                   funil_resumo=None, n_sugeridos=0):
    """Resumo para colar no Teams, para ser lido em 2 minutos.

    Desde 14/12/2026 compara com o ÚLTIMO E-MAIL ao time (ref_email=True; anterior_data e
    anterior são os dele): contas, gatilhos e prazos mostram só o que mudou desde então
    (memoria_email.py) — no piloto, 9 das 10 contas se repetiam de um e-mail para o outro.
    A planilha continua com o estoque completo.

    Antes era uma lista corrida por categoria técnica: 280 linhas em 30/11/2026, com os
    pedidos que interessavam enterrados nas linhas 212-214 e 1 em cada 4 linhas sendo
    ruído. Agora: números com variação, as contas da semana, os movimentos do ICP agrupados
    por produto (uma linha por instituição), a tendência como fato e o ruído só contado.
    A aba Novidades continua com tudo, item a item.
    """
    from collections import Counter, OrderedDict
    serie = serie or []
    contas = contas or []
    linhas_aut = linhas_aut or []
    melhor_por_cnpj = melhor_por_cnpj or {}
    estado, anterior = estado or {}, anterior or {}
    por_cnpj_aut = {l.get("CNPJ raiz"): l for l in linhas_aut if l.get("CNPJ raiz")}
    eventos = [n for n in novidades if n.get("Categoria") not in
               ("Referência", "Primeira execução", "Sem novidades")]

    try:
        d_ant = dt.date.fromisoformat(anterior_data)
        desde = (f"o que mudou desde {'o e-mail de ' if ref_email else ''}"
                 f"{d_ant.strftime('%d/%m/%Y')}, {_qtd((hoje - d_ant).days, 'dia', 'dias')}")
    except ValueError:
        d_ant, desde = None, "primeira execução"
    ref_txt = (f"desde o e-mail de {d_ant.strftime('%d/%m')}" if ref_email and d_ant
               else "desde a última execução")
    L = [f"RADAR BACEN — {hoje.strftime('%d/%m/%Y')} ({desde})"]
    if intermediarias:
        L.append("Inclui o que o radar detectou em "
                 + ", ".join(dt.date.fromisoformat(d).strftime("%d/%m") for d in intermediarias)
                 + (" — execução que não foi enviada ao time." if len(intermediarias) == 1
                    else " — execuções que não foram enviadas ao time."))

    novos_dados = []
    for chave, rotulo in (("db_seg_oficial", "lista oficial S1-S5"), ("db_ifdata", "IF.data"),
                          ("db_processos", "processos de autorização")):
        # como DATA e só para a frente: falha de leitura ("indisponível") ou trimestre que
        # recuou não é "dado novo"
        d0 = _data_de(anterior.get(chave)) if anterior else None
        d1 = _data_de(estado.get(chave))
        if d0 and d1 and d1 > d0:
            novos_dados.append(f"{rotulo} ({estado[chave]})")
    if novos_dados:
        L.append(f"Dado novo do BCB {'desde o último e-mail' if ref_email else 'nesta execução'}: "
                 + "; ".join(novos_dados))
    if pontuacao_suspensa:
        L.append(f"ATENÇÃO: pontuação e Contas da semana suspensas nesta execução "
                 f"({pontuacao_suspensa}) — rode de novo mais tarde.")
    if crm_aviso:
        L.append(f"ATENÇÃO — lista do Salesforce: {crm_aviso}.")
    L.append("")

    # ---- EM NÚMEROS
    if serie:
        atual = serie[-1]
        ant_linha = next((s for s in reversed(serie[:-1]) if s["Execução"] == anterior_data), None)
        primeira = serie[0] if len(serie) > 1 else None
        ref = f"vs {d_ant.strftime('%d/%m')}" if ant_linha else ""
        ref2 = f"vs {dt.date.fromisoformat(primeira['Execução']).strftime('%d/%m')}" if primeira else ""

        fonte_da_coluna = {"Open Finance (organizações)": "openfinance"}

        def quebra(col, linha_ref):
            """Data da mudança de método entre a execução de referência e a atual."""
            datas = QUEBRAS_DE_METODO.get(fonte_da_coluna.get(col), [])
            return next((d for d in datas if linha_ref["Execução"] < d <= atual["Execução"]), "")

        fontes_da_coluna = {"Autorizadas": ("ativas", "entidades"),
                            "Fila de autorização": ("processos",), "Fila sem SPSAV": ("processos",),
                            "Participantes do Pix": ("pix",),
                            "Open Finance (organizações)": ("openfinance",)}

        def problema(col, linha_s):
            ruins = set((linha_s.get("Fontes com problema na execução") or "").split(", "))
            return bool(ruins & set(fontes_da_coluna.get(col, ())))

        def num(col):
            v = atual[col]
            partes = []
            if problema(col, atual):
                partes.append("fonte com problema nesta execução")
            for ref_l in ((ant_linha, primeira) if not partes else ()):
                if not ref_l:
                    continue
                q = quebra(col, ref_l)
                quando = dt.date.fromisoformat(ref_l["Execução"]).strftime("%d/%m")
                if q:
                    partes.append(f"sem comparação: o radar mudou a leitura em "
                                  f"{dt.date.fromisoformat(q).strftime('%d/%m')}")
                elif problema(col, ref_l):
                    partes.append(f"sem comparação: fonte com problema em {quando}")
                else:
                    partes.append(_delta(v, ref_l.get(col)))
            partes = list(dict.fromkeys(x for x in partes if x))
            return f"{_br(v)} ({' | '.join(partes)})" if partes else _br(v)
        L.append(f"EM NÚMEROS ({' | '.join(x for x in (ref, ref2) if x)}):")
        L.append(f"  Autorizadas {num('Autorizadas')} · Fila de autorização "
                 f"{num('Fila de autorização')}, sem ativos virtuais {num('Fila sem SPSAV')}")
        L.append(f"  Participantes do Pix {num('Participantes do Pix')} · Open Finance "
                 f"{num('Open Finance (organizações)')}")
        L.append("")

    # ---- CONTAS DA SEMANA: só as que têm algo a dizer desde o último e-mail (a aba tem todas)
    if contas:
        col_c = memoria_email.COL_CONTA
        com_plano = any(col_c in c for c in contas)
        mostrar = [c for c in contas if not com_plano or memoria_email.no_email(c.get(col_c))]
        if mostrar:
            L.append(f"CONTAS DA SEMANA — por onde começar (★ = sinal novo {ref_txt})")
        else:
            L.append(f"CONTAS DA SEMANA — nenhuma conta com sinal novo {ref_txt}")
        for i, c in enumerate(mostrar, 1):
            L.append(f"  {i:>2}. {_marca_conta(c, hoje, com_plano)}{_curto(c['Conta'])} "
                     f"({c['Tipo']}, {c['UF'] or '-'}) — {c['Produto sugerido']} {c['Pontuação']}")
            L.append(f"      {c['Por que agora']}")
            L.append(f"      Gancho: {c['Gancho de abordagem']}")
        n_fora = len(contas) - len(mostrar)
        if n_fora:
            L.append(f"  ({n_fora} conta(s) da lista sem sinal novo — já estiveram em "
                     f"{memoria_email.SEMANAS_NO_EMAIL} e-mails; seguem na aba Contas da semana)")
        L.append("")

    # ---- GATILHOS: por que ligar agora (fato + fonte + abertura na aba Gatilhos SDR). Com a
    # memória do e-mail, cada tipo mostra o total e o NOME só do que entrou desde o último
    # cliente ou conta em negociação no Salesforce não é prospecção: fica na aba e, com sinal
    # novo, na seção CLIENTES E NEGOCIAÇÕES
    gat_email = [g for g in (gatilhos_sdr or []) if not g.get(crm_salesforce.COLUNA)]
    if gat_email:
        col_g = memoria_email.COL_NOVO
        por_tipo = OrderedDict()
        for g in gat_email:
            por_tipo.setdefault(g["Gatilho"], []).append(g)
        if not (ref_email and any(col_g in g for g in gat_email)):
            L.append("GATILHOS PARA PROSPECÇÃO (fato, fonte e abertura sugerida na aba Gatilhos SDR)")
            for tipo_g, itens in por_tipo.items():
                nomes = ", ".join(_curto(i["Conta"]) for i in itens[:3])
                L.append(f"  • {tipo_g}: {len(itens)} — {nomes}{' …' if len(itens) > 3 else ''}")
        else:
            novos = {t: [i for i in itens if i.get(col_g) == "sim"] for t, itens in por_tipo.items()}
            if any(novos.values()):
                L.append(f"GATILHOS PARA PROSPECÇÃO — o que entrou {ref_txt} (fato, fonte e "
                         f"abertura sugerida na aba Gatilhos SDR)")
                for tipo_g, itens in por_tipo.items():
                    nv = novos[tipo_g]
                    if nv:
                        nomes = ", ".join(_curto(i["Conta"]) for i in nv[:4])
                        L.append(f"  • {tipo_g}: {len(itens)} (+{len(nv)} "
                                 f"{'novo' if len(nv) == 1 else 'novos'}: {nomes}"
                                 f"{' …' if len(nv) > 4 else ''})")
                sem = [f"{t} ({len(its)})" for t, its in por_tipo.items() if not novos[t]]
                if sem:
                    L.append(f"  (sem entrada nova: {'; '.join(sem)})")
            else:
                L.append(f"GATILHOS PARA PROSPECÇÃO — nenhuma entrada nova {ref_txt} "
                         f"({len(gatilhos_sdr)} na aba Gatilhos SDR)")
        L.append("")
    # ---- PRAZOS: confiança alta, com instituição no perfil, em até 60 dias ou que entraram
    # no calendário desde o último e-mail; a mesma data com vários prazos vira uma linha só
    proximos = memoria_email.prazos_do_email(calendario)
    if proximos:
        col_p, recorte = memoria_email.COL_NOVO, memoria_email.COL_RECORTE
        limite = (hoje + dt.timedelta(days=memoria_email.DIAS_PRAZOS)).strftime("%d/%m/%Y")
        L.append(f"PRÓXIMOS PRAZOS REGULATÓRIOS — até {limite}"
                 + (" e os que entraram no calendário"
                    if any(c.get(col_p) == "sim" for c in proximos) else "")
                 + " (confira na norma antes de usar)")
        por_data = OrderedDict()
        for c in proximos:
            por_data.setdefault(c["Prazo"], []).append(c)
        for prazo, itens in por_data.items():
            n_novos = sum(1 for c in itens if c.get(col_p) == "sim")
            if len(itens) == 1:
                c = itens[0]
                teto = "" if c["Alcance"] == "todas do recorte" else "até "
                L.append(f"  • {prazo} — {c['Tema']}: {c['Obrigação']} — {teto}{_br(c[recorte])} "
                         f"instituições no perfil ({c['Produto Matera']}; {c['Norma']})"
                         + (" [novo no calendário]" if n_novos else ""))
            else:
                temas = Counter(c["Tema"] for c in itens)
                L.append(f"  • {prazo} — {len(itens)} prazos: "
                         + "; ".join(f"{t} ({n})" if n > 1 else t for t, n in temas.items())
                         + (f" [{n_novos} novo(s) no calendário]" if n_novos else "")
                         + " — detalhe na aba Calendário regulatório")
        L.append("")

    # ---- NORMAS NOVAS DO BCB (normas_bcb.py): as citadas estão marcadas na aba Normas do BCB
    if normas_problema:
        L.append(f"NORMAS NOVAS DO BCB — a busca de normas do BCB não respondeu nesta execução "
                 f"({normas_problema}); entram no próximo e-mail")
        L.append("")
    elif normas:
        no_email = [n for n in normas if n.get(normas_bcb.COL_EMAIL) == "sim"]
        n_novas = sum(1 for n in normas if n.get(memoria_email.COL_NOVO) == "sim")
        quando = (f"desde o e-mail de {d_ant.strftime('%d/%m')}" if ref_email and d_ant
                  else "nos últimos 7 dias")
        if no_email:
            L.append(f"NORMAS NOVAS DO BCB — publicadas {quando} (entre parênteses, o produto Matera provável "
                     f"pela ementa; confira a norma antes de usar)")
            for n in no_email:
                em = n["Ementa"] if len(n["Ementa"]) <= 170 else n["Ementa"][:167].rstrip() + "…"
                L.append(f"  • {n['Publicada em'][:5]} — {n['_curta']} "
                         f"({n['Produto Matera provável']}): {em}")
            if n_novas > len(no_email):
                L.append(f"  (+{n_novas - len(no_email)} norma(s) nova(s) fora da lista — sem produto "
                         f"Matera na ementa, internas do BCB ou além de {normas_bcb.MAX_NO_EMAIL}; "
                         f"todas na aba Normas do BCB)")
            if n_sugeridos:
                L.append(f"  ({n_sugeridos} data(s) futura(s) no texto dessas normas ainda fora do "
                         f"calendário regulatório — rascunho na aba Prazos sugeridos)")
            L.append("")
        elif n_novas:
            L.append(f"NORMAS NOVAS DO BCB — {n_novas} publicada(s) {quando}, nenhuma com produto "
                     f"Matera na ementa (aba Normas do BCB)")
            L.append("")

    # ---- PARA AÇÃO: uma linha por instituição do ICP, agrupada pelo produto mais aderente
    nas_contas = {c.get("CNPJ raiz") for c in contas}
    por_inst = OrderedDict()
    fora_do_perfil = set()
    for n in eventos:
        cat = n.get("Categoria")
        if cat not in EVENTOS_PARA_ACAO:
            continue
        cnpj = n.get("CNPJ raiz") or ""
        if (situacao_crm or {}).get(cnpj):        # cliente/negociação: seção própria
            continue
        aut_l = por_cnpj_aut.get(cnpj)
        if cat == "Novo pedido em análise":
            seg = (n.get("Detalhe") or "").split(" (PE")[0]
            if SEGMENTO_SPSAV in seg or not _eh_icp(seg) or n.get("Item") == PF_OMITIDO:
                continue
            # já autorizada com ESSA licença: processo ainda aberto, não licença nova
            if aut_l and _normaliza_nome(seg) == _normaliza_nome(aut_l.get("Tipo de entidade (BCB)", "")):
                continue
            tipo, texto = seg, f"pediu licença de {seg}"
        else:
            # sem CNPJ (entrou no cadastro só com o código do BCB): o tipo vem do evento
            tipo = ((aut_l or {}).get("Tipo de entidade (BCB)", "")
                    or (n.get("Detalhe") or "").split(" — ")[0].split(" | ")[0])
            if not _eh_icp(tipo):
                continue
            texto = EVENTOS_PARA_ACAO[cat]
            if cat == "Mudou de tipo de licença":
                texto = "licença " + (n.get("Detalhe") or "").split(" | ")[0]
            if "pedido PE" in (n.get("Detalhe") or ""):
                texto += " (pedido aprovado)"
        if cnpj in nas_contas:
            continue
        chave = cnpj or _normaliza_nome(n.get("Item", ""))
        pts = (melhor_por_cnpj.get(cnpj) or ("", 0))[1] if aut_l else None
        if aut_l is not None:
            # o mesmo filtro das Contas da semana: S1/S2, entidade de sistema cooperativo e
            # pontuação baixa ficam só na aba (antes a Getnet, S1 do Santander, saía aqui)
            seg_l = pontuacao.segmento_do_perfil(aut_l)
            de_sistema = (aut_l.get("Tipo de entidade (BCB)") in pontuacao.TIPOS_DE_SISTEMA_COOP
                          or aut_l.get("Classe da cooperativa") in ("Central", "Confederação"))
            if seg_l in ("S1", "S2") or de_sistema or (
                    not pontuacao_suspensa and (pts or 0) < pontuacao.PONTUACAO_MINIMA):
                fora_do_perfil.add(chave)
                continue
        reg = por_inst.setdefault(chave, {"nome": n.get("Item", ""), "tipo": tipo, "ev": [],
                                          "pts": pts})
        if texto not in reg["ev"]:
            reg["ev"].append(texto)
    if por_inst:
        por_produto = {}
        for chave, reg in por_inst.items():
            produto = (melhor_por_cnpj.get(chave) or ("", 0))[0] or \
                (fit_matera(reg["tipo"]) or "Outros").split(" / ")[0].replace(" (coop)", "")
            por_produto.setdefault(produto, []).append(reg)
        L.append("PARA AÇÃO — outras instituições do ICP com movimento no período, pelo produto mais aderente")
        for produto in sorted(por_produto, key=lambda p: -len(por_produto[p])):
            regs = por_produto[produto]
            L.append(f"  {produto} ({len(regs)}):")
            for reg in regs[:12]:
                L.append(f"    • {_curto(reg['nome'])} — {'; '.join(reg['ev'])}"
                         + (f" ({reg['pts']} pts)" if reg.get("pts") else ""))
            if len(regs) > 12:
                L.append(f"    • … e mais {len(regs) - 12} (aba Novidades)")
        if fora_do_perfil:
            L.append(f"  ({len(fora_do_perfil)} conta(s) com movimento fora do perfil — S1/S2, "
                     f"entidade de sistema cooperativo ou pontuação abaixo de "
                     f"{pontuacao.PONTUACAO_MINIMA} — ficam só na aba Novidades)")
        L.append("")

    # ---- CLIENTES E NEGOCIAÇÕES (Salesforce): fora das listas de prospecção; com sinal novo,
    # vale para quem cuida da conta (upsell, renovação, risco)
    if clientes_sinal or alertas_crm:
        L.append("CLIENTES E NEGOCIAÇÕES — alertas e sinais novos, para quem cuida da conta (fora "
                 "das listas de prospecção acima)")

        def quem(c):
            return f"{c['Salesforce']}" + (f" · {c['Dono']}" if c.get("Dono") else "")
        for a in (alertas_crm or [])[:10]:
            L.append(f"  • ⚠ {_curto(a['Conta'])} ({quem(a)}) — {'; '.join(a['Alertas'])}")
        for c in (clientes_sinal or [])[:10]:
            L.append(f"  • {_curto(c['Conta'])} ({quem(c)}) — {c['Sinais']}")
        resto = max(0, len(alertas_crm or []) - 10) + max(0, len(clientes_sinal or []) - 10)
        if resto:
            L.append(f"  (+{resto} na aba Autorizadas, coluna Salesforce)")
        L.append("")

    # ---- O RADAR NO FUNIL (funil_radar.py): contas mostradas x oportunidades no Salesforce
    if funil_resumo and funil_resumo["mostradas"]:
        f = funil_resumo
        desde = f"{f['desde'][8:10]}/{f['desde'][5:7]}/{f['desde'][:4]}"
        med = (f" (mediana de {_qtd(round(f['mediana_dias']), 'dia', 'dias')} até a oportunidade)"
               if f["mediana_dias"] is not None else "")
        L.append(f"O RADAR NO FUNIL — contas que o e-mail mostrou desde {desde} e o Salesforce hoje")
        L.append(f"  {_qtd(f['mostradas'], 'conta mostrada', 'contas mostradas')} · "
                 f"{_qtd(f['viraram'], 'virou', 'viraram')} oportunidade depois de aparecer{med} · "
                 f"{_qtd(f['ja_negociacao'], 'já estava', 'já estavam')} em negociação · "
                 f"{_qtd(f['clientes'], 'é cliente', 'são clientes')}")
        for n in f["novas"][:5]:
            L.append(f"  • Nova: {_curto(n['Conta'])} — no e-mail de {n['Primeiro e-mail'][:5]}, "
                     f"oportunidade criada em {n['Oportunidade criada em'][:5]}")
        L.append("  (correlação com data, não prova de causa — detalhe na aba Radar no funil)")
        L.append("")

    # ---- TENDÊNCIA E PAUTA: fatos com número, prontos para virar pauta (conferir antes)
    fatos = []
    pedidos = [n for n in eventos if n.get("Categoria") == "Novo pedido em análise"]
    spsav = [n for n in pedidos if SEGMENTO_SPSAV in (n.get("Detalhe") or "")]
    if spsav:
        k_sp, n_ped = len(spsav), len(pedidos)
        fato = ("O único pedido novo de autorização é de prestadora" if n_ped == 1 else
                f"Os {n_ped} pedidos novos de autorização são de prestadoras" if k_sp == n_ped else
                f"{k_sp} dos {n_ped} pedidos novos de autorização "
                f"{'é de prestadora' if k_sp == 1 else 'são de prestadoras'}")
        fato += " de serviços de ativos virtuais (SPSAV)"
        if serie and len(serie) > 1:
            fato += (f"; na fila, elas foram de {serie[0]['Fila: ativos virtuais (SPSAV)']} "
                     f"({dt.date.fromisoformat(serie[0]['Execução']).strftime('%d/%m')}) para "
                     f"{serie[-1]['Fila: ativos virtuais (SPSAV)']}. Sem elas, a fila foi de "
                     f"{serie[0]['Fila sem SPSAV']} para {serie[-1]['Fila sem SPSAV']}")
        fatos.append(fato)
        ligados = pedidos_com_nome_de_licenciada(spsav, estado)
        if ligados:
            grupos = sorted(set(ligados.values()))
            fatos.append(f"{_qtd(len(ligados), 'desses pedidos de ativos virtuais leva', 'desses pedidos de ativos virtuais levam')} "
                         f"o nome de {'instituição que já tem' if len(grupos) == 1 else 'instituições que já têm'} "
                         f"licença no BCB ({', '.join(grupos)}) — mesmo prefixo no nome; confirme o vínculo "
                         f"societário antes de citar")
    if fatos:
        L.append("TENDÊNCIA E PAUTA (fatos do período — confira no normativo antes de publicar)")
        for f in fatos:
            L.append(f"  • {f}.")
        L.append("")

    # ---- CONSOLIDAÇÃO E SAÍDAS
    saidas = [n for n in eventos if n.get("Categoria") == "Deixou de ser autorizada"]
    if saidas:
        L.append("CONSOLIDAÇÃO E SAÍDAS")
        coops = [n for n in saidas if "COOPERATIVA" in _normaliza_nome(n.get("Item", ""))]
        if coops:
            sis = Counter((sistema_de(n.get("CNPJ raiz") or "", n.get("Item", ""))
                           if sistema_de else "") or "sem grande sistema" for n in coops)
            L.append(f"  • {_qtd(len(coops), 'cooperativa deixou', 'cooperativas deixaram')} de ser "
                     f"{'autorizada' if len(coops) == 1 else 'autorizadas'}: "
                     + ", ".join(f"{v} {k}" for k, v in sis.most_common()))
        outras = [n for n in saidas if n not in coops]
        if outras:
            L.append(f"  • Outras saídas ({len(outras)}): " + "; ".join(
                f"{_curto(n['Item'])} ({_situacao_curta(n.get('Detalhe'))})"
                for n in outras[:15]) + (" …" if len(outras) > 15 else ""))
        saiu_of = [_curto(n["Item"]) for n in eventos if n.get("Categoria") == "Saiu do Open Finance"]
        if saiu_of:
            L.append("  • Saíram do Open Finance: " + ", ".join(saiu_of))
        L.append("")

    contagem = Counter(n.get("Categoria") for n in eventos)
    fora = []
    for cat, um, varios in (
            ("Novo pedido em análise", "novo pedido", "novos pedidos"),
            ("Mudou de razão social", "troca de razão social", "trocas de razão social"),
            ("A confirmar: cadastro do BCB inconsistente", "registro a confirmar no cadastro do BCB",
             "registros a confirmar no cadastro do BCB"),
            ("Pedido saiu da análise sem autorização correspondente", "pedido que saiu da fila sem autorização",
             "pedidos que saíram da fila sem autorização"),
            ("Saiu do Pix", "saída do Pix", "saídas do Pix"),
            ("Correção cadastral do BCB (mesmo trimestre)", "correção cadastral do BCB", "correções cadastrais do BCB"),
            ("Fonte com problema", "aviso de fonte", "avisos de fonte")):
        if contagem.get(cat):
            extra = {"Novo pedido em análise": " (no resumo, só os do ICP)",
                     "Fonte com problema": " (ver aba Leia-me)"}.get(cat, "")
            fora.append(_qtd(contagem[cat], um, varios) + extra)
    if not eventos:
        L.append(f"Sem novidades {ref_txt}." if anterior else
                 "Primeira execução — o radar passa a comparar a partir da próxima.")
    L.append(f"Na planilha: {_qtd(len(eventos), 'evento', 'eventos')} no total, aba Novidades"
             + (f" — inclui {'; '.join(fora)}" if fora else "") + ".")
    L.append("Fonte: dados abertos do Banco Central do Brasil"
             + ("; clientes e negociações: Salesforce." if situacao_crm else "."))
    caminho.write_text("\n".join(L) + "\n", encoding="utf-8")


def pedidos_com_nome_de_licenciada(pedidos, estado):
    """{item do pedido: prefixo do nome em comum} para pedidos cujo nome começa como o de
    uma autorizada. O prefixo é o MAIS LONGO em comum (até a primeira palavra genérica):
    'Mercado Bitcoin' casa com a corretora Mercado Bitcoin, não com o Mercado Pago."""
    nomes = {}
    for v in (estado.get("autorizadas") or {}).values():
        palavras = _normaliza_nome(v.get("nome", "")).split()
        if palavras and palavras[0] not in _PALAVRAS_GENERICAS_GRUPO:
            nomes.setdefault(palavras[0], []).append(palavras)
    out = {}
    for n in pedidos:
        p = _normaliza_nome(n.get("Item", "")).split()
        if not p or p[0] not in nomes:
            continue
        melhor = 0
        for outro in nomes[p[0]]:
            k = 0
            while (k < min(len(p), len(outro)) and p[k] == outro[k]
                   and (k == 0 or p[k] not in _PALAVRAS_PARA_DE_PREFIXO)):
                k += 1
            melhor = max(melhor, k)
        out[n.get("Item", "")] = " ".join(w.title() if len(w) > 3 else w for w in p[:melhor])
    return out


_PALAVRAS_PARA_DE_PREFIXO = {
    "SOCIEDADE", "INSTITUICAO", "PRESTADORA", "SERVICOS", "ATIVOS", "VIRTUAIS", "PAGAMENTO",
    "PAGAMENTOS", "CORRETORA", "DISTRIBUIDORA", "CREDITO", "FINANCEIRA", "BANCO", "DIGITAL",
    "ASSETS", "INVESTIMENTOS", "TITULOS", "VALORES", "MOBILIARIOS", "CAMBIO", "BRASIL",
}

_PALAVRAS_GENERICAS_GRUPO = {
    "BANCO", "SOCIEDADE", "BRASIL", "COOPERATIVA", "NEO", "BASE", "CROSS", "GATE", "MEGA",
    "FAST", "URBAN", "PAX", "ZERO", "CONTA", "INSTITUICAO", "DISTRIBUIDORA", "CORRETORA",
    "ESTADO", "AGENCIA", "CAIXA", "ASSOCIACAO", "COMPANHIA", "CENTRAL", "CONFEDERACAO",
}


# ---------------------------------------------------------------- dashboard HTML

def escreve_dashboard(caminho, autorizadas, proc, pix_linhas, of_linhas, regimes,
                      migracoes, novidades, fila, meta, contas=None, serie=None,
                      contas_vazio="", gatilhos_sdr=None, calendario=None):
    """Dashboard estático auto-contido (sem internet, sem servidor) — abre no navegador."""
    esc = html_mod.escape
    contas, serie = contas or [], serie or []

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

    contas_html = "".join(
        f"<tr><td>{esc(c['Conta'])}<br><small>{esc(c['Tipo'])} · {esc(c['UF'] or '-')}</small></td>"
        f"<td>{esc(c['Produto sugerido'])}</td><td class='c'>{c['Pontuação']}</td>"
        f"<td>{esc(c['Por que agora'])}</td><td>{esc(c['Gancho de abordagem'])}</td></tr>"
        for c in contas) or (f"<tr><td colspan='5'>{esc(contas_vazio or 'nenhuma conta com sinal nos últimos 90 dias e pontuação mínima')}</td></tr>")
    cols_serie = ["Execução", "Autorizadas", "Fila de autorização", "Fila: ativos virtuais (SPSAV)",
                  "Fila sem SPSAV", "Participantes do Pix", "Open Finance (organizações)",
                  "Fontes com problema na execução"]
    ultimas = serie[-10:]

    def cel_serie(s, k):
        # execução em que o PRÓPRIO radar mudou a leitura de uma fonte: sem a marca, o salto
        # do Open Finance de 69 para 107 em 03/08 parecia crescimento de mercado
        v = esc(str(s.get(k, "")))
        return f"<td class='c'>{v}{'*' if k == 'Execução' and s.get('Nota de método') else ''}</td>"
    serie_html = "".join(
        "<tr>" + "".join(cel_serie(s, k) for k in cols_serie) + "</tr>"
        for s in ultimas) or "<tr><td>sem histórico</td></tr>"
    notas_serie = "".join(f"<p class='vazio'>* {esc(s['Execução'])}: {esc(s['Nota de método'])}</p>"
                          for s in ultimas if s.get("Nota de método"))
    th_serie = "".join(f"<th>{esc(k)}</th>" for k in cols_serie)
    cont_g = {}
    for g in gatilhos_sdr or []:
        cont_g[g["Gatilho"]] = cont_g.get(g["Gatilho"], 0) + 1
    gat_html = barras(sorted(cont_g.items(), key=lambda x: -x[1]), cor="#461CDC")
    prazos_html = "".join(
        f"<tr><td class='c'>{esc(c['Prazo'])}</td><td>{esc(c['Tema'])}: {esc(c['Obrigação'])}</td>"
        f"<td class='c'>{'' if c['Alcance'] == 'todas do recorte' else 'até '}"
        f"{c['No recorte, fora de S1/S2 e de sistema cooperativo']}</td>"
        f"<td>{esc(c['Norma'])}</td></tr>" for c in (calendario or [])[:6]) or \
        "<tr><td colspan='4'>sem prazos no regulatorio.json</td></tr>"
    kpis =[("Autorizadas", len(autorizadas)), ("Em autorização", len(proc)),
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
               f"<tr><td colspan='3'>sem novidades {esc(meta.get('ref_novidades') or 'desde a última execução')}</td></tr>"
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
    .card{background:#fff;border-radius:10px;padding:16px 18px;box-shadow:0 1px 4px rgba(0,0,0,.08);
          overflow-x:auto}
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
<meta name="radar-data" content="{meta.get('data_iso', '')}">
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
<div class="card full"><h2>Contas da semana — por onde começar</h2>
<table><tr><th>Conta</th><th>Produto</th><th>Pontos</th><th>Por que agora</th><th>Gancho</th></tr>{contas_html}</table>
<p class='vazio'>Pontuação é heurística de marketing (pontuacao.py), não dado do BCB.</p></div>
<div class="card"><h2>Gatilhos para prospecção (aba Gatilhos SDR)</h2>{gat_html}</div>
<div class="card"><h2>Próximos prazos regulatórios</h2>
<table><tr><th>Prazo</th><th>Obrigação</th><th>No perfil</th><th>Norma</th></tr>{prazos_html}</table>
<p class='vazio'>Confira na norma antes de usar. Fonte de cada item na aba Calendário regulatório.</p></div>
<div class="card full"><h2>Mercado em movimento — execuções do radar</h2>
<table><tr>{th_serie}</tr>{serie_html}</table>{notas_serie}</div>
<div class="card full"><h2>Novidades {esc(meta.get('ref_novidades') or 'desde a última execução')}</h2>
<table><tr><th>Categoria</th><th>Instituição</th><th>Detalhe</th></tr>{nov_html}</table></div>
</main>
<footer>Uso interno Matera · dados declaratórios ao BCB (licença ODbL) · planilha completa:
mapeamento-bacen-{meta.get('data_iso', '')}.xlsx (anexa ao e-mail do radar e na pasta dele)</footer></body></html>"""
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
       ("Novidades", "Voltou ao cadastro de autorizadas",
        "Já constava como autorizada numa execução anterior do radar e tinha sumido do cadastro: "
        "costuma ser correção do BCB, não licença nova"),
       ("Novidades", "Nova autorizada (a confirmar)",
        "Entrou no cadastro numa execução em que o IF.data estava fora do ar: não deu para conferir "
        "se já atuava antes. Não entra na pontuação nem nas Contas da semana"),
       ("Novidades", "Nova autorizada (já operava no Pix)",
        "Licença nova de quem já participava do Pix antes (operava abaixo do teto regulatório): "
        "regularização, não operação começando do zero"),
       ("Tipo da cooperativa", "Livre Admissão / Empregados ou Servidores / …",
        "Do cadastro de cooperativas do BcBase: o critério de associação da cooperativa"),
       ("Série histórica", "Fontes com problema na execução",
        "Fontes que estavam fora do ar ou incompletas naquela execução: os números delas não "
        "são comparáveis com as outras linhas"),
       ("Novidades", "A confirmar: cadastro do BCB inconsistente",
        "Saiu do cadastro com a situação 'Falta de integridade referencial na fonte' — costuma "
        "ser falha temporária do BCB, não saída do mercado"),
       ("Novidades", "Pedido saiu da análise sem autorização correspondente",
        "Nenhuma autorizada nova com o mesmo CNPJ ou nome. O BCB não informa o motivo "
        "(arquivamento, desistência, indeferimento ou aprovação sob outro nome)"),
       ("Em autorização", "Pessoa física (nome omitido)",
        "Pedido feito por pessoa física: o nome não é reproduzido (regra de dados pessoais da Matera)"),
       ("Sistema cooperativo", "Sicoob / Sicredi / Unicred / Cresol / Ailos / Credisis / Uniprime",
        "Inferido do nome, nome fantasia, site e e-mail cadastrados no BCB (sistemas_coop.py). "
        "'Nenhum grande sistema identificado' não prova independência: a singular pode não usar "
        "o nome do sistema. Em 04/12/2026 todas as centrais do cadastro estavam nos 7 sistemas; "
        "marca compartilhada sem central (ex.: Sulcredi) aparece entre parênteses e não conta "
        "como sistema"),
       ("Open Finance", "Via sistema X",
        "A singular não está no diretório, mas a confederação/central do sistema X está — "
        "costuma atender as singulares pelo próprio servidor. Não diz quais APIs atendem a singular"),
       ("OF papéis", "CONTA / DADOS / PAGTO / CCORR",
        "Papéis ativos no diretório: detentora de conta, transmissora/receptora de dados, "
        "iniciadora de pagamento, correspondente de crédito"),
       ("OF APIs-chave", "lista",
        "APIs ativas e certificadas no diretório (openfinance_detalhe.APIS_CHAVE). As de "
        "pagamento indicam a detentora de conta que ACEITA iniciação; as de crédito indicam "
        "compartilhamento de contratos, não concessão de crédito"),
       ("Clientes de crédito (qtd)", "número",
        "IF.data relatório 10: clientes com operação de crédito ativa identificados no SCR "
        "(acima do limite de individualização). Não é a base total de clientes"),
       ("Clientes de crédito YoY (%)", "número",
        "Variação contra o mesmo trimestre do ano anterior; vazio quando a base tem menos de 100 clientes"),
       ("PJ micro e pequena (% da carteira PJ)", "número",
        "IF.data relatório 14: (micro + pequena) / total da carteira PJ publicado pelo BCB"),
       ("Índice de Basileia (%)", "número",
        "IF.data relatório 5. Acima de 100% é real (RWA ínfimo); negativo indica PR negativo"),
       ("Nível dos indicadores", "Instituição / Conglomerado prudencial",
        "No nível conglomerado o número é do GRUPO inteiro (ex.: uma SCD do grupo Itaú mostra "
        "os clientes do Itaú) — leia junto com esta coluna"),
       ("Modalidades de crédito (BCB)", "lista",
        "Modalidades em que a instituição concedeu operação nas 2 semanas mais recentes do "
        "ranking de taxas de juros do BCB. Só bancos e financeiras reportam: vazio não "
        "significa que não opera crédito"),
       ("Modalidade de crédito nova (12 meses)", "lista",
        "Modalidade que a instituição não operava em nenhuma de 13 semanas de um ano antes. "
        "Cerca de 1 em 5 é retomada de linha parada há mais de 3 meses, não linha inédita"),
       ("Pedido de nova licença em análise", "segmento pretendido",
        "A instituição já é autorizada e tem pedido em aberto para OUTRO tipo de licença"),
       ("Produto mais aderente / Pontuação / Porquê", "0 a 100",
        "Heurística de marketing (pontuacao.py), NÃO dado do BCB: soma pontos por tipo, porte, "
        "crescimento e eventos recentes, com redutores (S1 x0,2; S2 x0,5; sistema cooperativo "
        "x0,25; membro não líder de conglomerado x0,5; cooperativa pequena x0,6; de empregados "
        "x0,8) e desconto de 15 pontos em Core para banco sem varejo no Pix (fora do Pix ou com "
        "menos de 10 mil chaves). As colunas 'Score <produto>' trazem os 6"),
       ("Eventos recentes (180 d)", "lista",
        "Movimentos detectados pelo radar nos últimos 180 dias, com a data da execução que "
        "detectou — não só desde a última execução"),
       ("Contas da semana", "aba própria",
        "Até 10 contas com evento nos últimos 90 dias e pontuação >= 40, fora S1/S2 e entidades "
        "de sistema cooperativo; o evento mais recente vem primeiro"),
       ("Gatilhos SDR", "aba própria",
        "Por que ligar agora: uma linha por conta e gatilho, com o FATO, a FONTE e uma abertura "
        "sugerida montada só com o fato. Mesmo corte das Contas da semana (fora S1/S2 e sistema "
        "cooperativo). Gatilhos: subiu de segmento, Pix indireto com base grande, onda de crédito, "
        "cooperativa independente de porte, pedido de licença em análise, mudança de grupo ou de "
        "razão social e consolidação de cooperativas"),
       ("Gatilhos SDR", "Consolidação de cooperativas (180 d)",
        "Saídas do cadastro por sistema e UF. O BCB não publica quem incorporou quem: a "
        "incorporadora costuma ser do mesmo sistema e região, mas é preciso confirmar"),
       ("Contas da semana", "Ficha / Abertura sugerida",
        "Ficha: quem decide, porte, Pix/Open Finance, crédito e sinais, em 5 linhas. Abertura: "
        "primeira frase do SDR, com o fato e a fonte; nada sobre a Matera ou sobre clientes"),
       ("Calendário regulatório", "aba própria",
        "Prazos regulatórios futuros do regulatorio.json (curado à mão, com norma e URL oficial), "
        "cruzados com a base: quantas instituições cada prazo afeta. Confira na norma antes de usar"),
       ("Contas da semana", "No e-mail desta semana",
        "Se a conta foi para o e-mail de segunda e por quê: sinal novo desde o último e-mail (★), "
        "entrou na lista agora ou 2ª semana do mesmo sinal. Depois de 2 e-mails sem sinal novo a "
        "conta continua nesta aba, mas sai do e-mail"),
       ("Gatilhos SDR / Calendário regulatório", "Novo desde o último e-mail",
        "'sim' = o gatilho não estava em nenhum e-mail dos últimos 180 dias, ou o prazo entrou no "
        "regulatorio.json depois do último e-mail. O e-mail cita pelo nome só esses"),
       ("Autorizadas / Gatilhos SDR", "Salesforce",
        "Situação no Salesforce, da pasta crm\\: Cliente, Oportunidade aberta, Cliente com "
        "oportunidade aberta, ou Grupo de cliente / Grupo em negociação (mesmo conglomerado "
        "prudencial). Quem tem situação sai das Contas da semana e da prospecção do e-mail"),
       ("Normas do BCB", "aba própria",
        "Resoluções CMN, BCB e Conjuntas e Instruções Normativas BCB dos últimos 35 dias (busca de "
        "normas do site do BCB). Produto Matera é palavra-chave na ementa — quando a ementa só diz "
        "'Altera a Resolução X', vale a ementa da X. Comunicados ficam de fora"),
       ("Radar no funil", "aba própria",
        "Cada conta que o e-mail mostrou (Contas da semana e gatilhos citados pelo nome) e o que o "
        "Salesforce diz hoje: virou oportunidade (criada até 180 dias depois do 1º e-mail), já estava "
        "em negociação, é cliente ou sem oportunidade. Correlação com data, não prova de causa"),
       ("Prazos sugeridos", "aba própria",
        "Datas futuras citadas no texto das normas dos últimos 35 dias (vigência, data-base, prazo), "
        "com o trecho. É rascunho: confira na norma antes de levar ao regulatorio.json"),
       ("Novidades", "Detectado em",
        "Data da execução que detectou o evento. A aba cobre desde o último e-mail ao time: se "
        "houve execução que não foi enviada (manual, ou semana que ficou só com o Operador), os "
        "eventos dela entram aqui com a data dela"),
       ("Série histórica", "aba própria",
        "Uma linha por execução gravada do radar. 'Nota de método' marca quando o RADAR mudou a "
        "forma de ler uma fonte — salto nessa linha não é movimento de mercado")]
)


# ---------------------------------------------------------------- excel

SEG_CORES = {"S1": "1F4E79", "S2": "2E75B6", "S3": "9DC3E6", "S4": "DEEBF7", "S5": "F2F2F2"}
COLS_MOEDA = {"Ativo total (R$ mi)", "Carteira de crédito (R$ mi)",
              "Patrimônio líquido (R$ mi)", "Lucro líquido (R$ mi)",
              "Ativo somado dos membros (R$ mi)", "Ativo YoY (%)", "Carteira YoY (%)",
              "Ativo há 1 ano (R$ mi)", "Clientes de crédito YoY (%)",
              "PJ micro e pequena (% da carteira PJ)", "Índice de Basileia (%)"}
COLS_INTEIRO = {"Chaves Pix (qtd)", "Clientes de crédito (qtd)"}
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

    def aba(nome, linhas, larguras=None, vazio=None):
        ws = wb.create_sheet(nome)
        if not linhas:
            ws["A1"] = vazio or "Fonte indisponível nesta atualização — rode o script novamente mais tarde."
            return
        cols = list(linhas[0].keys())
        ws.append(cols)
        for cell in ws[1]:
            cell.fill, cell.font = header_fill, header_font
            cell.alignment = Alignment(vertical="center")
        for l in linhas:
            ws.append([limpa(l[c]) for c in cols])
        if "Ficha" in cols:                  # a ficha tem 5 linhas na mesma célula
            j_ficha = cols.index("Ficha") + 1
            for i in range(2, ws.max_row + 1):
                ws.cell(row=i, column=j_ficha).alignment = Alignment(wrap_text=True, vertical="top")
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
    aba("Contas da semana", abas.get("contas") or [],
        {"Conta": 45, "Tipo": 30, "Por que agora": 55, "Gancho de abordagem": 60,
         "Por que este produto": 80, "Site": 30, "Ficha": 70, "Abertura sugerida": 80,
         "No e-mail desta semana": 30},
        vazio=abas.get("contas_vazio") or
              "Nenhuma conta com evento nos últimos 90 dias e pontuação mínima nesta execução "
              "(ver colunas 'Pontuação' e 'Eventos recentes' na aba Autorizadas).")
    aba("Gatilhos SDR", abas.get("gatilhos") or [],
        {"Gatilho": 38, "Novo desde o último e-mail": 16, "Conta": 45, "Fato": 80, "Fonte": 55,
         "Abertura sugerida": 80, "Site": 30},
        vazio="Nenhum gatilho nesta execução (ou fontes com problema — ver Leia-me).")
    aba("Calendário regulatório", abas.get("calendario") or [],
        {"Tema": 22, "Obrigação": 70, "Aplica a": 50, "Norma": 30, "Fonte": 60, "Nota": 50,
         "Novo desde o último e-mail": 16},
        vazio=abas.get("calendario_vazio"))
    aba("Prazos sugeridos", abas.get("sugeridos") or [],
        {"Norma": 30, "Data": 26, "Tipo de menção": 20, "Trecho": 110, "Link": 45},
        vazio="Nenhuma data futura nas normas dos últimos 35 dias com produto Matera.")
    aba("Normas do BCB", abas.get("normas") or [],
        {"Norma": 30, "Novo desde o último e-mail": 16, "No e-mail desta semana": 32,
         "Ementa": 90, "Produto Matera provável": 28, "Base da classificação": 60, "Link": 45},
        vazio=abas.get("normas_vazio"))
    if abas.get("funil"):
        aba("Radar no funil", abas["funil"],
            {"Conta": 45, "Como apareceu": 40, "Salesforce hoje": 26, "Resultado": 24})
    aba("Autorizadas", abas["autorizadas"],
        {"Nome": 55, "Site": 35, "E-mail": 32, "Porquê": 70, "Eventos recentes (180 d)": 50,
         "Modalidades de crédito (BCB)": 60, "OF APIs-chave": 60, "Nível dos indicadores": 30})
    aba("Novidades", abas["novidades"], {"Item": 60, "Detalhe": 70, "Detectado em": 14})
    aba("Em autorização", abas["processos"], {"Interessado": 55})
    aba("Fila de autorização", abas["fila"], {"Segmento pretendido": 50})
    aba("Conglomerados", abas["conglomerados"], {"Conglomerado (IF.data)": 45, "Membros": 90})
    aba("Migrações de segmento", abas["migracoes"], {"Nome": 60})
    aba("Série histórica", abas.get("serie") or [], {"Execução": 12, "Nota de método": 90},
        vazio="Sem execuções gravadas em historico\\ ainda.")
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
        *(m.get("crm_linhas") or []),
        *([m["normas_linha"]] if m.get("normas_linha") else []),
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
        "PONTUAÇÃO E CONTAS DA SEMANA: 'Produto mais aderente', 'Pontuação' (0-100) e 'Porquê'",
        "ordenam QUEM priorizar; os pesos ficam em codigo\\pontuacao.py e são heurística de",
        "marketing, não dado do BCB. A aba 'Contas da semana' junta pontuação e evento recente",
        "(últimos 90 dias). Os eventos vêm de TODAS as execuções gravadas, não só da última.",
        "",
        "INDICADORES DO IF.DATA (clientes de crédito, PJ micro e pequena, Basileia): quando a",
        "coluna 'Nível dos indicadores' diz 'Conglomerado prudencial', o número é do grupo",
        "inteiro, não da instituição da linha.",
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
        "  - Para o perfil (fora S1/S2), a pontuação e a ficha vale o segmento MAIS ALTO das",
        "    duas: quem acabou de subir no IF.data já conta pelo segmento novo.",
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
        f_juros = ex.submit(coleta_juros, hoje)

        entidades = f_entidades.result()
        if len(entidades) < MINIMOS["entidades"]:
            raise SystemExit(
                f"ERRO CRÍTICO: cadastro de entidades veio com {len(entidades)} registros "
                f"(esperado >= {MINIMOS['entidades']}). Planilha NÃO gerada. Tente mais tarde.")

        ifdata, db_ifdata = f_ifdata.result()
        ifdata_bruto = ifdata        # completa_conglomerados devolve lista nova, não altera esta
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
        f_ind = ex.submit(coleta_indicadores_ifdata, db_ifdata)
        # trimestre anterior do cadastro: troca de conglomerado/líder (gatilho de mudança de grupo)
        f_ifd_ant = (ex.submit(_fetch_ifdata_cadastro, _tri_anterior(db_ifdata))
                     if db_ifdata != "indisponível" else None)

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
        ind_atual, ind_ano_ant = f_ind.result()
        ifd_ant_rows = (f_ifd_ant.result() if f_ifd_ant else None) or []
        juros_atuais, juros_novas, _juros_info = f_juros.result()


    ativas = checa("ativas", entidades_ativas(entidades),
                   "Autorizadas (após o filtro de situação)")
    # depois do checa("ativas"): o contrato das entidades também pode suspender as autorizadas
    perfis = verifica_contratos({
        "entidades": entidades, "cooperativas": coops, "ifdata": ifdata_bruto,
        "valores": BRUTOS.get("valores") or [], "processos": processos,
        "contatos": BRUTOS.get("contatos") or [], "pix": pix_rows,
        "chaves": BRUTOS.get("chaves") or [], "openfinance": of_rows,
        "seg_oficial": seg_oficial})
    coops_info = {}
    for c in coops:
        if c.get("descricaoTipoSituacaoPessoaJuridica") in SITUACOES_AUTORIZADAS:
            raiz = cnpj8_de(c.get("codigoCNPJ8"), c.get("codigoCNPJ14"))
            if raiz:
                coops_info[raiz] = {"tipo": (c.get("descricaoTipoCooperativa") or "").replace("\x96", "–"),
                                    "classe": c.get("descricaoClasseCooperativa") or "",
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
    of_diag = []
    of_det = openfinance_detalhe.papeis_e_apis(of_rows, diagnostico=of_diag, hoje=hoje)
    if of_rows and len(of_diag) > len(of_rows) * 0.1:
        aviso(f"Open Finance: {len(of_diag)} organizações descartadas no detalhe de papéis/APIs "
              f"(ex.: {of_diag[0]}) — o formato do diretório pode ter mudado.")
    indicadores = ifdata_indicadores.indicadores_por_instituicao(ind_atual, ind_ano_ant, ifdata)
    pedidos_licenca = pedidos_de_nova_licenca(
        processos, {l["CNPJ raiz"]: l["Tipo de entidade (BCB)"] for l in autorizadas if l["CNPJ raiz"]})
    autorizadas, sistema_por_cnpj = enriquece_autorizadas(
        autorizadas, of_cnpjs=of_cnpjs, of_det=of_det, indicadores=indicadores,
        juros_atuais=juros_atuais, juros_novas=juros_novas, pedidos_licenca=pedidos_licenca)
    proc = monta_processos(processos)
    pix_linhas = monta_pix(pix_rows, cnpjs_ativas, chaves)
    of_linhas = monta_openfinance(of_rows, cnpjs_ativas, of_det)
    regimes = monta_regimes_especiais(entidades)
    coop_linhas = monta_cooperativas(coops, por_cnpj8, por_cod)

    # SAUDE é preenchido por checa() e cobre mínimo absoluto E queda relativa ao histórico
    if FALHAS_REDE and any(v is False for v in SAUDE.values()):
        aviso("Diagnóstico de rede desta execução: "
              + "; ".join(f"{h}: {c}" for h, c in sorted(FALHAS_REDE.items()))
              + ". Rode de novo mais tarde; se persistir, mostre esta linha a quem mantém o radar.")
    fontes_ok = {f: SAUDE.get(f, True) for f in
                 ("seg_oficial", "ifdata", "processos", "pix", "openfinance", "chaves",
                  "contatos", "valores", "entidades", "ativas", "juros", "indicadores",
                  "cooperativas")}
    # IF.data que RECUOU de trimestre (o mais recente não respondeu): comparar 202512 com o
    # 202606 da execução anterior publicaria migrações de segmento ao contrário, e a volta
    # republicaria as já anunciadas. Gravar a fonte como não comparável fecha os dois lados.
    melhor_db = str(VOLUMES_ANTERIORES.get("_db_ifdata") or "")
    if db_ifdata != "indisponível" and melhor_db and db_ifdata < melhor_db:
        fontes_ok["ifdata"] = False
    volumes = dict(VOLUMES_ANTERIORES)
    for fonte, n in (("seg_oficial", len(seg_oficial)), ("ifdata", n_ifdata_bruto),
                     ("processos", len(processos)), ("pix", len(pix_rows)),
                     ("openfinance", len(of_rows)), ("chaves", len(chaves)),
                     ("contatos", len(contatos)), ("entidades", len(entidades)),
                     ("ativas", len(ativas)), ("cooperativas", len(coops))):
        # só a execução sadia atualiza a referência — ou a que aceitou o patamar novo
        if SAUDE.get(fonte, True) or fonte in ACEITOS:
            volumes[fonte] = n
    if db_ifdata != "indisponível":
        volumes["_db_ifdata"] = max(str(VOLUMES_ANTERIORES.get("_db_ifdata") or ""), db_ifdata)
    volumes["_pendente"] = dict(PENDENTES)     # só sobrevive se a queda se repetir
    volumes["_perfis"] = perfis                # contratos: a referência da próxima execução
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
    for k, v in estado["autorizadas"].items():
        if k in sistema_por_cnpj:
            v["sistema"] = sistema_por_cnpj[k]
    # gravados para o diff da PRÓXIMA execução (a primeira com eles não gera evento)
    estado["of_familias"] = {c: d.get("familias") or [] for c, d in of_det.items()}
    if SAUDE.get("juros"):
        estado["juros_novas"] = {c: {juros_modalidades._sem_acento(r): r for r in sorted(v)}
                                 for c, v in juros_novas.items()}
    anterior = carrega_estado_anterior(hoje)
    # memória de "visto por último em" (12 meses): impede que uma API ou modalidade que some
    # por uma semana e volta seja anunciada de novo como novidade
    corte_mem = (hoje - dt.timedelta(days=365)).isoformat()

    def memoria(chave, atuais_por_cnpj, fonte_ok):
        mem = {c: {k: d for k, d in v.items() if d >= corte_mem}
               for c, v in ((anterior or {}).get(chave) or {}).items()}
        if fonte_ok:
            for c, itens in atuais_por_cnpj.items():
                for k in itens:
                    mem.setdefault(c, {})[k] = hoje.isoformat()
        return {c: v for c, v in mem.items() if v}
    estado["of_familias_vistas"] = memoria(
        "of_familias_vistas", {c: d.get("familias") or [] for c, d in of_det.items()},
        fontes_ok.get("openfinance"))
    estado["juros_vistas"] = memoria(
        "juros_vistas", {c: [juros_modalidades._sem_acento(m) for m in v] for c, v in juros_atuais.items()},
        SAUDE.get("juros"))
    ja_autorizadas = set()
    for e_h in carrega_estados():
        if e_h.get("data", "") < hoje.isoformat():
            ja_autorizadas |= set(e_h.get("autorizadas") or {})
    if anterior:
        # situação de quem saiu do cadastro de autorizadas: sem ela, o replay do histórico
        # classificaria "cadastro do BCB inconsistente" como saída (35 contra 31 em 30/11)
        sit = {cnpj8_de(e.get("codigoCNPJ8"), e.get("codigoCNPJ14")):
               e.get("descricaoTipoSituacaoPessoaJuridica") or "?" for e in entidades}
        estado["situacao_saidas"] = {c: sit[c] for c in
                                     set(anterior.get("autorizadas") or {}) - set(estado["autorizadas"])
                                     if c in sit}
    novidades, encerrados_novos = monta_novidades(estado, anterior, entidades, fontes_ok, hoje,
                                                  ja_autorizadas=ja_autorizadas)
    HIST_DIR.mkdir(exist_ok=True)
    (HIST_DIR / f"estado-{hoje.isoformat()}.json").write_text(
        json.dumps(estado, ensure_ascii=False), encoding="utf-8")
    encerrados = registra_encerrados(encerrados_novos)
    fila = monta_fila(processos, encerrados, hoje)
    conglomerados = monta_conglomerados(ativas, por_cnpj8, por_cod, valores)

    # histórico do radar: eventos em janela fixa, pontuação, contas da semana e série
    estados = carrega_estados()
    replay = replay_novidades(estados)
    janela = eventos_janela(replay, hoje, 180)
    suspensa = ""
    if db_ifdata == "indisponível" or not SAUDE.get("ifdata", True):
        suspensa = "IF.data indisponível ou incompleto (sem segmento, conglomerado e porte)"
    elif not SAUDE.get("valores", True):
        suspensa = "valores do IF.data incompletos (porte financeiro faltando)"
    if suspensa:
        aviso(f"Pontuação e Contas da semana suspensas nesta execução: {suspensa}. Rode de "
              f"novo mais tarde.")
    autorizadas, scores, eventos_por_cnpj = pontua_autorizadas(
        autorizadas, janela=janela, pedidos_licenca=pedidos_licenca, migracoes=migracoes,
        pix_map=pix_map, juros_novas=juros_novas, hoje=hoje,
        pix_ok=bool(SAUDE.get("pix", True) and pix_rows),
        chaves_ok=bool(SAUDE.get("chaves", True) and chaves),
        teto_crescimento=cfg_num("crescimento_maximo_plausivel_pct", 10, 100000),
        suspensa=suspensa)
    # quem já é cliente ou está em negociação (exportações do Salesforce na pasta crm\, fora do
    # git): sai das Contas da semana, dos gatilhos do e-mail e do PARA AÇÃO (crm_salesforce.py)
    crm = crm_salesforce.le_crm(OUT_DIR, hoje)
    for p in crm["problemas"]:
        aviso(f"Salesforce: {p}")
    situacao_crm = crm_salesforce.situacoes(crm["situacao"], autorizadas) if crm["situacao"] else {}
    autorizadas = [memoria_email.com_coluna(l, "Pontuação", crm_salesforce.COLUNA,
                                            situacao_crm.get(l["CNPJ raiz"], "")) for l in autorizadas]
    contas = [] if suspensa else pontuacao.contas_da_semana(autorizadas, scores, eventos_por_cnpj, hoje)
    contas_vazio = (f"Contas da semana suspensas nesta execução: {suspensa}. Rode de novo mais tarde."
                    if suspensa else "")

    def sistema_de(cnpj, nome):
        if cnpj in sistema_por_cnpj:
            return sistema_por_cnpj[cnpj]
        s_ant = ((anterior or {}).get("autorizadas") or {}).get(cnpj, {}).get("sistema")
        return s_ant if s_ant is not None else sistemas_coop.sistema_cooperativo(nome)
    serie = serie_historica(estados, replay, sistema_de=sistema_de)
    melhor = {c: pontuacao.melhor_produto(sc)[:2] for c, sc in scores.items()}

    # gatilhos para o SDR: fato + fonte + abertura sugerida. Os que dependem de segmento,
    # porte e conglomerado só saem com o IF.data sadio (mesma regra da pontuação).
    regs, probs_reg = regulatorio.carrega(OUT_DIR / "codigo" / "regulatorio.json")
    for p in probs_reg:
        aviso(p)
    idade_reg = regulatorio.dias_desde_revisao(regs, hoje)
    if regs and isinstance(idade_reg, int) and idade_reg > regulatorio.DIAS_PARA_REVISAR:
        aviso(f"regulatorio.json revisado há {idade_reg} dias — confira se surgiram prazos novos "
              f"antes de usar o calendário regulatório.")
    por_cnpj_aut = {l["CNPJ raiz"]: l for l in autorizadas if l["CNPJ raiz"]}
    periodos = (_juros_info or {}).get("periodos_recentes") or []
    periodo_juros = (f"semanas de {min(p['inicio'] for p in periodos)} a {max(p['fim'] for p in periodos)}"
                     if periodos else "semanas mais recentes")
    gat = []
    if not suspensa:
        gat += gatilhos.subiu_de_segmento(autorizadas, migracoes, hoje, regulatorio.regras_segmento(regs),
                                          regulatorio.tipos_regulados(regs))
        gat += gatilhos.cooperativas_de_porte(autorizadas, db_ifdata)
        if fontes_ok.get("ifdata") and ifd_ant_rows:
            ifd_ant = {str(r["CodInst"]).zfill(8): r for r in ifd_ant_rows
                       if r.get("Td") == "I" and str(r.get("CodInst") or "").isdigit()}
            gat += gatilhos.mudanca_de_grupo(
                autorizadas, por_cnpj8, ifd_ant, nomes_congl, db_ifdata, _tri_anterior(db_ifdata),
                eventos_janela(replay, hoje, 180, categorias=("Mudou de razão social",)))
        if SAUDE.get("pix", True) and pix_rows:
            gat += gatilhos.pix_indireto_grande(autorizadas, pix_map, db_pix, db_chaves)
        if SAUDE.get("juros"):
            gat += gatilhos.ondas_de_credito(autorizadas, juros_atuais, juros_novas, periodo_juros)
    if SAUDE.get("processos", True) and processos:
        ligados = pedidos_com_nome_de_licenciada(
            [{"Item": p.get("NomeInteressado") or ""} for p in processos if not _eh_pessoa_fisica(p)], estado)
        gat += gatilhos.pedidos_em_analise(processos, estados, _eh_icp, fit_matera, _nome_interessado,
                                           _eh_pessoa_fisica, ligados, db_processos, SEGMENTO_SPSAV)
    if fontes_ok.get("entidades") and fontes_ok.get("ativas"):
        gat += gatilhos.consolidacao_cooperativas(estados, hoje, set(estado["autorizadas"]), sistema_de)
    gat = [memoria_email.com_coluna(g, "Conta", crm_salesforce.COLUNA,
                                    situacao_crm.get(g.get("CNPJ raiz") or "", "")) for g in gat]
    contas = gatilhos.enriquece_contas(contas, por_cnpj_aut, eventos_por_cnpj, db_ifdata,
                                       cfg_num("crescimento_maximo_plausivel_pct", 10, 100000))
    calend = regulatorio.calendario(autorizadas, hoje, regs) if regs else []
    normas, normas_problema = normas_bcb.busca(fetch_json, hoje)       # normas novas do BCB
    if normas_problema:
        aviso(f"Normas do BCB: {normas_problema}")

    # o e-mail de segunda mostra o que mudou desde o ÚLTIMO E-MAIL ao time (memoria_email):
    # a aba Novidades e o resumo somam as execuções que o time não recebeu, e contas,
    # gatilhos e prazos ganham a coluna que diz se vão ao e-mail
    base_email = memoria_email.le_ultimo_envio(OUT_DIR, hoje)
    inter = memoria_email.execucoes_intermediarias(replay, base_email, hoje)
    novidades = junta_novidades(novidades, inter, hoje, (base_email or {}).get("data", ""))
    plano = memoria_email.planeja(contas, eventos_por_cnpj, gat, calend, base_email, hoje,
                                  normas=normas, normas_ok=not normas_problema)
    contas, gat, calend = plano["contas"], plano["gatilhos"], plano["calendario"]
    normas = normas_bcb.marca_email(plano["normas"], memoria_email.COL_NOVO)
    clientes_sinal = crm_salesforce.sinais_em_clientes(
        autorizadas, situacao_crm, eventos_por_cnpj, gat, (base_email or {}).get("data"), hoje,
        memoria_email.COL_NOVO)
    dono_de = crm_salesforce.donos(crm)
    for c in clientes_sinal:
        c["Dono"] = dono_de.get(c["CNPJ raiz"], "")
    # risco em cliente/negociação (liquidação, cancelamento, troca de grupo...) para quem cuida
    alertas_crm = (crm_salesforce.alertas_em_clientes(novidades, gat, situacao_crm, dono_de,
                                                      memoria_email.COL_NOVO) if situacao_crm else [])
    faxina_crm = {}
    if crm["ativo"] and crm["situacao"]:        # crm\faxina-salesforce.xlsx, só para o Operador
        em_processo = {re.sub(r"\D", "", str(p.get("CNPJInteressado") or ""))[:8] for p in (processos or [])}
        try:
            faxina_crm = crm_salesforce.faxina(crm, autorizadas, estados, em_processo, OUT_DIR)
        except OSError as e:
            aviso(f"Salesforce: faxina não gravada em crm\\ ({e.__class__.__name__}) — o arquivo está aberto?")
    # o radar no funil: o que o e-mail mostra e se virou oportunidade no Salesforce
    nomeados = funil_radar.gatilhos_nomeados(gat, bool(base_email), memoria_email.COL_NOVO)
    mostradas_email = funil_radar.mostradas(contas, nomeados, memoria_email.COL_CONTA, memoria_email.no_email)
    funil_linhas, funil_resumo = funil_radar.avalia(OUT_DIR, crm, situacao_crm, hoje,
                                                    crm_salesforce.CLIENTE, crm_salesforce.OPORTUNIDADE)
    # prazos citados no texto das normas, para confirmar antes de entrar no calendário
    sugeridos, probs_sug = ((normas_bcb.prazos_sugeridos(fetch_json, normas, hoje, OUT_DIR, regs))
                            if normas and not normas_problema else ([], []))
    for p in probs_sug:
        aviso(f"Normas do BCB: {p}")
    data_ref, estado_ref = (anterior or {}).get("data", ""), anterior
    if base_email:
        data_ref = base_email["data"]
        estado_ref = next((e for e in estados if e.get("data") == data_ref), anterior)

    REL_DIR.mkdir(exist_ok=True)
    resumo = REL_DIR / f"novidades-{hoje.isoformat()}.txt"
    escreve_resumo(resumo, novidades, hoje,
                   anterior_data=data_ref, serie=serie, contas=contas,
                   linhas_aut=autorizadas, melhor_por_cnpj=melhor, estado=estado,
                   anterior=estado_ref, sistema_de=sistema_de, pontuacao_suspensa=suspensa,
                   gatilhos_sdr=gat, calendario=calend, ref_email=bool(base_email),
                   intermediarias=[d for d, _ in inter], situacao_crm=situacao_crm,
                   clientes_sinal=clientes_sinal,
                   crm_aviso="; ".join(crm["problemas"]) if crm["ativo"] else "",
                   normas=normas, normas_problema=normas_problema, alertas_crm=alertas_crm,
                   funil_resumo=funil_resumo,
                   n_sugeridos=sum(1 for s in sugeridos if s["_nova"] and s["Já no calendário"] == "não"))
    memoria_email.grava_plano(resumo, plano, hoje, [d for d, _ in inter], mostradas=mostradas_email)

    meta = {
        "gerado_em": dt.datetime.now().strftime("%d/%m/%Y %H:%M"),
        "data_iso": hoje.isoformat(),      # o e-mail só anexa o dashboard da MESMA execução
        "crm_linhas": crm_salesforce.resumo_leiame(crm) + (
            [f"Faxina do Salesforce: {sum(faxina_crm.values())} pendência(s) em crm\\"
             f"{crm_salesforce.ARQ_FAXINA} — " + "; ".join(f"{k}: {v}" for k, v in faxina_crm.items())
             + " (arquivo só para o Operador: fora do e-mail e do anexo)"] if faxina_crm else []) + (
            [f"Radar no funil: {_qtd(funil_resumo['mostradas'], 'conta mostrada', 'contas mostradas')} "
             f"pelo e-mail desde "
             f"{funil_resumo['desde'][8:10]}/{funil_resumo['desde'][5:7]}/{funil_resumo['desde'][:4]}, "
             f"{_qtd(funil_resumo['viraram'], 'virou', 'viraram')} oportunidade depois (aba Radar no funil)"]
            if funil_resumo else []),
        "normas_linha": (f"Normas do BCB: busca de normas indisponível ({normas_problema})"
                         if normas_problema else
                         f"Normas do BCB: {len(normas)} normas dos últimos {normas_bcb.DIAS_JANELA} dias "
                         f"(Resoluções CMN/BCB/Conjuntas e Instruções Normativas; busca de normas do site)"),
        "ref_novidades": (f"desde o e-mail de {dt.date.fromisoformat(data_ref).strftime('%d/%m/%Y')}"
                          if base_email else "desde a última execução"),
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
        "contas": contas, "serie": serie, "contas_vazio": contas_vazio,
        "gatilhos": gat, "calendario": calend, "normas": normas_bcb.para_aba(normas),
        "funil": funil_linhas, "sugeridos": [{c: s[c] for c in normas_bcb.COLUNAS_PRAZOS} for s in sugeridos],
        "normas_vazio": ("Busca de normas do BCB indisponível nesta execução: " + normas_problema
                         if normas_problema else "Nenhuma norma do BCB nos últimos 35 dias."),
        "calendario_vazio": ("regulatorio.json não encontrado na pasta codigo\\ — o calendário "
                             "regulatório fica de fora." if regs is None else
                             "Nenhum prazo regulatório futuro no regulatorio.json."),
        "processos": proc, "fila": fila, "conglomerados": conglomerados,
        "migracoes": migracoes, "pix": pix_linhas, "openfinance": of_linhas,
        "regimes": regimes, "coops": coop_linhas, "seg_oficial": seg_oficial,
        "nao_cruzados": nao_cruzados,
    }, meta)
    dash = OUT_DIR / "dashboard-bacen.html"
    escreve_dashboard(dash, autorizadas, proc, pix_linhas, of_linhas, regimes,
                      migracoes, novidades, fila, meta, contas=contas, serie=serie,
                      contas_vazio=contas_vazio, gatilhos_sdr=gat, calendario=calend)

    # cópia do IF.data para ensaio (codigo/ferramentas/ensaio_ifdata.py): renova sozinha
    # quando chega trimestre novo — foi o que permitiu validar o radar na queda de 30/11
    if (db_ifdata != "indisponível" and fontes_ok.get("ifdata") and SAUDE.get("valores", True)
            and db_ifdata > copia_ifdata.data_base_da_copia(OUT_DIR)):
        _ok_copia, msg_copia = copia_ifdata.congela(OUT_DIR, db_ifdata, fetch_json, OLINDA,
                                                    _fetch_ifdata_cadastro)
        print(f"  {msg_copia}")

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
    print(f"   Contas da semana: {len(contas)} (aba 'Contas da semana')")
    if AVISOS:
        print(f"   ATENCAO: {len(AVISOS)} aviso(s) — ver aba Leia-me.")
    return {"planilha": saida, "contas": len(contas), "suspensa": suspensa,
            "fontes_com_problema": sorted(f for f, ok in fontes_ok.items() if not ok),
            "avisos": list(AVISOS)}


# ---------------------------------------------------------------- execução agendada e e-mail

NOME_TAREFA = "Radar BACEN Semanal"
HORARIO_AGENDADO = "11:00"         # segunda; o clipping roda às 10:00
ROTULO_FONTE = {
    "seg_oficial": "lista oficial de segmentação", "ifdata": "IF.data", "processos":
    "processos de autorização", "pix": "participantes do Pix", "openfinance": "Open Finance",
    "chaves": "chaves Pix", "contatos": "contatos (site/e-mail)", "valores": "valores do IF.data",
    "entidades": "cadastro de entidades", "ativas": "cadastro de autorizadas",
    "juros": "taxas de juros", "indicadores": "indicadores do IF.data",
    "cooperativas": "cadastro de cooperativas",
}


@contextmanager
def trava_execucao(espera_max=900):
    """Uma execução por vez: a manual e a agendada gravam o mesmo histórico. Se uma já estiver
    rodando, a outra espera até 15 min."""
    HIST_DIR.mkdir(exist_ok=True)
    arq = open(HIST_DIR / ".execucao.trava", "a+b")
    try:
        import msvcrt
    except ImportError:                      # fora do Windows: sem trava
        msvcrt = None
    inicio = time.time()
    while msvcrt:
        try:
            arq.seek(0)
            msvcrt.locking(arq.fileno(), msvcrt.LK_NBLCK, 1)
            break
        except OSError:
            if time.time() - inicio > espera_max:
                arq.close()
                raise SystemExit("Outra execução do Radar BACEN está em andamento há mais de "
                                 "15 minutos — tente de novo mais tarde.")
            time.sleep(10)
    try:
        yield
    finally:
        if msvcrt:
            try:
                arq.seek(0)
                msvcrt.locking(arq.fileno(), msvcrt.LK_UNLCK, 1)
            except OSError:
                pass
        arq.close()


def _conta_ses():
    return (CONFIG.get("conta_ses") or "").strip() or envio_email.conta_ses_padrao()


# ---------------------------------------------------------------------------- portão de qualidade
# Antes do e-mail ao time, a bateria de testes roda sobre a planilha DESTA execução. Testes que
# conferem amostra contra a fonte AO VIVO (internet) não seguram o envio: a falha deles pode ser só
# a API do BCB fora do ar, ou mudando entre a geração e o teste. Os demais olham só os arquivos
# gerados: se um deles falhar, o e-mail vai só para o Operador, com o motivo. Teste novo que
# consulte a internet entra nesta lista (o teste I10 confere que os códigos existem).
TESTES_QUE_USAM_INTERNET = frozenset({"B3", "C1", "C2", "C3", "C4", "C5", "D7", "E11", "G7", "G8",
                                      "G12", "H7", "J1", "J5"})
TEMPO_MAX_TESTES = 1800          # segundos (a bateria leva de 3 a 5 minutos)


def avalia_bateria(saida):
    """Saída do testes_validacao.py -> (ok, motivo, falhas que seguram o envio, falhas ao vivo)."""
    if "RESULTADO:" not in (saida or ""):
        return False, "a bateria de testes não terminou", [], []
    falhas = []
    for m in re.finditer(r"^\[FAIL\] ([A-Z]\d+[a-z]?)\b", saida, re.M):
        if m.group(1) not in falhas:
            falhas.append(m.group(1))
    seguram = [f for f in falhas if f not in TESTES_QUE_USAM_INTERNET]
    ao_vivo = [f for f in falhas if f in TESTES_QUE_USAM_INTERNET]
    if seguram:
        return False, f"teste de qualidade falhou: {', '.join(seguram)}", seguram, ao_vivo
    return True, ("testes de qualidade ok" + (f" (conferência ao vivo falhou em {', '.join(ao_vivo)}, "
                                              f"o que não segura o envio)" if ao_vivo else "")), [], ao_vivo


def portao_de_qualidade():
    """Roda a bateria sobre a planilha desta execução. -> (ok, motivo, saída). Nunca levanta. Se a
    bateria não terminar (rede caiu no meio, por exemplo), tenta mais uma vez."""
    import subprocess
    if getattr(sys, "frozen", False):          # o .exe não leva a bateria: a tarefa usa o Python
        return True, "testes de qualidade não rodam pelo .exe (a tarefa agendada usa o Python)", ""
    py = Path(sys.executable)
    if py.name.lower() == "pythonw.exe" and py.with_name("python.exe").exists():
        py = py.with_name("python.exe")        # pythonw não tem saída de texto confiável
    cmd = [str(py), "-I", "-X", "utf8", str(OUT_DIR / "codigo" / "testes_validacao.py")]
    saida, ok, motivo = "", False, "a bateria de testes não rodou"
    for _tentativa in (1, 2):
        try:
            r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace",
                               timeout=TEMPO_MAX_TESTES, cwd=str(OUT_DIR), stdin=subprocess.DEVNULL,
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            saida = (r.stdout or "") + (r.stderr or "")
        except subprocess.TimeoutExpired:
            saida = f"a bateria passou de {TEMPO_MAX_TESTES // 60} minutos"
        except OSError as e:
            saida = f"não foi possível rodar a bateria: {e.__class__.__name__}: {e}"
        ok, motivo, _seguram, _ao_vivo = avalia_bateria(saida)
        if "RESULTADO:" in saida:              # terminou: vale o resultado (teste que falhou não se repete)
            break
    return ok, motivo, saida


def executa_agendado():
    """Toda segunda: roda o radar e envia o e-mail. Semana com fonte com problema (ou com a
    pontuação suspensa) vai SÓ para o Operador, com o motivo; execução que falhou vira
    alerta para o Operador. Tudo fica em historico\\execucoes-agendadas.log."""
    global CONFIG
    HIST_DIR.mkdir(exist_ok=True)
    log = open(HIST_DIR / "execucoes-agendadas.log", "a", encoding="utf-8", errors="replace")
    sys.stdout = sys.stderr = log           # roda sem janela: o log é o único registro
    print(f"\n===== Execução agendada {dt.datetime.now().strftime('%d/%m/%Y %H:%M')} =====")
    try:
        with trava_execucao():
            resultado = main()
            # portão de qualidade ainda sob a trava: nenhuma execução manual troca os arquivos no meio
            ok_q, motivo_q, saida_q = portao_de_qualidade()
    except BaseException as e:              # noqa: BLE001 - inclusive SystemExit do gerador
        import traceback
        traceback.print_exc()
        CONFIG = CONFIG or carrega_config()
        causa = str(e) if isinstance(e, SystemExit) else f"{e.__class__.__name__}: {e}"
        linhas = [f"Motivo: {causa}",
                  "Nada foi enviado ao time nesta segunda. Rode pelo atalho mais tarde; se "
                  "persistir, mostre esta mensagem a quem mantém o radar."]
        if FALHAS_REDE:
            linhas.insert(1, "Rede: " + "; ".join(f"{h}: {c}" for h, c in sorted(FALHAS_REDE.items())))
        ok, msg = envio_email.alerta_operador(OUT_DIR, _conta_ses(),
                                              "A execução agendada do Radar BACEN falhou", linhas)
        print(f"Alerta ao Operador: {msg}")
        log.flush()
        return 1
    problemas = [ROTULO_FONTE.get(f, f) for f in resultado["fontes_com_problema"]]
    motivos = ([f"fonte com problema: {', '.join(problemas)}"] if problemas else []) + \
              ([f"pontuação suspensa ({resultado['suspensa']})"] if resultado["suspensa"] else [])
    print(f"Portão de qualidade: {motivo_q}")
    if not ok_q:
        # o detalhe de cada teste que falhou fica só neste log (pode citar conta ou cliente)
        print("\n".join(l for l in saida_q.splitlines() if l.startswith("[FAIL]")) or saida_q[-3000:])
        motivos.append(f"{motivo_q} (detalhe em historico\\execucoes-agendadas.log)")
    ok, msg = envio_email.envia_radar(OUT_DIR, _conta_ses(), so_operador=bool(motivos),
                                      motivo="; ".join(motivos))
    print(("Só para o Operador — " + "; ".join(motivos) + ". " if motivos else "") + msg)
    log.flush()
    return 0 if ok else 2


def envia_manual(teste=False, simular=False):
    """--enviar: a última planilha para a lista (ex.: depois de conferir uma semana que ficou
    só com o Operador). --testar-email: só para o Operador. --simular: monta e não envia."""
    global CONFIG
    CONFIG = carrega_config()
    ok, msg = envio_email.envia_radar(OUT_DIR, _conta_ses(), so_operador=teste, teste=teste,
                                      simular=simular)
    print(msg)
    return 0 if ok else 1


def agenda(remover=False):
    """--agendar / --desagendar: a tarefa semanal no Agendador do Windows."""
    import subprocess
    if remover:
        r = subprocess.run(["schtasks", "/Delete", "/F", "/TN", NOME_TAREFA],
                           capture_output=True, text=True)
        print(f"{NOME_TAREFA}: {'removida' if r.returncode == 0 else 'não encontrada'}")
        return 0
    if getattr(sys, "frozen", False):
        comando = f'"{sys.executable}" --agendado'
    else:
        py = Path(sys.executable)
        pyw = py.with_name("pythonw.exe")     # sem janela de console às 11h de segunda
        comando = f'"{pyw if pyw.exists() else py}" "{Path(__file__).resolve()}" --agendado'
    r = subprocess.run(["schtasks", "/Create", "/F", "/TN", NOME_TAREFA, "/TR", comando,
                        "/SC", "WEEKLY", "/D", "MON", "/ST", HORARIO_AGENDADO],
                       capture_output=True, text=True)
    if r.returncode != 0:
        print(f"Falha ao agendar: {r.stderr.strip()}")
        return 1
    # computador desligado no horário: roda assim que ligar (como o clipping). Na bateria
    # também: o padrão do Windows pula a execução — a de 14/12/2026 não rodou por isso
    r2 = subprocess.run(["powershell", "-NoProfile", "-Command",
                         f"Set-ScheduledTask -TaskName '{NOME_TAREFA}' -Settings "
                         "(New-ScheduledTaskSettingsSet -StartWhenAvailable "
                         "-AllowStartIfOnBatteries -DontStopIfGoingOnBatteries "
                         "-ExecutionTimeLimit (New-TimeSpan -Hours 2))"],
                        capture_output=True, text=True)
    if r2.returncode != 0:
        print(f"Aviso: tarefa criada, mas não consegui ajustar 'rodar assim que ligar' e 'rodar "
              f"na bateria': {(r2.stderr or r2.stdout).strip()[:200]}")
    print(f"Agendada: '{NOME_TAREFA}', toda segunda às {HORARIO_AGENDADO} (ou assim que o "
          f"computador ligar). Envia para destinatarios.xlsx; semana com fonte com problema vai "
          f"só para o Operador. Log: historico\\execucoes-agendadas.log")
    return 0


if __name__ == "__main__":
    _args = sys.argv[1:]
    if "--agendado" in _args:
        sys.exit(executa_agendado())
    if "--agendar" in _args or "--desagendar" in _args:
        sys.exit(agenda(remover="--desagendar" in _args))
    if "--enviar" in _args or "--testar-email" in _args:
        sys.exit(envia_manual(teste="--testar-email" in _args, simular="--simular" in _args))
    try:
        with trava_execucao():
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
