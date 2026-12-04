"""Contrato declarativo por fonte: transforma mudança SILENCIOSA da fonte em aviso.

Por que existe: a checagem de volume do gerador (checa) só conta linhas. Os quatro
problemas reais que o radar já teve passaram por ela calados:
  - o BCB tirou os registros Td='C' do IfDataCadastro (out-nov/2026) e só percebemos
    pelo volume, semanas depois;
  - o rótulo "Carteira de Crédito" se chamava "Carteira de Crédito Classificada" até
    202412: com o rótulo antigo, 0 de 1.585 instituições teriam a carteira lida, com o
    mesmo número de linhas;
  - DataProtocolo dos processos passou a vir vazio em 287 de 288 (desde 2026-03; até
    2026-02 vinha preenchido em 99%);
  - a lista oficial S1-S5 pode perder um segmento inteiro sem mexer no volume
    (S1+S2 são 16 de 1.260 nomes: queda de 1,3%, abaixo da tolerância de 10%).

O contrato de cada fonte diz o que o gerador PRECISA que continue verdade:
  campos     - campos que o gerador lê (têm de existir), com taxa mínima de
               preenchimento e formato quando um valor fora do formato quebra o
               cruzamento em silêncio (ex.: CNPJ raiz com 14 dígitos não casa com nada);
  dominios   - valores que precisam aparecer (situação "Autorizada em Atividade",
               rótulos do IF.data, S1..S5) e, quando o domínio é fechado, valores novos
               que o gerador não sabe tratar;
  grupos     - contagens por grupo que não podem despencar contra a execução anterior
               (ex.: nomes por segmento na lista oficial).

Interface:
    verifica_contrato(fonte, rows, referencia=None) -> (avisos, perfil)

    avisos: list[str] em PT-BR, já específicas ("IF.data valores (Resumo): o valor
            'Carteira de Crédito' sumiu de NomeColuna — ..."). Lista vazia = contrato ok.
    perfil: dict JSON-serializável para guardar e passar como `referencia` na próxima
            execução. Só contém contagens e taxas (nunca nomes de instituição nem dado
            pessoal). Quando um grupo ou campo despenca, o perfil GUARDA O VALOR ANTIGO
            como referência e marca o novo como pendente: se o mesmo patamar se repetir
            na execução seguinte, é aceito como novo normal (mesma regra do checa() do
            gerador). Sem isso, uma fonte quebrada avisaria uma vez e depois viraria a
            nova referência em silêncio.

Módulo autocontido: só biblioteca padrão. Não faz rede (as linhas vêm de quem chama).
"""

import re
from collections import Counter

VERSAO_PERFIL = 1

# Queda de preenchimento (em pontos percentuais) que vira aviso contra a execução
# anterior. DataProtocolo foi de 99,4% (2026-02) para 0,6% (2026-03): queda de ~99 pp.
# Flutuação normal medida em 15 meses de processos: CNPJInteressado entre 56,6% e 77,8%,
# com a maior variação mês a mês de 6,8 pp. 25 pp fica longe do ruído e pega a quebra.
QUEDA_PREENCH_PP = 0.25

# Formato só é avaliado com amostra mínima: DataProtocolo hoje tem 1 valor preenchido
# em 288; um único valor estranho viraria "0% no formato" e alarme falso.
AMOSTRA_MIN_FORMATO = 10
FORMATO_MIN_PADRAO = 0.98

# Tolerância para aceitar um patamar pendente como novo normal (checa() usa 2%).
TOLERANCIA_PENDENTE = 0.05

# Limites de tamanho dos textos dos avisos (valores novos citados no aviso).
_MAX_VALORES_CITADOS = 5
_MAX_TAM_VALOR = 60
_MAX_GRUPOS_POR_DIMENSAO = 200

_AUTORIZADAS = ("Autorizada em Atividade", "Autorizada sem Atividade")

# Situações conhecidas no BcBase (EntidadesSupervisionadas + Cooperativas), medidas em
# 30/11/2026, mais as de regime especial que o gerador trata (SITUACOES_REGIME_ESPECIAL).
# Situação nova importa porque o gerador filtra por TEXTO: se "Autorizada sem Atividade"
# virar outra grafia, essas instituições somem da planilha sem nenhum volume mudar muito.
_SITUACOES_CONHECIDAS = {
    "Autorizada em Atividade", "Autorizada sem Atividade", "Cancelada/Encerrada",
    "Falta de integridade referencial na fonte", "Regime Especial Encerrado",
    "Regime Especial Encerrado por Decisão Judicial", "Em Liquidação Extrajudicial",
    "Em Falência", "Em Liquidação Ordinária", "Paralisada", "Em Intervenção",
    "Em Administração Especial Temporária", "Pendente de Validação",
}


def _e_autorizada(r):
    return r.get("descricaoTipoSituacaoPessoaJuridica") in _AUTORIZADAS


def _e_individual(r):
    return r.get("Td") == "I"


# ---------------------------------------------------------------------------------
# CONTRATOS
#
# Formato de cada fonte:
#   "rotulo":   nome usado nos avisos (o mesmo rótulo que o gerador usa no checa()).
#   "recorte":  (descrição, função linha->bool) opcional. Taxas de preenchimento,
#               formatos e grupos marcados com "recorte": True são medidos só nesse
#               subconjunto (ex.: só autorizadas — é o que vai para a planilha).
#   "recorte_min": tamanho mínimo do recorte; abaixo dele as medidas no recorte viram
#               ruído (2 CNPJ8 vazios em 15 linhas = "86,7% preenchido") e são puladas.
#   "campos":   {campo: {"uso": o que o gerador faz com ele,
#                        "falta": consequência se sumir (padrão: sai vazio),
#                        "min": taxa mínima de preenchimento (0-1) ou ausente,
#                        "formato": regex aplicada a str(valor) dos preenchidos,
#                        "formato_min": fração mínima no formato (padrão 0,98),
#                        "numerico": True se o gerador faz conta com o valor,
#                        "recorte": True para medir só no recorte,
#                        "sem_queda": True para não comparar preenchimento com a
#                                     execução anterior}}
#   "dominios": {campo: {"exigidos": {valor: consequência se sumir},
#                        "conhecidos": conjunto de valores que o gerador entende,
#                        "fechado": True -> valor fora de "conhecidos" vira aviso
#                                   (False -> só aparece como pista no aviso de
#                                   valor exigido que sumiu, ex.: rótulo renomeado),
#                        "cobertura": {"por": campo, "min": fração} -> cada valor
#                                   exigido tem de aparecer em ao menos essa fração
#                                   dos valores distintos de "por",
#                        "recorte": True}}
#   "grupos":   {nome da dimensão: {"campo": campo cujo valor é o grupo,
#                                   "queda": fração de queda que vira aviso,
#                                   "min_ref": grupos menores que isso na referência
#                                              não são comparados (ruído),
#                                   "somente": conjunto -> só esses grupos são comparados,
#                                   "recorte": True, "opcional": True -> ignora a
#                                   dimensão se o campo não existir em nenhuma linha}}
#   Grupos só usam campos de DOMÍNIO (tipo, segmento, situação): nunca nome de
#   instituição ou de pessoa — o perfil é gravado em disco.
# ---------------------------------------------------------------------------------
CONTRATOS = {
    "entidades": {
        "rotulo": "Cadastro de entidades (BcBase)",
        "recorte": ("autorizadas", _e_autorizada),
        # o gerador aborta abaixo de 1.500 autorizadas (MINIMOS["ativas"]); hoje são 1.740
        "recorte_min": 1500,
        "campos": {
            # 2 de 1.740 autorizadas vêm sem CNPJ8 em 30/11/2026 (99,9% preenchido)
            "codigoCNPJ8": {"uso": "é a chave (CNPJ raiz) de todos os cruzamentos",
                            "min": 0.98, "formato": r"^\d{8}$", "recorte": True},
            "codigoCNPJ14": {"uso": "é a segunda opção de CNPJ raiz e a coluna CNPJ",
                             "formato": r"^\d{14}$", "recorte": True},
            "nomeEntidadeInteresse": {"uso": "é o nome da instituição em todas as abas",
                                      "min": 0.99, "recorte": True},
            "siglaDaPessoaJuridica": {"uso": "alimenta a coluna Sigla e o cruzamento por sigla",
                                      "recorte": True},
            "nomeFantasia": {"uso": "alimenta a coluna Nome fantasia e o cruzamento por fantasia",
                             "recorte": True},
            # preenchida em 5.727 de 5.730 registros
            "descricaoTipoSituacaoPessoaJuridica": {
                "uso": "é o filtro de autorizadas — sem ele a planilha não é gerada",
                "min": 0.99},
            "descricaoTipoEntidadeSupervisionada": {
                "uso": "alimenta o tipo de entidade e o Fit Matera", "min": 0.98, "recorte": True},
            "descricaoNaturezaJuridica": {"uso": "alimenta a coluna Natureza jurídica",
                                          "min": 0.95, "recorte": True},
            "nomeDaUnidadeFederativa": {"uso": "alimenta a coluna UF", "min": 0.95, "recorte": True},
            "nomeDoMunicipio": {"uso": "alimenta a coluna Município", "min": 0.95, "recorte": True},
            "codigoIdentificadorBacen": {
                "uso": "é a chave do histórico para quem não tem CNPJ8", "min": 0.99},
        },
        "dominios": {
            "descricaoTipoSituacaoPessoaJuridica": {
                "exigidos": {"Autorizada em Atividade":
                             "o filtro de autorizadas casaria quase zero e a planilha não "
                             "seria gerada"},
                "conhecidos": _SITUACOES_CONHECIDAS, "fechado": True},
        },
        "grupos": {
            # tipo de licença entre as autorizadas: Cooperativa de Crédito 734, IP 198,
            # SCD 141... Renomear um tipo zera o grupo e apaga o Fit Matera dele.
            "tipo de entidade (autorizadas)": {
                "campo": "descricaoTipoEntidadeSupervisionada", "queda": 0.5, "min_ref": 10,
                "recorte": True},
            "situação": {"campo": "descricaoTipoSituacaoPessoaJuridica", "queda": 0.5,
                         "min_ref": 10},
        },
    },

    "cooperativas": {
        "rotulo": "Cadastro de cooperativas (BcBase)",
        "recorte": ("autorizadas", _e_autorizada),
        # 734 cooperativas autorizadas em 30/11/2026
        "recorte_min": 500,
        "campos": {
            "codigoCNPJ8": {"uso": "é a chave (CNPJ raiz) do cruzamento com as autorizadas",
                            "min": 0.98, "formato": r"^\d{8}$", "recorte": True},
            "codigoCNPJ14": {"uso": "é a segunda opção de CNPJ raiz e a coluna CNPJ",
                             "formato": r"^\d{14}$", "recorte": True},
            "descricaoTipoSituacaoPessoaJuridica": {"uso": "é o filtro de cooperativas ativas",
                                                    "min": 0.99},
            # 734 de 734 autorizadas com classe; categoria e tipo em 96,2%
            "descricaoClasseCooperativa": {
                "uso": "separa singular de central/confederação no Fit Matera",
                "min": 0.95, "recorte": True},
            "descricaoCategoriaCooperativa": {"uso": "alimenta a coluna Categoria da cooperativa",
                                              "min": 0.8, "recorte": True},
            "descricaoTipoCooperativa": {"uso": "alimenta a coluna Tipo da aba Cooperativas",
                                         "min": 0.8, "recorte": True},
            "nomeEntidadeInteresse": {"uso": "é o nome na aba Cooperativas", "min": 0.99,
                                      "recorte": True},
            "nomeFantasia": {"uso": "alimenta a coluna Nome fantasia", "recorte": True},
            "nomeDaUnidadeFederativa": {"uso": "alimenta a coluna UF", "min": 0.95, "recorte": True},
            "nomeDoMunicipio": {"uso": "alimenta a coluna Município", "min": 0.95, "recorte": True},
        },
        "dominios": {
            "descricaoTipoSituacaoPessoaJuridica": {
                "exigidos": {"Autorizada em Atividade":
                             "a aba Cooperativas e a classe/categoria das autorizadas sairiam vazias"},
                "conhecidos": _SITUACOES_CONHECIDAS, "fechado": True},
            # o Fit Matera compara a classe por igualdade de texto (FIT_COOP_CLASSE)
            "descricaoClasseCooperativa": {
                "exigidos": {"Singular": "nenhuma cooperativa seria classificada como singular",
                             "Central": "as centrais voltariam a aparecer como alvo de Core "
                                        "(o Fit Matera compara a classe pelo texto)"},
                "conhecidos": {"Singular", "Central", "Confederação"}, "fechado": True,
                "recorte": True},
        },
        "grupos": {
            "classe (autorizadas)": {"campo": "descricaoClasseCooperativa", "queda": 0.5,
                                     "min_ref": 10, "recorte": True},
        },
    },

    "ifdata": {
        "rotulo": "IF.data cadastro",
        "campos": {
            # CodInst: 8 dígitos nos individuais; 'C' + 7 dígitos nos conglomerados
            # (quando o BCB publicava Td='C')
            "CodInst": {"uso": "é a chave de tudo no IF.data", "min": 0.99,
                        "formato": r"^(\d{8}|C\d{7})$"},
            "Td": {"uso": "separa instituição individual de conglomerado", "min": 0.99},
            # Sr vem preenchido em 30,4% dos individuais (1.534 de 5.045): não há mínimo
            # absoluto; a proteção é o domínio S1..S5 e a contagem por segmento
            "Sr": {"uso": "é o segmento prudencial (S1-S5) da planilha"},
            "Tcb": {"uso": "alimenta a coluna Tipo consolidado (Tcb)", "min": 0.95},
            "NomeInstituicao": {"uso": "nomeia conglomerados e migrações de segmento", "min": 0.99},
            "CodConglomeradoPrudencial": {
                "uso": "liga o membro ao conglomerado (herança de segmento e aba Conglomerados)",
                "formato": r"^C\d{7}$"},
            "CodConglomeradoFinanceiro": {"uso": "é o fallback do líder do conglomerado"},
            "CnpjInstituicaoLider": {"uso": "aponta o líder do conglomerado", "formato": r"^\d{8}$"},
            # AAAAMM inteiro em 5.045 de 5.045
            "DataInicioAtividade": {
                "uso": "separa 'Nova autorizada' de 'já atuava' nas novidades",
                "min": 0.95, "formato": r"^\d{6}$"},
            "Atividade": {"uso": "alimenta a coluna Atividade (IF.data)"},
        },
        "dominios": {
            # Td='C' NÃO é exigido: o BCB deixou de publicá-lo (out-nov/2026) e o gerador
            # reconstrói os conglomerados a partir dos membros. Se voltar, é aceito.
            "Td": {"exigidos": {"I": "nenhuma instituição individual seria lida — segmento, porte "
                                     "e conglomerado sairiam vazios"},
                   "conhecidos": {"I", "C"}, "fechado": True},
            "Sr": {"exigidos": {s: f"nenhuma instituição sairia como {s} no segmento do "
                                   f"conglomerado" for s in ("S1", "S2", "S3", "S4", "S5")},
                   "conhecidos": {"S1", "S2", "S3", "S4", "S5"}, "fechado": True},
        },
        "grupos": {
            # 202606: S1 70, S2 40, S3 129, S4 470, S5 825 registros individuais
            "segmento (Sr)": {"campo": "Sr", "queda": 0.5, "min_ref": 10},
            # pegaria a retirada dos Td='C' no dia em que aconteceu
            "tipo de registro (Td)": {"campo": "Td", "queda": 0.5, "min_ref": 10},
            "tipo consolidado (Tcb)": {"campo": "Tcb", "queda": 0.5, "min_ref": 10},
        },
    },

    "valores": {
        "rotulo": "IF.data valores (Resumo)",
        "campos": {
            "CodInst": {"uso": "liga o valor à instituição", "min": 0.99, "formato": r"^\d{8}$"},
            "NomeColuna": {"uso": "diz qual indicador é cada valor", "min": 0.99},
            # Saldo vazio em 357 de 11.354 linhas (96,9% preenchido) em 202606
            "Saldo": {"uso": "é o valor dos indicadores de porte", "min": 0.8, "numerico": True},
        },
        "dominios": {
            "NomeColuna": {
                "exigidos": {
                    "Ativo Total": "as colunas Ativo total e Ativo YoY sairiam vazias",
                    "Carteira de Crédito": "as colunas Carteira de crédito e Carteira YoY "
                                           "sairiam vazias",
                    "Patrimônio Líquido": "a coluna Patrimônio líquido sairia vazia",
                    "Lucro Líquido": "a coluna Lucro líquido sairia vazia",
                },
                # rótulos de 202503 em diante; até 202412 eram "Carteira de Crédito
                # Classificada" e "Passivo Circulante e Exigível a Longo Prazo e ...".
                # Domínio aberto: rótulo novo só aparece como pista de renomeação.
                "conhecidos": {"Ativo Total", "Carteira de Crédito", "Patrimônio Líquido",
                               "Lucro Líquido", "Captações", "Passivo Exigível",
                               "Títulos e Valores Mobiliários"},
                "fechado": False,
                # cada rótulo exigido aparece para 1.622 de 1.622 instituições em 202606
                "cobertura": {"por": "CodInst", "min": 0.9}},
        },
        "grupos": {
            # só os 4 rótulos que o gerador lê: Captações, Passivo Exigível e TVM também
            # mudaram de nome em 202503 e não afetam nada na planilha
            "rótulo (NomeColuna)": {"campo": "NomeColuna", "queda": 0.5, "min_ref": 100,
                                    "somente": {"Ativo Total", "Carteira de Crédito",
                                                "Patrimônio Líquido", "Lucro Líquido"}},
        },
    },

    "processos": {
        "rotulo": "Processos em aberto",
        "campos": {
            "NumeroPE": {"uso": "identifica o pedido no histórico", "min": 0.99,
                         "formato": r"^\d+$"},
            "NomeInteressado": {"uso": "é o nome do interessado", "min": 0.95},
            # 56,6% a 77,8% preenchido em 15 meses (o resto é pedido sem CNPJ ou de PF)
            "CNPJInteressado": {"uso": "liga o pedido à autorizada quando sai aprovado"},
            # Sem este campo o gerador não sabe que o pedido é de PESSOA FÍSICA e o nome
            # dela iria para a planilha e para o resumo. Só a existência é exigida:
            # em 2026-09 nenhum pedido era de PF (0 de 184).
            "CPFInteressado": {"uso": "é o que identifica pedido de pessoa física",
                               "falta": "sem ele, o nome da PESSOA FÍSICA iria para a planilha "
                                        "e para o resumo (dado pessoal)"},
            "SegmentoPretendido": {"uso": "alimenta o segmento pretendido e o Fit Matera",
                                   "min": 0.9},
            # vazio em 287 de 288 desde 2026-03: sem mínimo; a queda de 99% para 1% teria
            # sido pega pela comparação com a execução anterior
            "DataProtocolo": {"uso": "mede a idade do pedido na fila",
                              "formato": r"^\d{2}/\d{2}/\d{4}$"},
            "DataBase": {"uso": "alimenta a coluna Data-base", "min": 0.99},
        },
        "dominios": {},
        "grupos": {
            # IP 83-106, SCD 30-40, SPSAV 7->120 entre 2025-09 e 2026-11: segmento renomeado
            # zera o grupo e apaga o Fit Matera dele
            "segmento pretendido": {"campo": "SegmentoPretendido", "queda": 0.5, "min_ref": 10},
        },
    },

    "contatos": {
        # linhas cruas dos 4 recursos de Instituicoes_em_funcionamento concatenadas; quem
        # chama deve marcar cada linha com "_recurso" (nome do recurso) para a contagem
        # por recurso funcionar
        "rotulo": "Contatos (site/e-mail)",
        "campos": {
            # o gerador faz isdigit() + zfill(8): CNPJ mascarado some do cruzamento e
            # CNPJ de 14 dígitos não casa com nenhuma raiz — site e e-mail sairiam vazios
            "CNPJ": {"uso": "é a chave do cruzamento de site/e-mail", "min": 0.99,
                     "formato": r"^\d{1,8}$"},
            # site em 69,9% e e-mail em 99,9% de 1.721 linhas
            "SITIO_NA_INTERNET": {"uso": "alimenta a coluna Site", "min": 0.4},
            "E_MAIL": {"uso": "alimenta a coluna E-mail", "min": 0.8},
        },
        "dominios": {},
        "grupos": {
            # 735 cooperativas, 703 sociedades, 153 bancos, 130 consórcios
            "recurso": {"campo": "_recurso", "queda": 0.5, "min_ref": 10, "opcional": True},
        },
    },

    "pix": {
        "rotulo": "Participantes do Pix",
        "campos": {
            "participante": {"uso": "é o CNPJ raiz (ISPB) do participante", "min": 0.99,
                             "formato": r"^\d{8}$"},
            "cnpj": {"uso": "é a coluna CNPJ e a segunda opção de CNPJ raiz", "min": 0.99,
                     "formato": r"^\d{14}$"},
            "nomeParticipante": {"uso": "é o nome na aba Participantes do Pix", "min": 0.99},
            "modalidadeParticipacaoPix": {"uso": "alimenta as colunas Modalidade Pix",
                                          "falta": "essas colunas sairiam vazias para todos os "
                                                   "participantes do Pix",
                                          "min": 0.99},
            "tipoParticipanteSpi": {"uso": "alimenta a coluna Tipo no SPI", "min": 0.99},
            # o gerador usa a data para dizer "Agendado" em vez de "Sim" a quem ainda não opera
            "dataHoraInicioOperacaoSpi": {"uso": "separa quem já opera Pix de quem está agendado",
                                          "min": 0.99, "formato": r"^\d{4}-\d{2}-\d{2}"},
        },
        "dominios": {
            # 30/11/2026: PDCT 841, LESP 2, GOVE 1
            "modalidadeParticipacaoPix": {
                "exigidos": {"PDCT": "nenhum participante sairia como provedor de conta"},
                "conhecidos": {"PDCT", "LESP", "GOVE"}, "fechado": True},
            # DRCT 216, IDRT 628
            "tipoParticipanteSpi": {
                "exigidos": {"DRCT": "nenhum participante sairia como Direto no SPI",
                             "IDRT": "nenhum participante sairia como Indireto no SPI"},
                "conhecidos": {"DRCT", "IDRT"}, "fechado": True},
        },
        "grupos": {
            "tipo no SPI": {"campo": "tipoParticipanteSpi", "queda": 0.5, "min_ref": 10},
            "modalidade": {"campo": "modalidadeParticipacaoPix", "queda": 0.5, "min_ref": 10},
        },
    },

    "chaves": {
        "rotulo": "Chaves Pix por participante",
        "campos": {
            "ISPB": {"uso": "liga as chaves ao participante", "min": 0.99,
                     "formato": r"^\d{1,8}$"},
            "qtdChaves": {"uso": "é a quantidade somada na coluna Chaves Pix (qtd)",
                          "min": 0.99, "numerico": True},
        },
        "dominios": {},
        "grupos": {
            # 31/10/2026: ~1.500 linhas por tipo de chave. Se um tipo some, o total por
            # participante cai em silêncio (a coluna continua preenchida, só menor).
            "tipo de chave": {"campo": "TipoChave", "queda": 0.5, "min_ref": 10},
            "natureza do usuário": {"campo": "NaturezaUsuario", "queda": 0.5, "min_ref": 10},
        },
    },

    "openfinance": {
        "rotulo": "Participantes do Open Finance",
        "campos": {
            "RegistrationNumber": {"uso": "é o CNPJ da organização (14 dígitos)", "min": 0.95,
                                   "formato": r"^\d{14}$"},
            # 67 de 105 com RegistrationId de 8 dígitos; o resto usa o RegistrationNumber
            "RegistrationId": {"uso": "é a primeira opção de CNPJ raiz", "formato": r"^\d{8}$"},
            "OrganisationName": {"uso": "é o nome na aba Open Finance", "min": 0.99},
            "Status": {"uso": "alimenta a coluna Status no diretório", "min": 0.99},
        },
        "dominios": {
            # 105 de 105 'Active' em 30/11/2026. O gerador lista todas as organizações
            # como participantes: um status novo (ex.: inativa) entraria como participante.
            "Status": {"exigidos": {"Active": "nenhuma organização ativa no diretório"},
                       "conhecidos": {"Active"}, "fechado": True},
        },
        "grupos": {},
    },

    "seg_oficial": {
        "rotulo": "Segmentação oficial (site BCB)",
        "campos": {
            "Segmento": {"uso": "é o segmento individual da lista oficial", "min": 0.99},
            "Nome (como publicado)": {"uso": "é o nome cruzado com o cadastro", "min": 0.99},
        },
        "dominios": {
            # junho de 2026: S1 6, S2 10, S3 66, S4 373, S5 805 nomes
            "Segmento": {
                "exigidos": {s: f"nenhuma instituição sairia como {s} no Segmento individual"
                             for s in ("S1", "S2", "S3", "S4", "S5")},
                "conhecidos": {"S1", "S2", "S3", "S4", "S5"}, "fechado": True},
        },
        "grupos": {
            "segmento": {"campo": "Segmento", "queda": 0.5, "min_ref": 3},
        },
    },
}

FONTES = tuple(CONTRATOS)


# ---------------------------------------------------------------------------------
# utilitários
# ---------------------------------------------------------------------------------

def _preenchido(v):
    if v is None:
        return False
    if isinstance(v, str):
        return bool(v.strip())
    return True


def _h(v):
    """Valor usável como chave de contagem (lista/dict vindos da fonte viram texto)."""
    try:
        hash(v)
        return v
    except TypeError:
        return str(v)


def _chave_grupo(v):
    """Grupo de uma linha. Vazio vira "(vazio)": nunca "", para não confundir com chave."""
    if not _preenchido(v):
        return "(vazio)"
    return str(v).strip()[:_MAX_TAM_VALOR]


def _cita(valores_contagem):
    """'X' (12), 'Y' (3) ... — só valores de campos de domínio (nunca nome de pessoa)."""
    itens = valores_contagem.most_common(_MAX_VALORES_CITADOS)
    txt = ", ".join(f"'{str(v)[:_MAX_TAM_VALOR]}' ({n})" for v, n in itens)
    resto = len(valores_contagem) - len(itens)
    return txt + (f" e mais {resto}" if resto > 0 else "")


def _pct(x):
    return f"{x * 100:.1f}%".replace(".", ",")


def _perto(a, b, absoluto=2):
    return abs(a - b) <= max(absoluto, TOLERANCIA_PENDENTE * abs(b))


def _referencia_valida(fonte, referencia):
    return (isinstance(referencia, dict) and referencia.get("fonte") == fonte
            and referencia.get("versao") == VERSAO_PERFIL)


# ---------------------------------------------------------------------------------
# verificação
# ---------------------------------------------------------------------------------

def verifica_contrato(fonte, rows, referencia=None):
    """Confere `rows` da `fonte` contra CONTRATOS[fonte].

    rows: lista de dicts como a fonte entrega (OData: r["value"]; CSV do SPI: linhas
          do csv.DictReader; contatos: linhas dos 4 recursos com "_recurso";
          seg_oficial: {"Segmento", "Nome (como publicado)"}).
    referencia: o `perfil` devolvido na execução anterior para a MESMA fonte, ou None.
    Devolve (avisos, perfil). Fonte desconhecida -> ValueError (erro de integração).
    """
    if fonte not in CONTRATOS:
        raise ValueError(f"contrato desconhecido: {fonte!r} (conhecidos: {', '.join(FONTES)})")
    c = CONTRATOS[fonte]
    rot = c["rotulo"]
    avisos = []

    ref = referencia
    if referencia is not None and not _referencia_valida(fonte, referencia):
        avisos.append(f"{rot}: a referência da execução anterior não é um perfil desta fonte "
                      f"(ou é de versão antiga) — comparações com a execução anterior "
                      f"desligadas nesta execução.")
        ref = None

    # ---- fonte vazia: um aviso só, e a referência anterior é preservada
    if not rows:
        avisos.append(f"{rot}: a fonte veio vazia (0 registros) — o contrato não pôde ser "
                      f"verificado e nada desta fonte deve ser comparado nesta execução.")
        perfil = dict(ref) if ref else {"versao": VERSAO_PERFIL, "fonte": fonte, "n": 0}
        return avisos, perfil
    if isinstance(rows, tuple):
        rows = list(rows)
    if not isinstance(rows, list) or not all(isinstance(r, dict) for r in rows):
        avisos.append(f"{rot}: a fonte não veio como lista de registros (formato inesperado) "
                      f"— o contrato não pôde ser verificado.")
        perfil = dict(ref) if ref else {"versao": VERSAO_PERFIL, "fonte": fonte, "n": 0}
        return avisos, perfil

    recorte_rows = rows
    nome_recorte = None
    if c.get("recorte"):
        nome_recorte, filtro = c["recorte"]
        recorte_rows = [r for r in rows if filtro(r)]

    presentes = set()
    for r in rows:
        presentes.update(r.keys())

    perfil = {"versao": VERSAO_PERFIL, "fonte": fonte, "n": len(rows),
              "preench": {}, "grupos": {}, "pendente": {"preench": {}, "grupos": {}}}
    if nome_recorte:
        perfil["n_recorte"] = len(recorte_rows)
    ref_preench = (ref or {}).get("preench") or {}
    ref_grupos = (ref or {}).get("grupos") or {}
    ref_pend = (ref or {}).get("pendente") or {}

    # recorte que despenca (ex.: autorizadas 1.740 -> 15) torna as taxas e os grupos
    # medidos nele ruído: um aviso para o recorte e nada mais medido nele
    recorte_ok = True
    if nome_recorte:
        n_ref = (ref or {}).get("n_recorte")
        r_min = c.get("recorte_min", 1)
        if not recorte_rows:
            avisos.append(f"{rot}: nenhum registro no recorte '{nome_recorte}' entre "
                          f"{len(rows)} — as verificações desse recorte foram puladas.")
            recorte_ok = False
        elif len(recorte_rows) < r_min:
            avisos.append(f"{rot}: só {len(recorte_rows)} registros no recorte '{nome_recorte}' "
                          f"(esperado >= {r_min}) — as verificações desse recorte foram puladas.")
            recorte_ok = False
        elif isinstance(n_ref, int) and n_ref >= 10 and len(recorte_rows) < n_ref * 0.5:
            avisos.append(f"{rot}: o recorte '{nome_recorte}' caiu de {n_ref} para "
                          f"{len(recorte_rows)} registros — as verificações desse recorte "
                          f"foram puladas.")
            recorte_ok = False
        if not recorte_ok:
            perfil["n_recorte"] = n_ref if isinstance(n_ref, int) else len(recorte_rows)

    def base(spec):
        return recorte_rows if spec.get("recorte") else rows

    def pula(spec):
        return spec.get("recorte") and not recorte_ok

    # ---- 1) campos: existência
    campos = c.get("campos", {})
    ausentes = [k for k in campos if k not in presentes]
    if len(ausentes) >= 4:
        avisos.append(f"{rot}: {len(ausentes)} campos lidos pelo gerador sumiram da fonte "
                      f"({', '.join(ausentes)}) — a fonte provavelmente mudou de formato; "
                      f"as abas que dependem dela sairiam vazias ou erradas.")
    else:
        for k in ausentes:
            falta = campos[k].get("falta", "o que depende dele sairia vazio")
            avisos.append(f"{rot}: o campo '{k}' sumiu da fonte — ele {campos[k]['uso']}; "
                          f"{falta}.")

    # ---- 2) campos: preenchimento, formato, tipo numérico, queda contra a referência
    for k, spec in campos.items():
        if k in ausentes:
            if k in ref_preench:                   # preserva a referência sadia
                perfil["preench"][k] = ref_preench[k]
            continue
        if pula(spec):
            if k in ref_preench:
                perfil["preench"][k] = ref_preench[k]
            continue
        linhas = base(spec)
        n = len(linhas)
        if not n:
            continue
        cheios = [r.get(k) for r in linhas if _preenchido(r.get(k))]
        taxa = len(cheios) / n
        onde = f" entre as {nome_recorte}" if spec.get("recorte") and nome_recorte else ""
        guardar = round(taxa, 4)

        minimo = spec.get("min")
        if minimo is not None and taxa < minimo:
            if not cheios:
                avisos.append(f"{rot}: o campo '{k}' veio vazio em todos os {n} registros{onde} "
                              f"— ele {spec['uso']}.")
            else:
                avisos.append(f"{rot}: o campo '{k}' está preenchido em {len(cheios)} de {n} "
                              f"registros{onde} ({_pct(taxa)}; mínimo {_pct(minimo)}) — ele "
                              f"{spec['uso']}.")

        if spec.get("formato") and len(cheios) >= AMOSTRA_MIN_FORMATO:
            rx = re.compile(spec["formato"])
            ok = sum(1 for v in cheios if rx.match(str(v).strip()))
            fmin = spec.get("formato_min", FORMATO_MIN_PADRAO)
            if ok / len(cheios) < fmin:
                avisos.append(f"{rot}: o campo '{k}' mudou de formato — só {ok} de {len(cheios)} "
                              f"valores preenchidos{onde} seguem o padrão esperado; ele "
                              f"{spec['uso']}, e valor fora do padrão não cruza com nada.")

        if spec.get("numerico") and cheios:
            num = sum(1 for v in cheios if isinstance(v, (int, float)) and not isinstance(v, bool))
            if num / len(cheios) < FORMATO_MIN_PADRAO:
                avisos.append(f"{rot}: o campo '{k}' deixou de vir como número — só {num} de "
                              f"{len(cheios)} valores{onde} são numéricos; ele {spec['uso']}, e "
                              f"as contas com ele sairiam vazias.")

        anterior = ref_preench.get(k)
        if (not spec.get("sem_queda") and isinstance(anterior, (int, float))
                and anterior - taxa > QUEDA_PREENCH_PP):
            pend = (ref_pend.get("preench") or {}).get(k)
            if isinstance(pend, (int, float)) and abs(taxa - pend) <= TOLERANCIA_PENDENTE:
                avisos.append(f"{rot}: o preenchimento de '{k}'{onde} caiu de {_pct(anterior)} "
                              f"para {_pct(taxa)} e se repetiu em duas execuções seguidas — "
                              f"aceito como o novo normal da fonte.")
            else:
                avisos.append(f"{rot}: o preenchimento de '{k}'{onde} caiu de {_pct(anterior)} "
                              f"para {_pct(taxa)} desde a execução anterior — ele {spec['uso']}.")
                perfil["pendente"]["preench"][k] = guardar
                guardar = anterior            # mantém a referência sadia até confirmar
        perfil["preench"][k] = guardar

    # ---- 3) domínios: valores exigidos, cobertura e valores novos
    exigidos_sumidos = {}                     # campo -> {valores exigidos que sumiram}
    for k, spec in c.get("dominios", {}).items():
        if k in ausentes or pula(spec):
            continue
        linhas = base(spec)
        contagem = Counter(_h(r.get(k)) for r in linhas if _preenchido(r.get(k)))
        conhecidos = spec.get("conhecidos") or set()
        novos = Counter({v: n for v, n in contagem.items() if conhecidos and v not in conhecidos})
        sumidos = [v for v in spec.get("exigidos", {}) if v not in contagem]
        exigidos_sumidos[k] = set(sumidos)
        onde = f" (entre as {nome_recorte})" if spec.get("recorte") and nome_recorte else ""
        pista = (f" Valores que o gerador não conhece e podem ser a nova grafia: {_cita(novos)}."
                 if novos and sumidos else "")
        if len(sumidos) > 1:
            consequencias = "; ".join(f"{v}: {spec['exigidos'][v]}" for v in sumidos)
            avisos.append(f"{rot}: os valores {', '.join(repr(v) for v in sumidos)} sumiram de "
                          f"'{k}'{onde} — {consequencias}.{pista}")
        elif sumidos:
            v = sumidos[0]
            avisos.append(f"{rot}: o valor '{v}' sumiu de '{k}'{onde} — "
                          f"{spec['exigidos'][v]}.{pista}")
        if novos and spec.get("fechado") and not sumidos:
            avisos.append(f"{rot}: valor(es) novo(s) em '{k}'{onde} que o gerador não sabe "
                          f"tratar: {_cita(novos)} — confira se é grafia nova de um valor "
                          f"conhecido.")

        cob = spec.get("cobertura")
        if cob:
            por = cob["por"]
            universo = {_h(r.get(por)) for r in linhas if _preenchido(r.get(por))}
            if universo:
                for v in spec.get("exigidos", {}):
                    if v in sumidos:
                        continue
                    com = {_h(r.get(por)) for r in linhas
                           if _h(r.get(k)) == v and _preenchido(r.get(por))}
                    if len(com) / len(universo) < cob["min"]:
                        avisos.append(f"{rot}: o valor '{v}' de '{k}' aparece para só {len(com)} "
                                      f"de {len(universo)} '{por}' distintos ({_pct(len(com) / len(universo))}) "
                                      f"— {spec['exigidos'][v]} para as demais.")

    # ---- 4) grupos: contagem por grupo contra a execução anterior
    for dim, spec in c.get("grupos", {}).items():
        campo = spec["campo"]
        if campo not in presentes:
            if not spec.get("opcional") and campo not in campos:
                avisos.append(f"{rot}: o campo '{campo}' (contagem por {dim}) sumiu da fonte.")
            if dim in ref_grupos:
                perfil["grupos"][dim] = ref_grupos[dim]
            continue
        if pula(spec):
            if dim in ref_grupos:
                perfil["grupos"][dim] = ref_grupos[dim]
            continue
        atual = Counter(_chave_grupo(r.get(campo)) for r in base(spec))
        if len(atual) > _MAX_GRUPOS_POR_DIMENSAO:
            # não é campo de domínio (cardinalidade de nome): não guarda nada em disco
            avisos.append(f"{rot}: a contagem por {dim} tem {len(atual)} grupos distintos — "
                          f"o campo '{campo}' deixou de ser um domínio; contagem desligada.")
            continue
        anteriores = ref_grupos.get(dim) or {}
        pend_dim = (ref_pend.get("grupos") or {}).get(dim) or {}
        ja_ditos = exigidos_sumidos.get(campo, set())
        caidos, aceitos = [], []
        guardar = dict(atual)
        for g, n_ant in anteriores.items():
            if not isinstance(n_ant, int) or n_ant < spec.get("min_ref", 1):
                continue
            if spec.get("somente") and g not in spec["somente"]:
                continue
            n_atu = atual.get(g, 0)
            if n_atu >= n_ant * (1 - spec["queda"]):
                continue
            pend = pend_dim.get(g)
            if isinstance(pend, int) and _perto(n_atu, pend):
                aceitos.append((g, n_ant, n_atu))
                continue
            perfil["pendente"]["grupos"].setdefault(dim, {})[g] = n_atu
            guardar[g] = n_ant                 # mantém a referência sadia até confirmar
            if g not in ja_ditos:              # já avisado como valor exigido que sumiu
                caidos.append((g, n_ant, n_atu))
        if caidos:
            lista = ", ".join(f"'{g}' {a} -> {b}" for g, a, b in caidos[:_MAX_VALORES_CITADOS])
            if len(caidos) > _MAX_VALORES_CITADOS:
                lista += f" e mais {len(caidos) - _MAX_VALORES_CITADOS}"
            avisos.append(f"{rot}: a contagem por {dim} despencou desde a execução anterior: "
                          f"{lista} — grupo renomeado ou fonte incompleta; as linhas desses "
                          f"grupos sairiam faltando.")
        if aceitos:
            lista = ", ".join(f"'{g}' {a} -> {b}" for g, a, b in aceitos[:_MAX_VALORES_CITADOS])
            avisos.append(f"{rot}: a queda na contagem por {dim} ({lista}) se repetiu em duas "
                          f"execuções seguidas — aceita como o novo normal da fonte.")
        perfil["grupos"][dim] = guardar

    return avisos, perfil
