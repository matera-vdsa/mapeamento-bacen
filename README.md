# Radar BACEN

Mapeamento de mercado do Banco Central para o time de Marketing Matera. Baixa dados
abertos oficiais do BCB e gera, em menos de 1 minuto, um retrato completo do mercado
financeiro brasileiro, o que mudou desde a última execução e **por onde começar a
prospecção** (pontuação por produto e "Contas da semana").

> **Manual completo**: [`MANUAL - Radar BACEN.docx`](MANUAL%20-%20Radar%20BACEN.docx)
> (uso, aba por aba, ajustes, problemas comuns).

## Estrutura da pasta

| Onde | O quê |
|---|---|
| raiz | `Atualizar mapeamento BACEN.exe`/`.bat` (execução), `config.json` (ajustes), `dashboard-bacen.html` (sempre o mais recente), manual e este README |
| `relatorios/` | `mapeamento-bacen-<data>.xlsx` (17 abas) e `novidades-<data>.txt` (resumo de 2 minutos pra colar no Teams) — um por dia de execução |
| `codigo/` | o gerador, os módulos de dados e a bateria de testes |
| `historico/` | caches e estados internos do radar (não mexer) |

### Módulos (`codigo/`)

| Arquivo | O que faz |
|---|---|
| `atualizar_mapeamento_bacen.py` | gerador: coleta, cruzamentos, novidades, abas, dashboard e resumo |
| `gatilhos.py` | gatilhos para o SDR (por que ligar agora): fato + fonte + abertura sugerida; ficha das Contas da semana |
| `regulatorio.py` + `regulatorio.json` | calendário regulatório e o que muda ao subir de segmento — dados curados à mão, com norma e URL oficial |
| `envio_email.py` | e-mail semanal pelo Amazon SES (conta do clipping), destinatários, aviso ao Operador |
| `memoria_email.py` | o que o último e-mail ao time já mostrou — base para o e-mail trazer só o que mudou |
| `normas_bcb.py` | normas novas do BCB (busca de normas do site): aba própria e seção no e-mail |
| `crm_salesforce.py` | quem já é cliente ou está em negociação, lido de exportações do Salesforce (pasta `crm\`); alertas em clientes e faxina do CRM |
| `funil_radar.py` | o radar no funil: as contas que o e-mail mostrou viraram oportunidade no Salesforce? |
| `pontuacao.py` | pontuação 0-100 por produto Matera e a lista "Contas da semana" (heurística de marketing — pesos editáveis) |
| `sistemas_coop.py` | sistema cooperativo de cada cooperativa (Sicoob, Sicredi, Cresol…) e Open Finance "via sistema" |
| `ifdata_indicadores.py` | IF.data relatórios 10/14/5: clientes de crédito (e YoY), carteira PJ micro e pequena, Basileia |
| `juros_modalidades.py` | modalidades de crédito em que cada instituição opera (ranking de taxas de juros) e as novas em 12 meses |
| `openfinance_detalhe.py` | papéis e APIs-chave de cada organização no diretório do Open Finance |
| `contratos.py` | contrato declarativo por fonte: detecta coluna renomeada, valor que some, campo que muda de formato |
| `copia_ifdata.py` | cópia congelada do IF.data para ensaios; renovada sozinha a cada trimestre novo |
| `conglomerados_semente.py` | nomes de conglomerados para instalação nova (o BCB deixou de publicá-los) |

## Como rodar

```
python codigo/atualizar_mapeamento_bacen.py
```

ou dois cliques em `Atualizar mapeamento BACEN.bat` (ou no `.exe`). Requisitos: Python 3.10+
com `requests` e `openpyxl` (`pip install requests openpyxl truststore`).

- **Primeira execução**: ~5 min (baixa o histórico de segmentação desde 2018).
- **Seguintes**: ~45 s (caches incrementais em `historico/`).
- Desde 04/12/2026 roda sozinho toda segunda às 11:00 e envia por e-mail (abaixo); a
  execução manual pelo atalho continua disponível a qualquer momento.

### Gatilhos para o SDR (aba "Gatilhos SDR" e seção do e-mail)

Por que ligar agora, com um fato público que o SDR pode citar na primeira frase. Cada linha
traz o **fato**, a **fonte** e uma **abertura sugerida** montada só com o fato (nada sobre a
Matera ou clientes). Mesmo corte das Contas da semana: fora S1/S2 e sistema cooperativo.

| Gatilho | Fonte |
|---|---|
| Subiu de segmento (12 meses) — com o que muda na exigência prudencial | IF.data + `regulatorio.json` |
| Pix indireto com base grande (≥ 100 mil chaves) | SPI + chaves Pix |
| Onda de crédito — quem começou uma linha e quem tem perfil para começar | ranking de juros |
| Cooperativa independente de porte (ativo ≥ R$ 300 mi) | IF.data + sistema cooperativo |
| Pedido de licença em análise (ICP, sem PF e sem ativos virtuais) | processos de autorização |
| Mudou de grupo (conglomerado/líder) ou de razão social | IF.data (2 trimestres) + cadastro |
| Consolidação de cooperativas por sistema e UF (180 d) | cadastro — o BCB **não** publica quem incorporou quem |

As Contas da semana ganharam **Ficha** (quem decide, porte, Pix/OF, crédito, sinais) e
**Abertura sugerida**. O **calendário regulatório** (aba própria) cruza cada prazo do
`regulatorio.json` com a base: quantas instituições ele afeta. O arquivo é mantido à mão;
item sem norma e URL oficial é ignorado, prazo vencido sai sozinho e arquivo revisado há
mais de 120 dias vira aviso.

### Clientes e negociações (Salesforce)

Cliente da Matera, ou conta com oportunidade aberta, não é prospecção: sai das Contas da
semana, dos gatilhos citados no e-mail e do PARA AÇÃO, e — quando tem sinal novo — aparece
numa seção própria do e-mail, **para quem cuida da conta**. Vale também para o conglomerado
prudencial: controlada ou controladora de cliente vira "Grupo de cliente".

O radar lê exportações do Salesforce na pasta **`crm\`** (na pasta do radar; fora do git — é
dado de cliente):

1. Relatório de contas que são clientes, com o nome e a coluna de CNPJ → salve como
   `crm\clientes.xlsx` (ou `.csv`).
2. Relatório de oportunidades abertas, com o nome e o CNPJ da conta → salve como
   `crm\oportunidades.xlsx` (ou `.csv`).
3. Exporte de novo toda semana, antes de segunda 11:00 (vale o arquivo mais recente de cada
   tipo; o nome só precisa começar com `clientes`/`oportunidades`).

Cada arquivo precisa de uma coluna com "CNPJ" no título. O radar também usa, se existirem,
"Nome da conta", "Proprietário" (o dono vai junto dos alertas), "Data de criação" (o funil) e
"Cliente Matera" (linha com falso não conta como cliente). CNPJ com dígito verificador
inválido, zero ou formato de CPF é recusado. Arquivo com mais de 14 dias vira aviso no
e-mail. Sem a pasta, nada muda. A situação de cada instituição fica na coluna **Salesforce**
das abas Autorizadas e Gatilhos SDR. Os arquivos do Salesforce nunca vão para o anexo, a
pasta compartilhada ou o histórico; do Salesforce, o histórico guarda só a data em que uma
conta **que o radar mostrou** virou oportunidade (o funil, abaixo).

- **Alertas em clientes**: liquidação, mudança de situação no BCB, saída do cadastro, troca de
  razão social, de licença ou de grupo, saída do Pix ou do Open Finance de quem é cliente ou
  está em negociação — com o dono da conta — abrem a seção de clientes do e-mail (⚠).
- **Faxina do Salesforce** (`crm\faxina-salesforce.xlsx`, só para o Operador): CNPJ inválido
  (com a linha do arquivo), cliente fora do cadastro do BCB (com o motivo provável), cliente
  com situação especial e oportunidade em instituição que saiu do mercado.
- **O radar no funil** (aba própria e seção do e-mail): cada conta que o e-mail mostrou (Contas
  da semana e gatilhos citados pelo nome) cruzada com a data de criação das oportunidades:
  virou oportunidade depois de aparecer (até 180 dias), já estava em negociação, é cliente ou
  sem oportunidade. É correlação com data, não prova de causa. Histórico em
  `historico\radar-no-funil.json`, somado a cada e-mail enviado à lista.

### Normas novas do BCB

Toda execução lê a busca de normas do site do BCB e lista, na aba **Normas do BCB** e numa
seção do e-mail, as Resoluções CMN, BCB e Conjuntas e as Instruções Normativas publicadas
desde o último e-mail, com link para a norma. O produto Matera provável é palavra-chave na
ementa (quando a ementa só diz "Altera a Resolução X", vale a ementa da X). Ficam fora do
e-mail os Comunicados (pedidos de autorização e avisos operacionais, ~80% das publicações),
as normas internas do BCB e as sem produto Matera na ementa — todas continuam na aba.

**Prazos sugeridos** (aba própria): o radar lê o texto completo das normas com produto Matera
(a mesma chamada da página do BCB) e lista as datas futuras citadas — vigência, data-base,
prazo, "a partir de" — com o trecho e se a norma já está no `regulatorio.json`. É rascunho:
o calendário continua curado à mão; confira na norma antes de levar a data para lá.

### Envio por e-mail e execução automática (toda segunda às 11:00)

Mesma estrutura do clipping: remetente `clipping@matera.com` pelo Amazon SES, com a conta
do clipping (`ses_conta.txt` dele e a senha no Cofre de Credenciais do Windows — nada de
credencial no radar). O e-mail leva o resumo de 2 minutos no corpo, as Contas da semana uma
por bloco (nome curto, produto, por que agora e abertura — legível no celular; até 15/12/2026
era uma tabela de 5 colunas que não cabia na tela) e, anexados, a planilha e o **dashboard**
(`dashboard-bacen-<data>.html`, página estática sem script: quem recebe abre no navegador). O
dashboard só vai junto se for da mesma execução da planilha. O rodapé cita as fontes (BCB e,
quando há a seção de clientes, Salesforce) e convida a responder — a resposta vai ao Operador.

**O e-mail mostra o que mudou desde o último e-mail ao time** (desde 14/12/2026 — no
piloto, 9 das 10 contas se repetiam de uma semana para a outra). A planilha continua com o
estoque completo; o critério de cada linha fica numa coluna própria:

- **Contas da semana** (coluna "No e-mail desta semana"): vão ao e-mail as com sinal novo
  desde o último envio (★), as que acabaram de entrar na lista e as da 2ª semana do mesmo
  sinal. Depois de 2 e-mails sem sinal novo, a conta sai do e-mail (o resumo diz quantas).
- **Gatilhos** (coluna "Novo desde o último e-mail"): cada tipo mostra o total e o nome só
  do que entrou; quem sai da lista e volta em até 180 dias não conta como novo.
- **Prazos regulatórios**: confiança alta, com instituição no perfil, vencendo em até 60
  dias — ou que entraram no calendário. Data com vários prazos vira uma linha só.
- **Novidades**: cobrem desde o último e-mail. Se houve execução que o time não recebeu
  (manual no meio da semana, ou a segunda que ficou só com o Operador), os eventos dela
  entram no e-mail seguinte — coluna "Detectado em".
- A memória fica em `historico/ultimo-envio.json` e só muda quando o e-mail vai para a
  **lista** (teste, simulação e semana só do Operador não contam). Apagar o arquivo faz o
  próximo e-mail sair completo, como na primeira vez. Foi o que se fez na passagem do piloto
  para o time (15/12/2026): a memória e o funil do piloto ficaram guardados em
  `historico\ultimo-envio-piloto.json` e `historico\radar-no-funil-piloto.json`, e o funil
  recomeça no primeiro e-mail do time.

- **Destinatários**: `destinatarios.xlsx` na raiz (fora do git), colunas Nome | E-mail |
  Campo, com Campo = Para, Cc, Cco ou **Operador**. O Operador recebe os avisos e o teste, e
  é o "responder para" do e-mail do time: quem responde fala com o Operador, não com a
  caixa do remetente (clipping@).
- **Semana com problema** (alguma fonte do BCB com falha ou pontuação suspensa): vai **só
  para o Operador**, com o motivo. Para mandar ao time depois de conferir: `--enviar`.
- **Portão de qualidade** (desde 15/12/2026): antes de enviar, a execução de segunda roda a
  bateria de testes sobre a planilha que acabou de gerar. Se falhar um teste que olha só os
  arquivos gerados, o e-mail vai só para o Operador, com os códigos dos testes; o detalhe fica em
  `historico\execucoes-agendadas.log`. Falha de teste que confere amostra na fonte ao vivo (lista
  `TESTES_QUE_USAM_INTERNET`) não segura o envio. Bateria que não termina tenta de novo uma vez.
  Isso leva de 3 a 5 minutos a mais.
- **Execução que falha**: o Operador recebe um alerta por e-mail; nada vai ao time.
- **Log**: `historico/execucoes-agendadas.log`. Uma trava impede que a execução manual e a
  agendada rodem ao mesmo tempo.

```
python codigo/atualizar_mapeamento_bacen.py --agendar        # cria a tarefa (seg 11:00, roda ao ligar, também na bateria)
python codigo/atualizar_mapeamento_bacen.py --desagendar     # remove a tarefa
python codigo/atualizar_mapeamento_bacen.py --testar-email   # última planilha só para o Operador
python codigo/atualizar_mapeamento_bacen.py --enviar         # última planilha para a lista
```

`--simular` junto de `--enviar`/`--testar-email` monta o e-mail sem enviar. A execução
manual (atalho/.exe sem argumentos) continua igual: gera os arquivos e não envia nada.

Para gerar o executável standalone (roda sem Python):

```
pip install pyinstaller
pyinstaller --onefile --console --name "Atualizar mapeamento BACEN" --paths codigo ^
  --hidden-import conglomerados_semente --hidden-import truststore ^
  --hidden-import pontuacao --hidden-import sistemas_coop --hidden-import ifdata_indicadores ^
  --hidden-import juros_modalidades --hidden-import openfinance_detalhe --hidden-import contratos ^
  --hidden-import envio_email --hidden-import keyring --hidden-import gatilhos --hidden-import regulatorio ^
  --hidden-import copia_ifdata --hidden-import memoria_email ^
  --hidden-import normas_bcb --hidden-import crm_salesforce --hidden-import funil_radar ^
  codigo/atualizar_mapeamento_bacen.py
```

Validação dos dados: `python codigo/testes_validacao.py` — 96 testes em 12 camadas
(integridade, consistência entre abas, reverificação contra as APIs do BCB ao vivo, âncoras
de mercado, caça a erros, cobertura das abas + pisos de preenchimento, e priorização —
pontuação, contas da semana, série histórica e os indicadores novos reconferidos linha a
linha no IF.data — gatilhos para o SDR, fichas, aberturas e calendário regulatório, e o
e-mail: só o que mudou, memória do último envio e anexos; normas do BCB reconferidas na
busca de normas ao vivo, inclusive os prazos sugeridos no texto oficial; Salesforce, com a
pasta `crm\` relida pelo próprio teste, alertas e faxina; e o funil). Rode após qualquer
mudança no gerador; depois de mexer nos testes, rode também
`codigo/ferramentas/verifica_mutacoes.py` (31 adulterações em 10 rodadas, todas têm de ser pegas).

### Ferramentas de manutenção (`codigo/ferramentas/`)

| Ferramenta | Para quê |
|---|---|
| `ensaio_ifdata.py` | Roda o gerador e os testes numa **cópia** da ferramenta com o IF.data congelado, para validar mudanças quando a API do IF.data está fora (aconteceu de 30/11 a 04/12/2026). A cópia fica em `historico/copia-ifdata/` e **o gerador a renova sozinho quando chega trimestre novo** (`copia_ifdata.py`); `congelar` força a renovação à mão; `copiar <pasta>` cria a cópia isolada; `gerador <pasta>` e `testes <pasta>` rodam nela. No ensaio, o teste D7 não prova nada (compara o cache com ele mesmo). |
| `verifica_mutacoes.py` | O teste dos testes: adultera planilha, resumo, dashboard, memória do e-mail, normas, Salesforce, funil e faxina em 10 rodadas, em cópias temporárias, e exige que cada adulteração derrube o teste que a protege. Rode depois de mexer em `testes_validacao.py` (10 a 20 min; copia também a pasta `crm\` para as cópias temporárias, apagadas no fim; `--congelado` usa o IF.data congelado). |

```
python codigo/ferramentas/ensaio_ifdata.py congelar
python codigo/ferramentas/verifica_mutacoes.py
```

## Configuração — `config.json` na raiz

Criado com os padrões na primeira execução. Vale igual para o `.exe` e para o `.py`
(editar o código-fonte não tem efeito para quem roda o executável). Apague o arquivo
para voltar aos padrões.

| Opção | Para quê |
|---|---|
| `pasta_compartilhada` | Espelhar os arquivos gerados numa pasta OneDrive/Teams (vazio = desligado) |
| `queda_tolerada_pct` | Queda de volume de uma fonte, vs a última execução sadia, ainda considerada normal (padrão 10) |
| `crescimento_maximo_plausivel_pct` | Acima disso o crescimento é tratado como reorganização societária e sai do ranking (padrão 300) |
| `dias_defasagem_alerta` | Defasagem máxima aceitável da data-base de cada fonte, em dias, antes de virar aviso |

Ajustes que continuam no código: `FIT_MATERA` (heurística tipo → produtos), `MINIMOS` (piso
absoluto por fonte), `PRIMEIRO_TRI_SEGMENTACAO`, `_ABREV`/`_UFS` (cruzamento por nome),
`QUEBRAS_DE_METODO`/`NOTAS_DE_METODO` (quando o próprio radar mudou a leitura de uma fonte),
os pesos de `pontuacao.py`, os tokens de `sistemas_coop.py`, `APIS_CHAVE` e
`MODALIDADES_DESTAQUE`. Quem roda pelo `.exe` precisa reempacotar após mexer nesses.

## Proteções contra dado errado

- **Join de CNPJ**: `cnpj8_de()` nunca converte vazio em `00000000` (que é o CNPJ raiz real
  do Banco do Brasil) — a armadilha que já causou 35 instituições marcadas erradas.
- **Sanidade por fonte, em duas camadas**: volume (piso absoluto **e** queda relativa à última
  execução sadia, em `historico/volumes-fontes.json`) e **contrato** (`contratos.py`: campo que
  some, segmento S1/S2 que desaparece, coluna do IF.data renomeada). Fonte com problema
  suspende as comparações dela e vira aviso no Leia-me.
- **Diff protegido**: cada seção das Novidades só é comparada quando a fonte estava sadia nas
  **duas** execuções — o estado guarda `fontes_ok`, então falha de rede não envenena a semana seguinte.
- **Eventos em janela fixa**: a pontuação e as "Contas da semana" usam os eventos dos últimos
  90/180 dias, recalculados com a MESMA lógica das Novidades sobre todas as execuções gravadas,
  com as mudanças de método do próprio radar neutralizadas.
- **Pontuação suspensa sem IF.data**: sem segmento, conglomerado e porte, os redutores de
  S1/S2 e de "não líder" deixariam de valer. Nesse caso pontuação e Contas da semana saem
  vazias, com o motivo declarado na planilha, no resumo e no dashboard (aconteceu de 30/11 a
  pelo menos 04/12/2026: a API do IF.data devolvia HTTP 500 em todo trimestre).
- **Indicador de grupo identificado**: clientes de crédito e Basileia publicados no nível do
  conglomerado vêm marcados na coluna "Nível dos indicadores".
- **Cache com revalidação**: o histórico do IF.data se revalida por inteiro a cada 30 dias e
  ao detectar divergência com a fonte.
- **Defasagem visível**: a idade de cada data-base sai no Leia-me e vira aviso quando passa do limite.

## Fontes (todas públicas, licença ODbL)

BcBase v2, IF.data (cadastro + relatórios Resumo, 10, 14 e 5), Processos de Autorização,
Instituições em Funcionamento, Pix Dados Abertos, CSV de participantes do SPI, taxas de
juros por modalidade, página de segmentação e busca de normas — via APIs Olinda/site BCB — e
o diretório oficial do Open Finance Brasil. Detalhe de endpoints e formatos nos comentários dos módulos.

## Notas

- Os arquivos gerados (`relatorios/`, dashboard), caches (`historico/`) e o `.exe`
  **não são versionados** (ver `.gitignore`) — este repo guarda a ferramenta, não os dados.
- O S1–S5 aparece em duas colunas de propósito (enquadramento individual da lista
  oficial × visão de conglomerado do IF.data) — ver seção 5 do manual antes de usar. Para o
  perfil (fora S1/S2), a pontuação e a ficha vale o **mais alto** das duas: as fontes saem
  em datas diferentes, e em 14/12/2026 o Banco C6 já era S2 no IF.data de 09/2026 e ainda S3
  na lista oficial de junho — entrava como conta nº 1 da semana.
- Pontuação, "Fit Matera" e "Contas da semana" são heurística de marketing, não dado do BCB.
  Os pesos não são calibrados com a carteira de clientes da Matera: o Salesforce (pasta
  `crm\`) só tira clientes e negociações da prospecção.
- Dados declaratórios das instituições ao BCB; citar fonte e data-base em conteúdo público.
