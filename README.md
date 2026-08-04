# Radar BACEN

Mapeamento de mercado do Banco Central para o time de Marketing Matera. Baixa dados
abertos oficiais do BCB e gera, em ~30 segundos, um retrato completo do mercado
financeiro brasileiro — e o que mudou desde a última execução.

> **Manual completo**: [`MANUAL - Radar BACEN.docx`](MANUAL%20-%20Radar%20BACEN.docx)
> (uso, aba por aba, ajustes, problemas comuns).

## Estrutura da pasta

| Onde | O quê |
|---|---|
| raiz | `Atualizar mapeamento BACEN.exe`/`.bat` (execução), `config.json` (ajustes), `dashboard-bacen.html` (sempre o mais recente), manual e este README |
| `relatorios/` | `mapeamento-bacen-<data>.xlsx` (15 abas) e `novidades-<data>.txt` (resumo pra colar no Teams) — um por dia de execução |
| `codigo/` | o script gerador e a bateria de testes |
| `historico/` | caches e estados internos do radar (não mexer) |

## Como rodar

```
python codigo/atualizar_mapeamento_bacen.py
```

ou dois cliques em `Atualizar mapeamento BACEN.bat` (ou no `.exe`). Requisitos: Python 3.10+
com `requests` e `openpyxl` (`pip install requests openpyxl`).

- **Primeira execução**: ~5 min (baixa o histórico de segmentação desde 2018).
- **Seguintes**: ~30 s (caches incrementais em `historico/`).
- A execução é manual por decisão de projeto; todo o resto é automático.

Para gerar o executável standalone (roda sem Python):

```
pip install pyinstaller
pyinstaller --onefile --console --name "Atualizar mapeamento BACEN" codigo/atualizar_mapeamento_bacen.py
```

Validação dos dados: `python codigo/testes_validacao.py` — 48 testes em 6 camadas
(integridade, consistência entre abas, reverificação por amostra estratificada contra as
APIs do BCB ao vivo, âncoras de mercado, caça a erros e cobertura das abas + pisos de
preenchimento). Rode após qualquer mudança no gerador.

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

Ajustes que continuam no código (`codigo/atualizar_mapeamento_bacen.py`): `FIT_MATERA`
(heurística tipo → produtos), `MINIMOS` (piso absoluto por fonte),
`PRIMEIRO_TRI_SEGMENTACAO` e `_ABREV`/`_UFS` (cruzamento por nome). Quem roda pelo `.exe`
precisa reempacotar após mexer nesses.

## Proteções contra dado errado

- **Join de CNPJ**: `cnpj8_de()` nunca converte vazio em `00000000` (que é o CNPJ raiz real
  do Banco do Brasil) — a armadilha que já causou 35 instituições marcadas erradas.
- **Sanidade por fonte**: piso absoluto **e** queda relativa à última execução sadia
  (`historico/volumes-fontes.json`); fonte degradada suspende as colunas e comparações dela.
- **Diff protegido**: cada seção das Novidades só é comparada quando a fonte estava sadia nas
  **duas** execuções — o estado guarda `fontes_ok`, então falha de rede não envenena a semana seguinte.
- **Cache com revalidação**: os 2 trimestres mais recentes do IF.data são sempre rebaixados,
  porque o BCB revisa o cadastro por semanas depois de publicar.
- **Defasagem visível**: a idade de cada data-base sai no Leia-me e vira aviso quando passa do limite.

## Fontes (todas públicas, licença ODbL)

BcBase v2, IF.data (cadastro + relatório Resumo), Processos de Autorização,
Instituições em Funcionamento, Pix Dados Abertos, CSV de participantes do SPI e
página de segmentação — via APIs Olinda/site BCB — e o diretório oficial do
Open Finance Brasil. Detalhe de endpoints e formatos nos comentários do script.

## Notas

- Os arquivos gerados (`relatorios/`, dashboard), caches (`historico/`) e o `.exe`
  **não são versionados** (ver `.gitignore`) — este repo guarda a ferramenta, não os dados.
- O S1–S5 aparece em duas colunas de propósito (enquadramento individual da lista
  oficial × visão de conglomerado do IF.data) — ver seção 5 do manual antes de usar.
- Dados declaratórios das instituições ao BCB; citar fonte e data-base em conteúdo público.
