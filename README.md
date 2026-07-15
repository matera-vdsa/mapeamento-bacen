# Radar BACEN

Mapeamento de mercado do Banco Central para o time de Marketing Matera. Baixa dados
abertos oficiais do BCB e gera, em ~30 segundos, um retrato completo do mercado
financeiro brasileiro — e o que mudou desde a última execução.

> **Manual completo**: [`MANUAL - Radar BACEN.docx`](MANUAL%20-%20Radar%20BACEN.docx)
> (uso, aba por aba, ajustes, problemas comuns).

## Estrutura da pasta

| Onde | O quê |
|---|---|
| raiz | `Atualizar mapeamento BACEN.exe`/`.bat` (execução), `dashboard-bacen.html` (sempre o mais recente), manual e este README |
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

Validação dos dados: `python codigo/testes_validacao.py` (37 testes em 5 camadas,
incluindo reverificação por amostra contra as APIs do BCB ao vivo).

## Configuração (topo de `codigo/atualizar_mapeamento_bacen.py`)

| Constante | Para quê |
|---|---|
| `PASTA_COMPARTILHADA` | Espelhar os arquivos gerados numa pasta OneDrive/Teams (vazio = desligado) |
| `FIT_MATERA` | Heurística tipo de instituição → produtos Matera (editável à vontade) |
| `MINIMOS` | Volumes mínimos por fonte (validação de sanidade) |
| `PRIMEIRO_TRI_SEGMENTACAO` | Início do histórico de migrações (`201803`) |
| `_ABREV` | Abreviações usadas no cruzamento por nome com a lista oficial |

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
