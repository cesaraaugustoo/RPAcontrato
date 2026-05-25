# RPA Contratos — D4Sign Downloader

Robô de automação que lê uma planilha Excel com códigos de contratos, faz login no portal **D4Sign** e realiza o download automático de cada contrato em PDF.

---

## Como funciona

```
Planilha Excel (.xlsx)
        │
        ▼
  Lê códigos únicos
        │
        ▼
  Login no D4Sign  ──── falha? ──► encerra
        │
        ▼
  Para cada código:
    ├─ Já baixado? ──► pula
    ├─ Busca no portal
    ├─ Abre o contrato
    └─ Faz o download  ──── erro? ──► retenta (até 2x)
        │
        ▼
  Relatório final no log
```

---

## Funcionalidades

- **Detecção automática de coluna:** identifica qual coluna da planilha contém os códigos sem necessidade de configuração manual
- **Idempotente:** contratos já baixados são pulados, permitindo retomar execuções interrompidas sem duplicatas
- **Retry automático:** em caso de falha no download, tenta novamente até `MAX_RETRIES` vezes com intervalo de 3 segundos
- **Suporte a múltiplos comportamentos do portal:** lida com abertura em nova aba, navegação na mesma aba e redirecionamento via `href` direto
- **Log completo:** gera arquivo `.log` com timestamp em cada execução e exibe o progresso no terminal
- **Barra de progresso:** exibe progresso em tempo real via `tqdm` quando disponível
- **Relatório final:** ao encerrar, exibe totais de sucesso, pulados, não encontrados e erros

---

## Pré-requisitos

- Python **3.10+**
- Conta ativa no [D4Sign](https://d4sign.com.br)
- Planilha `.xlsx` com os códigos dos contratos

---

## Instalação

**1. Clone o repositório**

```bash
git clone https://github.com/cesaraaugustoo/RPAcontrato.git
cd RPAcontrato
```

**2. Crie e ative um ambiente virtual** *(recomendado)*

```bash
# Windows
python -m venv .venv
.venv\Scripts\activate

# Linux / macOS
python -m venv .venv
source .venv/bin/activate
```

**3. Instale as dependências**

```bash
pip install -r requirements.txt
```

**4. Instale os navegadores do Playwright**

```bash
playwright install chromium
```

---

## Configuração

**1. Crie o arquivo `.env`** a partir do exemplo:

```bash
cp .env.example .env
```

**2. Preencha com suas credenciais do D4Sign:**

```env
D4SIGN_EMAIL=seu_email@exemplo.com
D4SIGN_PASSWORD=sua_senha
```

> O arquivo `.env` está no `.gitignore` e **nunca é enviado ao repositório**.

**3. Coloque a planilha Excel** na mesma pasta do script.

**4. Abra `rpa_d4sign.py` e ajuste as configurações no topo do arquivo:**

| Variável | Padrão | Descrição |
|---|---|---|
| `EXCEL_FILE` | `"PARCEIROS PAGOS EM 2024.xlsx"` | Nome da planilha de entrada |
| `COLUNA_CODIGO` | `""` (automático) | Nome da coluna com os códigos; vazio = detecção automática |
| `DOWNLOAD_DIR` | `downloads_contratos/` | Pasta onde os contratos serão salvos |
| `HEADLESS` | `False` | `True` para rodar sem abrir o navegador |
| `TIMEOUT_MS` | `30000` | Timeout padrão em milissegundos |
| `MAX_RETRIES` | `2` | Tentativas extras por contrato em caso de falha |

---

## Uso

```bash
python rpa_d4sign.py
```

O robô irá:
1. Ler os códigos da planilha
2. Fazer login no D4Sign
3. Buscar e baixar cada contrato para a pasta `downloads_contratos/`
4. Gerar um arquivo de log com timestamp (ex: `rpa_20260521_143000.log`)
5. Exibir o relatório final:

```
═══════════════════════════════════════════════════════
              RELATÓRIO FINAL DE EXECUÇÃO
═══════════════════════════════════════════════════════
  Total de códigos processados : 150
  Baixados com sucesso         : 142
  Já existiam (pulados)        : 5
  Não encontrados no sistema   : 2
  Erros                        : 1
═══════════════════════════════════════════════════════
```

---

## Estrutura do projeto

```
RPAcontrato/
├── rpa_d4sign.py       # Script principal
├── requirements.txt    # Dependências Python
├── .env.example        # Modelo de configuração de credenciais
├── .env                # Credenciais reais (local, não versionado)
├── .gitignore
└── downloads_contratos/  # Contratos baixados (gerado em tempo de execução)
```

---

## Dependências

| Pacote | Uso |
|---|---|
| [playwright](https://playwright.dev/python/) | Automação do navegador |
| [pandas](https://pandas.pydata.org/) | Leitura da planilha Excel |
| [openpyxl](https://openpyxl.readthedocs.io/) | Engine de leitura `.xlsx` |
| [tqdm](https://tqdm.github.io/) | Barra de progresso no terminal |
| [python-dotenv](https://pypi.org/project/python-dotenv/) | Carregamento de variáveis do `.env` |

---

## Solução de problemas

**Login falhou**
- Verifique as credenciais no arquivo `.env`
- Consulte o screenshot `debug_falha_login.png` gerado na raiz do projeto

**Contrato não encontrado**
- Confira se o código existe no portal D4Sign
- Os códigos não encontrados são listados no relatório final e no arquivo `.log`

**Timeout no download**
- Aumente o valor de `TIMEOUT_MS` no script (ex: `60_000` para 60 segundos)
- O D4Sign pode estar lento; o screenshot `debug_{codigo}_timeout.png` ajuda a diagnosticar

**Coluna de códigos não detectada**
- Defina `COLUNA_CODIGO` manualmente com o nome exato da coluna na planilha
- O log exibe todas as colunas disponíveis ao iniciar a execução

---

## Licença

Distribuído sob a licença MIT. Consulte o arquivo [LICENSE](LICENSE) para mais detalhes.
