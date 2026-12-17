# MCP SINESP DW

Servidor **Model Context Protocol (MCP)** e painel web em Python para consulta, inspeção de filtros e exportação automatizada de cubos do **SINESP DW (MicroStrategy Web)** via chamadas diretas à API HTTP/REST.

## Principais Recursos

- **Comunicação direta via API REST/Tasks**: consultas, aplicação de filtros e exportações binárias (`.xlsx`, `.csv`, `.pdf`) executadas via `httpx` sem automação de interface gráfica.
- **Autenticação SSO e TOTP**: suporte a login único via Gov.br com preenchimento assistido de credenciais e gerador TOTP integrado (chave Base32, URI `otpauth://` ou leitura de QR Code).
- **Isolamento por conta**: identificação do usuário autenticado e sincronização dinâmica de catálogo (`Meus relatórios`, `Relatórios Compartilhados` e pastas padrão acessíveis), exibindo apenas os cubos disponíveis para a conta logada.
- **Inspeção dinâmica de filtros**: leitura em tempo real dos seletores do cubo (`getServerJSONResults`), incluindo origem, proprietário, data da última modificação e valores salvos atualmente no relatório.
- **Painel Web integrado**: interface Starlette/Uvicorn com tela inicial de login/OTP, abas de **Catálogo e cubos**, **Relatórios Compartilhados**, **Agendamentos** e **Arquivos baixados**, além de keep-alive em background.
- **CLI e Agendamento**: módulo `sinesp_api_client.py` utilizável diretamente em linha de comando ou via Windows Task Scheduler.

---

## Arquitetura e Fluxo da API

```text
[Cliente MCP / Painel Web / CLI]
        │
        ▼
1. GET  /DWSINESP/servlet/taskAdmin?taskId=ssoSinesp
   Handshake SSO utilizando o cookie iPlanetDirectoryPro
        │
        ▼
2. GET  /DWSINESP/servlet/mstrWeb?evt=3010&usrSmgr=...
   Estabelecimento da sessão MicroStrategy (MSTR_AUTH / JSESSIONID)
        │
        ▼
3. GET  /DWSINESP/servlet/mstrWeb?evt=3003 / evt=2001
   Descoberta dinâmica de pastas, relatórios pessoais e compartilhados da conta
        │
        ▼
4. POST /DWSINESP/servlet/mstrWeb (evt=3140, resolveOnly=true)
   Abertura do cubo em modo pausado e obtenção de messageID e rwb
        │
        ▼
5. POST /DWSINESP/servlet/taskProc (taskId=getServerJSONResults)
   Extração da árvore de seletores, tipos e valores salvos do cubo
        │
        ▼
6. POST /DWSINESP/servlet/taskProc (taskId=mojoRWManipulation)
   Aplicação de filtros e rebuildDocument no servidor
        │
        ▼
7. POST /DWSINESP/servlet/mstrWeb (evt=3132)
   Download binário direto em .xlsx, .csv ou .pdf
```

---

## Estrutura do Projeto

```text
.
├── sinesp_api_client.py         # Cliente REST MicroStrategy, sessão SSO, TOTP e CLI
├── sinesp_mcp_server.py         # Servidor FastMCP com ferramentas de catálogo e extração
├── app_web.py                   # Painel Web Starlette/Uvicorn
├── exportar_todos.py            # Script para exportação em lote
├── catalogo_filtros_completo.json # Esquema estrutural base de filtros
├── requirements.txt             # Dependências Python
├── .env.example                 # Modelo de variáveis de ambiente
├── tests/                       # Suíte de testes unitários e simulados
│   ├── test_api_client.py
│   ├── test_integration_simulated.py
│   ├── test_seletores_meses.py
│   └── smoke_test.py
├── fazer_login.bat              # Atalho para login interativo no Windows
├── iniciar_painel.bat           # Atalho para iniciar o Painel Web
└── iniciar.vbs                  # Inicializador em segundo plano no Windows
```

---

## Instalação e Configuração

### 1. Ambiente Virtual e Dependências

```powershell
python -m venv .venv
.\.venv\Scripts\activate
pip install -r requirements.txt
pip install httpx python-dotenv openpyxl starlette uvicorn
```

### 2. Variáveis de Ambiente

Copie `.env.example` para `.env` e ajuste conforme o ambiente:

```powershell
copy .env.example .env
```

Principais variáveis:
- `SINESP_DW_URL`: URL base do DWSINESP (`https://dw.sinesp.gov.br/DWSINESP/`)
- `SINESP_STATE_FILE`: caminho do arquivo de cookies de sessão (`sinesp_state.json`)
- `SINESP_DOWNLOAD_DIR`: diretório de saída dos relatórios (`downloads`)
- `SINESP_TIMEOUT`: tempo limite das requisições HTTP em segundos
- `SINESP_DEFAULT_UF`: UF padrão quando omitida nos filtros

---

## Uso

### Painel Web

Inicie o painel com `iniciar_painel.bat` ou diretamente via Python:

```powershell
.\.venv\Scripts\python.exe app_web.py
```

Ao abrir o navegador, o painel exibe a tela de login e configuração de token OTP. Após autenticar com Gov.br, o catálogo é sincronizado exclusivamente para a conta logada, liberando as abas **Catálogo e cubos**, **Relatórios Compartilhados**, **Agendamentos** e **Arquivos baixados**.

### Servidor MCP (`FastMCP`)

Para registrar em clientes compatíveis com MCP via stdio:

```json
{
  "mcpServers": {
    "sinesp-dw": {
      "command": "python",
      "args": ["sinesp_mcp_server.py"]
    }
  }
}
```

#### Ferramentas Disponíveis

| Ferramenta | Descrição |
|---|---|
| `obter_versao` | Retorna versão e recursos ativos do servidor |
| `verificar_sessao` | Valida a sessão ativa e identifica a conta autenticada |
| `renovar_sessao_keepalive` | Renova a sessão no MicroStrategy via requisição HTTP |
| `listar_pastas` | Lista as pastas acessíveis à conta, com filtro opcional por categoria |
| `listar_relatorios` | Lista os relatórios da conta logada por pasta ou categoria |
| `inspecionar_filtros` | Consulta ao vivo os filtros, valores salvos, origem e última modificação do cubo |
| `executar_cubo` | Executa um cubo aplicando filtros e salva o arquivo exportado |
| `baixar_relatorio` | Baixa um relatório com suporte a fatiamento mensal e unificação |
| `baixar_todos_relatorios` | Executa exportação em lote de múltiplos relatórios de uma pasta |
| `listar_downloads` | Lista os arquivos disponíveis no diretório de downloads |
| `agendar_exportacao` | Cria agendamentos locais e no Windows Task Scheduler |
| `listar_agendamentos` | Lista os agendamentos configurados |
| `remover_agendamento` | Remove um agendamento existente |

### CLI (`sinesp_api_client.py`)

```powershell
# Validar sessão ativa
.\.venv\Scripts\python.exe sinesp_api_client.py --validar-sessao

# Exportar relatório em Excel
.\.venv\Scripts\python.exe sinesp_api_client.py --cubo "banco de dados diario" --de 01/09/2026 --para 30/09/2026 --uf "AM" --ano 2026 --formato xlsx

# Exportar em CSV
.\.venv\Scripts\python.exe sinesp_api_client.py --cubo "banco de dados diario" --de 01/09/2026 --para 30/09/2026 --formato csv
```

### Login via Terminal

```powershell
.\.venv\Scripts\python.exe sinesp_mcp_server.py login
```

---

## Testes

Execute a suíte de testes unitários e simulados:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -p "test_*.py" -v
```
