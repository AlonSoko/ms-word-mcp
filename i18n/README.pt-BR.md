<h1 align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ms-word-mcp/main/assets/word-mcp-logo-letter.svg" alt="Word MCP (ms-word-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <strong>Português (pt-BR)</strong> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
</p>

<p align="center">
  <a href="https://pypi.org/project/ms-word-mcp/"><img src="https://img.shields.io/pypi/v/ms-word-mcp.svg" alt="PyPI"></a>
  <a href="https://www.python.org/"><img src="https://img.shields.io/badge/Python-3.10%2B-blue.svg" alt="Python"></a>
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/LICENSE"><img src="https://img.shields.io/badge/License-MIT-green.svg" alt="License"></a>
  <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS-0078d4.svg" alt="Platform">
  <a href="https://pepy.tech/projects/ms-word-mcp"><img src="https://static.pepy.tech/personalized-badge/ms-word-mcp?period=total&units=ABBREVIATION&left_color=BLACK&right_color=GREEN&left_text=downloads" alt="Downloads"></a>
  <a href="https://github.com/ykuwai/ms-word-mcp/stargazers"><img src="https://img.shields.io/github/stars/ykuwai/ms-word-mcp?style=flat" alt="GitHub stars"></a>
</p>

<p align="center">
  <strong>Controle do Microsoft Word em tempo real no Windows e no macOS:<br>um servidor MCP com <!--tools-->108<!--/tools--> ferramentas que trabalha no documento ao seu lado.</strong>
</p>

<p align="center">
  🧩 Um dos três projetos irmãos para os apps do Office: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <strong>Word</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **Não é um produto da Microsoft.** O ms-word-mcp é um projeto independente e de código aberto. Ele não é feito, endossado, patrocinado nem suportado pela Microsoft, e não tem nenhuma ligação com a Microsoft. Microsoft, Word, Microsoft 365 e Office são marcas comerciais do grupo de empresas Microsoft; aparecem aqui apenas para nomear o software com que este projeto trabalha.

Um servidor MCP (Model Context Protocol) que dá a agentes de IA o controle de um Microsoft Word aberto, via COM no Windows e via Apple Events no macOS. Ao contrário de bibliotecas que trabalham com arquivos, como a python-docx, ele trabalha no Word que você tem aberto, e você pode continuar digitando enquanto ele escreve em outro ponto do mesmo documento.

> **Status:** estável (1.x). Nomes das ferramentas, argumentos e configurações continuam funcionando em todas as versões 1.x. Veja [O que a 1.x mantém](#-o-que-a-1x-mantém).

## 🎬 Demonstração

Um agente escrevendo uma proposta de duas páginas numa janela do Word aberta (velocidade 4x):

https://github.com/user-attachments/assets/74cf44dc-807b-4fd1-9a39-36a8a9e1b414

## ✨ Principais recursos

- **Trabalha ao seu lado**: toda escrita passa por um intervalo, nunca pelo seu cursor ou pela sua seleção. A janela rola até o que mudou
- **Releitura após cada escrita**: o resultado diz o que o Word de fato contém agora e lista em `warnings` o que não foi aplicado
- **Todos os sistemas de escrita**: texto latino, do Leste Asiático (chinês, japonês, coreano) e de escrita complexa (árabe, hebraico...) têm cada um a sua fonte; espaçamento em grade, ruby, marcas de ênfase, texto vertical e numeração em largura total já vêm prontos
- **Estilos primeiro**: toda propriedade de caractere e de parágrafo pode ser definida num estilo, além de no texto, então a aparência de um documento é definida uma só vez
- **Equações**: a partir de LaTeX ou UnicodeMath, montadas pelo próprio editor de equações do Word e numeradas (1), (2)... na margem direita por campos que se renumeram sozinhos
- **Vê a página** — O modelo pode olhar uma imagem da página como o Word a diagrama, sem capturar sua tela
- **Seguro por padrão**: as macros ficam desligadas enquanto um documento abre, e campos que acessam algo fora do documento são recusados, a menos que você os permita
- **Windows e macOS**: as mesmas ferramentas, argumentos e respostas; quando o Word para Mac não consegue fazer algo, a ferramenta avisa

## 📋 Requisitos

- Windows 10 ou 11, ou macOS
- Microsoft Word (Microsoft 365 ou 2021 e posteriores)
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

No macOS, a primeira chamada de ferramenta dispara o aviso de automação do sistema, e é preciso permitir o Word ali uma vez. Veja [Suporte ao macOS](#macos-support) para o que muda.

## 🚀 Primeiros passos

Configuração padrão, que funciona no Claude Desktop, no Cursor, em `.mcp.json` e na maioria dos outros clientes MCP:

```json
{
  "mcpServers": {
    "word": {
      "command": "uvx",
      "args": ["ms-word-mcp"]
    }
  }
}
```

### Claude Code

**Escopo de usuário** (disponível em todos os projetos)
```bash
claude mcp add --scope user word uvx ms-word-mcp
```

**Escopo de projeto** (salvo em `.mcp.json` e compartilhado com o time)
```bash
claude mcp add --scope project word uvx ms-word-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-word-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy13b3JkLW1jcCJdfQ==)

Ou adicione manualmente em `~/.cursor/mcp.json` usando a configuração padrão acima.

### Claude Desktop

Edite `claude_desktop_config.json` usando a configuração padrão acima. Ele fica em `%APPDATA%\Claude\` no Windows e em `~/Library/Application Support/Claude/` no macOS.

### Codex

Edite `~/.codex/config.toml`:

```toml
[mcp_servers.ms-word-mcp]
command = "uvx"
args = ["ms-word-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"word","command":"uvx","args":["ms-word-mcp"]}'
```

### A partir do código-fonte

```bash
git clone https://github.com/ykuwai/ms-word-mcp.git
cd ms-word-mcp
uv sync
```

```json
{
  "mcpServers": {
    "word": {
      "command": "uv",
      "args": ["--directory", "/path/to/ms-word-mcp", "run", "ms-word-mcp"]
    }
  }
}
```

## 🛠️ Categorias de ferramentas

Documentos, leitura, escrita, formatação, estilos, listas, tabelas, imagens, legendas e referências cruzadas, a página, equações, formas e imagens flutuantes, notas de rodapé e notas de fim, comentários, ortografia e uma verificação geral, hiperlinks e indicadores, campos e sumários, o modo de exibição, a imagem de uma página e desfazer.

A lista completa de ferramentas, por categoria, está em [TOOLS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/TOOLS.md) (em inglês). Os comentários ainda não estão nela.

## 💡 Exemplos de prompts

Basta descrever o que você quer em linguagem comum, sem precisar de código.

**Simples**: só o tema

> *"Escreva um comunicado interno de uma página anunciando a mudança para a semana de quatro dias de trabalho."*

**Com direção de estilo**: tema + estilo

> *"Escreva uma proposta de duas páginas para uma nova biblioteca no escritório. Corpo do texto com serifa, títulos em azul-marinho e uma tabela com os custos."*

**Corrigindo o que já existe**: um documento aberto

> *"Abra report.docx. Os títulos são só texto em negrito e os marcadores foram digitados à mão: transforme-os em títulos e listas de verdade e depois adicione um sumário."*

**Layout japonês**

> *"Diagrame este aviso em japonês vertical em A4, 40 caracteres por 30 linhas, com ruby nos nomes difíceis."*

**Matemática**

> *"Adicione a densidade da distribuição normal como uma equação numerada depois do segundo parágrafo e faça referência a ela pelo número no texto."*

**Palavras-chave que ajudam:**

| Aspecto | Palavras-chave / expressões | O que faz |
|---|---|---|
| **Estrutura** | `títulos de verdade` · `sumário` · `seções numeradas` | Usa os estilos e campos do Word, então a navegação e os números de página funcionam |
| **Aparência** | `corpo com serifa` · `títulos em azul-marinho` · `Yu Mincho para o japonês` | Define a aparência nos estilos, uma vez para o documento todo |
| **Página** | `A4` · `duas colunas` · `40 caracteres por 30 linhas` · `números de página no rodapé` | Define o papel, as margens, as colunas e a grade do documento |
| **Tabelas** | `tabela com os custos` · `mesclar o cabeçalho` · `sombrear a primeira linha` | Monta a tabela com todas as células de uma vez e depois a formata |
| **Imagens e formas** | `legenda em cada figura` · `texto em volta` · `atrás do texto` | Adiciona legendas e referências cruzadas, ou deixa imagens e formas flutuando |
| **Verificação** | `confira como ficou cada página` | Faz o modelo olhar as imagens das páginas e corrigir o layout |

## ⚙️ Configuração avançada

Defina no `env` do servidor.

| Variável | Padrão | O que faz |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` lista três ferramentas (`word_describe`, `word_run`, `word_run_steps`) que alcançam todas as outras, o que economiza boa parte da janela de contexto. `full` lista cada ferramenta pelo próprio nome, para clientes que aprovam ou bloqueiam ferramentas uma a uma |
| `WORD_FOLLOW_EDITS` | `on` | `off` deixa a janela onde você a colocou enquanto o modelo escreve. Você também pode pedir ao assistente que pare de acompanhar as edições a qualquer momento |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | `on` permite campos que alcançam fora do documento, como INCLUDETEXT, LINK e DDE |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | `on` permite arquivos em caminhos de rede |
| `WORD_VBA_BRIDGE` | `on` | Carrega no Word algumas macros do próprio servidor. Elas leem e substituem texto muito mais rápido e, no macOS, alcançam o que os scripts do Word para Mac não alcançam. `off` as deixa de fora |
| `WORD_EXTENSIONS` | desligado | Carrega suporte a suplementos de terceiros do Word pelo nome (`mendeley`) ou `all`. Veja [EXTENSIONS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/EXTENSIONS.md) |
| `WORD_MAC_FILES_DIR` | a pasta do documento | No macOS, onde o Word grava por um instante o PDF do qual a imagem de uma página é desenhada |

```json
{
  "mcpServers": {
    "word": {
      "command": "uvx",
      "args": ["ms-word-mcp"],
      "env": { "WORD_FOLLOW_EDITS": "off" }
    }
  }
}
```

### 🔒 Segurança

O servidor roda no seu computador com as suas permissões. Ele não abre portas nem faz requisições de rede por conta própria. Uma IA que o use pode ler e alterar qualquer documento aberto no Word, e o texto de um documento pode tentar conduzi-la, então confira o que ela faz com documentos que você recebeu de outra pessoa. As macros ficam desligadas enquanto um documento abre, as únicas macros que o servidor roda são as dele, e campos e caminhos de rede que alcançam fora do documento são recusados a menos que você os permita acima. Um documento aberto pelo servidor não recebe o Modo de Exibição Protegido do Word, então abra só documentos que você mesmo abriria. Para relatar uma vulnerabilidade, veja [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 O que a 1.x mantém

Os nomes das ferramentas e seus argumentos, os campos que uma ferramenta retorna, o modo catálogo e as configurações acima continuam funcionando em todas as versões 1.x. Coisas novas podem ser adicionadas. O que for sair é marcado antes como obsoleto, continua funcionando e só é removido a partir da 2.0. O texto das mensagens, as macros em si e as extensões para suplementos de terceiros não estão cobertos.

<a id="macos-support"></a>

## 🍎 Suporte ao macOS

As mesmas ferramentas funcionam no macOS. Onde os scripts do Word para Mac não chegam, como controles de conteúdo, respostas a comentários, agrupar formas ou parágrafos da direita para a esquerda, as macros do servidor cobrem, e sem elas a ferramenta avisa.

- Cada alteração é um passo próprio de Desfazer
- O Word para Mac roda em sandbox, então salvar fora da própria pasta dele pode fazer o Word pedir acesso, e o macOS pode perguntar uma vez se o app do servidor pode usar os dados do Word
- No macOS 14 e posteriores, o app que roda o servidor precisa de Acesso Total ao Disco para carregar as macros

## 🧩 Projetos irmãos

O Word MCP é um dos três projetos irmãos que dão aos agentes de IA os apps do Office abertos no seu próprio computador. Eles são feitos da mesma forma: cada um controla o app de verdade aberto na sua área de trabalho (por COM no Windows e por Apple Events no macOS), funciona nas duas plataformas e lista as ferramentas em modo catálogo. Use-os juntos para todo o pacote Office:

| Projeto | App | Instalação | Mantenedor |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-word-mcp** (este projeto) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Por exemplo, um mesmo agente pode ler os números de um relatório do Word, transformá-los em slides no PowerPoint e deixar no Outlook um rascunho com a apresentação anexada.

## 🤝 Como contribuir

Pull requests são bem-vindos. Baseie-os em `develop`, um assunto por PR, com testes.

```bash
uv run pytest -q                    # no Word needed
uv run python scripts/live_check.py # runs every tool on a real Word, in a scratch document
```

A verificação ao vivo cria um documento, roda as ferramentas nele, imprime PASS ou FAIL para cada passo, exporta um PDF e fecha o documento. Ela não toca em nenhum outro documento.

No Windows, enquanto um cliente estiver com o servidor rodando, `uv sync` não consegue substituir `.venv\Scripts\ms-word-mcp.exe`; rode os testes com `uv run --no-sync` ou pare o servidor antes.

## 📄 Licença

MIT

## 🙏 Créditos

- [@AlonSoko](https://github.com/AlonSoko): um dos principais colaboradores, com dezenas de pull requests
- [ppt-mcp](https://github.com/ykuwai/ppt-mcp): o design em que este servidor se baseia
- [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk): framework de servidor MCP
- [pywin32](https://github.com/mhammond/pywin32): automação COM no Windows
- [appscript](https://github.com/hhas/appscript): ponte de Apple Events para macOS
- [Model Context Protocol](https://modelcontextprotocol.io/): da Anthropic
