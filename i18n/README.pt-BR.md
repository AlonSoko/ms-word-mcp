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
- **Enxerga a página**: `word_get_page_image` dá ao modelo uma imagem da página do jeito que o Word a diagrama, sem capturar a sua tela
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

## 🔍 Recursos em detalhe

### 🎯 Documento alvo

`word_activate_document` escolhe o documento em que todas as chamadas seguintes atuam, seja qual for a janela que está na frente. A escolha é um valor único para o servidor inteiro, e um cliente como o Claude Desktop passa todas as conversas pelo mesmo servidor; por isso, passe `document` em cada chamada quando várias conversas trabalham ao mesmo tempo. Ele vale só para aquela chamada e aceita o caminho completo ou o nome do arquivo. Um documento que não está aberto gera erro; nunca há troca silenciosa para outro.

### ✍️ Trabalhando ao seu lado

As escritas passam por intervalos, então o seu cursor e a sua seleção ficam onde estão. Cada escrita rola a janela do documento até o que mudou; com uma segunda janela no documento (Exibir > Nova Janela), a última acompanha e a primeira fica onde você está. Para manter todas as janelas paradas, peça ao assistente que pare de acompanhar as edições (ele chama `word_follow_edits`), em qualquer ponto da conversa; `WORD_FOLLOW_EDITS=off` já inicia o servidor assim. No Windows on ARM (Word rodando como x64 em emulação), já se viu o Word fechar de vez em quando, dentro do próprio código de layout, depois desse tipo de rolagem num documento com quebras de seção (#44); isso não aconteceu num PC x64 em 18 rodadas dos mesmos passos. Se o Word fechar assim para você, desligue o acompanhamento.

Cada chamada de ferramenta é um único passo de Desfazer no Word para Windows quando o documento é o ativo; caso contrário, o resultado informa isso em `undo`.

### ✅ Respostas confiáveis

Cada escrita relê o que o Word contém agora. Um resultado com `warnings` foi aplicado só em parte, e os avisos dizem o que não foi. Um resultado com `error` não mudou nada, a menos que diga o contrário.

Cada membro e constante é conferido com a documentação da Microsoft ([docs/reference](https://github.com/ykuwai/ms-word-mcp/tree/main/docs/reference)), e o que a documentação não diz é medido num Word de verdade ([docs/PROBES.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/PROBES.md)).

### 🌏 Todos os sistemas de escrita

- **Três fontes em todo texto**: latina, do Leste Asiático e de escrita complexa são definidas separadamente
- **Layout do Leste Asiático**: espaçamento em linhas da grade, recuos em larguras de caractere, regras de quebra de linha, pontuação pendente, marcas de ênfase, texto vertical, tate-chu-yoko (números na horizontal dentro de texto vertical, `horizontal_in_vertical` de `word_format_text`) e ruby (furigana) com `word_add_ruby`, removido de novo com `word_remove_ruby`
- **Numeração de listas**: dígitos em largura total, ①, 一, ア, 가, א, α, а e mais

### 🎨 Estilos

`word_set_style` define qualquer propriedade de caractere e de parágrafo num estilo; `word_format_text` e `word_set_paragraph_format` aceitam as mesmas propriedades para as exceções. Os nomes internos em inglês ("Normal", "Heading 1", "TOC 1"...) funcionam no Word em qualquer idioma.

Texto da direita para a esquerda (hebraico, árabe): `direction: "right_to_left"` nos parágrafos ou num estilo. O Word mantém o alinhamento de início ou de fim de um parágrafo quando a direção dele muda, então passe `alignment` na mesma chamada para escolher o lado; o resultado avisa quando o lado se inverteu. A nova direção de um estilo chega aos parágrafos que só têm o estilo (o Word os deixa como estavam, gravando a direção antiga em cada um; o servidor lhes dá a nova). O idioma deles é marcado com `word_set_language`, que define o idioma de escrita complexa do Word para hebraico e árabe; um estilo não pode ter um. Um parágrafo que começa com um número pode perder o espaço depois dele: uma marca da direita para a esquerda (U+200F) no início do texto o preserva.

### 🧮 Equações

`word_insert_equation` aceita LaTeX ou UnicodeMath e faz o próprio editor de equações do Word montá-la. Com `numbered`, o número fica na margem direita e é um campo, então inserir uma equação renumera as demais. `word_insert_inline_equation` coloca uma no meio das palavras de um parágrafo, no início ou no fim do texto, ou no lugar de um marcador de posição; `word_get_equation` e `word_set_equation` a alcançam pela posição dela no parágrafo (`nth`). Com `chapter`, equações numeradas e legendas (`word_insert_caption`) contam dentro de cada capítulo, (2.1) e Figura 2.1, com o número do capítulo tirado do título numerado que vem antes delas.

### 🗂️ Controles de conteúdo

`word_list_content_controls`, `word_insert_content_control`, `word_set_content_control` e `word_delete_content_control` leem e gravam as caixas marcadas com tags que modelos, formulários e suplementos mantêm num documento: texto, tag, título e bloqueios. Uma tag de dezenas de milhares de caracteres, como as que os suplementos usam para guardar seus dados, passa inteira. `word_insert_content_control` com `around` transforma um texto que já está no documento no conteúdo de um controle, com formatação e tudo. No Mac eles passam pela [ponte VBA](#the-vba-bridge), já que os scripts do Word para Mac não têm controles de conteúdo.

`word_unlink_fields` transforma campos no texto que eles mostram, com a formatação que têm: os de um tipo (`kind`) ou cujo código contém um texto (`contains`), no texto principal, nas notas de rodapé e nas notas de fim.

### 🖼️ Formas e imagens flutuantes

`word_insert_shape`, `word_insert_text_box`, `word_insert_line` e `word_insert_floating_picture` adicionam objetos com quebra automática de texto, posição, ordem das camadas, preenchimento, linha e texto. `word_set_shape` os altera depois, recorta e esmaece imagens, alterna uma imagem entre flutuante e alinhada ao texto, e ancora uma forma em outro parágrafo (`anchor_to`). Com `header_footer`, eles vão para um cabeçalho ou rodapé, como um logotipo ou um fio em todas as páginas (no Mac, uma imagem flutuante ali passa pela [ponte VBA](#the-vba-bridge)).

### 📄 Vendo uma página

`word_get_page_image` devolve uma página do jeito que o Word a diagrama, para que o modelo confira um layout que reler o texto não consegue mostrar. No Windows, a página vem direto do Word. No macOS, o Word salva um PDF por um instante e a página é desenhada a partir dele. Nenhum dos dois captura a tela.

## ⚙️ Configuração avançada

| Variável | Padrão | O que faz |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` lista três ferramentas que chegam às demais; `full` lista todas as ferramentas. |
| `WORD_FOLLOW_EDITS` | `on` | Rola a janela do documento até cada mudança. `word_follow_edits` liga ou desliga isso com o servidor em execução. |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | Permite campos que acessam algo fora do documento: INCLUDETEXT, INCLUDEPICTURE, INCLUDE, LINK, IMPORT, RD, EMBED, DATABASE, DDE, DDEAUTO, MACROBUTTON, PRINT, ASK, FILLIN. Desligado, `word_insert_field` os recusa e `word_update_fields` deixa como estão os que já existem num documento. Ligado, o Word pode parar e perguntar sobre eles numa caixa de diálogo própria, e a ferramenta espera até você responder. |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | Permite arquivos indicados por um caminho de rede (`\\server\share\...`). Desligado, eles são recusados: salvar num deles envia o documento para aquele servidor, e até verificar se o arquivo existe já se conecta a ele com as suas credenciais. |
| `WORD_VBA_BRIDGE` | `on` | Carrega a ponte VBA do servidor no Word: algumas macros que leem parágrafos e fazem localizar e substituir numa única chamada e, no Mac, dão aos comentários as respostas e o estado de concluído. Desligado, tudo é lido como antes, mais devagar, e no Mac responder a um comentário ou resolvê-lo é recusado. Veja [A ponte VBA](#the-vba-bridge). |
| `WORD_EXTENSIONS` | off | Carrega extensões para suplementos do Word de terceiros, pelo nome (`mendeley`), separados por vírgula, ou `all`. Desligado por padrão. Veja [docs/EXTENSIONS.md](../docs/EXTENSIONS.md). |
| `WORD_MAC_FILES_DIR` | a pasta do documento | macOS: onde o Word grava, por um instante, o PDF do qual a imagem de uma página é desenhada. Por padrão, a própria pasta do documento, ou a pasta do próprio Word para um documento nunca salvo. |

Defina-as no `env` do servidor:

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

### A lista de ferramentas: modo catálogo

Um cliente envia a descrição de cada ferramenta que lista em toda requisição, e as descrições destas ferramentas somam cerca de 180 mil caracteres. Por padrão, o servidor lista apenas três ferramentas, cerca de 2.500 caracteres, e o modelo chega às demais por meio delas:

| Ferramenta | O que faz |
|---|---|
| `word_describe` | Sem nomes, a lista de todas as ferramentas, uma linha para cada. Com nomes, a descrição completa e os argumentos delas. |
| `word_run` | Executa uma ferramenta: `{"tool": "word_insert_paragraphs", "params": {...}}`. |
| `word_run_steps` | Executa várias em ordem, numa única chamada. Um passo pode usar o que um passo anterior respondeu: `"$prev.key"` é o `key` do passo anterior, `"$2.inserted.0.index"` o do segundo passo. O primeiro passo que falhar encerra a execução e diz o motivo. |

As ferramentas em si são as mesmas. O que o modo catálogo sacrifica é o controle por ferramenta no cliente: aprovar ou bloquear uma ferramenta pelo nome passa a valer para as três ferramentas acima e não para cada uma. Um cliente que depende disso define `WORD_TOOL_MODE=full`.

### Quando o Word está ocupado

As chamadas chegam ao Word uma de cada vez, na ordem em que foram pedidas. Quando o Word está com uma caixa de diálogo ou um menu aberto, uma chamada espera até 15 segundos que ele feche e depois responde que o Word está ocupado. Uma chamada que ainda está rodando depois de 45 segundos no Windows ou 69 no macOS é abandonada, e o servidor segue para a próxima. Ferramentas que podem demorar mais, um localizar e substituir grande, por exemplo, param a tempo e respondem `complete: false` com um aviso, para que possam ser chamadas de novo.

Se o Word não estiver em execução, `word_create_document` e `word_open_document` o iniciam; as outras ferramentas respondem que ele não está em execução.

<a id="the-vba-bridge"></a>

### A ponte VBA

Ler um parágrafo via COM ou Apple Events pergunta ao Word uma vez para cada propriedade, e 200 parágrafos levavam de 8 a 27 segundos. O servidor traz um modelo do Word, `ms-word-mcp-bridge.dotm`, cujas macros os leem dentro do Word numa única chamada. As macros são o código-fonte em [`WordMcpBridge.bas`](../src/ms_word_mcp/backend/vba/WordMcpBridge.bas), e um teste garante que o modelo foi gerado a partir dele.

| `word_get_paragraphs`, 200 parágrafos | Sem a ponte | Com ela |
|---|---|---|
| Windows | 8,1 s; 11,7 s com `detail` | 0,28 s; 0,30 s com `detail` |
| macOS | 6,9 s; 26,9 s com `detail` | 0,45 s; 0,53 s com `detail` |

`word_find_replace` também passa por ela: 3.000 ocorrências são substituídas numa única chamada, em 2,4 s no Windows e 7,4 s no macOS, onde antes uma chamada dava conta de 740 e 1.249 delas. No macOS ela também traz as buscas com caracteres curinga, e a substituição inteira vira um único passo de Desfazer.

As respostas são as mesmas, e no Mac `detail` agora dá o que o Windows dá (o negrito de um parágrafo misto aparece como misto, e cores do tema e automáticas, como nenhuma). No Mac a ponte também alcança o que falta aos scripts do Word para Mac: as respostas e o estado de concluído dos comentários, adicionar colunas a uma tabela, criar um estilo, a direção do parágrafo e as paradas de tabulação, o tamanho de escrita complexa e a cor de um sublinhado, e o texto alternativo e a âncora vertical de uma forma.

A primeira chamada que precisa do modelo o torna um modelo global do Word com que o servidor conversa, e o servidor o retira de novo ao parar, então o seu Word fica como estava. No Windows ele é adicionado a partir do pacote com `AddIns.Add`. Os scripts do Word para Mac não conseguem adicionar um, então o modelo é copiado para a pasta do próprio Word e aberto por um instante (o que cria um documento novo a partir dele), e a macro desse documento adiciona o modelo e o documento é fechado. Se a ponte não puder ser usada, por exemplo porque uma política desativa as macros, as ferramentas leem como antes e `word_get_app_info` diz o motivo em `vba_bridge`; `vba_bridge_version` dá a versão do modelo.

No macOS 14 e posteriores, gravar na pasta de outro app exige a permissão do usuário: o app em que o servidor roda (um terminal para o Claude Code, o próprio Claude para o app desktop do Claude) precisa de Acesso Total ao Disco (Ajustes do Sistema > Privacidade e Segurança > Acesso Total ao Disco), e depois ser reiniciado. Sem isso a ponte não pode ser carregada, e `vba_bridge` informa isso e nomeia o app.

### 🔒 Segurança

O servidor roda no seu computador com as suas permissões e conversa com um único cliente local via stdio; ele não abre nenhuma porta nem faz nenhuma requisição de rede por conta própria.

Uma IA que usa estas ferramentas pode ler e alterar qualquer documento aberto no Word, abrir qualquer arquivo que o Word abra, e salvar ou incorporar arquivos onde quer que a sua conta possa gravar ou ler. Um texto dentro de um documento, de uma página da web ou da resposta de outra ferramenta pode tentar conduzir a IA; por isso, confira o que ela faz com documentos que você recebeu de outras pessoas e aprove as chamadas de ferramenta dela onde isso for importante.

O que o servidor faz a respeito:

- As macros ficam desativadas enquanto ele abre um documento ou cria um a partir de um modelo. Do contrário, o Word as executaria. O documento continua aberto com as macros desligadas.
- As únicas macros que ele executa são as próprias, do modelo da ponte que vem no pacote, e elas só fazem o que as ferramentas pedem: ler parágrafos, localizar e substituir, trabalhar com comentários e, no Mac, aplicar a formatação que os scripts não alcançam. `WORD_VBA_BRIDGE=off` as deixa de fora.
- Campos que acessam algo fora do documento são recusados e deixados como estão, a menos que você defina `WORD_ALLOW_ACTIVE_FIELDS`.
- Caminhos de rede são recusados, a menos que você defina `WORD_ALLOW_NETWORK_PATHS`.
- Um link novo aponta para http, https, mailto ou tel, ou para um caminho relativo ao documento. Um link que o documento já tem fica como está.

O que ele não faz: um documento aberto por estas ferramentas não recebe o Modo de Exibição Protegido do Word, então abra apenas documentos que você mesmo abriria.

Para relatar uma vulnerabilidade, veja [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 O que a 1.x mantém

A partir da 1.0, isto continua funcionando em todas as versões 1.x:

- **Nomes das ferramentas e seus argumentos.** Ferramentas e argumentos opcionais novos podem ser adicionados; nenhum é renomeado, removido ou tornado obrigatório.
- **Os campos do que uma ferramenta retorna.** Campos novos podem aparecer; os existentes mantêm nome e significado.
- **O modo catálogo:** `word_describe`, `word_run` e `word_run_steps`, com `$prev` e `$N` nas etapas.
- **As configurações** de [Configuração avançada](#-configuração-avançada), por nome, valor e padrão.

O que for sair é primeiro marcado como obsoleto na descrição e nas notas da versão, continua funcionando e não é removido antes da 2.0.

Não estão incluídos: o texto de mensagens e avisos, as macros internas da ponte VBA (a configuração `WORD_VBA_BRIDGE` em si está incluída), as extensões para suplementos de terceiros, que acompanham o suplemento, e o que o próprio Word faz de forma diferente de uma versão para outra.

<a id="macos-support"></a>

## 🍎 Suporte ao macOS

As mesmas ferramentas, os mesmos argumentos, as mesmas respostas. O que muda é o que os scripts do Word para Mac conseguem alcançar, e onde eles não alcançam algo a ferramenta avisa.

Só pela [ponte VBA](#the-vba-bridge), já que os scripts do Word para Mac não os alcançam (sem ela, as ferramentas avisam):

- `word_insert_table_columns`, criar um estilo e vincular um estilo a uma numeração
- A direção do parágrafo (da direita para a esquerda) e as paradas de tabulação
- O tamanho do texto de escrita complexa e a cor de um sublinhado
- `quick_style` e `priority` de um estilo
- O texto alternativo de uma forma flutuante, e onde o texto fica, de cima para baixo, dentro dela
- Agrupar e desagrupar formas (`word_group_shapes`, `word_ungroup_shape`), e os `members` de um grupo em `word_list_shapes`
- Uma imagem flutuante num cabeçalho ou rodapé
- Controles de conteúdo (`word_list_content_controls` e as demais)
- Campos em notas de rodapé e notas de fim, transformados no próprio texto (`word_unlink_fields`)
- Respostas a comentários e o estado de concluído deles, buscas com caracteres curinga, e texto adicionado depois de uma equação que encerra o documento

Diferenças menores:

- Cada mudança é um passo de Desfazer separado, porque os scripts do Word para Mac não conseguem agrupá-las. As ferramentas informam isso nos resultados. Uma substituição pela [ponte VBA](#the-vba-bridge) é um único passo.
- Carregar a [ponte VBA](#the-vba-bridge) pela primeira vez abre, por cerca de um segundo, um documento criado a partir do modelo dela, e deixa o modelo e um arquivo de bloqueio na pasta do próprio Word.
- O Word para Mac roda em sandbox: ele só grava sem perguntar dentro de `~/Library/Containers/com.microsoft.Word/Data/Documents`, e salvar em outro lugar pode fazer o Word pedir acesso.
- O Word pergunta sobre cada arquivo fora da própria pasta, então `word_insert_picture` coloca uma cópia na pasta do Word por um instante e a lê dali. Na primeira vez, o macOS pode perguntar uma vez se o app em que o servidor roda pode usar os dados do Word.
- `word_get_page_image` faz o Word salvar um PDF ao lado do documento por um instante. Para um documento nunca salvo, o PDF vai para a pasta do próprio Word, e o macOS pode fazer a mesma pergunta.
- O Word para Mac só cria uma tabela no documento ativo, então inserir uma tabela traz o documento dela para a frente por um instante e depois devolve a frente ao que estava ativo antes.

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
