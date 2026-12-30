<p align="center">
  <img src="apps/shell/src/renderer/src/assets/app-icon.svg" width="104" height="104" alt="SuitePerfect" />
</p>

<h1 align="center">SuitePerfect</h1>

<p align="center">
  <strong>Suíte de escritório desktop open-source, local-first e com IA integrada.</strong><br/>
  Documentos, Planilhas com fórmulas em Português do Brasil, Apresentações, PDF, Markdown, HTML e Whiteboard em um único aplicativo rápido e moderno.
</p>

<p align="center">
  <a href="https://github.com/sandroassis/SuitePerfect/releases/latest"><strong>Baixar Última Versão</strong></a>
  &nbsp;·&nbsp;
  <a href="#downloads-por-plataforma">Downloads por Plataforma</a>
  &nbsp;·&nbsp;
  <a href="#capturas-de-tela">Capturas de Tela</a>
  &nbsp;·&nbsp;
  <a href="#módulos-e-formatos-nativos">Módulos e Formatos</a>
  &nbsp;·&nbsp;
  <a href="#fórmulas-em-português-do-brasil">Fórmulas PT-BR</a>
  &nbsp;·&nbsp;
  <a href="https://github.com/sandroassis/SuitePerfect/issues">Reportar Problema</a>
</p>

<p align="center">
  <img src="docs/screenshots/home.png" alt="SuitePerfect — Tela Inicial" width="100%" />
</p>

---

## Downloads por Plataforma

Todos os instaladores oficiais são compilados automaticamente e publicados na página de **[Releases do SuitePerfect](https://github.com/sandroassis/SuitePerfect/releases/latest)**:

| Sistema Operacional | Arquitetura / Empacotamento | Instalador | Link de Download |
| :--- | :--- | :--- | :--- |
| **macOS** | Apple Silicon (`arm64` — M1/M2/M3/M4) | Instalador `.dmg` | [Baixar para macOS (.dmg)](https://github.com/sandroassis/SuitePerfect/releases/latest/download/SuitePerfect-0.15.0-arm64.dmg) |
| **macOS** | Apple Silicon (`arm64`) | Arquivo compactado `.zip` | [Baixar para macOS (.zip)](https://github.com/sandroassis/SuitePerfect/releases/latest/download/SuitePerfect-0.15.0-arm64-mac.zip) |
| **Windows** | Windows 10 / 11 (`x64`) | Instalador `.exe` (NSIS) | [Baixar para Windows (.exe)](https://github.com/sandroassis/SuitePerfect/releases/latest) |
| **Linux (Flatpak)** | Todas as distros (`x86_64`) | Pacote `.flatpak` | [Baixar para Linux (Flatpak)](https://github.com/sandroassis/SuitePerfect/releases/latest) |
| **Linux (AppImage / .deb)** | Ubuntu, Debian e derivados (`x86_64`) | `.AppImage` / `.deb` | [Baixar para Linux (.AppImage / .deb)](https://github.com/sandroassis/SuitePerfect/releases/latest) |

> **Todas as versões e históricos:** acesse [github.com/sandroassis/SuitePerfect/releases](https://github.com/sandroassis/SuitePerfect/releases).

### Instruções rápidas de instalação

- **macOS:** abra o arquivo `.dmg` e arraste o **SuitePerfect** para a pasta **Aplicativos**. Na primeira abertura (caso o macOS exiba aviso de desenvolvedor não verificado), clique com o botão direito em `SuitePerfect.app` → **Abrir** → **Abrir**.
- **Windows:** execute o instalador `.exe` e siga as etapas na tela. As extensões nativas `.sp*` e os ícones dos módulos serão registrados automaticamente.
- **Linux (Flatpak):** instale o pacote `.flatpak` baixado com:
  ```bash
  flatpak install --user ./SuitePerfect-*.flatpak
  flatpak run com.suiteperfect.app
  ```

---

## Por que usar o SuitePerfect?

- **Um único app, 7 módulos completos:** abra documentos, planilhas, apresentações, PDFs, Markdown, HTML e quadros brancos lado a lado em abas, com inicialização rápida e interface unificada (tema claro, escuro ou automático do sistema).
- **100% Local-First e privado:** seus arquivos permanecem no seu computador e funcionam totalmente offline.
- **IA integrada com liberdade de provedor:** use suas próprias chaves de API (OpenAI, Anthropic, Google Gemini, modelos compatíveis com OpenAI ou modelos locais via Ollama/LM Studio) diretamente ao lado de cada editor.
- **Atualizações automáticas integradas:** o SuitePerfect verifica novas versões diretamente em [Releases](https://github.com/sandroassis/SuitePerfect/releases) pelo menu **Ajuda › Procurar atualizações...** ou em segundo plano.

---

## Capturas de Tela

| SuitePerfect Docs (Documentos) | SuitePerfect Sheets (Planilhas) |
| :---: | :---: |
| <img src="docs/screenshots/docs.png" alt="SuitePerfect Docs" width="100%" /> | <img src="docs/screenshots/sheets.png" alt="SuitePerfect Sheets" width="100%" /> |

| SuitePerfect Whiteboard (Quadro Branco) | SuitePerfect PDF (Leitor e Editor) |
| :---: | :---: |
| <img src="docs/screenshots/whiteboard.png" alt="SuitePerfect Whiteboard" width="100%" /> | <img src="docs/screenshots/pdf.png" alt="SuitePerfect PDF" width="100%" /> |

---

## Módulos e Formatos Nativos

Cada módulo do **SuitePerfect** possui **ícone próprio** e **extensão nativa exclusiva (`.sp*`)** reconhecida pelo sistema operacional, mantendo **100% de compatibilidade** para abrir, editar e salvar nos formatos padrão de mercado:

| Módulo | Ícone | Extensão Nativa | Formatos Compatíveis | Principais Recursos |
| :--- | :---: | :---: | :--- | :--- |
| **Docs** | <img src="apps/shell/src/renderer/src/assets/file-docx.svg" width="28" height="28" alt="Docs" /> | `.spdoc` | `.docx`, `.doc`, `.dot`, `.odt`, `.ott`, `.hwp`, `.hwpx` | Editor de texto completo, estilos, tabelas, cabeçalhos, controle de alterações, comentários e exportação para PDF/HTML/Markdown. |
| **Sheets** | <img src="apps/shell/src/renderer/src/assets/file-xlsx.svg" width="28" height="28" alt="Sheets" /> | `.spsheet` | `.xlsx`, `.xlsm`, `.xls`, `.csv`, `.tsv`, `.ods`, `.ots` | Planilhas com motor nativo em Rust, **fórmulas em Português do Brasil**, gráficos, filtros, tabelas dinâmicas e formatação condicional. |
| **Slides** | <img src="apps/shell/src/renderer/src/assets/file-pptx.svg" width="28" height="28" alt="Slides" /> | `.spslide` | `.pptx`, `.ppt`, `.odp`, `.otp` | Criação e edição de apresentações, animações, modo apresentador e exportação em alta fidelidade. |
| **PDF** | <img src="apps/shell/src/renderer/src/assets/file-pdf.svg" width="28" height="28" alt="PDF" /> | `.sppdf` | `.pdf` | Leitura rápida, anotações, marcações, preenchimento, comparação de documentos, assinatura e redução de tamanho. |
| **Markdown** | <img src="apps/shell/src/renderer/src/assets/file-md.svg" width="28" height="28" alt="Markdown" /> | `.spmd` | `.md`, `.markdown`, `.txt`, `.json` | Editor por blocos e código-fonte com visualização em tempo real, diagramas, fórmulas KaTeX e exportação para Word/PDF. |
| **HTML** | <img src="apps/shell/src/renderer/src/assets/file-html.svg" width="28" height="28" alt="HTML" /> | `.sphtml` | `.html`, `.htm` | Edição de páginas HTML com pré-visualização instantânea ao vivo e exportação. |
| **Whiteboard** | <img src="apps/shell/src/renderer/src/assets/file-whiteboard.svg" width="28" height="28" alt="Whiteboard" /> | `.spboard` | `.board`, `.whiteboard`, `.vsdx`, `.vsdm` | Quadro branco infinito para fluxogramas, mapas mentais, diagramas e importação de arquivos Visio. |

---

## Fórmulas em Português do Brasil

O módulo **SuitePerfect Sheets** conta com uma camada nativa de tradução bidirecional de fórmulas no **padrão Excel Brasil**, com suporte a mais de **220 funções oficiais em PT-BR** e separador de argumentos por **ponto e vírgula (`;`)**:

- **Exemplos suportados diretamente na célula e na barra de fórmulas:**
  - `=SOMA(A1:G17)` (também aceita minúsculas: `=soma(A1:G17)`)
  - `=SE(A1>10; "Sim"; "Não")`
  - `=MÉDIA(B2:B20)` (aceita digitação com ou sem acento, como `=media(B2:B20)`)
  - `=SEERRO(PROCV(A2; Dados!A:C; 3; FALSO()); "Não encontrado")`
  - `=CONT.SE(A1:A50; ">100")`
  - `=ARREDONDAR.PARA.CIMA(C3; 2)`
- **Compatibilidade total:** ao salvar em `.spsheet` ou `.xlsx`, as fórmulas são armazenadas no padrão OOXML internacional — abrindo perfeitamente no Microsoft Excel, LibreOffice Calc e Google Planilhas. Fórmulas digitadas em inglês também continuam funcionando normalmente.

---

## Atualizações Automáticas

O **SuitePerfect** possui verificador de atualizações integrado apontando para este repositório:
- Para verificar manualmente: abra o menu **Ajuda › Procurar atualizações...**.
- Quando uma nova versão for publicada em [Releases](https://github.com/sandroassis/SuitePerfect/releases), o aplicativo exibe o card de atualização, faz o download com barra de progresso e instala automaticamente ao reiniciar.

---

## Desenvolvimento e Compilação Local

### Pré-requisitos
- **Node.js** `>= 22.12.0` e **npm** `>= 10`
- **Rust (`cargo`)** para compilar o motor nativo de planilhas (`apps/sheets/native/xlsx-engine`)

### Comandos principais

```bash
# 1. Clonar o repositório
git clone https://github.com/sandroassis/SuitePerfect.git
cd SuitePerfect

# 2. Instalar dependências
npm install

# 3. Rodar em modo desenvolvimento
NODE_OPTIONS=--max-old-space-size=4096 npm run dev

# 4. Compilar build de produção (todos os módulos)
NODE_OPTIONS=--max-old-space-size=4096 npm run build:all

# 5. Executar o app compilado localmente (abertura rápida)
npx electron apps/shell
```

### Gerar instaladores localmente

```bash
# macOS (.dmg e .zip — executar no macOS)
CSC_IDENTITY_AUTO_DISCOVERY=false NODE_OPTIONS=--max-old-space-size=4096 npm run dist:mac -w @genoffice/shell

# Linux (Flatpak, AppImage e .deb — executar no Linux com flatpak-builder)
NODE_OPTIONS=--max-old-space-size=4096 npm run dist:linux -w @genoffice/shell

# Windows (.exe NSIS — executar no Windows)
NODE_OPTIONS=--max-old-space-size=4096 npm run dist:win
```

### Publicar uma nova Release automática (CI/CD)

O workflow [.github/workflows/release-suiteperfect.yml](.github/workflows/release-suiteperfect.yml) compila e publica automaticamente os instaladores de **macOS**, **Windows** e **Linux (Flatpak/AppImage/.deb)** no GitHub Releases sempre que uma tag `v*` é enviada:

```bash
# Atualize a versão em apps/shell/package.json (ex.: 0.16.0), faça commit e execute:
git tag v0.16.0
git push origin v0.16.0
```

---

## Licença e Créditos

Distribuído sob a licença **Apache-2.0** — consulte [LICENSE](LICENSE) e [NOTICE](NOTICE) para mais detalhes.  
Baseado no projeto open-source [GenOffice](https://github.com/genspark-ai/genoffice), personalizado e adaptado para **SuitePerfect**.
