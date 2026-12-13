# OfficeTab-rs 📑✨

<p align="center"><b>🇧🇷 Português</b> | <a href="README.en.md">🇺🇸 English</a> | <a href="README.es.md">🇪🇸 Español</a></p>

> **Suplemento COM nativo em Rust para adicionar uma interface de documentos com abas (TDI), ultrarrápida e sem flicker, a toda a suíte Microsoft Office.**

[![Download Direto v0.3.1](https://img.shields.io/badge/Download_Direto-v0.3.1_(Setup_x64)-blue?style=for-the-badge&logo=windows)](https://github.com/washingtonwdc/officetab-rs/releases/latest)
[![Licença](https://img.shields.io/badge/Licen%C3%A7a-Apache_2.0-blue.svg?style=for-the-badge)](LICENSE)
[![Rust](https://img.shields.io/badge/Rust-2024-orange.svg?style=for-the-badge&logo=rust)](https://www.rust-lang.org/)
[![Microsoft Office](https://img.shields.io/badge/Office-2016_%7C_2019_%7C_2021_%7C_365-green.svg?style=for-the-badge)](https://www.office.com/)

---

### 🎨 Galeria Visual — Abas Reais no Office & Configurador Fluent Design

| Abas Reais no Microsoft Word | Abas Reais no Microsoft Excel |
| :---: | :---: |
| ![Abas no Microsoft Word](docs/images/word-tabs.png) | ![Abas no Microsoft Excel](docs/images/excel-tabs.png) |

| Os 5 Estilos de Abas (Chrome, Fluent, Glass 3D, Clássico e Minimalista) | Painel de Configurações Moderno (Modo Claro/Escuro e Preview ao Vivo) |
| :---: | :---: |
| ![Estilos de Abas do OfficeTab-rs](docs/images/tab-styles.jpg) | ![Configurador Fluent Design do OfficeTab-rs](docs/images/configurator-fluent.jpg) |

---

## Sumário

- [Visão Geral](#-visão-geral)
- [Novidades da v0.3.1](#-novidades-da-v031)
- [Principais Recursos](#-principais-recursos)
- [Suíte Microsoft Office Suportada](#-suíte-microsoft-office-suportada)
- [Atalhos e Interações](#-atalhos-e-interações)
- [Instalação](#-instalação)
- [Compilação e Desenvolvimento](#-compilação-e-desenvolvimento)
- [Diagnóstico e Depuração](#-diagnóstico-e-depuração)
- [Arquitetura do Projeto](#-arquitetura-do-projeto)
- [Roadmap & Como Ajudar](#-roadmap--como-ajudar)
- [Documentação Adicional](#-documentação-adicional)
- [Licença](#-licença)

---

## 📌 Visão Geral

O **OfficeTab-rs** é um suplemento COM (*in-process DLL*) escrito 100% em **Rust** sobre as APIs nativas Win32 (`windows-rs`), projetado para transformar a navegação entre documentos no Microsoft Office em uma experiência fluida ao estilo navegador — com alto desempenho, renderização GDI com *double-buffering* (zero *flicker*), segurança de memória e integração nativa via COM (`IDispatch`).

---

## 🆕 Novidades da v0.3.1

A versão **0.3.1** traz um painel de configurações totalmente redesenhado no estilo **Windows 11 Fluent Design**, **recarregamento em tempo real**, **5 estilos de abas configuráveis**, **adaptação automática ao Modo Escuro do Office** e **suporte multilíngue (PT-BR, EN, ES)**.

<details>
<summary>Clique para expandir os detalhes técnicos da v0.3.1</summary>

- **Configurador Windows 11 Fluent Design (`officetab-config.exe`):** barra lateral (*sidebar*), alternância entre modo claro e escuro, *toggle switches* modernos, pré-visualização ao vivo fiel ao tema, suporte dinâmico a múltiplos monitores/DPI (`WM_DPICHANGED`) e navegação por teclado (`IsDialogMessageW`).
- **Recarregamento em Tempo Real no Office:** ao salvar ou importar configurações no painel, todas as janelas abertas do Office recebem `WM_OFFICETAB_RECARREGAR` e aplicam imediatamente o novo tema, estilo, idioma e fonte sem reiniciar o aplicativo.
- **5 Estilos Visuais de Abas:** escolha entre **Chrome** (arredondado moderno), **Fluent** (elevado com destaque), **Glass 3D** (profundidade adaptativa para temas claros e escuros), **Clássico** (retangular tradicional) e **Minimalista** (linha inferior limpa), com recorte `SetWindowRgn` alinhado ao estilo selecionado.
- **Adaptação Automática ao Modo Escuro do Office:** detecção automática da Ribbon escura do Office para garantir contraste perfeito de texto, bordas e botão `+` mesmo quando um tema claro está selecionado.
- **Suporte Multilíngue (`pt`, `en`, `es`):** seletor de idioma com troca ao vivo no configurador e tradução automática de tooltips e menu de contexto das abas no Office.
- **Estabilidade COM, Win32 e Persistência:** guards RAII para `VARIANT` (`VariantClear`), `HKEY` (`RegCloseKey`) e `LoadLibraryW`/`FreeLibrary`, escrita atômica de arquivos JSON portáteis, sincronização completa de favoritos no Registro e validação de arquitetura PE no instalador.

</details>

---

## ✨ Principais Recursos

### 🗂️ Manipulação de Múltiplos Arquivos em Uma Só Janela
- **Modo Janela Única (Single Window Mode):** mantém uma única janela visível na tela e na barra de tarefas enquanto alterna entre documentos abertos no Word, Excel, PowerPoint e demais aplicativos da suíte.
- **Ordem Global Fixa (`ordem_global`):** todas as janelas compartilham exatamente a mesma ordem estável de abas — ao clicar em uma aba, ela permanece na mesma posição e recebe o destaque visual de aba ativa.

### 🌐 Fluxo de Trabalho ao Estilo Navegador
- **Alternância em 1 Clique:** troca imediata com pintura forçada fora do lock global (zero atraso e zero tela branca).
- **Fechamento Seguro Nativo via COM:** ao fechar uma aba pelo botão `×` (que exibe tooltip traduzido ao posicionar o cursor), clique do meio ou `Ctrl+W`, o add-in invoca `Workbooks(i).Close()`, `Documents(i).Close()` ou `Presentations(i).Close()` diretamente via COM, fechando exclusivamente o arquivo escolhido sem encerrar o aplicativo inteiro.
- **Renomear e Salvar Diretamente na Aba:** use **Renomear e Salvar...** no menu de contexto para salvar o documento ativo com novo nome nativamente via COM (`SaveAs`), mantendo o foco e a sincronização das abas.
- **Criação Rápida:** clique no botão `+` ou dê duplo clique na área livre da barra para abrir um novo documento via COM.

### 📑 Agrupamento Flexível com Arrastar e Soltar
- **Arrastar e Soltar (`Drag-and-Drop`) na Barra de Abas:** arraste qualquer aba horizontalmente para reordenar e organizar seus arquivos por projeto ou prioridade em tempo real.

### 🏷️ Etiquetas Coloridas Inteligentes
- **Cor Individual por Aba:** clique com o botão direito sobre qualquer aba para atribuir uma etiqueta colorida (`Verde`, `Azul`, `Roxa`, `Vermelha` ou `Limpar Etiqueta Colorida`), facilitando a identificação visual instantânea entre dezenas de arquivos.
- **Persistência de Tema e Destaque:** suporta temas claros/escuros, cores personalizadas e gravação de `CustomAccentColor` no Registro do Windows (`HKCU`) ou em arquivo JSON portátil.

### 🎨 Layout Adaptativo e Zero-Flicker
- **Identidade Visual por Aplicativo:** badge nativo à esquerda de cada aba (`W`, `X`, `P`, `A`, `J`, `V`, `B`), aba ativa destacada com a fonte e tamanho do tema e largura adequada para exibir nomes completos de arquivos.
- **Fundo Transparente Sincronizado com o Tema do Office:** amostragem automática da cor real da interface do Office (`amostrar_cor_office`) combinada com recorte `SetWindowRgn` alinhado ao estilo ativo e *double-buffering* GDI (`CreateCompatibleDC` + `BitBlt`), eliminando faixas brancas e cintilação.
- **Detecção Inteligente de Tela Inicial e Backstage:** oculta automaticamente a barra na tela de abertura (*Boa noite / Novo* do Excel sem `EXCEL7`, Start Screen do Word sem `_WwG`), no menu *Arquivo* (Backstage) e no modo apresentação do PowerPoint.

---

## 🧩 Suíte Microsoft Office Suportada

O registro COM ativa automaticamente o suplemento (`OfficeTabRs.Connect`, `LoadBehavior = 3`) para os **7 aplicativos** da suíte, todos compatíveis com os **5 estilos configuráveis** e **paleta adaptativa por aplicativo**:

| Aplicativo | Classe Principal | Badge | Estilo Visual da Aba |
| :--- | :--- | :---: | :--- |
| **Microsoft Word** | `OpusApp` | `W` (Azul) | 5 estilos configuráveis + paleta adaptativa |
| **Microsoft Excel** | `XLMAIN` | `X` (Verde) | 5 estilos configuráveis + paleta adaptativa |
| **Microsoft PowerPoint** | `PPTFrameClass` | `P` (Laranja) | 5 estilos configuráveis + paleta adaptativa |
| **Microsoft Access** | `OMain` | `A` (Vinho) | 5 estilos configuráveis + paleta adaptativa |
| **Microsoft Project** | `JWinProj` / `WINPROJ` | `J` (Verde) | 5 estilos configuráveis + paleta adaptativa |
| **Microsoft Visio** | `VISIOA` | `V` (Azul) | 5 estilos configuráveis + paleta adaptativa |
| **Microsoft Publisher** | `MSPUB` | `B` (Verde-água) | 5 estilos configuráveis + paleta adaptativa |

---

## ⌨️ Atalhos e Interações

| Ação | Atalho / Gesto |
| :--- | :--- |
| Alternar para próxima aba | `Ctrl + Tab` ou rolagem do mouse sobre a barra |
| Alternar para aba anterior | `Ctrl + Shift + Tab` ou rolagem do mouse |
| Criar novo documento | Botão `+`, duplo clique na barra ou `Ctrl + T` |
| Fechar apenas a aba atual | Botão `×`, botão do meio do mouse, `Ctrl + W` ou `Ctrl + F4` |
| Reordenar abas | Arrastar e soltar (`Drag-and-Drop`) horizontalmente |
| Etiquetas coloridas e ações extras | Clique com o botão direito sobre a aba (Fechar Outras, Fechar à Direita, Copiar Caminho, Abrir Pasta, Cor da Aba) |

---

## 🚀 Instalação

### Opção 1: Instalador Gráfico Windows (Recomendado)
Baixe e execute o instalador Inno Setup na página de [**Releases (`OfficeTab-rs-Setup-v0.3.1.exe`)**](https://github.com/washingtonwdc/officetab-rs/releases/latest):
- Instala a DLL COM x64 (`officetab_rs.dll`), o configurador (`officetab-config.exe`) e o ícone oficial (`officetab-config.ico`).
- Registra o suplemento automaticamente nos 7 aplicativos do Office e limpa entradas antigas em *Itens Desabilitados (Resiliency)*.

### Opção 2: Script em 1 Clique (`Instalar.bat` / PowerShell)
```powershell
# Instalar e registrar o suplemento
.\Instalar-OfficeTab.ps1

# Verificar integridade e registro COM
.\Testar-OfficeTab.ps1

# Desinstalar completamente
.\Desinstalar-OfficeTab.ps1
```
Também é possível dar duplo clique em [`Instalar.bat`](Instalar.bat), [`Configurar.bat`](Configurar.bat), [`Testar.bat`](Testar.bat) ou [`Desinstalar.bat`](Desinstalar.bat).

> Consulte o guia detalhado em [`GUIA_INSTALADORES.md`](GUIA_INSTALADORES.md).

---

## 🛠️ Compilação e Desenvolvimento

### Pré-requisitos
- Windows 10 ou 11 (x64)
- Microsoft Office 2016, 2019, 2021 ou Microsoft 365 (x64)
- [Rust Toolchain](https://rustup.rs/) (edição 2024)
- [Inno Setup 6](https://jrsoftware.org/isinfo.php) (opcional, apenas para gerar o instalador `.exe`)

### Comandos de Verificação e Build
```powershell
# Clonar o repositório
git clone https://github.com/washingtonwdc/officetab-rs.git
cd officetab-rs

# Validação estrita de qualidade (0 warnings)
cargo clippy --all-targets -- -W clippy::all

# Executar toda a suíte de testes (52 testes unitários)
cargo test --workspace

# Gerar binários otimizados de produção (target\release\officetab_rs.dll e officetab-config.exe)
cargo build --release --lib --bin officetab-config

# Gerar o instalador gráfico Windows com Inno Setup 6 (saída em dist\OfficeTab-rs-Setup-v0.3.1.exe)
& "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" installer.iss
```

---

## 🔍 Diagnóstico e Depuração

Para garantir máxima fluidez na thread de UI do Office, a gravação de logs em disco fica **desativada por padrão**.

Caso precise investigar algum comportamento em ambiente específico, defina a variável de ambiente `OFFICETAB_DEBUG=1` antes de abrir o aplicativo Office:

```powershell
$env:OFFICETAB_DEBUG = "1"
```

Com a variável ativa, o suplemento grava eventos de diagnóstico em `officetab.log` no mesmo diretório da DLL (`officetab_rs.dll`).

---

## 🏗️ Arquitetura do Projeto

```text
officetab-rs/
├── src/
│   ├── lib.rs                 # Exportações COM (DllGetClassObject, DllCanUnloadNow, DllRegisterServer)
│   ├── com_addin_simple.rs    # ABI binário IDTExtensibility2/IClassFactory, VariantGuard e automação COM
│   ├── tab_manager.rs         # Ciclo de vida Win32, Modo Janela Única, 5 estilos, i18n, Modo Escuro do Office
│   ├── tab_control.rs         # Subclassing de SysTabControl32, drag-and-drop, WM_ERASEBKGND e DPI
│   ├── subclass.rs            # Subclassing de janelas Office e despacho diferido de mensagens WM_APP
│   ├── theme.rs               # Paletas, presets e utilitários GDI
│   ├── persistence.rs         # Persistência no Registro (HKCU) com RAII e modo portátil JSON atômico
│   ├── utils.rs               # Utilitários de DPI, caminhos de documentos e área de transferência
│   ├── implementation.rs      # Orquestração de inicialização e encerramento do add-in
│   ├── license.rs             # Módulo de persistência e validação offline de licença
│   └── config_main.rs         # Configurador gráfico Fluent Design (officetab-config.exe)
├── docs/
│   ├── images/                # Capturas e ícone oficial usados na documentação
│   ├── API.md                 # Referência da API pública em Rust
│   └── DEVELOPER_GUIDE.md     # Guia técnico de arquitetura e manutenção
├── build.rs                   # Script de build (embed de ícone/manifest no configurador)
├── installer.iss              # Script do instalador Inno Setup 6
├── officetab-config.ico       # Ícone oficial do aplicativo e instalador
├── officetab-config.manifest  # Manifesto Win32 (Common Controls v6 + PerMonitorV2 DPI)
├── Instalar-OfficeTab.ps1     # Script automatizado de instalação e registro COM
├── Desinstalar-OfficeTab.ps1  # Script de remoção limpa
├── Testar-OfficeTab.ps1       # Script de diagnóstico e checagem de integridade
└── Cargo.toml                 # Manifesto do pacote e features Win32
```

---

## 🤝 Roadmap & Como Ajudar

O **OfficeTab-rs** é um projeto independente em código aberto e a participação da comunidade faz toda a diferença:

- **Teste em diferentes versões do Office:** experimente no Office 2016, 2019, 2021 e Microsoft 365 (temas claro, colorido, cinza escuro e preto) e reporte qualquer incompatibilidade.
- **Abra Issues com logs de diagnóstico:** ao encontrar um bug, ative `$env:OFFICETAB_DEBUG = "1"`, reproduza o problema e anexe o `officetab.log` na Issue.
- **Contribua com código e traduções:** Pull Requests para novos idiomas, melhorias de acessibilidade, posicionamento lateral/inferior de abas e novos presets de temas são muito bem-vindos! Confira [`CONTRIBUTING.md`](CONTRIBUTING.md).

---

## 📚 Documentação Adicional

- [**Registro de Alterações (`CHANGELOG.md`)**](CHANGELOG.md)
- [**Referência da API (`docs/API.md`)**](docs/API.md)
- [**Guia do Desenvolvedor (`docs/DEVELOPER_GUIDE.md`)**](docs/DEVELOPER_GUIDE.md)
- [**Guia de Instaladores (`GUIA_INSTALADORES.md`)**](GUIA_INSTALADORES.md)
- [**Como Contribuir (`CONTRIBUTING.md`)**](CONTRIBUTING.md)

---

## 📜 Licença

Distribuído sob a licença **[Apache License 2.0](LICENSE)**.  
Implementação independente em código aberto, sem qualquer código proprietário de terceiros.
