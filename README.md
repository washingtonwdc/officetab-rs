# OfficeTab-rs 📑✨

> **Suplemento COM nativo em Rust para adicionar uma interface de documentos com abas (TDI), ultrarrápida e sem flicker, a toda a suíte Microsoft Office.**

[![Licença](https://img.shields.io/badge/Licen%C3%A7a-Apache_2.0-blue.svg)](LICENSE)
[![Rust](https://img.shields.io/badge/Feito_com-Rust_2024-orange.svg)](https://www.rust-lang.org/)
[![Plataforma](https://img.shields.io/badge/Plataforma-Windows_10_%7C_11_(x64)-lightgrey.svg)](https://www.microsoft.com/windows)
[![Microsoft Office](https://img.shields.io/badge/Office-2016_%7C_2019_%7C_2021_%7C_365-green.svg)](https://www.office.com/)
[![Versão](https://img.shields.io/badge/Vers%C3%A3o-0.3.1-brightgreen.svg)](Cargo.toml)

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
- [Documentação Adicional](#-documentação-adicional)
- [Licença](#-licença)

---

## 📌 Visão Geral

O **OfficeTab-rs** é um suplemento COM (*in-process DLL*) escrito 100% em **Rust** sobre as APIs nativas Win32 (`windows-rs`), projetado para transformar a navegação entre documentos no Microsoft Office em uma experiência fluida ao estilo navegador — com alto desempenho, renderização GDI com *double-buffering* (zero *flicker*), segurança de memória e integração nativa via COM (`IDispatch`).

---

## 🆕 Novidades da v0.3.1

- **Novo Configurador Windows 11 Fluent Design (`officetab-config.exe`):** interface redesenhada com barra lateral (*sidebar*), alternância entre modo claro e escuro, *toggle switches* modernos, pré-visualização ao vivo fiel ao tema, suporte dinâmico a múltiplos monitores/DPI (`WM_DPICHANGED`) e navegação por teclado (`IsDialogMessageW`).
- **Recarregamento em Tempo Real no Office:** ao salvar ou importar configurações no painel, todas as janelas abertas do Office recebem `WM_OFFICETAB_RECARREGAR` e aplicam imediatamente o novo tema, estilo e fonte sem reiniciar o aplicativo.
- **5 Estilos Visuais de Abas:** escolha entre **Chrome** (arredondado moderno), **Fluent** (elevado com destaque), **Glass 3D** (profundidade adaptativa para temas claros e escuros), **Clássico** (retangular tradicional) e **Minimalista** (linha inferior limpa), com recorte `SetWindowRgn` alinhado ao estilo selecionado.
- **Adaptação Automática ao Modo Escuro do Office:** detecção automática da Ribbon escura do Office para garantir contraste perfeito de texto, bordas e botão `+` mesmo quando um tema claro está selecionado.
- **Suporte Multilíngue (PT-BR, EN, ES):** seleção de idioma (**Português (Brasil)**, **English** e **Español**) com troca ao vivo no configurador (`officetab-config.exe`) e tradução automática dos tooltips e menu de contexto das abas no Office.
- **Estabilidade COM, Win32 e Persistência:** guards RAII para `VARIANT` (`VariantClear`), `HKEY` (`RegCloseKey`) e `LoadLibraryW`/`FreeLibrary`, escrita atômica de arquivos JSON portáteis, sincronização completa de favoritos no Registro e validação de arquitetura PE no instalador.

---

## ✨ Principais Recursos

### 🗂️ Manipulação de Múltiplos Ficheiros numa Só Janela
- **Modo Janela Única (Single Window Mode):** mantém uma única janela visível na tela e na barra de tarefas enquanto alterna entre documentos abertos no Word, Excel, PowerPoint e demais aplicativos da suíte.
- **Ordem Global Fixa (`ordem_global`):** todas as janelas compartilham exatamente a mesma ordem estável de abas — ao clicar em uma aba, ela permanece na mesma posição e recebe o destaque visual de aba ativa.

### 🌐 Fluxo de Trabalho ao Estilo Navegador
- **Alternância em 1 Clique:** troca imediata com pintura forçada fora do lock global (zero atraso e zero tela branca).
- **Fechamento Seguro Nativo via COM:** ao fechar uma aba pelo botão `×` (que exibe tooltip `"Fechar"` ao posicionar o cursor), clique do meio ou `Ctrl+W`, o add-in invoca `Workbooks(i).Close()`, `Documents(i).Close()` ou `Presentations(i).Close()` diretamente via COM, fechando exclusivamente o arquivo escolhido sem encerrar o aplicativo inteiro.
- **Renomear e Salvar Diretamente na Aba:** use **Renomear e Salvar...** no menu de contexto (ou a opção dedicada de renomeação) para salvar o documento ativo com novo nome nativamente via COM (`SaveAs`), mantendo o foco e a sincronização das abas.
- **Criação Rápida:** clique no botão `+` ou dê duplo clique na área livre da barra para abrir um novo documento via COM.

### 📑 Agrupamento Flexível com Arrastar e Largar
- **Drag-and-Drop na Barra de Abas:** arraste qualquer aba horizontalmente para reordenar e organizar seus arquivos por projeto ou prioridade em tempo real.

### 🏷️ Etiquetas Coloridas Inteligentes
- **Cor Individual por Aba:** clique com o botão direito sobre qualquer aba para atribuir uma etiqueta colorida (`Verde`, `Azul`, `Roxa`, `Vermelha` ou `Limpar Etiqueta Colorida`), facilitando a identificação visual instantânea entre dezenas de arquivos.
- **Persistência de Tema e Destaque:** suporta temas claros/escuros, cores personalizadas e gravação de `CustomAccentColor` no Registro do Windows (`HKCU`) ou em arquivo JSON portátil.

### 🎨 Layout Adaptativo e Zero-Flicker
- **Identidade Visual por Aplicativo:** badge nativo à esquerda de cada aba (`W`, `X`, `P`, `A`, `J`, `V`, `B`), formato de aba dedicado por produto (incluindo estilo nativo de guia de planilha no Excel e largura padronizada também no Word), aba ativa destacada com texto em negrito (`Segoe UI Semibold`) e largura adequada para exibir nomes completos de arquivos.
- **Fundo Transparente Sincronizado com o Tema do Office:** amostragem automática da cor real da interface do Office (`amostrar_cor_office`) combinada com recorte `SetWindowRgn` e *double-buffering* GDI (`CreateCompatibleDC` + `BitBlt`), eliminando faixas brancas e cintilação na inicialização, no redimensionamento e na alternância.
- **Detecção Inteligente de Tela Inicial e Backstage:** oculta automaticamente a barra na tela de abertura (*Boa noite / Novo* do Excel sem `EXCEL7`, Start Screen do Word sem `_WwG`), no menu *Arquivo* (Backstage) e no modo apresentação do PowerPoint.

---

## 🧩 Suíte Microsoft Office Suportada

O registro COM ativa automaticamente o suplemento (`OfficeTabRs.Connect`, `LoadBehavior = 3`) para os **7 aplicativos** da suíte:

| Aplicativo | Classe Principal | Badge | Estilo Visual da Aba |
| :--- | :--- | :---: | :--- |
| **Microsoft Word** | `OpusApp` | `W` (Azul) | Cantos arredondados suaves |
| **Microsoft Excel** | `XLMAIN` | `X` (Verde) | Trapezoidal (estilo navegador) |
| **Microsoft PowerPoint** | `PPTFrameClass` | `P` (Laranja) | Angular chanfrado |
| **Microsoft Access** | `OMain` | `A` (Vinho) | Cantos arredondados suaves |
| **Microsoft Project** | `JWinProj` / `WINPROJ` | `J` (Verde) | Cantos arredondados suaves |
| **Microsoft Visio** | `VISIOA` | `V` (Azul) | Cantos arredondados suaves |
| **Microsoft Publisher** | `MSPUB` | `B` (Verde-água) | Cantos arredondados suaves |

---

## ⌨️ Atalhos e Interações

| Ação | Atalho / Gesto |
| :--- | :--- |
| Alternar para próxima aba | `Ctrl + Tab` ou rolagem do mouse sobre a barra |
| Alternar para aba anterior | `Ctrl + Shift + Tab` ou rolagem do mouse |
| Criar novo documento | Botão `+`, duplo clique na barra ou `Ctrl + T` |
| Fechar apenas a aba atual | Botão `×`, botão do meio do mouse, `Ctrl + W` ou `Ctrl + F4` |
| Reordenar abas | Arrastar e largar (`Drag-and-Drop`) horizontalmente |
| Etiquetas coloridas e ações extras | Clique com o botão direito sobre a aba (Fechar Outras, Fechar à Direita, Copiar Caminho, Abrir Pasta, Cor da Aba) |

---

## 🚀 Instalação

### Opção 1: Instalador Gráfico Windows (Recomendado)
Execute o instalador Inno Setup (`dist\OfficeTab-rs-Setup-v0.3.1.exe` ou [`installers/OfficeTab-rs-Setup-latest.exe`](installers/OfficeTab-rs-Setup-latest.exe)):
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

### Comandos de Verificação e Build
```powershell
# Clonar o repositório
git clone https://github.com/washingtonwdc/officetab-rs.git
cd officetab-rs

# Validação estrita de qualidade (0 warnings)
cargo clippy --all-targets -- -D warnings

# Executar toda a suíte de testes (52 testes unitários)
cargo test --all-targets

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
│   ├── com_addin_simple.rs    # ABI binário IDTExtensibility2/IClassFactory, catch_unwind e automação COM (Add / Close / SaveAs)
│   ├── tab_manager.rs         # Ciclo de vida Win32, Modo Janela Única, ordem global, etiquetas, double-buffering
│   ├── tab_control.rs         # Subclassing de SysTabControl32, drag-and-drop, WM_ERASEBKGND e DPI
│   ├── subclass.rs            # Subclassing de janelas Office e despacho diferido de mensagens WM_APP
│   ├── theme.rs               # Paletas, presets e utilitários GDI
│   ├── persistence.rs         # Persistência no Registro (HKCU) e modo portátil JSON
│   ├── utils.rs               # Utilitários de DPI, caminhos de documentos e área de transferência
│   ├── implementation.rs      # Orquestração de inicialização e encerramento do add-in
│   ├── license.rs             # Módulo experimental de persistência de licença
│   └── config_main.rs         # Aplicativo utilitário officetab-config
├── docs/
│   ├── API.md                 # Referência da API pública em Rust
│   └── DEVELOPER_GUIDE.md     # Guia técnico de arquitetura e manutenção
├── Instalar-OfficeTab.ps1     # Script automatizado de instalação e registro COM
├── Desinstalar-OfficeTab.ps1  # Script de remoção limpa
├── Testar-OfficeTab.ps1       # Script de diagnóstico e checagem de integridade
└── Cargo.toml                 # Manifesto do pacote e features Win32
```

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
