# Changelog — OfficeTab-rs

Todas as alterações notáveis deste projeto estão documentadas neste arquivo, seguindo o padrão [Keep a Changelog](https://keepachangelog.com/pt-BR/1.1.0/) e [Semantic Versioning](https://semver.org/lang/pt-BR/).

## [0.3.3] - 2026-12-14

### Corrigido
- **Tema do Office, Posicionamento e Renderização de UI (`tab_manager.rs`, `tab_control.rs`):**
  - Detecção do tema real do Office via `HKCU\Software\Microsoft\Office\16.0\Common\UI Theme` (com fallback em `AppsUseLightTheme`) e validação `pixel_compativel_com_tema_office` rejeitando sombras da Ribbon (`0x828282`) e barras amarelas de aviso (`0xD6FAFF`), além de `y_base.max(0)` em `pintar_faixa_fundo_pai`.
  - Removido falso positivo de modo Apresentação de Slides no PowerPoint (`paneClassDC` removido de `encontrar_fullpage_ou_screen`).
  - Eliminada lacuna branca de 7px abaixo da Ribbon no Word e PowerPoint priorizando `MsoCommandBarDock` e `NetUIHWND` sobre `DropShadow` em `calcular_y_ribbon`.
  - Removida retenção de lock (`GLOBAL_TAB_MANAGER`) em chamadas Win32 reentrantes (`preparar_destroy` + `executar_destroy_actions_fora_lock` e refatoração de `despachar_inicializar` com `try_lock()`).
  - Corrigido clique no botão `×` em abas inativas interceptando `WM_LBUTTONDOWN` em `tab_control.rs` (respeitando `show_close_button`) sem disparar `TCN_SELCHANGE`.
  - Proteção contra panic de `clamp` em telas High-DPI (`max_y = (altura_cliente - escala(40)).max(min_y)`), suporte à Barra de Fórmulas multilinha no Excel, remoção de `EXCEL2` de `CLASSES_DOC`, escala DPI em `calcular_altura_status_bar`, `SetWindowRgn(..., false)` assíncrono e `RedrawWindow` com `RDW_ALLCHILDREN` para evitar rastros visuais.
- **COM, Persistência, Licença, Registro e Instalador (`com_addin_simple.rs`, `persistence.rs`, `license.rs`, `registry_simple.rs`, `Instalar-OfficeTab.ps1`):**
  - Guardas `this.is_null()` -> `E_POINTER` em `OnConnection`/`OnDisconnection`, propagação de erros de `app.initialize()`, `Drop for AddinInstance`, preenchimento de `DISPID_UNKNOWN` em `GetIDsOfNames`, conversão segura de `BSTR` via `transmute`, validação de extensões conhecidas do Office (`EXTENSOES_OFFICE`) e suporte a `Projects` (`.mpp`/`.mpt`).
  - Isolamento de testes de registro em `persistence.rs` e `license.rs` em subchaves dedicadas por PID, propagação de erros de serialização/escrita e criação de diretório pai + contador atômico em `write_file_atomic`.
  - Propagação de erro em `get_current_module_path()` e correção de `REG_SAM_FLAGS` em `registry_simple.rs`; remoção de caminhos hardcoded, adição de `CLSID\{GUID}\ProgID` e fallback `WOW6432Node` em `Instalar-OfficeTab.ps1`.

## [0.3.2] - 2026-12-14

### Corrigido
- **Posicionamento da barra de abas no Excel (`tab_manager.rs`):**
  - Detecção da janela superior `EXCEL2` (Ribbon do Excel) em `calcular_y_ribbon`, combinada com a Barra de Fórmulas (`EXCEL;` / `EXCEL<`). Elimina o salto da barra de `y=89` para o fallback `escala(148)` (ex.: `y=170` em 110 DPI) quando a Barra de Fórmulas está oculta ou a Ribbon está recolhida.
  - Invalidação da faixa anterior na janela pai (`InvalidateRect(..., true)`) em `sincronizar_janela` sempre que `y_ribbon` ou a altura da barra mudar, impedindo rastros/duplicação visual da barra de abas ao expandir ou recolher a Ribbon.

## [0.3.1] - 2026-12-13

### Adicionado
- **Configurador Moderno Windows 11 Fluent Design (`config_main.rs`):** interface com barra lateral (*sidebar*), modo claro/escuro, *toggle switches*, pré-visualização ao vivo dos 5 estilos de abas, suporte a `WM_DPICHANGED`, ajuste automático à área de trabalho (`SPI_GETWORKAREA`) e navegação por teclado (`IsDialogMessageW`).
- **Recarregamento em Tempo Real:** `officetab-config.exe` notifica as janelas abertas do Office (`WM_OFFICETAB_RECARREGAR`) ao salvar ou importar configurações, atualizando tema, fonte, altura e região transparente instantaneamente.
- **5 Estilos de Abas Completos:** suporte consistente a **Chrome**, **Fluent**, **Glass 3D**, **Clássico** e **Minimalista** tanto no add-in (`tab_manager.rs`) quanto na pré-visualização (`config_main.rs`), com recorte `SetWindowRgn` alinhado ao estilo ativo.
- **Adaptação Automática ao Modo Escuro do Office:** leitura da cor real da Ribbon (`ULTIMA_COR_OFFICE`) para ajustar contraste de texto, abas e botão `+` quando o Office está em modo escuro.
- **Suporte Multilíngue (`pt`, `en`, `es`):** seletor de idioma com troca ao vivo no configurador (`config_main.rs`) e tradução dinâmica de tooltips e menu de contexto das abas (`tab_manager.rs`) para **Português (Brasil)**, **English** e **Español**.
- **Instalador e Ícone Oficial:** `installer.iss` e `officetab-config.manifest` atualizados para `0.3.1`, incluindo `officetab-config.ico` como ícone do instalador, desinstalador e atalhos.

### Corrigido
- **COM, Subclassing e Win32 (`com_addin_simple.rs`, `subclass.rs`, `implementation.rs`, `utils.rs`, `registry_simple.rs`, `lib.rs`):**
  - Guard RAII `VariantGuard` (`VariantClear`) eliminando vazamentos de `BSTR` e `IDispatch` em retornos antecipados.
  - Remoção da condição `count == 1` em `fechar_documento_com` / `renomear_e_salvar_documento_com` e leitura completa de `BSTR` via `SysStringLen`.
  - Contabilização de `FabricaSuplemento` em `OBJETOS_ATIVOS`, decremento após `drop` em `addin_release` e liberação de `OFFICE_APP_DISPATCH` em `addin_on_begin_shutdown`.
  - Correção de `unsubclass_all` (liberação de lock antes de `RemoveWindowSubclass` + validação de thread/janela) e fallback de DPI (`GetDeviceCaps`).
- **UI e GDI (`tab_manager.rs`, `tab_control.rs`, `config_main.rs`):**
  - Aplicação das flags `mouse_wheel_scroll` e `drag_drop_reorder` em runtime; fonte da aba ativa respeitando `theme.font_name` e `theme.font_size`; contraste garantido em temas com `bar_background` escuro (ex.: *Excel Emerald*).
  - Limpeza de `self.font.take()` no fallback de `aplicar_fonte_tema` e `FreeLibrary` após `LoadLibraryW` em `config_main.rs`.
- **Persistência, Licença e Scripts (`persistence.rs`, `license.rs`, `Instalar-OfficeTab.ps1`, `Configurar.bat`):**
  - Wrappers RAII `RegKeyGuard` (`RegCloseKey`), abertura `KEY_READ` em `load_config` / `load_license_from_registry`, leitura dinâmica com retry em `ERROR_MORE_DATA`, escrita atômica de arquivos JSON e sincronização/limpeza de `Favorites`.
  - Verificação de `$DllPath` vazio, checagem de arquitetura PE (x86/x64) e limpeza de `Resiliency\DisabledItems` nas versões `14.0`, `15.0` e `16.0` em `Instalar-OfficeTab.ps1`.

## [0.3.0] - 2026-12-11

### Adicionado
- **Renomear e Salvar Abas via COM:** opção de renomear e salvar documentos diretamente pela aba (`renomear_e_salvar_documento_com` / `WM_OFFICETAB_RENOMEAR_ABA` com chamada `SaveAs` nativa no Word, Excel e PowerPoint).
- **Estilo Nativo de Planilhas no Excel e Largura Padronizada no Word:** abas no Excel estilizadas como guias nativas de planilha e largura uniforme entre Word e Excel para exibição clara dos nomes completos.
- **Transparência Real e Sincronização de Tema do Office:** recorte `SetWindowRgn` combinado com `amostrar_cor_office` para alinhar o fundo da barra ao tema ativo do Office sem faixas brancas.
- **Tooltip `"Fechar"` Limpo:** exibição do texto `"Fechar"` ao posicionar o cursor sobre o botão `×`, sem destaque vermelho intrusivo.

### Corrigido
- **Memória e Segurança COM (`com_addin_simple.rs`):**
  - Corrigido *double-free* de `BSTR` em `renomear_e_salvar_documento_com` utilizando `std::mem::forget`.
  - Corrigido acesso concorrente a `OFFICE_APP_DISPATCH` com `AddRef` seguro via `obter_app_dispatch()` e liberação fora do lock.
  - Adicionada proteção `std::panic::catch_unwind` em todos os callbacks da vtable `IDTExtensibility2` (`OnConnection`, `OnDisconnection`, `OnStartupComplete`, `OnBeginShutdown`).
- **Gerenciamento de Abas e UI (`tab_manager.rs` / `tab_control.rs`):**
  - Corrigido duplo clique na aba para despachar `WM_OFFICETAB_FECHAR_DOC` (fechando apenas a aba em vez de encerrar toda a janela/processo).
  - Alinhadas as coordenadas de hit-test do botão `×` entre `tratar_lbutton_up` e `processar_tooltip_notify` (incluindo margem do PowerPoint).
  - Removidos buffers `static` compartilhados em `processar_tooltip_notify`, copiando o texto diretamente para `NMTTDISPINFOW.szText`.
  - Adicionada verificação `IsWindow` e restauração de janelas minimizadas (`SW_RESTORE`) ao alternar abas ou destruir janelas no Modo Janela Única.
  - Seleção da fonte do controle em `mem_dc` durante `pintar_tab_control` e limpeza de `HFONT` em caso de falha em `TabControl::new`, além de backoff em `WM_PAINT`.
- **Persistência, Registro e Utilitários (`persistence.rs`, `registry_simple.rs`, `theme.rs`, `utils.rs`):**
  - Alocação dinâmica de buffer em `get_string_value` e persistência completa de `ActiveTabGradientEnd` e `BarGradientEnd`.
  - Wrapper RAII `RegKey` com `Drop` para fechamento automático de handles `HKEY` e registro completo da subchave `CLSID\{GUID}\ProgID`.
  - Validação hexadecimal estrita (`is_ascii_hexdigit`) em `Theme::hex_to_color`.
  - Uso de `CommandExt::raw_arg` em `abrir_pasta_no_explorer` para preservar `/select,"..."` sem escape incorreto.

## [0.2.5] - 2026-12-11

### Adicionado
- Modo Janela Única em toda a suíte Office com `ordem_global` estável entre janelas.
- Etiquetas coloridas individuais por aba via menu de contexto (Verde, Azul, Roxa, Vermelha).
- Reordenação de abas via *drag-and-drop* horizontal na barra.
- Fechamento e criação de documentos via automação COM (`fechar_documento_com`, `criar_documento_com`).
- Double-buffering GDI e bloqueio de `WM_ERASEBKGND` para eliminação de flicker.
