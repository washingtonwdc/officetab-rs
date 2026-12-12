# Changelog — OfficeTab-rs

Todas as alterações notáveis deste projeto estão documentadas neste arquivo, seguindo o padrão [Keep a Changelog](https://keepachangelog.com/pt-BR/1.1.0/) e [Semantic Versioning](https://semver.org/lang/pt-BR/).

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
