# API Pública — OfficeTab-rs

Esta API é destinada exclusivamente ao ambiente **Windows (x64)**. As estruturas de configuração derivam `Serialize` e `Deserialize`; utilize as funções de importação para validar e migrar dados externos com segurança.

---

## 1. Configuração e Persistência (`persistence`)

`persistence::OfficeTabConfig` agrega configurações gerais, tema, atalhos, favoritos, documentos recentes e grupos de abas. `OfficeTabConfig::default()` instancia os padrões atuais (incluindo `tab_bar_height = 30`).

```rust
use officetab_rs::persistence::{
    OfficeTabConfig, export_config_to_file, export_favorites_to_file,
    import_config_from_file, import_favorites_from_file,
};

let mut config = OfficeTabConfig::default();
config.add_favorite("Relatório", r"C:\Docs\Relatorio.xlsx");
config.add_recent_document("Relatório", r"C:\Docs\Relatorio.xlsx");
config.save_tab_group("Fechamento", vec![], Some("Excel"));

export_config_to_file(&config, std::path::Path::new("config.json"))?;
export_favorites_to_file(&config, std::path::Path::new("favorites.json"))?;

let mut restored = import_config_from_file(std::path::Path::new("config.json"))?;
import_favorites_from_file(&mut restored, std::path::Path::new("favorites.json"))?;
```

- `load_effective_config` / `save_effective_config`: priorizam o arquivo JSON portátil ao lado da DLL, se existir; caso contrário, utilizam o Registro do Windows (`HKCU\Software\OfficeTab`, incluindo `CustomAccentColor`, `ActiveTabGradientEnd` e `BarGradientEnd`).
- `load_config` / `save_config`: acessam diretamente o Registro.
- `migrate_config`: valida o esquema JSON e aplica migrações de versão.

---

## 2. Temas e Aparência (`theme`)

- `theme::Theme::presets()`: retorna todos os presets integrados.
- `theme::Theme::find_preset(name)`: busca um preset pelo nome.
- `theme::Theme::for_app(OfficeApp)`: retorna a paleta adaptativa recomendada por aplicativo.
- `theme::Theme::to_colorref(rgb)`: converte `0x00RRGGBB` para o formato `COLORREF` (`0x00BBGGRR`) do GDI.

O controle de abas renderiza com *double-buffering* em memória (`BitBlt`) e suporta etiquetas coloridas individuais por janela via `TabManager::definir_etiqueta_cor_aba`.

---

## 3. Automação COM (`com_addin_simple`)

- `criar_documento_com() -> bool`: cria um novo arquivo nativamente via `IDispatch` (`Documents.Add`, `Workbooks.Add`, `Presentations.Add` ou `Projects.Add`).
- `fechar_documento_com(titulo_alvo: &str) -> bool`: fecha exclusivamente o documento/pasta/apresentação correspondente via `Workbooks(i).Close()`, `Documents(i).Close()` ou `Presentations(i).Close()`, preservando o aplicativo aberto.
- `renomear_e_salvar_documento_com(titulo_alvo: &str, novo_caminho: &str) -> bool`: salva e renomeia o documento ativo ou selecionado via `SaveAs` nativo do Office, atualizando o título na barra de abas.

---

## 4. Gerenciamento de Janelas e Abas (`implementation`, `tab_manager`)

- `implementation::OfficeTab::new()`: cria o orquestrador principal do suplemento.
- `initialize()` / `shutdown()`: iniciam e encerram o `WinEventHook`, timers, subclasses e controles de abas. Todas as operações Win32 de janela devem executar na thread de UI proprietária do Office.
- `tab_manager::obter_tipo_app(classe)`: converte a classe Win32 (`OpusApp`, `XLMAIN`, `PPTFrameClass`, `OMain`, `WINPROJ`, `VISIOA`, `MSPUB`, etc.) em `TipoAppOffice`.
- `tab_manager::listar_janelas_processo()`: enumera as janelas Office do processo atual (incluindo janelas ocultas gerenciadas pelo Modo Janela Única).
- `TabManager::reordenar_aba(de_idx, para_idx)`: reordena a posição fixa das abas em `ordem_global` via *drag-and-drop* e sincroniza todas as janelas.
- Mensagens customizadas `WM_APP` despachadas fora do lock global:
  - `WM_OFFICETAB_INICIALIZAR` (`WM_APP + 0x01`)
  - `WM_OFFICETAB_RECARREGAR` (`WM_APP + 0x02`)
  - `WM_OFFICETAB_NOVO_DOC` (`WM_APP + 0x03`)
  - `WM_OFFICETAB_ALTERNAR` (`WM_APP + 0x04`)
  - `WM_OFFICETAB_FECHAR_DOC` (`WM_APP + 0x05`)
  - `WM_OFFICETAB_RENOMEAR_ABA` (`WM_APP + 0x06`)

### Log de Diagnóstico
`tab_manager::log_debug` só escreve em disco quando a variável de ambiente `OFFICETAB_DEBUG` está definida, evitando I/O síncrono na thread de UI em produção.

---

## 5. Persistência de Licença (`license`)

O módulo `license` é experimental e não restringe o carregamento do suplemento. Não utilize esta interface para proteção comercial de licenças.

---

## 6. Tratamento de Erros

- Chamadas Win32 retornam `windows::core::Result`.
- Configurações inválidas ou JSON malformado retornam erro antes da persistência.
- Pontos de entrada COM exportados e callbacks Win32 são protegidos por `std::panic::catch_unwind` e convertem falhas em `HRESULT`, garantindo estabilidade do processo hospedeiro do Office.
