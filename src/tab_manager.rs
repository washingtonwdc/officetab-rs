// Gerenciador central de abas do Office (baseado no TOTWindowsManager).
//
// Copyright 2024 The OfficeTabRs Authors
//
// Licensed under the Apache License, Version 2.0 (the "License");
// you may not use this file except in compliance with the License.
// You may obtain a copy of the License at
//
//     http://www.apache.org/licenses/LICENSE-2.0
//
// Unless required by applicable law or agreed to in writing, software
// distributed under the License is distributed on an "AS IS" BASIS,
// WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
// See the License for the specific language governing permissions and
// limitations under the License.
//!
//! Gerenciador central de abas do Office (baseado no TOTWindowsManager).
//! Arquitetura orientada a eventos: WinEventHook e timer UI somente como fallback.
//! Criação/renderização de janelas Win32 exclusivamente na thread de UI.

use std::collections::HashMap;
use std::ffi::OsString;
use std::os::windows::ffi::OsStringExt;
use std::path::PathBuf;
use std::sync::atomic::{AtomicBool, AtomicU32, Ordering};
use std::sync::{Mutex, OnceLock};

use windows::Win32::Foundation::{BOOL, COLORREF, HWND, LPARAM, LRESULT, POINT, RECT, WPARAM};
use windows::Win32::Graphics::Gdi::{
    BitBlt, CLEARTYPE_QUALITY, CLIP_DEFAULT_PRECIS, ClientToScreen, CombineRgn,
    CreateCompatibleBitmap, CreateCompatibleDC, CreateFontW, CreatePen, CreateRectRgn,
    CreateRoundRectRgn, CreateSolidBrush, DEFAULT_CHARSET, DEFAULT_PITCH, DT_CENTER,
    DT_END_ELLIPSIS, DT_LEFT, DT_NOPREFIX, DT_SINGLELINE, DT_VCENTER, DeleteDC, DeleteObject,
    DrawTextW, FF_DONTCARE, FW_BOLD, FW_SEMIBOLD, FillRect, GetDC, GetPixel, HDC, HGDIOBJ, HRGN,
    InvalidateRect, OUT_DEFAULT_PRECIS, PS_SOLID, RDW_ALLCHILDREN, RDW_ERASE, RDW_INVALIDATE,
    RGN_OR, RedrawWindow, ReleaseDC, RoundRect, SRCCOPY, ScreenToClient, SelectObject, SetBkMode,
    SetTextColor, SetWindowRgn, TRANSPARENT, UpdateWindow,
};
use windows::Win32::System::Threading::GetCurrentProcessId;
use windows::Win32::UI::Accessibility::{HWINEVENTHOOK, SetWinEventHook, UnhookWinEvent};
use windows::Win32::UI::Controls::{
    CDDS_ITEMPREPAINT, CDDS_PREPAINT, CDIS_HOT, CDIS_SELECTED, CDRF_NOTIFYITEMDRAW,
    CDRF_SKIPDEFAULT, NM_CUSTOMDRAW, NMCUSTOMDRAW, NMCUSTOMDRAW_DRAW_STATE_FLAGS, NMHDR,
    TCN_SELCHANGE,
};
use windows::Win32::UI::Input::KeyboardAndMouse::{
    KEYEVENTF_KEYUP, SetFocus, VK_CONTROL, keybd_event,
};
use windows::Win32::UI::WindowsAndMessaging::{
    AppendMenuW, BringWindowToTop, CreatePopupMenu, DestroyMenu, EVENT_OBJECT_CREATE,
    EVENT_OBJECT_SHOW, EnumChildWindows, EnumWindows, FindWindowExW, GWL_STYLE, GetClassNameW,
    GetClientRect, GetCursorPos, GetDlgItem, GetParent, GetWindowLongPtrW, GetWindowRect,
    GetWindowTextW, GetWindowThreadProcessId, HWND_TOP, IsIconic, IsWindow, IsWindowVisible,
    IsZoomed, KillTimer, MF_SEPARATOR, MF_STRING, MoveWindow, PostMessageW, SW_HIDE, SW_MAXIMIZE,
    SW_RESTORE, SW_SHOW, SWP_NOACTIVATE, SWP_NOMOVE, SWP_NOSIZE, SWP_NOZORDER, SendMessageW,
    SetForegroundWindow, SetTimer, SetWindowLongPtrW, SetWindowPos, ShowWindow, TPM_RETURNCMD,
    TPM_RIGHTBUTTON, TrackPopupMenu, WINEVENT_OUTOFCONTEXT, WM_CLOSE, WS_CLIPCHILDREN,
};
use windows::core::{PCWSTR, Result, w};

use crate::persistence::OfficeTabConfig;
use crate::subclass::SubclassManager;
use crate::tab_control::TabControl;

// ---------------------------------------------------------------------------
// Mensagens customizadas REA
// ---------------------------------------------------------------------------

/// Mensagem REA: fallback — postada pela thread de polling quando WinEventHook não disponível.
pub const WM_OFFICETAB_INICIALIZAR: u32 = windows::Win32::UI::WindowsAndMessaging::WM_APP + 0x01;

/// Mensagem REA: recarga forçada dos títulos/abas.
pub const WM_OFFICETAB_RECARREGAR: u32 = windows::Win32::UI::WindowsAndMessaging::WM_APP + 0x02;

/// Mensagem customizada: criação assíncrona de novo documento.
pub const WM_OFFICETAB_NOVO_DOC: u32 = windows::Win32::UI::WindowsAndMessaging::WM_APP + 0x03;

/// Mensagem customizada: alternância DIFERIDA de janela (Modo Janela Única).
/// Postada pelo handler de clique em aba e processada FORA do WM_NOTIFY,
/// na própria janela de destino — evita reentrância e o WM_ACTIVATE forjado
/// com lParam=0 que causava Access Violation dentro do Excel ao alternar abas.
/// wParam = HWND bruto da janela de origem (que será ocultada).
pub const WM_OFFICETAB_ALTERNAR: u32 = windows::Win32::UI::WindowsAndMessaging::WM_APP + 0x04;

/// Mensagem customizada: fechamento DIFERIDO de documento/aba FORA do lock global.
/// No Excel, usa COM `Workbooks(i).Close()` para nunca encerrar o processo inteiro.
pub const WM_OFFICETAB_FECHAR_DOC: u32 = windows::Win32::UI::WindowsAndMessaging::WM_APP + 0x05;

/// Mensagem customizada: renomeia e salva o documento correspondente fora do lock global.
pub const WM_OFFICETAB_RENOMEAR_DOC: u32 = windows::Win32::UI::WindowsAndMessaging::WM_APP + 0x06;

// ---------------------------------------------------------------------------
// Constantes e utilitários de log
// ---------------------------------------------------------------------------

pub fn log_debug(msg: &str) {
    static DEBUG_ATIVO: OnceLock<bool> = OnceLock::new();
    if !*DEBUG_ATIVO.get_or_init(|| std::env::var_os("OFFICETAB_DEBUG").is_some()) {
        return;
    }
    static CAMINHO_LOG: OnceLock<PathBuf> = OnceLock::new();
    let caminho_log = CAMINHO_LOG.get_or_init(|| {
        crate::utils::get_current_module_path()
            .ok()
            .and_then(|p| p.parent().map(|d| d.join("officetab.log")))
            .unwrap_or_else(|| std::env::temp_dir().join("officetab.log"))
    });

    use std::io::Write;
    if let Ok(mut f) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(caminho_log)
    {
        let _ = writeln!(f, "[LOG] {}", msg);
    }
}

pub const OFFICETAB_CONTROL_ID: u32 = 5001;
pub const OFFICETAB_TIMER_ID: usize = 0x544142; // 'TAB'
pub const ALTURA_BARRA_ABAS: i32 = 30;

// ---------------------------------------------------------------------------
// Estruturas de dados
// ---------------------------------------------------------------------------

/// Metadados de uma janela de documento do Office
#[derive(Debug, Clone)]
pub struct JanelaDocumento {
    pub hwnd: HWND,
    pub titulo: String,
    pub classe: String,
}

/// Enumeração dos 7 aplicativos Microsoft Office suportados e mapeados pela engenharia reversa:
/// Word, Excel, PowerPoint, Access, Project, Visio e Publisher.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum TipoAppOffice {
    Word,
    Excel,
    PowerPoint,
    Access,
    Project,
    Visio,
    Publisher,
    Desconhecido,
}

impl TipoAppOffice {
    /// Retorna verdadeiro se o tipo de aplicação pertencer a um aplicativo Office mapeado.
    pub fn e_office(&self) -> bool {
        !matches!(self, TipoAppOffice::Desconhecido)
    }

    /// Nome amigável do aplicativo Office para logs e depuração.
    pub fn nome(&self) -> &'static str {
        match self {
            TipoAppOffice::Word => "Word",
            TipoAppOffice::Excel => "Excel",
            TipoAppOffice::PowerPoint => "PowerPoint",
            TipoAppOffice::Access => "Access",
            TipoAppOffice::Project => "Project",
            TipoAppOffice::Visio => "Visio",
            TipoAppOffice::Publisher => "Publisher",
            TipoAppOffice::Desconhecido => "Desconhecido",
        }
    }
}

/// Identifica o aplicativo Office com base no nome da classe da janela Win32.
/// Reconhece com precisão os 7 aplicativos originais mapeados pelo relatório de engenharia reversa:
/// - Word: OpusApp
/// - Excel: XLMAIN, EXCEL7, EXCEL2
/// - PowerPoint: PPTFrameClass, PP9FrameClass, PP10FrameClass, PP11FrameClass, PP12FrameClass
/// - Access: MSACCESS, OMain, AccessApp
/// - Project: PB, WINPROJ, Project
/// - Visio: VISIO, VISIOA, VISIOM, VISIOU
/// - Publisher: PUBLISHER, MSPUB, PUBDesk
pub fn obter_tipo_app(classe: &str) -> TipoAppOffice {
    if classe.eq_ignore_ascii_case("OpusApp") {
        TipoAppOffice::Word
    } else if ["XLMAIN", "EXCEL7", "EXCEL2"]
        .iter()
        .any(|c| classe.eq_ignore_ascii_case(c))
    {
        TipoAppOffice::Excel
    } else if [
        "PPTFrameClass",
        "PP9FrameClass",
        "PP10FrameClass",
        "PP11FrameClass",
        "PP12FrameClass",
        "PPTSlideShowFrameClass",
        "PowerPoint Slide Show",
    ]
    .iter()
    .any(|c| classe.eq_ignore_ascii_case(c))
    {
        TipoAppOffice::PowerPoint
    } else if ["MSACCESS", "OMain", "AccessApp"]
        .iter()
        .any(|c| classe.eq_ignore_ascii_case(c))
    {
        TipoAppOffice::Access
    } else if ["PB", "WINPROJ", "Project"]
        .iter()
        .any(|c| classe.eq_ignore_ascii_case(c))
    {
        TipoAppOffice::Project
    } else if ["VISIO", "VISIOA", "VISIOM", "VISIOU"]
        .iter()
        .any(|c| classe.eq_ignore_ascii_case(c))
    {
        TipoAppOffice::Visio
    } else if ["PUBLISHER", "MSPUB", "PUBDesk"]
        .iter()
        .any(|c| classe.eq_ignore_ascii_case(c))
    {
        TipoAppOffice::Publisher
    } else {
        TipoAppOffice::Desconhecido
    }
}

/// Classes de janela reconhecidas para as 7 aplicações Office
pub const OFFICE_WINDOW_CLASSES: &[&str] = &[
    // Microsoft Word
    "OpusApp",
    // Microsoft Excel
    "XLMAIN",
    "EXCEL7",
    "EXCEL2",
    // Microsoft PowerPoint
    "PPTFrameClass",
    "PP9FrameClass",
    "PP10FrameClass",
    "PP11FrameClass",
    "PP12FrameClass",
    // Microsoft Access
    "MSACCESS",
    "OMain",
    "AccessApp",
    // Microsoft Project
    "PB",
    "WINPROJ",
    "Project",
    // Microsoft Visio
    "VISIO",
    "VISIOA",
    "VISIOM",
    "VISIOU",
    // Microsoft Publisher
    "PUBLISHER",
    "MSPUB",
    "PUBDesk",
];

/// Localiza a janela interna de documento (MDI client desk ou área de visualização) para os 7 aplicativos Office.
/// Retorna APENAS janelas reais que estejam atualmente visíveis na tela de edição.
pub fn localizar_area_documento(hwnd_top: HWND) -> Option<HWND> {
    unsafe {
        const CLASSES_DOC: &[PCWSTR] = &[
            w!("_WwF"),          // Word
            w!("XLDESK"),        // Excel MDI desk
            w!("paneClassDC"),   // PowerPoint slide canvas
            w!("PP9FrameClass"), // PowerPoint legacy frame
            w!("MDIClient"),     // Access / Visio / Project / PowerPoint MDI
            w!("MDICLIENT"),     // Access MDI alternativo
            w!("VISIOA"),        // Visio workspace
            w!("VISIOM"),        // Visio main view
            w!("ViewDesk"),      // Project / Visio desktop
            w!("ProjDesk"),      // Project desk
            w!("PBView"),        // Project view
            w!("PUBDesk"),       // Publisher layout desk
            w!("mdiClass"),      // Modern Office MDI container
            w!("_WwG"),          // Word document edit area
            // Excel adicional para versões modernas
            w!("EXCEL7"),        // Excel 7+ document area
            w!("Sheet"),         // Excel worksheet
            w!("XLSpreadsheet"), // Excel spreadsheet class
        ];

        for &classe in CLASSES_DOC {
            let child = FindWindowExW(hwnd_top, HWND::default(), classe, PCWSTR::null())
                .unwrap_or_default();
            if !child.is_invalid() && IsWindowVisible(child).as_bool() {
                let mut rc = RECT::default();
                if GetWindowRect(child, &mut rc).is_ok() {
                    let w = rc.right - rc.left;
                    let h = rc.bottom - rc.top;
                    if w > 80 && h > 80 {
                        return Some(child);
                    }
                }
            }
        }

        // Fallback: procurar qualquer janela filha grande e visível
        let mut child = HWND::default();
        loop {
            child = match FindWindowExW(hwnd_top, child, PCWSTR::null(), PCWSTR::null()) {
                Ok(h) if !h.is_invalid() => h,
                _ => break,
            };
            if IsWindowVisible(child).as_bool() {
                let mut rc = RECT::default();
                if GetWindowRect(child, &mut rc).is_ok() {
                    let w = rc.right - rc.left;
                    let h = rc.bottom - rc.top;
                    if w > 200 && h > 200 {
                        let classe = extrair_classe_janela(child);
                        log_debug(&format!(
                            "localizar_area_documento: fallback encontrou classe '{}' ({})x({})",
                            classe, w, h
                        ));
                        return Some(child);
                    }
                }
            }
        }

        None
    }
}

/// Calcula a altura da barra de status no rodapé da janela do Office (se presente),
/// garantindo que a área do documento não se sobreponha à barra de status nos 7 aplicativos.
pub fn calcular_altura_status_bar(hwnd_top: HWND, altura_cliente: i32) -> i32 {
    if hwnd_top.is_invalid() {
        return 24;
    }
    let dpi = crate::utils::get_dpi_for_window(hwnd_top);
    let dpi_safe = if dpi == 0 { 96 } else { dpi };
    let escala = |px: i32| -> i32 { ((px * dpi_safe as i32) + 48) / 96 };

    unsafe {
        let sb = FindWindowExW(
            hwnd_top,
            HWND::default(),
            w!("msctls_statusbar32"),
            PCWSTR::null(),
        )
        .unwrap_or_default();
        if !sb.is_invalid() && IsWindowVisible(sb).as_bool() {
            let mut rc = RECT::default();
            if GetWindowRect(sb, &mut rc).is_ok() {
                let h = rc.bottom - rc.top;
                if (escala(16)..=escala(48)).contains(&h) {
                    return h;
                }
            }
        }

        let mut child = HWND::default();
        loop {
            child = match FindWindowExW(hwnd_top, child, PCWSTR::null(), PCWSTR::null()) {
                Ok(h) if !h.is_invalid() => h,
                _ => break,
            };
            if IsWindowVisible(child).as_bool() {
                let mut rc = RECT::default();
                if GetWindowRect(child, &mut rc).is_ok() {
                    let mut pt = POINT {
                        x: rc.left,
                        y: rc.top,
                    };
                    let _ = ScreenToClient(hwnd_top, &mut pt);
                    let h = rc.bottom - rc.top;
                    if pt.y >= altura_cliente - escala(36)
                        && pt.y < altura_cliente
                        && (escala(18)..=escala(36)).contains(&h)
                    {
                        return h;
                    }
                }
            }
        }

        escala(24) // Altura padrão do rodapé nos aplicativos Office modernos escalada por DPI
    }
}

/// Contexto para o callback de enumeração de janela filha visível por classe.
struct EnumClasseVisivelCtx<'a> {
    classe_alvo: &'a str,
    encontrado: &'a mut bool,
}

/// Callback para EnumChildWindows: procura qualquer janela filha visível da classe especificada.
unsafe extern "system" fn enum_classe_visivel_callback(hwnd: HWND, lparam: LPARAM) -> BOOL {
    let ctx = lparam.0 as *mut EnumClasseVisivelCtx;
    if ctx.is_null() {
        return BOOL(1); // continua enumeração
    }
    let mut buf = [0u16; 64];
    let cn = unsafe { GetClassNameW(hwnd, &mut buf) };
    if cn > 0 {
        let cls = String::from_utf16_lossy(&buf[..cn as usize]);
        let alvo = unsafe { (*ctx).classe_alvo };
        if cls.eq_ignore_ascii_case(alvo) {
            unsafe {
                if IsWindowVisible(hwnd).as_bool() {
                    *(*ctx).encontrado = true;
                    return BOOL(0); // para enumeração — achou um visível
                }
            }
        }
    }
    BOOL(1) // continua enumeração
}

fn tem_classe_filha_visivel(hwnd_pai: HWND, classe_alvo: &str) -> bool {
    let mut encontrado = false;
    let cb = Some(enum_classe_visivel_callback as unsafe extern "system" fn(HWND, LPARAM) -> BOOL);
    let mut ctx = EnumClasseVisivelCtx {
        classe_alvo,
        encontrado: &mut encontrado,
    };
    unsafe {
        let _ = EnumChildWindows(hwnd_pai, cb, LPARAM(&mut ctx as *mut _ as isize));
    }
    encontrado
}

/// Procura recursivamente janelas FullpageUIHost ou Screen em toda a hierarquia.
pub fn encontrar_fullpage_ou_screen(hwnd_root: HWND) -> Option<HWND> {
    unsafe {
        let mut stack = vec![hwnd_root];
        while let Some(h) = stack.pop() {
            let mut child = HWND::default();
            loop {
                child = match FindWindowExW(h, child, PCWSTR::null(), PCWSTR::null()) {
                    Ok(c) if !c.is_invalid() => c,
                    _ => break,
                };
                let mut buf = [0u16; 64];
                let cn = GetClassNameW(child, &mut buf);
                if cn > 0 {
                    let cls = String::from_utf16_lossy(&buf[..cn as usize]);
                    if (cls.eq_ignore_ascii_case("FullpageUIHost")
                        || cls.eq_ignore_ascii_case("screen 1")
                        || cls.eq_ignore_ascii_case("screen2"))
                        && IsWindowVisible(child).as_bool()
                    {
                        return Some(child);
                    }
                }
                stack.push(child);
            }
        }
        None
    }
}

/// Detecta se a janela do Office está na tela inicial ou no modo Backstage (Menu Arquivo / Novo / Abrir).
pub fn backstage_esta_aberto(hwnd_top: HWND) -> bool {
    unsafe {
        let mut rc_client = RECT::default();
        if GetClientRect(hwnd_top, &mut rc_client).is_err() {
            return false;
        }
        let w_client = rc_client.right - rc_client.left;
        let h_client = rc_client.bottom - rc_client.top;
        if w_client <= 100 || h_client <= 100 {
            return false;
        }

        // Se a área de documento não existe ou não está visível, o Office está no Backstage/tela inicial
        if localizar_area_documento(hwnd_top).is_none() {
            return true;
        }

        // Verificar se há janela NetUIHWND de grande porte cobrindo mais de 60% da tela (Backstage ativo)
        let mut child = HWND::default();
        loop {
            child = match FindWindowExW(hwnd_top, child, w!("NetUIHWND"), PCWSTR::null()) {
                Ok(h) if !h.is_invalid() => h,
                _ => break,
            };
            if IsWindowVisible(child).as_bool() {
                let mut rc = RECT::default();
                let _ = GetWindowRect(child, &mut rc);
                let w = rc.right - rc.left;
                let h = rc.bottom - rc.top;
                if w > (w_client * 3 / 4) && h > (h_client * 3 / 5) {
                    return true;
                }
            }
        }

        false
    }
}

/// Detecta se PowerPoint está em modo de apresentação (Slide Show).
/// No modo de apresentação o PowerPoint usa uma janela filha `Screen 1`/`paneClassDC` que ocupa
/// praticamente toda a área cliente, ou a classe da janela top muda para `PPTSlideShowFrameClass`.
pub fn powerpoint_em_apresentacao(hwnd_top: HWND, app_tipo: TipoAppOffice) -> bool {
    unsafe {
        if app_tipo != TipoAppOffice::PowerPoint {
            return false;
        }

        // 1) Classe da janela top com nome contendo "SlideShow" é apresentação
        let mut nome = [0u16; 64];
        let n = GetClassNameW(hwnd_top, &mut nome);
        if n > 0 {
            let nome_str = String::from_utf16_lossy(&nome[..n as usize]);
            if nome_str.to_lowercase().contains("slideshow") {
                return true;
            }
        }

        // 1b) Título da janela contém "Apresentação de Slides" / "Slide Show"
        let titulo = extrair_texto_janela(hwnd_top);
        let titulo_lower = titulo.to_lowercase();
        if titulo_lower.contains("apresentação de slides")
            || titulo_lower.contains("slide show")
            || titulo_lower.contains("modo de exibição")
        {
            return true;
        }

        // 1c) Busca recursiva por janela Screen 1/paneClassDC que ocupe quase toda a área
        if let Some(host) = encontrar_fullpage_ou_screen(hwnd_top) {
            let mut rc_client = RECT::default();
            let mut rc_host = RECT::default();
            if GetClientRect(hwnd_top, &mut rc_client).is_ok()
                && GetWindowRect(host, &mut rc_host).is_ok()
            {
                let w_client = rc_client.right - rc_client.left;
                let h_client = rc_client.bottom - rc_client.top;
                let w_host = rc_host.right - rc_host.left;
                let h_host = rc_host.bottom - rc_host.top;
                if w_client > 100
                    && h_client > 100
                    && w_host > w_client * 9 / 10
                    && h_host > h_client * 9 / 10
                {
                    return true;
                }
            }
        }

        false
    }
}

/// Estado interno e visual associado a cada janela principal de documento do Office
pub struct EstadoJanela {
    pub hwnd: HWND,
    pub tab_control: Option<TabControl>,
    pub hwnd_doc_view: Option<HWND>,
    pub y_base: i32,
    pub doc_hwnds: Vec<HWND>,
    pub titulos_cache: Vec<String>,
    pub ordem_documentos: Vec<HWND>,
    pub ult_largura: i32,
    pub ult_altura: i32,
    pub ult_y_ribbon: i32,
    pub ult_y_doc: i32,
    pub ult_x_doc: i32,
    pub ult_altura_barra: i32,
}

unsafe impl Send for EstadoJanela {}
unsafe impl Sync for EstadoJanela {}

// ---------------------------------------------------------------------------
// Cálculo Dinâmico da Posição do Ribbon
// ---------------------------------------------------------------------------

/// Contexto para coletar a borda inferior da barra de fórmulas do Excel durante EnumChildWindows.
struct ContextoFormulaBar {
    hwnd_top: HWND,
    bottom_cliente: i32,
}

/// Callback de EnumChildWindows: procura classes EXCEL; (Name Box) e EXCEL< (editor fx)
/// em TODOS os descendentes (não apenas filhos diretos) e coleta a maior borda inferior
/// convertida para coordenadas de cliente da janela principal.
unsafe extern "system" fn callback_formula_bar(child: HWND, lparam: LPARAM) -> BOOL {
    unsafe {
        let ctx = &mut *(lparam.0 as *mut ContextoFormulaBar);
        let mut nome_buf = [0u16; 32];
        let n = GetClassNameW(child, &mut nome_buf);
        if n > 0 {
            let nome = String::from_utf16_lossy(&nome_buf[..n as usize]);
            if (nome == "EXCEL;" || nome == "EXCEL<") && IsWindowVisible(child).as_bool() {
                let mut rc = RECT::default();
                if GetWindowRect(child, &mut rc).is_ok() {
                    let mut pt = POINT {
                        x: rc.left,
                        y: rc.top,
                    };
                    if ScreenToClient(ctx.hwnd_top, &mut pt).as_bool() {
                        let bottom = pt.y + (rc.bottom - rc.top);
                        if bottom > ctx.bottom_cliente {
                            ctx.bottom_cliente = bottom;
                        }
                    }
                }
            }
        }
        true.into() // continuar a enumeração (BOOL)
    }
}

/// Localiza a borda inferior (em coordenadas de cliente da janela principal) da barra
/// de fórmulas do Excel, buscando recursivamente por EXCEL; / EXCEL< em toda a árvore
/// de janelas. Retorna None se nenhuma barra de fórmulas visível for encontrada.
fn localizar_fim_formula_bar_excel(hwnd_top: HWND) -> Option<i32> {
    let mut ctx = ContextoFormulaBar {
        hwnd_top,
        bottom_cliente: 0,
    };
    unsafe {
        let ok = EnumChildWindows(
            hwnd_top,
            Some(callback_formula_bar),
            LPARAM(&mut ctx as *mut ContextoFormulaBar as isize),
        );
        if ok.as_bool() && ctx.bottom_cliente > 0 {
            Some(ctx.bottom_cliente)
        } else {
            None
        }
    }
}

/// Calcula a coordenada Y logo abaixo do Ribbon para ancorar a barra de abas.
/// Detecta dinamicamente DropShadow, MsoCommandBarDock e NetUIHWND no topo,
/// aplicando verificação completa com DPI awareness e limites estritos da Ribbon.
pub fn calcular_y_ribbon(hwnd_top: HWND) -> i32 {
    let dpi = crate::utils::get_dpi_for_window(hwnd_top);
    let dpi_safe = if dpi == 0 { 96 } else { dpi };
    let escala = |px: i32| -> i32 { ((px * dpi_safe as i32) + 48) / 96 };

    unsafe {
        // No Microsoft Excel, a Ribbon fica em uma janela filha direta `EXCEL2` no topo
        // (pt.y <= escala(25)), enquanto a Barra de Fórmulas fica em `EXCEL;` / `EXCEL<`.
        // Detectamos ambos: se a Barra de Fórmulas estiver visível, ancoramos logo abaixo
        // dela (e nunca acima da borda inferior da Ribbon); se estiver oculta, ancoramos
        // exatamente na borda inferior da `EXCEL2` do topo (evitando cair no fallback
        // fixo `escala(148)`, que fazia a barra pular de y=89 para y=170 e deixar rastro).
        let classe_top = extrair_classe_janela(hwnd_top);
        if obter_tipo_app(&classe_top) == TipoAppOffice::Excel {
            let mut ribbon_excel_bottom = 0;
            let mut child_xl = HWND::default();
            loop {
                child_xl = match FindWindowExW(hwnd_top, child_xl, w!("EXCEL2"), PCWSTR::null()) {
                    Ok(h) if !h.is_invalid() => h,
                    _ => break,
                };
                if IsWindowVisible(child_xl).as_bool() {
                    let mut rc = RECT::default();
                    if GetWindowRect(child_xl, &mut rc).is_ok() {
                        let mut pt = POINT {
                            x: rc.left,
                            y: rc.top,
                        };
                        if ScreenToClient(hwnd_top, &mut pt).as_bool() {
                            let w = rc.right - rc.left;
                            let h = rc.bottom - rc.top;
                            if pt.x.abs() <= escala(4)
                                && pt.y <= escala(25)
                                && w > escala(200)
                                && h >= escala(20)
                                && h < escala(320)
                            {
                                let bottom = pt.y + h;
                                if bottom > ribbon_excel_bottom {
                                    ribbon_excel_bottom = bottom;
                                }
                            }
                        }
                    }
                }
            }

            // Busca RECURSIVA (EnumChildWindows) por EXCEL; / EXCEL< em toda a árvore
            // de descendentes — as versões modernas do Excel não as expõem como filhos
            // diretos de XLMAIN. Permite barra de fórmulas multi-linha até metade da janela.
            let mut rc_cli_xl = RECT::default();
            let altura_cli_xl = if GetClientRect(hwnd_top, &mut rc_cli_xl).is_ok() {
                (rc_cli_xl.bottom - rc_cli_xl.top).max(0)
            } else {
                0
            };
            let max_formula_bottom = (altura_cli_xl / 2).max(escala(350));
            if let Some(bottom) = localizar_fim_formula_bar_excel(hwnd_top)
                && bottom > escala(20)
                && bottom < max_formula_bottom
            {
                return bottom
                    .max(ribbon_excel_bottom)
                    .clamp(escala(20), max_formula_bottom);
            }

            if ribbon_excel_bottom > escala(20) && ribbon_excel_bottom < escala(350) {
                return ribbon_excel_bottom.clamp(escala(20), escala(350));
            }
        }

        // 1. Procurar MsoCommandBarDock no topo (preferido sobre DropShadow para eliminar
        //    o vão branco de ~7px entre a Ribbon e a barra de abas no Word/PowerPoint).
        //    Coleta o maior bottom entre docks de topo válidos.
        let mut dock_bottom = 0;
        let mut child = HWND::default();
        loop {
            child = match FindWindowExW(hwnd_top, child, w!("MsoCommandBarDock"), PCWSTR::null()) {
                Ok(h) if !h.is_invalid() => h,
                _ => break,
            };
            if IsWindowVisible(child).as_bool() {
                let mut rc = RECT::default();
                if GetWindowRect(child, &mut rc).is_ok() {
                    let mut pt = POINT {
                        x: rc.left,
                        y: rc.top,
                    };
                    if ScreenToClient(hwnd_top, &mut pt).as_bool() {
                        let w = rc.right - rc.left;
                        let h = rc.bottom - rc.top;
                        if pt.x.abs() <= escala(4)
                            && pt.y <= escala(25)
                            && w > escala(200)
                            && h >= escala(20)
                            && h < escala(280)
                        {
                            let bottom = pt.y + h;
                            if bottom > dock_bottom {
                                dock_bottom = bottom;
                            }
                        }
                    }
                }
            }
        }
        if dock_bottom > escala(20) {
            return dock_bottom.clamp(escala(25), escala(280));
        }

        // 2. Procurar NetUIHWND no topo com limites da Ribbon (maior bottom)
        let mut netui_bottom = 0;
        child = HWND::default();
        loop {
            child = match FindWindowExW(hwnd_top, child, w!("NetUIHWND"), PCWSTR::null()) {
                Ok(h) if !h.is_invalid() => h,
                _ => break,
            };
            if IsWindowVisible(child).as_bool() {
                let mut rc = RECT::default();
                if GetWindowRect(child, &mut rc).is_ok() {
                    let mut pt = POINT {
                        x: rc.left,
                        y: rc.top,
                    };
                    if ScreenToClient(hwnd_top, &mut pt).as_bool() {
                        let w = rc.right - rc.left;
                        let h = rc.bottom - rc.top;
                        if pt.x.abs() <= escala(4)
                            && pt.y <= escala(25)
                            && w > escala(200)
                            && h >= escala(20)
                            && h < escala(280)
                        {
                            let bottom = pt.y + h;
                            if bottom > netui_bottom {
                                netui_bottom = bottom;
                            }
                        }
                    }
                }
            }
        }
        if netui_bottom > escala(20) {
            return netui_bottom.clamp(escala(25), escala(280));
        }

        // 3. Fallback: procurar DropShadow com pt.y >= escala(20) e dentro dos limites da Ribbon
        child = HWND::default();
        loop {
            child = match FindWindowExW(hwnd_top, child, w!("DropShadow"), PCWSTR::null()) {
                Ok(h) if !h.is_invalid() => h,
                _ => break,
            };
            if IsWindowVisible(child).as_bool() {
                let mut rc = RECT::default();
                if GetWindowRect(child, &mut rc).is_ok() {
                    let mut pt = POINT {
                        x: rc.left,
                        y: rc.top,
                    };
                    if ScreenToClient(hwnd_top, &mut pt).as_bool() {
                        let h = rc.bottom - rc.top;
                        if pt.y >= escala(20) && pt.y < escala(250) && pt.x.abs() <= escala(4) {
                            return (pt.y + h).clamp(escala(25), escala(280));
                        }
                    }
                }
            }
        }

        // 4. Fallback pelo topo da área de documento (apenas se a barra de abas ainda não foi criada)
        let tab_ja_existe = !GetDlgItem(hwnd_top, OFFICETAB_CONTROL_ID as i32)
            .unwrap_or_default()
            .is_invalid();
        if !tab_ja_existe && let Some(doc_view) = localizar_area_documento(hwnd_top) {
            let mut rc = RECT::default();
            if GetWindowRect(doc_view, &mut rc).is_ok() {
                let mut pt = POINT {
                    x: rc.left,
                    y: rc.top,
                };
                if ScreenToClient(hwnd_top, &mut pt).as_bool()
                    && pt.y >= escala(25)
                    && pt.y < escala(250)
                {
                    return pt.y.clamp(escala(25), escala(250));
                }
            }
        }

        // Fallback padrão ajustado para DPI (148px base em 96 DPI do Office moderno com Ribbon expandido)
        escala(148).clamp(escala(20), escala(350))
    }
}

// ---------------------------------------------------------------------------
// TabManager — opera SOMENTE na thread de UI
// ---------------------------------------------------------------------------

/// Identificadores de comandos do menu de contexto de abas
pub const IDM_FECHAR: usize = 3001;
pub const IDM_FECHAR_OUTRAS: usize = 3002;
pub const IDM_FECHAR_DIREITA: usize = 3003;
pub const IDM_COPIAR_CAMINHO: usize = 3004;
pub const IDM_ABRIR_PASTA: usize = 3005;
pub const IDM_NOVA_ABA: usize = 3006;
pub const IDM_FECHAR_TODAS: usize = 3007;
pub const IDM_COR_VERDE: usize = 3008;
pub const IDM_COR_AZUL: usize = 3009;
pub const IDM_COR_ROXA: usize = 3010;
pub const IDM_COR_VERMELHA: usize = 3011;
pub const IDM_LIMPAR_COR_ABA: usize = 3012;
pub const IDM_RENOMEAR_ABA: usize = 3013;

/// Dados capturados antes de abrir o menu de contexto (fora do lock de `GLOBAL_TAB_MANAGER`).
/// Permite construir e exibir o menu SEM segurar o lock global, evitando deadlock com
/// WM_PAINT, WM_TIMER e handlers de janela que também precisam do lock.
pub(crate) struct ContextMenuInfo {
    pub hwnd_parent: HWND,
    pub tab_idx: Option<i32>,
    pub doc_hwnds: Vec<HWND>,
    pub titulos_cache: Vec<String>,
    pub language: String,
}

/// Gerenciador central de abas e janelas do Office.
pub struct TabManager {
    subclass_manager: SubclassManager,
    estados: HashMap<isize, EstadoJanela>,
    ordem_global: Vec<HWND>,
    tab_colors: HashMap<isize, u32>,
    pub config: OfficeTabConfig,
}

unsafe impl Send for TabManager {}
unsafe impl Sync for TabManager {}

impl TabManager {
    pub fn new() -> Self {
        let config = crate::persistence::load_effective_config();
        Self {
            subclass_manager: SubclassManager::new(),
            estados: HashMap::new(),
            ordem_global: Vec::new(),
            tab_colors: HashMap::new(),
            config,
        }
    }

    /// Retorna a altura da barra de abas configurada escalonada pelo DPI da janela especificada.
    pub fn obter_altura_barra(&self, hwnd: HWND) -> i32 {
        let base = if self.config.general.tab_bar_height > 0 {
            self.config.general.tab_bar_height
        } else if self.config.theme.tab_height > 0 {
            self.config.theme.tab_height
        } else {
            ALTURA_BARRA_ABAS
        };
        let altura = crate::tab_control::calcular_altura_por_dpi(hwnd, base);
        altura.clamp(20, 120)
    }

    /// Recarrega as configurações persistidas do registro (temas, posicionamento, etc.).
    pub fn recarregar_configuracao(&mut self) {
        self.config = crate::persistence::load_effective_config();
    }

    /// Descobre janelas visíveis das aplicações do Microsoft Office.
    pub fn discover_document_windows(&mut self) -> Vec<JanelaDocumento> {
        listar_todas_janelas_office()
    }

    /// Aplica o subclassing a uma janela do Office e a registra.
    /// DEVE ser chamado da thread de UI do Office.
    pub fn monitor_window(&mut self, hwnd: HWND) -> Result<()> {
        let raw_hwnd = hwnd.0 as isize;
        if self.estados.contains_key(&raw_hwnd) {
            return Ok(());
        }

        log_debug(&format!(
            "monitor_window (thread UI): HWND=0x{:X}",
            hwnd.0 as usize
        ));

        // Assegurar WS_CLIPCHILDREN na janela moldura para não repintar sobre o TabControl
        unsafe {
            let estilo = GetWindowLongPtrW(hwnd, GWL_STYLE);
            let _ = SetWindowLongPtrW(hwnd, GWL_STYLE, estilo | (WS_CLIPCHILDREN.0 as isize));
        }

        self.subclass_manager.subclass_window(hwnd)?;

        self.estados.insert(
            raw_hwnd,
            EstadoJanela {
                hwnd,
                tab_control: None,
                hwnd_doc_view: None,
                y_base: 0,
                doc_hwnds: Vec::new(),
                titulos_cache: Vec::new(),
                ordem_documentos: Vec::new(),
                ult_largura: 0,
                ult_altura: 0,
                ult_y_ribbon: 0,
                ult_y_doc: 0,
                ult_x_doc: 0,
                ult_altura_barra: 0,
            },
        );

        // Ativar timer periódico de atualização (350ms, sem I/O nem repintura redundante)
        unsafe {
            let _ = SetTimer(hwnd, OFFICETAB_TIMER_ID, 350, None);
        }

        // Sincronização inicial imediata
        let res = self.sincronizar_janela(hwnd);
        log_debug(&format!(
            "monitor_window: sincronizar res={:?}",
            res.is_ok()
        ));

        res
    }

    /// Alterna suavemente para a janela de documento selecionada no Modo de Janela Única.
    /// Exibe e focaliza o documento de destino e oculta a janela anterior (SW_HIDE),
    /// garantindo que apenas uma única janela do Word permaneça visível na tela
    /// e na barra de tarefas do Windows (Single Window Mode / Single Taskbar Button).
    pub fn alternar_para_janela(&self, hwnd_origem: HWND, hwnd_alvo: HWND) {
        unsafe {
            if !IsWindow(hwnd_alvo).as_bool() {
                return;
            }
            if IsIconic(hwnd_alvo).as_bool() {
                let _ = ShowWindow(hwnd_alvo, SW_RESTORE);
            }

            if IsZoomed(hwnd_origem).as_bool() {
                if !IsZoomed(hwnd_alvo).as_bool() {
                    let _ = ShowWindow(hwnd_alvo, SW_MAXIMIZE);
                }
            } else {
                let mut rc = RECT::default();
                if GetWindowRect(hwnd_origem, &mut rc).is_ok() {
                    let _ = SetWindowPos(
                        hwnd_alvo,
                        HWND::default(),
                        rc.left,
                        rc.top,
                        rc.right - rc.left,
                        rc.bottom - rc.top,
                        SWP_NOZORDER,
                    );
                }
            }
            let _ = ShowWindow(hwnd_alvo, SW_SHOW);
            let _ = BringWindowToTop(hwnd_alvo);
            let _ = SetForegroundWindow(hwnd_alvo);

            // NOTA: NÃO forjamos WM_ACTIVATE via SendMessageW. O SetForegroundWindow
            // acima gera a ativação REAL com wParam/lParam corretos. O WM_ACTIVATE
            // forjado com lParam=0 desreferenciava handle nulo nos internos MDI do
            // Excel e derrubava o processo ao alternar abas (Access Violation).

            // Oculta a janela anterior APÓS exibir e ativar a de destino para manter
            // o Modo Janela Única em toda a suíte (incluindo Word e Excel SDI).
            if hwnd_alvo != hwnd_origem && IsWindowVisible(hwnd_alvo).as_bool() {
                let _ = ShowWindow(hwnd_origem, SW_HIDE);
            }

            // Garante reposicionamento imediato da área do documento na janela alvo
            // (evita linha 1 coberta após troca de aba no Excel SDI).
            self.ajustar_area_documento_apos_alternancia(hwnd_alvo);
        }

        log_debug(&format!(
            "Alternado foco de HWND=0x{:X} para HWND=0x{:X} (Modo Janela Única)",
            hwnd_origem.0 as usize, hwnd_alvo.0 as usize
        ));
    }

    /// Ajusta a área do documento (XLDESK/EXCEL7) imediatamente após alternância de aba,
    /// garantindo que a linha 1 não fique coberta pela barra de abas no Excel SDI.
    pub fn ajustar_area_documento_apos_alternancia(&self, hwnd: HWND) {
        unsafe {
            if let Some(estado) = self.estados.get(&(hwnd.0 as isize)) {
                let mut rc_client = windows::Win32::Foundation::RECT::default();
                if windows::Win32::UI::WindowsAndMessaging::GetClientRect(hwnd, &mut rc_client)
                    .is_ok()
                {
                    let largura_cliente = rc_client.right - rc_client.left;
                    let altura_cliente = rc_client.bottom - rc_client.top;
                    if largura_cliente <= 100 || altura_cliente <= 100 {
                        return;
                    }
                    let altura_barra = self.obter_altura_barra(hwnd);
                    let y_ribbon = if estado.ult_y_ribbon > 0 {
                        estado.ult_y_ribbon
                    } else {
                        calcular_y_ribbon(hwnd)
                    };
                    let y_doc = y_ribbon + altura_barra;
                    if let Some(dv) = estado.hwnd_doc_view
                        && windows::Win32::UI::WindowsAndMessaging::IsWindowVisible(dv).as_bool()
                    {
                        let h_status =
                            crate::tab_manager::calcular_altura_status_bar(hwnd, altura_cliente);
                        let h_doc = (altura_cliente - y_doc - h_status).max(10);
                        if y_doc >= 0 && h_doc > 0 && largura_cliente > 0 && altura_cliente > 0 {
                            let _ = windows::Win32::UI::WindowsAndMessaging::MoveWindow(
                                dv,
                                0,
                                y_doc,
                                largura_cliente,
                                h_doc,
                                true,
                            );
                            crate::tab_manager::log_debug(&format!(
                                "ajustar_area_documento_apos_alternancia: MoveWindow XLDESK 0x{:X} y={} h={}",
                                dv.0 as usize, y_doc, h_doc
                            ));
                        }
                    }
                }
            }
        }
    }

    /// Sincroniza o controle visual de abas e redimensionamento.
    /// Suporta os 7 aplicativos do Office (Word, Excel, PowerPoint, Access, Project, Visio, Publisher).
    /// DEVE ser chamado da thread de UI do Office.
    pub fn sincronizar_janela(&mut self, hwnd: HWND) -> Result<()> {
        unsafe {
            if !IsWindow(hwnd).as_bool() {
                log_debug(&format!(
                    "sincronizar_janela: HWND inválido 0x{:X}",
                    hwnd.0 as usize
                ));
                self.estados.remove(&(hwnd.0 as isize));
                return Ok(());
            }

            // Janela oculta em segundo plano (Modo Janela Única) não deve sincronizar layout
            if !IsWindowVisible(hwnd).as_bool() {
                return Ok(());
            }

            let mut rc_client = RECT::default();
            if GetClientRect(hwnd, &mut rc_client).is_err() {
                log_debug(&format!(
                    "sincronizar_janela: GetClientRect falhou para HWND 0x{:X}",
                    hwnd.0 as usize
                ));
                return Ok(());
            }

            let largura_cliente = rc_client.right - rc_client.left;
            let altura_cliente = rc_client.bottom - rc_client.top;

            if largura_cliente <= 100 || altura_cliente <= 100 {
                log_debug(&format!(
                    "sincronizar_janela: dimensões muito pequenas {}x{} para HWND 0x{:X}",
                    largura_cliente, altura_cliente, hwnd.0 as usize
                ));
                return Ok(());
            }

            // Verificar se a janela do Office está na tela inicial ou Backstage (Novo/Abrir/Opções)
            // NOTA: Para Excel, a detecção de backstage pode falhar e esconder as abas incorretamente.
            // Usamos uma verificação mais robusta que não depende de localizar_area_documento.
            let classe_top = extrair_classe_janela(hwnd);
            let app_tipo = obter_tipo_app(&classe_top);
            let is_backstage = if app_tipo == TipoAppOffice::Excel {
                // Para Excel, verificar apenas se há NetUIHWND grande cobrindo a tela
                // (Backstage real), sem depender de localizar_area_documento
                let mut rc_client = RECT::default();
                if GetClientRect(hwnd, &mut rc_client).is_err() {
                    false
                } else {
                    let w_client = rc_client.right - rc_client.left;
                    let h_client = rc_client.bottom - rc_client.top;
                    let mut child = HWND::default();
                    let mut found_big_netui = false;
                    loop {
                        child = match FindWindowExW(hwnd, child, w!("NetUIHWND"), PCWSTR::null()) {
                            Ok(h) if !h.is_invalid() => h,
                            _ => break,
                        };
                        if IsWindowVisible(child).as_bool() {
                            let mut rc = RECT::default();
                            if GetWindowRect(child, &mut rc).is_ok() {
                                let w = rc.right - rc.left;
                                let h = rc.bottom - rc.top;
                                if w > (w_client * 3 / 4) && h > (h_client * 3 / 5) {
                                    found_big_netui = true;
                                    break;
                                }
                            }
                        }
                    }
                    found_big_netui
                }
            } else {
                backstage_esta_aberto(hwnd)
            };
            log_debug(&format!(
                "sincronizar_janela: backstage_esta_aberto={} para HWND 0x{:X} ({:?})",
                is_backstage, hwnd.0 as usize, app_tipo
            ));
            if is_backstage {
                if let Some(estado) = self.estados.get_mut(&(hwnd.0 as isize))
                    && let Some(ref tab) = estado.tab_control
                {
                    let _ = ShowWindow(tab.hwnd, SW_HIDE);
                }
                return Ok(());
            }

            // Esconder abas no PowerPoint em modo de apresentação (Slide Show)
            if powerpoint_em_apresentacao(hwnd, app_tipo) {
                if let Some(estado) = self.estados.get_mut(&(hwnd.0 as isize))
                    && let Some(ref tab) = estado.tab_control
                {
                    let _ = ShowWindow(tab.hwnd, SW_HIDE);
                }
                log_debug(&format!(
                    "sincronizar_janela: PowerPoint em apresentação - abas ocultas HWND 0x{:X}",
                    hwnd.0 as usize
                ));
                return Ok(());
            }

            // Excel: esconder abas na tela de abertura ("Boa noite / Novo") ou Backstage
            // quando nenhuma planilha EXCEL7 está visível ou há FullpageUIHost/Screen.
            if app_tipo == TipoAppOffice::Excel
                && (encontrar_fullpage_ou_screen(hwnd).is_some()
                    || !tem_classe_filha_visivel(hwnd, "EXCEL7"))
            {
                if let Some(estado) = self.estados.get_mut(&(hwnd.0 as isize))
                    && let Some(ref tab) = estado.tab_control
                {
                    let _ = ShowWindow(tab.hwnd, SW_HIDE);
                }
                log_debug(&format!(
                    "sincronizar_janela: Excel tela inicial/sem EXCEL7 visível - abas ocultas HWND 0x{:X}",
                    hwnd.0 as usize
                ));
                return Ok(());
            }

            // Word: esconder abas na tela de abertura (Start Screen).
            // Na tela inicial do Word a _WwF permanece visível (engana o fallback de
            // localizar_area_documento), mas a _WwG (área de edição do documento) NÃO
            // está visível — é o estado exato de "nenhum documento aberto".
            if app_tipo == TipoAppOffice::Word && !tem_classe_filha_visivel(hwnd, "_WwG") {
                if let Some(estado) = self.estados.get_mut(&(hwnd.0 as isize))
                    && let Some(ref tab) = estado.tab_control
                {
                    let _ = ShowWindow(tab.hwnd, SW_HIDE);
                }
                log_debug(&format!(
                    "sincronizar_janela: Word tela de abertura (_WwG invisível) - abas ocultas HWND 0x{:X}",
                    hwnd.0 as usize
                ));
                return Ok(());
            }

            // Documento em edição ativo: garantir que o controle de abas esteja visível
            if let Some(estado) = self.estados.get_mut(&(hwnd.0 as isize))
                && let Some(ref tab) = estado.tab_control
                && !IsWindowVisible(tab.hwnd).as_bool()
            {
                let _ = ShowWindow(tab.hwnd, SW_SHOW);
            }

            // Obter altura da barra escalonada por DPI e configurações de fonte/estilo
            let altura_barra = self.obter_altura_barra(hwnd);
            let font_name = self.config.theme.font_name.clone();
            let font_size = self.config.theme.font_size;
            let estilo_tema = self.config.theme.style;
            let janelas_gerenciadas: Vec<isize> = self.estados.keys().copied().collect();

            let estado = match self.estados.get_mut(&(hwnd.0 as isize)) {
                Some(e) => e,
                None => return Ok(()),
            };

            // Localizar janela interna de documento nos 7 aplicativos suportados
            let doc_view = localizar_area_documento(hwnd);
            estado.hwnd_doc_view = doc_view;

            // Calcular y_base DINAMICAMENTE para acompanhar ribbon recolhido/expandido com DPI awareness
            let y_ribbon_raw = calcular_y_ribbon(hwnd);
            log_debug(&format!(
                "sincronizar_janela: y_ribbon_raw={} para HWND 0x{:X}",
                y_ribbon_raw, hwnd.0 as usize
            ));
            let dpi = crate::utils::get_dpi_for_window(hwnd);
            let dpi_safe = if dpi == 0 { 96 } else { dpi };
            let escala = |px: i32| -> i32 { ((px * dpi_safe as i32) + 48) / 96 };
            let min_y = escala(20);
            let max_y = (altura_cliente - escala(40)).max(min_y);
            let y_ribbon = y_ribbon_raw.clamp(min_y, max_y);
            log_debug(&format!(
                "sincronizar_janela: y_ribbon_clamped={} (raw={}, altura_cliente={}) para HWND 0x{:X}",
                y_ribbon, y_ribbon_raw, altura_cliente, hwnd.0 as usize
            ));
            estado.y_base = y_ribbon;

            let layout_mudou = largura_cliente != estado.ult_largura
                || altura_cliente != estado.ult_altura
                || y_ribbon != estado.ult_y_ribbon
                || altura_barra != estado.ult_altura_barra;

            // Criar controle de abas se ainda não existir
            let mut tab_recem_criado = false;
            if estado.tab_control.is_none() {
                match TabControl::new(
                    hwnd,
                    OFFICETAB_CONTROL_ID,
                    0,
                    y_ribbon,
                    largura_cliente,
                    altura_barra,
                ) {
                    Ok(mut tab) => {
                        tab.aplicar_fonte_tema(&font_name, font_size);
                        log_debug(&format!(
                            "TabControl CRIADO (thread UI): HWND=0x{:X}, pai=0x{:X}, y={}, h={}",
                            tab.hwnd.0 as usize, hwnd.0 as usize, y_ribbon, altura_barra
                        ));
                        estado.tab_control = Some(tab);
                        estado.ult_largura = largura_cliente;
                        estado.ult_altura = altura_cliente;
                        estado.ult_y_ribbon = y_ribbon;
                        estado.ult_altura_barra = altura_barra;
                        tab_recem_criado = true;
                    }
                    Err(e) => {
                        log_debug(&format!("ERRO AO CRIAR TabControl: {:?}", e));
                        return Err(e);
                    }
                }
            } else if layout_mudou && let Some(ref tab) = estado.tab_control {
                let old_y = estado.ult_y_ribbon;
                let old_h = estado.ult_altura_barra;
                let old_w = estado.ult_largura;
                let _ = tab.resize(0, y_ribbon, largura_cliente, altura_barra);
                estado.ult_largura = largura_cliente;
                estado.ult_altura = altura_cliente;
                estado.ult_y_ribbon = y_ribbon;
                estado.ult_altura_barra = altura_barra;
                aplicar_regiao_transparente_abas(tab.hwnd, app_tipo, estilo_tema);
                if old_y > 0 && (old_y != y_ribbon || old_h != altura_barra) {
                    let rc_antigo = RECT {
                        left: 0,
                        top: (old_y - 4).max(0),
                        right: old_w.max(largura_cliente),
                        bottom: old_y + old_h + 4,
                    };
                    let _ = RedrawWindow(
                        hwnd,
                        Some(&rc_antigo),
                        HRGN::default(),
                        RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN,
                    );
                }
            }

            // Manter o TabControl no topo da Z-order sem disparar UpdateWindow dentro do lock
            // (UpdateWindow dentro do lock causava falha no try_lock de WM_PAINT -> barra branca!).
            if let Some(ref tab) = estado.tab_control
                && IsWindowVisible(tab.hwnd).as_bool()
                && (layout_mudou || tab_recem_criado)
            {
                let _ = SetWindowPos(
                    tab.hwnd,
                    HWND_TOP,
                    0,
                    0,
                    0,
                    0,
                    SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
                );
                if let Some(dv) = estado.hwnd_doc_view {
                    let _ = SetWindowPos(
                        dv,
                        tab.hwnd,
                        0,
                        0,
                        0,
                        0,
                        SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
                    );
                }
                let _ = InvalidateRect(tab.hwnd, None, false);
            }

            // Deslocar área do documento para baixo da barra de abas SOMENTE quando a geometria
            // real de `dv` divergir do alvo (elimina loop infinito de MoveWindow/WM_SIZE/piscada branca)
            if let Some(dv) = estado.hwnd_doc_view
                && IsWindowVisible(dv).as_bool()
            {
                let y_doc = y_ribbon + altura_barra;
                let h_status = calcular_altura_status_bar(hwnd, altura_cliente);
                let h_doc = (altura_cliente - y_doc - h_status).max(10);
                if y_doc >= 0 && h_doc > 0 && largura_cliente > 0 && altura_cliente > 0 {
                    let mut precisa_mover = layout_mudou
                        || tab_recem_criado
                        || y_doc != estado.ult_y_doc
                        || largura_cliente != estado.ult_x_doc;
                    if !precisa_mover {
                        let mut rc_dv = RECT::default();
                        if GetWindowRect(dv, &mut rc_dv).is_ok() {
                            let mut pt = POINT {
                                x: rc_dv.left,
                                y: rc_dv.top,
                            };
                            if ScreenToClient(hwnd, &mut pt).as_bool() {
                                let w_dv = rc_dv.right - rc_dv.left;
                                let h_dv = rc_dv.bottom - rc_dv.top;
                                if pt.x != 0
                                    || (pt.y - y_doc).abs() > 1
                                    || (w_dv - largura_cliente).abs() > 1
                                    || (h_dv - h_doc).abs() > 2
                                {
                                    precisa_mover = true;
                                }
                            }
                        }
                    }
                    if precisa_mover {
                        let _ = MoveWindow(dv, 0, y_doc, largura_cliente, h_doc, true);
                        estado.ult_y_doc = y_doc;
                        estado.ult_x_doc = largura_cliente;
                    }
                }
            }

            // Popular abas com documentos abertos
            // As janelas não ativas do Word ficam ocultas no modo de abas,
            // mas continuam sendo documentos abertos e precisam permanecer
            // representadas na barra. Janelas ocultas nunca gerenciadas (ex: preload "Word")
            // são filtradas para evitar abas fantasmas.
            let mut docs_processo = listar_janelas_processo();
            docs_processo.retain(|(h, tit)| {
                let vis = IsWindowVisible(*h).as_bool();
                if !vis && !IsIconic(*h).as_bool() {
                    return janelas_gerenciadas.contains(&(h.0 as isize));
                }
                // Evita aba fantasma de janela vazia/tela inicial (ex: "Excel" sem EXCEL7 ou "Word" sem _WwG)
                if vis {
                    let tipo = obter_tipo_app(&extrair_classe_janela(*h));
                    if tipo == TipoAppOffice::Excel
                        && tit.eq_ignore_ascii_case("Excel")
                        && !tem_classe_filha_visivel(*h, "EXCEL7")
                    {
                        return false;
                    }
                    if tipo == TipoAppOffice::Word
                        && tit.eq_ignore_ascii_case("Word")
                        && !tem_classe_filha_visivel(*h, "_WwG")
                    {
                        return false;
                    }
                }
                true
            });

            if docs_processo.is_empty() {
                let tit = extrair_texto_janela(hwnd);
                let tit_limpo = if tit.is_empty() {
                    "Documento".to_string()
                } else {
                    limpar_titulo_documento(&tit)
                };
                docs_processo.push((hwnd, tit_limpo));
            }

            // Preserva rigorosamente a posição estável das abas em TODAS as janelas:
            let hwnds_atuais: Vec<HWND> = docs_processo.iter().map(|(h, _)| *h).collect();
            self.ordem_global.retain(|h| hwnds_atuais.contains(h));

            for &h in &hwnds_atuais {
                if !self.ordem_global.contains(&h) {
                    self.ordem_global.push(h);
                }
            }

            let mut docs_estaveis: Vec<(HWND, String)> = Vec::new();
            for &h in &self.ordem_global {
                if let Some((_, tit)) = docs_processo.iter().find(|(dh, _)| *dh == h) {
                    docs_estaveis.push((h, tit.clone()));
                }
            }

            let novos_titulos: Vec<String> = docs_estaveis.iter().map(|(_, t)| t.clone()).collect();
            let novos_hwnds: Vec<HWND> = docs_estaveis.iter().map(|(h, _)| *h).collect();

            if let Some(estado) = self.estados.get_mut(&(hwnd.0 as isize))
                && let Some(ref tab) = estado.tab_control
            {
                if novos_titulos != estado.titulos_cache || novos_hwnds != estado.doc_hwnds {
                    tab.clear_tabs();

                    for (idx, (doc_hwnd, doc_titulo)) in docs_estaveis.iter().enumerate() {
                        // Garante largura mínima generosa (~24 chars) no SysTabControl32 para
                        // exibir o nome completo do arquivo sem alargar o botão '+'
                        let titulo_medicao = if doc_titulo.chars().count() < 24 {
                            format!("{:<24}", doc_titulo)
                        } else {
                            doc_titulo.clone()
                        };
                        let _ = tab.add_tab(idx as i32, &titulo_medicao);
                        if *doc_hwnd == hwnd {
                            let _ = tab.set_selected_tab(idx as i32);
                        }
                    }

                    // Aba "+" para novo documento
                    let _ = tab.add_tab(docs_estaveis.len() as i32, "+");

                    estado.doc_hwnds = novos_hwnds;
                    estado.titulos_cache = novos_titulos;
                    aplicar_regiao_transparente_abas(tab.hwnd, app_tipo, estilo_tema);
                    tab.repaint();
                } else if let Some(pos) = estado.doc_hwnds.iter().position(|&h| h == hwnd)
                    && tab.get_selected_tab() != pos as i32
                {
                    let _ = tab.set_selected_tab(pos as i32);
                    aplicar_regiao_transparente_abas(tab.hwnd, app_tipo, estilo_tema);
                    tab.repaint();
                } else if tab_recem_criado || layout_mudou {
                    aplicar_regiao_transparente_abas(tab.hwnd, app_tipo, estilo_tema);
                }
            }

            Ok(())
        }
    }

    /// Processa notificações do TabControl (clique em aba).
    pub fn processar_notify(&mut self, hwnd: HWND, lparam: LPARAM) -> Option<LRESULT> {
        if lparam.0 == 0 {
            return None;
        }

        let pnmhdr = unsafe { &*(lparam.0 as *const NMHDR) };
        if pnmhdr.idFrom != OFFICETAB_CONTROL_ID as usize || pnmhdr.code != TCN_SELCHANGE {
            if pnmhdr.idFrom == OFFICETAB_CONTROL_ID as usize && pnmhdr.code == NM_CUSTOMDRAW {
                let draw = unsafe { &*(lparam.0 as *const NMCUSTOMDRAW) };
                return self
                    .processar_custom_draw(hwnd, draw)
                    .map(|result| LRESULT(result as isize));
            }

            // Notificações de Tooltip (apenas TTN_GETDISPINFOW Unicode para evitar corrupção ANSI)
            const TTN_GETDISPINFOW: u32 = 0xFFFF_FDEE; // -530
            if pnmhdr.code == TTN_GETDISPINFOW {
                return self.processar_tooltip_notify(hwnd, lparam);
            }

            return None;
        }

        let estado = self.estados.get(&(hwnd.0 as isize))?;
        let tab = estado.tab_control.as_ref()?;
        let (sel, total_docs, doc_hwnds) = (
            tab.get_selected_tab(),
            estado.doc_hwnds.len(),
            estado.doc_hwnds.clone(),
        );

        if sel >= 0 && (sel as usize) < total_docs {
            let alvo = doc_hwnds[sel as usize];
            if alvo != hwnd {
                // Mantém na janela de origem a aba correspondente a ela selecionada
                if let Some(pos_origem) = doc_hwnds.iter().position(|&h| h == hwnd) {
                    let _ = tab.set_selected_tab(pos_origem as i32);
                }
                static ULTIMA_TROCA: Mutex<Option<(isize, std::time::Instant)>> = Mutex::new(None);
                let agora = std::time::Instant::now();
                if let Ok(mut lock) = ULTIMA_TROCA.lock() {
                    if let Some((ult_alvo, ult_tempo)) = *lock
                        && ult_alvo == alvo.0 as isize
                        && agora.duration_since(ult_tempo).as_millis() < 250
                    {
                        return Some(LRESULT(0));
                    }
                    *lock = Some((alvo.0 as isize, agora));
                }

                // ALTERNÂNCIA DIFERIDA: NÃO tocamos nas janelas dentro do WM_NOTIFY.
                // Postamos WM_OFFICETAB_ALTERNAR para a janela de DESTINO; ela fará
                // mostrar/ocultar/ativar no próprio contexto de mensagem, fora do
                // handler aninhado — elimina a reentrância e o WM_ACTIVATE forjado
                // (lParam=0) que derrubava o Excel ao alternar abas.
                unsafe {
                    let _ = PostMessageW(
                        alvo,
                        WM_OFFICETAB_ALTERNAR,
                        WPARAM(hwnd.0 as usize),
                        LPARAM(0),
                    );
                }
            }
            return Some(LRESULT(0));
        } else if (sel as usize) == total_docs {
            // Clicou na aba "+": criar nova aba na mesma instância
            unsafe {
                let _ = PostMessageW(hwnd, WM_OFFICETAB_NOVO_DOC, WPARAM(0), LPARAM(0));
            }
            // Não re-seleciona - a nova aba será criada e sincronizada pelo WM_OFFICETAB_NOVO_DOC
            return Some(LRESULT(0));
        }
        None
    }

    fn processar_custom_draw(&self, hwnd: HWND, draw: &NMCUSTOMDRAW) -> Option<u32> {
        let estado = self.estados.get(&(hwnd.0 as isize))?;
        let tab = estado.tab_control.as_ref()?;
        if draw.hdr.hwndFrom != tab.hwnd {
            return None;
        }
        let theme = self.tema_da_janela(hwnd);

        // Diagnóstico throttled (primeiras 3 pinturas) para confirmar rota + show_close + rect
        static LOG_COUNT: AtomicU32 = AtomicU32::new(0);
        let _n = LOG_COUNT.fetch_add(1, Ordering::Relaxed);
        if _n < 6 {
            log_debug(&format!(
                "CUSTOM_DRAW stage={} item={} show_close={} rc=({},{},{},{}) w={} h={}",
                draw.dwDrawStage.0,
                draw.dwItemSpec,
                theme.show_close_button,
                draw.rc.left,
                draw.rc.top,
                draw.rc.right,
                draw.rc.bottom,
                draw.rc.right - draw.rc.left,
                draw.rc.bottom - draw.rc.top
            ));
        }

        if draw.dwDrawStage == CDDS_PREPAINT {
            // Preenche o buffer offscreen com a cor real amostrada da barra do Office (ou `theme.bar_background`)
            // para evitar que abas sem caixa (Chrome/Fluent inativas e Minimalista) herdem o preto (0x00000000)
            // de um CreateCompatibleBitmap recém-alocado.
            let cr_office = ULTIMA_COR_OFFICE.load(Ordering::Relaxed);
            let bg_cr = if cr_office != u32::MAX {
                COLORREF(cr_office)
            } else {
                COLORREF(crate::theme::Theme::to_colorref(theme.bar_background))
            };
            unsafe {
                let brush = CreateSolidBrush(bg_cr);
                if !brush.is_invalid() {
                    let _ = FillRect(draw.hdc, &draw.rc, brush);
                    let _ = DeleteObject(brush);
                }
            }
            return Some(CDRF_NOTIFYITEMDRAW);
        }

        if draw.dwDrawStage != CDDS_ITEMPREPAINT {
            return None;
        }

        let tab_idx = draw.dwItemSpec;
        let total_docs = estado.doc_hwnds.len();
        let is_plus = tab_idx == total_docs;

        let selected = (draw.uItemState.0 & CDIS_SELECTED.0) != 0;
        let hot = (draw.uItemState.0 & CDIS_HOT.0) != 0;
        let rc = draw.rc;

        let accent_color = theme.custom_accent_color.unwrap_or(0x00185ABD);
        let border_cr = COLORREF(crate::theme::Theme::to_colorref(theme.tab_border));
        let app_tipo = obter_tipo_app(&extrair_classe_janela(hwnd));

        unsafe {
            let mut rc_bar = RECT::default();
            if GetClientRect(tab.hwnd, &mut rc_bar).is_err() || rc_bar.bottom <= rc_bar.top {
                rc_bar = rc;
            }
            let dpi_scale = |px: i32| -> i32 {
                crate::tab_control::calcular_altura_por_dpi(draw.hdr.hwndFrom, px)
            };
            let margin_v = dpi_scale(2).max(2);
            let margin_h = dpi_scale(2).max(1);
            let pill_top = rc_bar.top + margin_v;
            let pill_bottom = (rc_bar.bottom - margin_v).max(pill_top + 12);
            let pill_rc = RECT {
                left: rc.left + margin_h,
                top: pill_top,
                right: (rc.right - margin_h).max(rc.left + margin_h + 12),
                bottom: pill_bottom,
            };

            let misturar_com_branco = |cor: u32, fator_branco: f32| -> u32 {
                let r = ((cor >> 16) & 0xFF) as f32;
                let g = ((cor >> 8) & 0xFF) as f32;
                let b = (cor & 0xFF) as f32;
                let nr = (r * (1.0 - fator_branco) + 255.0 * fator_branco).round() as u32;
                let ng = (g * (1.0 - fator_branco) + 255.0 * fator_branco).round() as u32;
                let nb = (b * (1.0 - fator_branco) + 255.0 * fator_branco).round() as u32;
                ((nr & 0xFF) << 16) | ((ng & 0xFF) << 8) | (nb & 0xFF)
            };

            let escurecer_cor = |cor: u32, valor: u8| -> u32 {
                let r = (((cor >> 16) & 0xFF) as u8).saturating_sub(valor);
                let g = (((cor >> 8) & 0xFF) as u8).saturating_sub(valor);
                let b = ((cor & 0xFF) as u8).saturating_sub(valor);
                ((r as u32) << 16) | ((g as u32) << 8) | (b as u32)
            };

            // Desenha a forma da aba conforme o estilo configurado (theme.style)
            let desenhar_forma_aba = |hdc: HDC,
                                      r: RECT,
                                      bg_rgb: u32,
                                      border_rgb: u32,
                                      border_w: i32| {
                let pen = CreatePen(
                    PS_SOLID,
                    border_w,
                    COLORREF(crate::theme::Theme::to_colorref(border_rgb)),
                );
                let brush = CreateSolidBrush(COLORREF(crate::theme::Theme::to_colorref(bg_rgb)));
                let old_pen = SelectObject(hdc, pen);
                let old_brush = SelectObject(hdc, brush);
                match theme.style {
                    crate::theme::TabStyle::Chrome => {
                        let radius = dpi_scale(8).max(6);
                        let _ = RoundRect(
                            hdc,
                            r.left,
                            r.top,
                            r.right,
                            r.bottom + radius / 2,
                            radius,
                            radius,
                        );
                    }
                    crate::theme::TabStyle::Edge => {
                        // Fluent (Windows 11): cápsula flutuante
                        let radius = dpi_scale(10).max(8);
                        let _ = RoundRect(
                            hdc,
                            r.left,
                            r.top + 1,
                            r.right,
                            r.bottom - 1,
                            radius,
                            radius,
                        );
                    }
                    crate::theme::TabStyle::RightAngle => {
                        // Glass 3D (Vidro Fosco)
                        let radius = dpi_scale(7).max(5);
                        let _ = RoundRect(hdc, r.left, r.top, r.right, r.bottom, radius, radius);
                    }
                    crate::theme::TabStyle::LeftRounded => {
                        // Clássico (Retangular)
                        let _ = RoundRect(hdc, r.left, r.top, r.right, r.bottom, 0, 0);
                    }
                    crate::theme::TabStyle::RightRounded => {
                        // Minimalista (Linha Inferior)
                        let radius = dpi_scale(6).max(4);
                        let _ = RoundRect(hdc, r.left, r.top, r.right, r.bottom, radius, radius);
                    }
                }
                let _ = SelectObject(hdc, old_brush);
                let _ = SelectObject(hdc, old_pen);
                let _ = DeleteObject(brush);
                let _ = DeleteObject(pen);
            };

            let cor_e_escura = |rgb: u32| -> bool {
                let (r, g, b) = crate::theme::Theme::rgb_to_components(rgb);
                (r as u32 * 299 + g as u32 * 587 + b as u32 * 114) / 1000 < 140
            };
            let cr_office = ULTIMA_COR_OFFICE.load(Ordering::Relaxed);
            let cor_fundo_real = if cr_office != u32::MAX {
                ((cr_office & 0xFF) << 16) | (cr_office & 0x00FF00) | ((cr_office >> 16) & 0xFF)
            } else {
                theme.bar_background
            };
            let office_escuro = cor_e_escura(cor_fundo_real);
            let tema_claro = !cor_e_escura(theme.bar_background);
            let usar_paleta_app = self.config.general.adaptive_theme_by_app
                || self.config.theme.name.eq_ignore_ascii_case("Light");

            if is_plus {
                // -----------------------------------------------------------
                // Botão "+" (Novo Documento) compacto no estilo do aplicativo
                // -----------------------------------------------------------
                let (bg_color, plus_border, text_color) =
                    if app_tipo == TipoAppOffice::Excel && usar_paleta_app {
                        let bg = if hot { 0x002D333B } else { 0x001C2126 };
                        let fg = if hot { 0x00FFFFFF } else { 0x00EAECEE };
                        (bg, bg, fg)
                    } else if office_escuro && tema_claro {
                        // Adapta automaticamente o botão "+" para Office em Modo Escuro
                        let bg = if hot { 0x003D4249 } else { 0x002D3035 };
                        (bg, 0x004A4F57, 0x00FFFFFF)
                    } else {
                        let bg = if hot {
                            theme.hover_tab_bg
                        } else {
                            theme.inactive_tab_bg
                        };
                        let bd = if hot { accent_color } else { theme.tab_border };
                        let fg = if hot {
                            accent_color
                        } else {
                            theme.inactive_tab_text
                        };
                        (bg, bd, fg)
                    };
                desenhar_forma_aba(draw.hdc, pill_rc, bg_color, plus_border, 1);

                let _ = SetBkMode(draw.hdc, TRANSPARENT);
                let _ = SetTextColor(
                    draw.hdc,
                    COLORREF(crate::theme::Theme::to_colorref(text_color)),
                );

                let mut plus_str: [u16; 1] = [b'+' as u16];
                let mut text_rc = pill_rc;
                let _ = DrawTextW(
                    draw.hdc,
                    &mut plus_str,
                    &mut text_rc,
                    DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX,
                );
            } else {
                // -----------------------------------------------------------
                // Abas de Documentos (Layout Office Tab + Etiquetas Coloridas)
                // -----------------------------------------------------------
                let doc_key = estado
                    .doc_hwnds
                    .get(tab_idx)
                    .map(|h| h.0 as isize)
                    .unwrap_or(0);
                let cor_etiqueta = self.tab_colors.get(&doc_key).copied();

                let bar_escura = office_escuro;
                let line_accent = if bar_escura && cor_e_escura(accent_color) {
                    0x00FFFFFF
                } else {
                    accent_color
                };
                let borda_efetiva = if office_escuro && tema_claro {
                    0x0042464D
                } else {
                    theme.tab_border
                };

                let tem_caixa = match theme.style {
                    crate::theme::TabStyle::Chrome | crate::theme::TabStyle::Edge => {
                        selected || hot || cor_etiqueta.is_some()
                    }
                    crate::theme::TabStyle::RightAngle | crate::theme::TabStyle::LeftRounded => {
                        true
                    }
                    crate::theme::TabStyle::RightRounded => hot || cor_etiqueta.is_some(),
                };

                let (bg_color, _border_rgb, _border_w, raw_text_color) =
                    if let Some(tag_cor) = cor_etiqueta {
                        if selected {
                            (
                                escurecer_cor(tag_cor, 25),
                                escurecer_cor(tag_cor, 35),
                                dpi_scale(2).clamp(1, 2),
                                0x00FFFFFF,
                            )
                        } else if hot {
                            (misturar_com_branco(tag_cor, 0.55), tag_cor, 1, 0x001B1A19)
                        } else {
                            (misturar_com_branco(tag_cor, 0.78), tag_cor, 1, 0x00252423)
                        }
                    } else if app_tipo == TipoAppOffice::Excel && usar_paleta_app {
                        // Estilo idêntico às abas de planilha nativas do Excel:
                        // ativa branca com sublinhado verde na base; inativas escuras com divisor '|'
                        if selected {
                            (0x00FFFFFF, 0x00D0D7DE, 1, 0x001B1A19)
                        } else if hot {
                            (0x002D333B, 0x002D333B, 1, 0x00FFFFFF)
                        } else {
                            (0x001C2126, 0x001C2126, 1, 0x00EAECEE)
                        }
                    } else if office_escuro && tema_claro {
                        // Office em Modo Escuro usando tema claro: adapta caixas e textos para alto contraste
                        if selected {
                            (0x002D3035, 0x0042464D, dpi_scale(2).clamp(1, 2), 0x00FFFFFF)
                        } else if hot {
                            (0x0026292E, 0x0042464D, 1, 0x00FFFFFF)
                        } else {
                            (0x001E2126, 0x0042464D, 1, 0x00E0E4E8)
                        }
                    } else if selected {
                        (
                            theme.active_tab_bg,
                            accent_color,
                            dpi_scale(2).clamp(1, 2),
                            theme.active_tab_text,
                        )
                    } else if hot {
                        (
                            theme.hover_tab_bg,
                            theme.tab_border,
                            1,
                            theme.hover_tab_text,
                        )
                    } else {
                        (
                            theme.inactive_tab_bg,
                            theme.tab_border,
                            1,
                            theme.inactive_tab_text,
                        )
                    };

                let text_color = if !tem_caixa {
                    // Aba sem caixa de fundo: garante alto contraste sobre a cor real da barra do Office
                    if bar_escura {
                        if selected { 0x00FFFFFF } else { 0x00E0E4E8 }
                    } else if selected {
                        0x001A1A1A
                    } else {
                        0x00444746
                    }
                } else if cor_etiqueta.is_some() {
                    // Garante contraste do texto mesmo em etiquetas personalizadas escuras
                    if cor_e_escura(bg_color) {
                        0x00FFFFFF
                    } else {
                        0x001B1A19
                    }
                } else {
                    raw_text_color
                };

                match theme.style {
                    crate::theme::TabStyle::Chrome => {
                        if selected || hot || cor_etiqueta.is_some() {
                            desenhar_forma_aba(draw.hdc, pill_rc, bg_color, borda_efetiva, 1);
                        } else {
                            let div_pad = dpi_scale(6);
                            let pen_d = CreatePen(
                                PS_SOLID,
                                1,
                                COLORREF(crate::theme::Theme::to_colorref(borda_efetiva)),
                            );
                            let old_pd = SelectObject(draw.hdc, pen_d);
                            let _ = RoundRect(
                                draw.hdc,
                                pill_rc.right - 1,
                                pill_rc.top + div_pad,
                                pill_rc.right,
                                pill_rc.bottom - div_pad,
                                0,
                                0,
                            );
                            let _ = SelectObject(draw.hdc, old_pd);
                            let _ = DeleteObject(pen_d);
                        }
                    }
                    crate::theme::TabStyle::Edge => {
                        // Fluent (Windows 11): cápsula flutuante com sombra leve na ativa
                        if selected {
                            let shadow_rc = RECT {
                                left: pill_rc.left + 1,
                                top: pill_rc.top + 2,
                                right: pill_rc.right - 1,
                                bottom: pill_rc.bottom + 1,
                            };
                            desenhar_forma_aba(
                                draw.hdc,
                                shadow_rc,
                                escurecer_cor(theme.bar_background, 18),
                                escurecer_cor(theme.bar_background, 18),
                                1,
                            );
                            desenhar_forma_aba(draw.hdc, pill_rc, bg_color, borda_efetiva, 1);
                        } else if hot || cor_etiqueta.is_some() {
                            desenhar_forma_aba(draw.hdc, pill_rc, bg_color, borda_efetiva, 1);
                        } else {
                            let div_pad = dpi_scale(6);
                            let pen_d = CreatePen(
                                PS_SOLID,
                                1,
                                COLORREF(crate::theme::Theme::to_colorref(borda_efetiva)),
                            );
                            let old_pd = SelectObject(draw.hdc, pen_d);
                            let _ = RoundRect(
                                draw.hdc,
                                pill_rc.right - 1,
                                pill_rc.top + div_pad,
                                pill_rc.right,
                                pill_rc.bottom - div_pad,
                                0,
                                0,
                            );
                            let _ = SelectObject(draw.hdc, old_pd);
                            let _ = DeleteObject(pen_d);
                        }
                    }
                    crate::theme::TabStyle::RightAngle => {
                        // Glass 3D (Vidro Fosco): adapta halo ao brilho do fundo real (Office claro ou escuro)
                        let tema_escuro = office_escuro;
                        let glass_bg = if tema_escuro {
                            if selected {
                                crate::theme::Theme::interpolate_color(bg_color, accent_color, 0.25)
                            } else if hot {
                                crate::theme::Theme::interpolate_color(bg_color, accent_color, 0.16)
                            } else {
                                crate::theme::Theme::lighten(bg_color, 0.08)
                            }
                        } else if selected {
                            misturar_com_branco(accent_color, 0.86)
                        } else if hot {
                            misturar_com_branco(accent_color, 0.90)
                        } else {
                            misturar_com_branco(bg_color, 0.35)
                        };
                        let glass_border = if selected {
                            if tema_escuro {
                                accent_color
                            } else {
                                misturar_com_branco(accent_color, 0.55)
                            }
                        } else {
                            theme.tab_border
                        };
                        desenhar_forma_aba(draw.hdc, pill_rc, glass_bg, glass_border, 1);
                        let spec_cor = if tema_escuro {
                            crate::theme::Theme::lighten(glass_bg, 0.22)
                        } else {
                            0x00FFFFFF
                        };
                        let spec_pen = CreatePen(
                            PS_SOLID,
                            1,
                            COLORREF(crate::theme::Theme::to_colorref(spec_cor)),
                        );
                        let old_sp = SelectObject(draw.hdc, spec_pen);
                        let _ = RoundRect(
                            draw.hdc,
                            pill_rc.left + dpi_scale(4),
                            pill_rc.top + 1,
                            pill_rc.right - dpi_scale(4),
                            pill_rc.top + 2,
                            0,
                            0,
                        );
                        let _ = SelectObject(draw.hdc, old_sp);
                        let _ = DeleteObject(spec_pen);
                    }
                    crate::theme::TabStyle::LeftRounded => {
                        // Clássico (Retangular): bordas definidas + faixa de destaque no topo da aba ativa
                        desenhar_forma_aba(draw.hdc, pill_rc, bg_color, borda_efetiva, 1);
                        if selected {
                            let classic_accent =
                                if cor_e_escura(bg_color) && cor_e_escura(accent_color) {
                                    0x00FFFFFF
                                } else {
                                    accent_color
                                };
                            let line_h = dpi_scale(3).max(2);
                            let top_brush = CreateSolidBrush(COLORREF(
                                crate::theme::Theme::to_colorref(classic_accent),
                            ));
                            let pen_t = CreatePen(
                                PS_SOLID,
                                1,
                                COLORREF(crate::theme::Theme::to_colorref(classic_accent)),
                            );
                            let old_pt = SelectObject(draw.hdc, pen_t);
                            let old_bt = SelectObject(draw.hdc, top_brush);
                            let _ = RoundRect(
                                draw.hdc,
                                pill_rc.left,
                                pill_rc.top,
                                pill_rc.right,
                                pill_rc.top + line_h,
                                0,
                                0,
                            );
                            let _ = SelectObject(draw.hdc, old_bt);
                            let _ = SelectObject(draw.hdc, old_pt);
                            let _ = DeleteObject(top_brush);
                            let _ = DeleteObject(pen_t);
                        }
                    }
                    crate::theme::TabStyle::RightRounded => {
                        // Minimalista (Linha Inferior): sem caixas, apenas linha arredondada na base da aba ativa
                        if hot || cor_etiqueta.is_some() {
                            desenhar_forma_aba(draw.hdc, pill_rc, bg_color, bg_color, 1);
                        }
                        if selected {
                            let line_h = dpi_scale(3).max(2);
                            let line_pad = dpi_scale(4);
                            let bot_brush = CreateSolidBrush(COLORREF(
                                crate::theme::Theme::to_colorref(line_accent),
                            ));
                            let pen_b = CreatePen(
                                PS_SOLID,
                                1,
                                COLORREF(crate::theme::Theme::to_colorref(line_accent)),
                            );
                            let old_pb = SelectObject(draw.hdc, pen_b);
                            let old_bb = SelectObject(draw.hdc, bot_brush);
                            let _ = RoundRect(
                                draw.hdc,
                                pill_rc.left + line_pad,
                                pill_rc.bottom - line_h,
                                (pill_rc.right - line_pad).max(pill_rc.left + line_pad + 4),
                                pill_rc.bottom,
                                2,
                                2,
                            );
                            let _ = SelectObject(draw.hdc, old_bb);
                            let _ = SelectObject(draw.hdc, old_pb);
                            let _ = DeleteObject(bot_brush);
                            let _ = DeleteObject(pen_b);
                        }
                    }
                }

                // Detalhes nativos das abas de planilha do Excel:
                // linha verde na base da aba ativa e divisor '|' à direita nas inativas (quando paleta adaptativa ativa)
                if app_tipo == TipoAppOffice::Excel && cor_etiqueta.is_none() && usar_paleta_app {
                    if selected {
                        let line_h = dpi_scale(3).max(2);
                        let line_pad = dpi_scale(6);
                        let green_rc = RECT {
                            left: pill_rc.left + line_pad,
                            top: pill_rc.bottom - line_h - dpi_scale(2),
                            right: (pill_rc.right - line_pad).max(pill_rc.left + line_pad + 4),
                            bottom: pill_rc.bottom - dpi_scale(2),
                        };
                        let green_brush = CreateSolidBrush(COLORREF(
                            crate::theme::Theme::to_colorref(0x00107C41),
                        ));
                        let pen_g = CreatePen(
                            PS_SOLID,
                            1,
                            COLORREF(crate::theme::Theme::to_colorref(0x00107C41)),
                        );
                        let old_pg = SelectObject(draw.hdc, pen_g);
                        let old_bg = SelectObject(draw.hdc, green_brush);
                        let _ = RoundRect(
                            draw.hdc,
                            green_rc.left,
                            green_rc.top,
                            green_rc.right,
                            green_rc.bottom,
                            2,
                            2,
                        );
                        let _ = SelectObject(draw.hdc, old_bg);
                        let _ = SelectObject(draw.hdc, old_pg);
                        let _ = DeleteObject(green_brush);
                        let _ = DeleteObject(pen_g);
                    } else {
                        let div_pad = dpi_scale(5);
                        let pen_d = CreatePen(
                            PS_SOLID,
                            1,
                            COLORREF(crate::theme::Theme::to_colorref(0x004E555E)),
                        );
                        let old_pd = SelectObject(draw.hdc, pen_d);
                        let _ = RoundRect(
                            draw.hdc,
                            pill_rc.right - 1,
                            pill_rc.top + div_pad,
                            pill_rc.right,
                            pill_rc.bottom - div_pad,
                            0,
                            0,
                        );
                        let _ = SelectObject(draw.hdc, old_pd);
                        let _ = DeleteObject(pen_d);
                    }
                }

                // Badge/Ícone do aplicativo à esquerda (como W / X / P do Office Tab)
                let (badge_cor, badge_char) = match app_tipo {
                    TipoAppOffice::Word => (0x00185ABD, b'W' as u16),
                    TipoAppOffice::Excel => (0x00107C41, b'X' as u16),
                    TipoAppOffice::PowerPoint => (0x00C43E1C, b'P' as u16),
                    TipoAppOffice::Access => (0x00A4373A, b'A' as u16),
                    TipoAppOffice::Project => (0x0031752F, b'J' as u16),
                    TipoAppOffice::Visio => (0x003955A3, b'V' as u16),
                    TipoAppOffice::Publisher => (0x00008272, b'B' as u16),
                    TipoAppOffice::Desconhecido => (0x00185ABD, b'D' as u16),
                };
                let slope_offset = dpi_scale(3);
                let badge_size = dpi_scale(15).max(12);
                let badge_x = pill_rc.left + slope_offset + dpi_scale(5);
                let badge_y = pill_rc.top + (pill_rc.bottom - pill_rc.top - badge_size) / 2;
                let badge_rc = RECT {
                    left: badge_x,
                    top: badge_y,
                    right: badge_x + badge_size,
                    bottom: badge_y + badge_size,
                };
                let badge_bg = if selected && text_color == 0x00FFFFFF {
                    0x00FFFFFF
                } else {
                    badge_cor
                };
                let badge_fg = if selected && text_color == 0x00FFFFFF {
                    badge_cor
                } else {
                    0x00FFFFFF
                };
                let pen_b = CreatePen(
                    PS_SOLID,
                    1,
                    COLORREF(crate::theme::Theme::to_colorref(badge_bg)),
                );
                let brush_b =
                    CreateSolidBrush(COLORREF(crate::theme::Theme::to_colorref(badge_bg)));
                let old_pb = SelectObject(draw.hdc, pen_b);
                let old_bb = SelectObject(draw.hdc, brush_b);
                let _ = RoundRect(
                    draw.hdc,
                    badge_rc.left,
                    badge_rc.top,
                    badge_rc.right,
                    badge_rc.bottom,
                    4,
                    4,
                );
                let _ = SelectObject(draw.hdc, old_bb);
                let _ = SelectObject(draw.hdc, old_pb);
                let _ = DeleteObject(brush_b);
                let _ = DeleteObject(pen_b);

                let _ = SetBkMode(draw.hdc, TRANSPARENT);
                let _ = SetTextColor(
                    draw.hdc,
                    COLORREF(crate::theme::Theme::to_colorref(badge_fg)),
                );
                let hfont_badge = CreateFontW(
                    -dpi_scale(10).max(9),
                    0,
                    0,
                    0,
                    FW_BOLD.0 as i32,
                    0,
                    0,
                    0,
                    DEFAULT_CHARSET.0 as u32,
                    OUT_DEFAULT_PRECIS.0 as u32,
                    CLIP_DEFAULT_PRECIS.0 as u32,
                    CLEARTYPE_QUALITY.0 as u32,
                    (DEFAULT_PITCH.0 | FF_DONTCARE.0) as u32,
                    w!("Segoe UI"),
                );
                let old_fb = if !hfont_badge.is_invalid() {
                    SelectObject(draw.hdc, hfont_badge)
                } else {
                    HGDIOBJ::default()
                };
                let mut badge_glyph = [badge_char];
                let mut badge_text_rc = badge_rc;
                let _ = DrawTextW(
                    draw.hdc,
                    &mut badge_glyph,
                    &mut badge_text_rc,
                    DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX,
                );
                if !hfont_badge.is_invalid() {
                    let _ = SelectObject(draw.hdc, old_fb);
                    let _ = DeleteObject(hfont_badge);
                }

                // Título do Documento (em negrito quando a aba está ativa)
                let titulo = if tab_idx < estado.titulos_cache.len() {
                    &estado.titulos_cache[tab_idx]
                } else {
                    "Documento"
                };

                let show_close = theme.show_close_button;
                let close_size = dpi_scale(16);
                let close_margin = dpi_scale(6)
                    + if app_tipo == TipoAppOffice::PowerPoint {
                        dpi_scale(4)
                    } else {
                        0
                    };
                let text_left = badge_rc.right + dpi_scale(6);
                let text_right = if show_close {
                    pill_rc.right - close_size - close_margin - dpi_scale(3)
                } else {
                    pill_rc.right - dpi_scale(8)
                };
                let mut text_rc = RECT {
                    left: text_left,
                    top: pill_rc.top,
                    right: text_right.max(text_left),
                    bottom: pill_rc.bottom,
                };

                let _ = SetTextColor(
                    draw.hdc,
                    COLORREF(crate::theme::Theme::to_colorref(text_color)),
                );

                let hfont_titulo = if selected {
                    let dpi = crate::utils::get_dpi_for_window(draw.hdr.hwndFrom);
                    let dpi_eff = if dpi > 0 { dpi } else { 96 } as i32;
                    let tamanho_pt = theme.font_size.max(8) as i32;
                    let altura_px = -((tamanho_pt * dpi_eff) / 72);
                    let nome_fonte = if theme.font_name.trim().is_empty() {
                        "Segoe UI"
                    } else {
                        theme.font_name.as_str()
                    };
                    let font_w: Vec<u16> = nome_fonte
                        .encode_utf16()
                        .chain(std::iter::once(0))
                        .collect();
                    CreateFontW(
                        altura_px,
                        0,
                        0,
                        0,
                        FW_SEMIBOLD.0 as i32,
                        0,
                        0,
                        0,
                        DEFAULT_CHARSET.0 as u32,
                        OUT_DEFAULT_PRECIS.0 as u32,
                        CLIP_DEFAULT_PRECIS.0 as u32,
                        CLEARTYPE_QUALITY.0 as u32,
                        (DEFAULT_PITCH.0 | FF_DONTCARE.0) as u32,
                        PCWSTR(font_w.as_ptr()),
                    )
                } else {
                    windows::Win32::Graphics::Gdi::HFONT::default()
                };
                let old_ft = if !hfont_titulo.is_invalid() {
                    SelectObject(draw.hdc, hfont_titulo)
                } else {
                    HGDIOBJ::default()
                };

                let mut utf16: Vec<u16> = titulo.encode_utf16().collect();
                let _ = DrawTextW(
                    draw.hdc,
                    &mut utf16,
                    &mut text_rc,
                    DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX,
                );
                if !hfont_titulo.is_invalid() {
                    let _ = SelectObject(draw.hdc, old_ft);
                    let _ = DeleteObject(hfont_titulo);
                }

                // Botão de fechar elegante ("×") — centralizado na aba
                if show_close {
                    let close_x = pill_rc.right - close_size - close_margin;
                    let close_y = pill_rc.top + (pill_rc.bottom - pill_rc.top - close_size) / 2;
                    let mut close_rc = RECT {
                        left: close_x,
                        top: close_y,
                        right: close_x + close_size,
                        bottom: close_y + close_size,
                    };

                    // Hit test no cursor do mouse para detecção de hover em tempo real
                    let mut pt_cursor = POINT::default();
                    let mut x_hover = false;
                    if GetCursorPos(&mut pt_cursor).is_ok() {
                        let _ = ScreenToClient(draw.hdr.hwndFrom, &mut pt_cursor);
                        x_hover = pt_cursor.x >= (close_x - dpi_scale(3))
                            && pt_cursor.x <= (close_x + close_size + dpi_scale(3))
                            && pt_cursor.y >= (close_y - dpi_scale(3))
                            && pt_cursor.y <= (close_y + close_size + dpi_scale(3));
                    }

                    if x_hover {
                        let hover_color = if text_color == 0x00FFFFFF {
                            0x00FFFFFF
                        } else {
                            0x00000000
                        };
                        let _ = SetTextColor(
                            draw.hdc,
                            COLORREF(crate::theme::Theme::to_colorref(hover_color)),
                        );
                    } else {
                        let close_color = if text_color == 0x00FFFFFF {
                            0x00F0F0F0
                        } else if selected {
                            0x00507A5E
                        } else {
                            0x008A8886
                        };
                        let _ = SetTextColor(
                            draw.hdc,
                            COLORREF(crate::theme::Theme::to_colorref(close_color)),
                        );
                    }

                    let mut x_glyph: [u16; 1] = [0x00D7]; // '×' (U+00D7)
                    let x_font_h = -dpi_scale(14).max(11);
                    let hfont_x = CreateFontW(
                        x_font_h,
                        0,
                        0,
                        0,
                        FW_BOLD.0 as i32,
                        0,
                        0,
                        0,
                        DEFAULT_CHARSET.0 as u32,
                        OUT_DEFAULT_PRECIS.0 as u32,
                        CLIP_DEFAULT_PRECIS.0 as u32,
                        CLEARTYPE_QUALITY.0 as u32,
                        (DEFAULT_PITCH.0 | FF_DONTCARE.0) as u32,
                        w!("Segoe UI"),
                    );
                    let old_font_x = if !hfont_x.is_invalid() {
                        SelectObject(draw.hdc, hfont_x)
                    } else {
                        HGDIOBJ::default()
                    };

                    let _ = DrawTextW(
                        draw.hdc,
                        &mut x_glyph,
                        &mut close_rc,
                        DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX,
                    );

                    if !hfont_x.is_invalid() {
                        let _ = SelectObject(draw.hdc, old_font_x);
                        let _ = DeleteObject(hfont_x);
                    }
                }
                let _ = border_cr;
            }
        }

        Some(CDRF_SKIPDEFAULT)
    }

    /// Pinta o TabControl com Double-Buffering em memória (BitBlt único), eliminando
    /// completamente flicker branco durante inicialização, hover e alternância de abas.
    fn pintar_tab_control(&self, hwnd_tab: HWND, hdc: HDC, _rc_paint: RECT) {
        let mut hwnd_parent = HWND::default();
        let mut tab_count = 0i32;
        let mut selected_idx = -1i32;
        for (raw, estado) in &self.estados {
            if let Some(ref tab) = estado.tab_control
                && tab.hwnd == hwnd_tab
            {
                hwnd_parent = HWND(*raw as *mut _);
                tab_count = tab.get_tab_count();
                selected_idx = tab.get_selected_tab();
                break;
            }
        }
        if hwnd_parent.is_invalid() {
            return;
        }

        let mut rc_bar = RECT::default();
        unsafe {
            let _ = GetClientRect(hwnd_tab, &mut rc_bar);
        }
        let largura = rc_bar.right - rc_bar.left;
        let altura = rc_bar.bottom - rc_bar.top;
        if largura <= 0 || altura <= 0 {
            return;
        }

        // Prepara buffer offscreen em memória para renderização atômica sem flicker
        let (target_dc, mem_dc_opt, mem_bmp_opt, old_bmp_opt, old_font_opt) = unsafe {
            let mem_dc = CreateCompatibleDC(hdc);
            if !mem_dc.is_invalid() {
                let mem_bmp = CreateCompatibleBitmap(hdc, largura, altura);
                if !mem_bmp.is_invalid() {
                    let old_bmp = SelectObject(mem_dc, mem_bmp);
                    let hfont_res = SendMessageW(
                        hwnd_tab,
                        windows::Win32::UI::WindowsAndMessaging::WM_GETFONT,
                        WPARAM(0),
                        LPARAM(0),
                    );
                    let old_font = if hfont_res.0 != 0 {
                        Some(SelectObject(
                            mem_dc,
                            windows::Win32::Graphics::Gdi::HGDIOBJ(hfont_res.0 as *mut _),
                        ))
                    } else {
                        None
                    };
                    (mem_dc, Some(mem_dc), Some(mem_bmp), Some(old_bmp), old_font)
                } else {
                    let _ = DeleteDC(mem_dc);
                    (hdc, None, None, None, None)
                }
            } else {
                (hdc, None, None, None, None)
            }
        };

        // 1. Fundo da barra (equivale a CDDS_PREPAINT)
        let nmcd_bg = NMCUSTOMDRAW {
            hdr: NMHDR {
                hwndFrom: hwnd_tab,
                idFrom: OFFICETAB_CONTROL_ID as usize,
                code: NM_CUSTOMDRAW,
            },
            dwDrawStage: CDDS_PREPAINT,
            hdc: target_dc,
            rc: rc_bar,
            dwItemSpec: 0,
            uItemState: NMCUSTOMDRAW_DRAW_STATE_FLAGS(0),
            lItemlParam: LPARAM(0),
        };
        let _ = self.processar_custom_draw(hwnd_parent, &nmcd_bg);

        // 2. Itens (equivale a CDDS_ITEMPREPAINT)
        let mut pt_cursor = POINT::default();
        unsafe {
            if GetCursorPos(&mut pt_cursor).is_ok() {
                let _ = ScreenToClient(hwnd_tab, &mut pt_cursor);
            }
        }

        for i in 0..tab_count {
            let mut item_rc = RECT::default();
            unsafe {
                let _ = SendMessageW(
                    hwnd_tab,
                    crate::tab_control::TCM_GETITEMRECT,
                    WPARAM(i as usize),
                    LPARAM(&mut item_rc as *mut _ as isize),
                );
            }

            let selected = selected_idx == i;
            let hot = pt_cursor.x >= item_rc.left
                && pt_cursor.x < item_rc.right
                && pt_cursor.y >= item_rc.top
                && pt_cursor.y < item_rc.bottom;

            let mut state = 0u32;
            if selected {
                state |= CDIS_SELECTED.0;
            }
            if hot {
                state |= CDIS_HOT.0;
            }

            let nmcd = NMCUSTOMDRAW {
                hdr: NMHDR {
                    hwndFrom: hwnd_tab,
                    idFrom: OFFICETAB_CONTROL_ID as usize,
                    code: NM_CUSTOMDRAW,
                },
                dwDrawStage: CDDS_ITEMPREPAINT,
                hdc: target_dc,
                rc: item_rc,
                dwItemSpec: i as usize,
                uItemState: NMCUSTOMDRAW_DRAW_STATE_FLAGS(state),
                lItemlParam: LPARAM(0),
            };
            let _ = self.processar_custom_draw(hwnd_parent, &nmcd);
        }

        // Transfere o quadro completo para a tela de uma só vez e libera recursos GDI
        if let (Some(mem_dc), Some(mem_bmp), Some(old_bmp)) = (mem_dc_opt, mem_bmp_opt, old_bmp_opt)
        {
            unsafe {
                let _ = BitBlt(hdc, 0, 0, largura, altura, mem_dc, 0, 0, SRCCOPY);
                if let Some(old_font) = old_font_opt {
                    let _ = SelectObject(mem_dc, old_font);
                }
                let _ = SelectObject(mem_dc, old_bmp);
                let _ = DeleteObject(mem_bmp);
                let _ = DeleteDC(mem_dc);
            }
        }
    }

    /// Processa requisições de Tooltip para abas exibindo o caminho completo do arquivo.
    fn processar_tooltip_notify(&self, hwnd: HWND, lparam: LPARAM) -> Option<LRESULT> {
        let estado = self.estados.get(&(hwnd.0 as isize))?;
        let tab = estado.tab_control.as_ref()?;

        let mut pt = POINT::default();
        unsafe {
            if GetCursorPos(&mut pt).is_ok() {
                let _ = ScreenToClient(tab.hwnd, &mut pt);
            }
        }

        #[repr(C)]
        #[allow(non_snake_case, clippy::upper_case_acronyms)]
        struct NMTTDISPINFOW {
            hdr: NMHDR,
            lpszText: *mut u16,
            szText: [u16; 80],
            hinst: windows::Win32::Foundation::HINSTANCE,
            uFlags: u32,
            lParam: LPARAM,
        }

        if let Some(idx) = tab.hit_test(pt.x, pt.y) {
            let total_docs = estado.doc_hwnds.len();
            if idx >= 0 && (idx as usize) < total_docs {
                // Se o cursor estiver sobre o botão '×', exibe apenas a palavra "Fechar"
                let mut rc_tab = RECT::default();
                let mut rc_bar = RECT::default();
                unsafe {
                    let _ = SendMessageW(
                        tab.hwnd,
                        crate::tab_control::TCM_GETITEMRECT,
                        WPARAM(idx as usize),
                        LPARAM(&mut rc_tab as *mut _ as isize),
                    );
                    let _ = GetClientRect(tab.hwnd, &mut rc_bar);
                }
                let dpi_scale =
                    |px: i32| -> i32 { crate::tab_control::calcular_altura_por_dpi(tab.hwnd, px) };
                let app_tipo = obter_tipo_app(&extrair_classe_janela(hwnd));
                let margin_v = dpi_scale(2).max(2);
                let margin_h = dpi_scale(2).max(1);
                let pill_top = rc_bar.top + margin_v;
                let pill_bottom = (rc_bar.bottom - margin_v).max(pill_top + 12);
                let close_size = dpi_scale(16);
                let close_margin = dpi_scale(6)
                    + if app_tipo == TipoAppOffice::PowerPoint {
                        dpi_scale(4)
                    } else {
                        0
                    };
                let close_x = (rc_tab.right - margin_h) - close_size - close_margin;
                let close_y = pill_top + (pill_bottom - pill_top - close_size) / 2;
                let hover_margin = dpi_scale(4);
                let sobre_fechar = self.config.theme.show_close_button
                    && pt.x >= close_x - hover_margin
                    && pt.x <= close_x + close_size + hover_margin
                    && pt.y >= close_y - hover_margin
                    && pt.y <= close_y + close_size + hover_margin;

                let lang = self.config.general.language.as_str();
                let tooltip_text = if sobre_fechar {
                    match lang {
                        "en" => "Close".to_string(),
                        "es" => "Cerrar".to_string(),
                        _ => "Fechar".to_string(),
                    }
                } else {
                    let titulo = if (idx as usize) < estado.titulos_cache.len() {
                        &estado.titulos_cache[idx as usize]
                    } else {
                        match lang {
                            "en" => "Document",
                            "es" => "Documento",
                            _ => "Documento",
                        }
                    };
                    if let Some(caminho) = crate::utils::localizar_caminho_documento(titulo) {
                        format!("{}\n{}", titulo, caminho.display())
                    } else {
                        let ativo_lbl = match lang {
                            "en" => "[Active Document]",
                            "es" => "[Documento Activo]",
                            _ => "[Documento Ativo]",
                        };
                        format!("{}\n{}", titulo, ativo_lbl)
                    }
                };

                unsafe {
                    let p_disp = &mut *(lparam.0 as *mut NMTTDISPINFOW);
                    p_disp.szText.fill(0);
                    for (i, ch) in tooltip_text.encode_utf16().take(79).enumerate() {
                        p_disp.szText[i] = ch;
                    }
                    p_disp.lpszText = p_disp.szText.as_mut_ptr();
                }
                return Some(LRESULT(0));
            } else if (idx as usize) == total_docs {
                let novo_txt = match self.config.general.language.as_str() {
                    "en" => "New Document (Ctrl+O / Ctrl+T)",
                    "es" => "Nuevo Documento (Ctrl+O / Ctrl+T)",
                    _ => "Novo Documento (Ctrl+O / Ctrl+T)",
                };
                unsafe {
                    let p_disp = &mut *(lparam.0 as *mut NMTTDISPINFOW);
                    p_disp.szText.fill(0);
                    for (i, ch) in novo_txt.encode_utf16().take(79).enumerate() {
                        p_disp.szText[i] = ch;
                    }
                    p_disp.lpszText = p_disp.szText.as_mut_ptr();
                }
                return Some(LRESULT(0));
            }
        }
        None
    }

    fn tema_da_janela(&self, hwnd: HWND) -> crate::theme::Theme {
        let app_tipo = obter_tipo_app(&extrair_classe_janela(hwnd));
        let mut theme = self.config.theme.clone();

        // Só aplica a paleta pastel adaptativa por aplicativo se `adaptive_theme_by_app` estiver
        // habilitado OU se o usuário estiver usando o tema padrão "Light".
        // Se o usuário escolheu Dark, Dracula, Nord, Solarized, High Contrast, etc., respeita o tema!
        let usar_paleta_app =
            self.config.general.adaptive_theme_by_app || theme.name.eq_ignore_ascii_case("Light");

        if usar_paleta_app {
            theme.bar_background = 0x00F5F6F8;
            theme.inactive_tab_bg = 0x00CDD4DE;
            theme.inactive_tab_text = 0x001B1A19;
            theme.hover_tab_text = 0x0011100F;
            match app_tipo {
                TipoAppOffice::Word => {
                    theme.active_tab_bg = 0x00185ABD;
                    theme.active_tab_text = 0x00FFFFFF;
                    theme.hover_tab_bg = 0x00BCCFEF;
                    theme.tab_border = 0x008DA9D4;
                    theme.custom_accent_color = Some(0x00185ABD);
                }
                TipoAppOffice::Excel => {
                    theme.active_tab_bg = 0x00107C41;
                    theme.active_tab_text = 0x00FFFFFF;
                    theme.hover_tab_bg = 0x00BCE0C6;
                    theme.tab_border = 0x007BB888;
                    theme.custom_accent_color = Some(0x00107C41);
                }
                TipoAppOffice::PowerPoint => {
                    theme.active_tab_bg = 0x00C43E1C;
                    theme.active_tab_text = 0x00FFFFFF;
                    theme.hover_tab_bg = 0x00F2C2B5;
                    theme.tab_border = 0x00D89886;
                    theme.custom_accent_color = Some(0x00C43E1C);
                }
                TipoAppOffice::Access => {
                    theme.active_tab_bg = 0x00A4373A;
                    theme.active_tab_text = 0x00FFFFFF;
                    theme.hover_tab_bg = 0x00E8BEC0;
                    theme.tab_border = 0x00C98E91;
                    theme.custom_accent_color = Some(0x00A4373A);
                }
                TipoAppOffice::Project => {
                    theme.active_tab_bg = 0x0031752F;
                    theme.active_tab_text = 0x00FFFFFF;
                    theme.hover_tab_bg = 0x00C2DEC0;
                    theme.tab_border = 0x008BB889;
                    theme.custom_accent_color = Some(0x0031752F);
                }
                TipoAppOffice::Visio => {
                    theme.active_tab_bg = 0x003955A3;
                    theme.active_tab_text = 0x00FFFFFF;
                    theme.hover_tab_bg = 0x00C0CCE8;
                    theme.tab_border = 0x008E9FD1;
                    theme.custom_accent_color = Some(0x003955A3);
                }
                TipoAppOffice::Publisher => {
                    theme.active_tab_bg = 0x00008272;
                    theme.active_tab_text = 0x00FFFFFF;
                    theme.hover_tab_bg = 0x00B4DFDA;
                    theme.tab_border = 0x0078BEB6;
                    theme.custom_accent_color = Some(0x00008272);
                }
                TipoAppOffice::Desconhecido => {
                    theme.active_tab_bg = 0x00185ABD;
                    theme.active_tab_text = 0x00FFFFFF;
                    theme.hover_tab_bg = 0x00BCCFEF;
                    theme.tab_border = 0x008DA9D4;
                    theme.custom_accent_color = Some(0x00185ABD);
                }
            }
        }

        theme
    }

    fn aplicar_cor_abas_personalizada(&mut self, cor_base: u32) {
        fn canal(cor: u32, shift: u32) -> u8 {
            ((cor >> shift) & 0xFF) as u8
        }
        fn rgb(r: u8, g: u8, b: u8) -> u32 {
            ((r as u32) << 16) | ((g as u32) << 8) | (b as u32)
        }
        fn clarear(cor: u32, valor: u8) -> u32 {
            let r = canal(cor, 16).saturating_add(valor);
            let g = canal(cor, 8).saturating_add(valor);
            let b = canal(cor, 0).saturating_add(valor);
            rgb(r, g, b)
        }
        fn escurecer(cor: u32, valor: u8) -> u32 {
            let r = canal(cor, 16).saturating_sub(valor);
            let g = canal(cor, 8).saturating_sub(valor);
            let b = canal(cor, 0).saturating_sub(valor);
            rgb(r, g, b)
        }

        self.config.general.adaptive_theme_by_app = false;
        self.config.theme.name = "Custom Color".to_string();
        self.config.theme.active_tab_bg = escurecer(cor_base, 35);
        self.config.theme.inactive_tab_bg = clarear(cor_base, 38);
        self.config.theme.hover_tab_bg = cor_base;
        self.config.theme.bar_background = clarear(cor_base, 65);
        self.config.theme.tab_border = escurecer(cor_base, 15);
        self.config.theme.active_tab_text = 0x00FFFFFF;
        self.config.theme.inactive_tab_text = 0x00FFFFFF;
        self.config.theme.hover_tab_text = 0x00FFFFFF;
        self.config.theme.custom_accent_color = Some(escurecer(cor_base, 35));

        if let Err(error) = crate::persistence::save_effective_config(&self.config) {
            log_debug(&format!(
                "Falha ao salvar cor personalizada das abas: {:?}",
                error
            ));
        }

        for estado in self.estados.values() {
            if let Some(ref tab) = estado.tab_control {
                tab.repaint();
            }
        }
    }

    /// Retorna o HWND do TabControl associado à janela do Office, se existir.
    fn obter_tab_hwnd(&self, hwnd: HWND) -> Option<HWND> {
        self.estados
            .get(&(hwnd.0 as isize))
            .and_then(|e| e.tab_control.as_ref().map(|t| t.hwnd))
    }

    /// Retorna todos os HWNDs de TabControl ativos para pintura imediata fora do lock.
    fn listar_tabs_hwnds(&self) -> Vec<HWND> {
        self.estados
            .values()
            .filter_map(|e| e.tab_control.as_ref().map(|t| t.hwnd))
            .collect()
    }
}

/// Ações Win32 deferidas de destruição para execução FORA de `GLOBAL_TAB_MANAGER`.
struct DestroyActions {
    tab_to_destroy: Option<TabControl>,
    prox_to_show: Option<HWND>,
    rest_to_reload: Vec<HWND>,
}

impl TabManager {
    /// Remove o estado interno da janela destruída SEM executar chamadas Win32 síncronas
    /// de janelamento (`DestroyWindow`, `ShowWindow`, `SetForegroundWindow`) sob o lock global.
    /// Retorna `None` se o HWND já foi removido (evita duplicidade entre `WM_DESTROY` e `WM_NCDESTROY`).
    fn preparar_destroy(&mut self, hwnd: HWND) -> Option<DestroyActions> {
        let estado = self.estados.remove(&(hwnd.0 as isize))?;
        self.tab_colors.remove(&(hwnd.0 as isize));
        self.ordem_global.retain(|&h| h != hwnd);

        // Se todas as janelas restantes estiverem ocultas (Modo Janela Única), seleciona a próxima
        let alguma_visivel = self.estados.keys().any(|&raw| unsafe {
            let h = HWND(raw as *mut _);
            IsWindow(h).as_bool() && IsWindowVisible(h).as_bool()
        });
        let prox_to_show = if !alguma_visivel {
            self.ordem_global
                .iter()
                .copied()
                .find(|&h| {
                    self.estados.contains_key(&(h.0 as isize)) && unsafe { IsWindow(h).as_bool() }
                })
                .or_else(|| {
                    self.estados
                        .keys()
                        .copied()
                        .map(|raw| HWND(raw as *mut _))
                        .find(|&h| unsafe { IsWindow(h).as_bool() })
                })
        } else {
            None
        };

        let rest_to_reload: Vec<HWND> = self
            .estados
            .keys()
            .copied()
            .map(|raw| HWND(raw as *mut _))
            .collect();

        log_debug(&format!(
            "processar_destroy: HWND 0x{:X} removido do gerenciamento",
            hwnd.0 as usize
        ));

        Some(DestroyActions {
            tab_to_destroy: estado.tab_control,
            prox_to_show,
            rest_to_reload,
        })
    }
}

fn executar_destroy_actions_fora_lock(hwnd: HWND, actions: DestroyActions) {
    unsafe {
        let _ = KillTimer(hwnd, OFFICETAB_TIMER_ID);
    }
    if let Some(mut tab) = actions.tab_to_destroy {
        tab.destroy();
    }
    if let Some(h_prox) = actions.prox_to_show {
        unsafe {
            if IsWindow(h_prox).as_bool() {
                let _ = ShowWindow(h_prox, SW_SHOW);
                let _ = BringWindowToTop(h_prox);
                let _ = SetForegroundWindow(h_prox);
            }
        }
    }
    for h_rest in actions.rest_to_reload {
        unsafe {
            let _ = PostMessageW(h_rest, WM_OFFICETAB_RECARREGAR, WPARAM(0), LPARAM(0));
        }
    }
}

impl TabManager {
    /// Trata a destruição de uma janela no Modo de Janela Única.
    pub fn processar_destroy(&mut self, hwnd: HWND) {
        if let Some(actions) = self.preparar_destroy(hwnd) {
            executar_destroy_actions_fora_lock(hwnd, actions);
        } else {
            unsafe {
                let _ = KillTimer(hwnd, OFFICETAB_TIMER_ID);
            }
        }
    }

    /// Limpa todos os hooks e referências ativas.
    pub fn cleanup(&mut self) {
        for (&raw_hwnd, estado) in self.estados.iter_mut() {
            let hwnd = HWND(raw_hwnd as *mut _);
            unsafe {
                let _ = KillTimer(hwnd, OFFICETAB_TIMER_ID);
            }
            if let Some(ref mut tab) = estado.tab_control {
                tab.destroy();
            }
        }
        self.estados.clear();
        self.subclass_manager.unsubclass_all();
    }

    /// Retorna true se o HWND já está sendo monitorado.
    pub fn esta_monitorado(&self, hwnd: HWND) -> bool {
        self.estados.contains_key(&(hwnd.0 as isize))
    }

    /// Verifica se o ponto `(x, y)` (em coordenadas de cliente do TabControl) está sobre o
    /// botão de fechar ('×') de uma aba válida. Retorna `None` quando `show_close_button` está desativado.
    pub fn hit_test_botao_fechar(
        &self,
        hwnd_tab: HWND,
        x: i32,
        y: i32,
    ) -> Option<(HWND, HWND, i32)> {
        if !self.config.theme.show_close_button {
            return None;
        }
        for estado in self.estados.values() {
            if let Some(ref tab) = estado.tab_control
                && tab.hwnd == hwnd_tab
            {
                let total_docs = estado.doc_hwnds.len();
                if let Some(tab_idx) = tab.hit_test(x, y)
                    && tab_idx >= 0
                    && (tab_idx as usize) < total_docs
                {
                    let mut rc_tab = RECT::default();
                    unsafe {
                        let _ = windows::Win32::UI::WindowsAndMessaging::SendMessageW(
                            hwnd_tab,
                            crate::tab_control::TCM_GETITEMRECT,
                            WPARAM(tab_idx as usize),
                            LPARAM(&mut rc_tab as *mut _ as isize),
                        );
                    }

                    let dpi_scale = |px: i32| -> i32 {
                        crate::tab_control::calcular_altura_por_dpi(hwnd_tab, px)
                    };
                    let app_tipo = obter_tipo_app(&extrair_classe_janela(estado.hwnd));
                    let mut rc_bar = RECT::default();
                    let _ = unsafe { GetClientRect(hwnd_tab, &mut rc_bar) };
                    let margin_v = dpi_scale(2).max(2);
                    let margin_h = dpi_scale(2).max(1);
                    let pill_top = rc_bar.top + margin_v;
                    let pill_bottom = (rc_bar.bottom - margin_v).max(pill_top + 12);
                    let close_size = dpi_scale(16);
                    let close_margin = dpi_scale(6)
                        + if app_tipo == TipoAppOffice::PowerPoint {
                            dpi_scale(4)
                        } else {
                            0
                        };
                    let close_x = (rc_tab.right - margin_h) - close_size - close_margin;
                    let close_y = pill_top + (pill_bottom - pill_top - close_size) / 2;
                    let hover_margin = dpi_scale(4);

                    if x >= close_x - hover_margin
                        && x <= close_x + close_size + hover_margin
                        && y >= close_y - hover_margin
                        && y <= close_y + close_size + hover_margin
                    {
                        return Some((estado.hwnd, estado.doc_hwnds[tab_idx as usize], tab_idx));
                    }
                }
                break;
            }
        }
        None
    }

    /// Trata o clique do botão esquerdo do mouse sobre o controle de abas.
    /// Retorna true se o clique ocorreu sobre o botão de fechar ('×') de uma aba,
    /// interceptando a mensagem e fechando o documento diretamente.
    pub fn tratar_lbutton_up(&mut self, hwnd_tab: HWND, x: i32, y: i32) -> bool {
        if let Some((hwnd_pai, doc_fechar, tab_idx)) = self.hit_test_botao_fechar(hwnd_tab, x, y) {
            log_debug(&format!(
                "tratar_lbutton_up: agendando fechamento da aba {} HWND=0x{:X}",
                tab_idx, doc_fechar.0 as usize
            ));
            unsafe {
                let _ = PostMessageW(
                    hwnd_pai,
                    WM_OFFICETAB_FECHAR_DOC,
                    WPARAM(doc_fechar.0 as usize),
                    LPARAM(0),
                );
            }
            return true;
        }
        false
    }

    /// Trata o clique com o botão do meio (mouse middle click) em uma aba para fechá-la.
    pub fn tratar_mbutton_up(&mut self, hwnd_tab: HWND, x: i32, y: i32) {
        for estado in self.estados.values_mut() {
            if let Some(ref tab) = estado.tab_control
                && tab.hwnd == hwnd_tab
            {
                if let Some(tab_idx) = tab.hit_test(x, y) {
                    let total_docs = estado.doc_hwnds.len();
                    if tab_idx >= 0 && (tab_idx as usize) < total_docs {
                        let doc_fechar = estado.doc_hwnds[tab_idx as usize];
                        let hwnd_pai = estado.hwnd;
                        log_debug(&format!(
                            "tratar_mbutton_up: agendando fechamento da aba {} HWND=0x{:X}",
                            tab_idx, doc_fechar.0 as usize
                        ));
                        unsafe {
                            let _ = PostMessageW(
                                hwnd_pai,
                                WM_OFFICETAB_FECHAR_DOC,
                                WPARAM(doc_fechar.0 as usize),
                                LPARAM(0),
                            );
                        }
                    }
                }
                break;
            }
        }
    }

    /// Trata o clique duplo do mouse (Double Click) sobre o controle de abas.
    /// Clique duplo na aba remove a aba da barra (instância independente).
    /// Clique duplo na barra vazia ou no botão '+' cria novo documento.
    pub fn tratar_lbutton_dblclk(&mut self, hwnd_tab: HWND, x: i32, y: i32) {
        for estado in self.estados.values_mut() {
            if let Some(ref tab) = estado.tab_control
                && tab.hwnd == hwnd_tab
            {
                let total_docs = estado.doc_hwnds.len();
                if let Some(tab_idx) = tab.hit_test(x, y) {
                    if tab_idx >= 0 && (tab_idx as usize) < total_docs {
                        let doc_fechar = estado.doc_hwnds[tab_idx as usize];
                        let hwnd_pai = estado.hwnd;
                        log_debug(&format!(
                            "tratar_lbutton_dblclk: agendando fechamento da aba {} HWND=0x{:X}",
                            tab_idx, doc_fechar.0 as usize
                        ));
                        unsafe {
                            let _ = PostMessageW(
                                hwnd_pai,
                                WM_OFFICETAB_FECHAR_DOC,
                                WPARAM(doc_fechar.0 as usize),
                                LPARAM(0),
                            );
                        }
                    } else if (tab_idx as usize) == total_docs {
                        log_debug("tratar_lbutton_dblclk: novo doc via clique duplo no '+'");
                        unsafe {
                            let _ = PostMessageW(
                                estado.hwnd,
                                WM_OFFICETAB_NOVO_DOC,
                                WPARAM(0),
                                LPARAM(0),
                            );
                        }
                    }
                } else {
                    log_debug("tratar_lbutton_dblclk: novo doc via clique duplo na barra vazia");
                    unsafe {
                        let _ =
                            PostMessageW(estado.hwnd, WM_OFFICETAB_NOVO_DOC, WPARAM(0), LPARAM(0));
                    }
                }
                break;
            }
        }
    }

    /// Trata a rolagem da roda do mouse (Mouse Wheel) sobre a barra de abas, alternando para aba anterior ou seguinte.
    pub fn tratar_mousewheel(&mut self, hwnd_tab: HWND, delta: i16) {
        if !self.config.general.mouse_wheel_scroll {
            return;
        }
        let mut transicao: Option<(HWND, HWND)> = None;
        for estado in self.estados.values() {
            if let Some(ref tab) = estado.tab_control
                && tab.hwnd == hwnd_tab
            {
                let total = estado.doc_hwnds.len();
                if total > 1 {
                    let cur = tab.get_selected_tab();
                    let proximo = if delta > 0 {
                        // Scroll para cima/frente: aba anterior
                        if cur <= 0 {
                            (total - 1) as i32
                        } else {
                            cur - 1
                        }
                    } else {
                        // Scroll para baixo/trás: próxima aba
                        if cur >= (total - 1) as i32 {
                            0
                        } else {
                            cur + 1
                        }
                    };
                    if (proximo as usize) < total {
                        let alvo = estado.doc_hwnds[proximo as usize];
                        if alvo != estado.hwnd {
                            transicao = Some((estado.hwnd, alvo));
                        }
                    }
                }
                break;
            }
        }

        if let Some((origem, alvo)) = transicao {
            // Alternância DIFERIDA via mensagem postada (mesma proteção do clique em aba)
            unsafe {
                let _ = PostMessageW(
                    alvo,
                    WM_OFFICETAB_ALTERNAR,
                    WPARAM(origem.0 as usize),
                    LPARAM(0),
                );
            }
        }
    }

    /// Trata atalhos de teclado do OfficeTab:
    /// - Ctrl+Tab: Próxima aba
    /// - Ctrl+Shift+Tab: Aba anterior
    /// - Ctrl+W / Ctrl+F4: Fechar documento atual
    /// - Ctrl+T: Nova aba / documento
    pub fn tratar_keydown(&mut self, hwnd: HWND, vk: usize) -> bool {
        let ctrl_pressionado = unsafe {
            (windows::Win32::UI::Input::KeyboardAndMouse::GetKeyState(VK_CONTROL.0 as i32) as u16
                & 0x8000)
                != 0
        };
        if !ctrl_pressionado {
            return false;
        }
        let shift_pressionado = unsafe {
            (windows::Win32::UI::Input::KeyboardAndMouse::GetKeyState(
                windows::Win32::UI::Input::KeyboardAndMouse::VK_SHIFT.0 as i32,
            ) as u16
                & 0x8000)
                != 0
        };

        let (total, cur, doc_hwnds) = match self.estados.get(&(hwnd.0 as isize)) {
            Some(e) => (
                e.doc_hwnds.len(),
                e.tab_control
                    .as_ref()
                    .map(|t| t.get_selected_tab())
                    .unwrap_or(0),
                e.doc_hwnds.clone(),
            ),
            None => return false,
        };

        if total == 0 {
            return false;
        }

        // VK_TAB = 0x09
        if vk == 0x09 {
            let proximo = if shift_pressionado {
                if cur <= 0 {
                    (total - 1) as i32
                } else {
                    cur - 1
                }
            } else {
                if cur >= (total - 1) as i32 {
                    0
                } else {
                    cur + 1
                }
            };
            if (proximo as usize) < total {
                let alvo = doc_hwnds[proximo as usize];
                if alvo != hwnd {
                    // Alternância DIFERIDA via mensagem postada (mesma proteção do clique)
                    unsafe {
                        let _ = PostMessageW(
                            alvo,
                            WM_OFFICETAB_ALTERNAR,
                            WPARAM(hwnd.0 as usize),
                            LPARAM(0),
                        );
                    }
                }
                return true;
            }
        } else if vk == b'W' as usize || vk == 0x73
        /* VK_F4 */
        {
            // Ctrl+W ou Ctrl+F4: fechar documento da aba atualmente selecionada.
            // Se a seleção estiver inconsistente, cai no HWND ativo como fallback.
            let alvo_fechamento = if cur >= 0 && (cur as usize) < total {
                doc_hwnds[cur as usize]
            } else {
                hwnd
            };
            unsafe {
                let _ = PostMessageW(
                    hwnd,
                    WM_OFFICETAB_FECHAR_DOC,
                    WPARAM(alvo_fechamento.0 as usize),
                    LPARAM(0),
                );
            }
            return true;
        } else if vk == b'T' as usize {
            // No Excel, Ctrl+T é o atalho nativo universal para "Criar Tabela" (Create Table).
            // Para não quebrar o fluxo de trabalho do usuário no Excel, não interceptamos Ctrl+T no Excel,
            // permitindo que o usuário use o botão '+' da barra ou Ctrl+O/Ctrl+N nativos.
            let classe = extrair_classe_janela(hwnd);
            if obter_tipo_app(&classe) != TipoAppOffice::Excel {
                // Ctrl+T: nova aba / novo documento nos demais aplicativos Office
                unsafe {
                    let _ = PostMessageW(hwnd, WM_OFFICETAB_NOVO_DOC, WPARAM(0), LPARAM(0));
                }
                return true;
            }
        }

        false
    }

    /// Extrai uma cópia rápida dos metadados da aba para abrir o menu de contexto FORA do lock global.
    fn obter_info_menu_contexto(
        &self,
        hwnd_tab: HWND,
        pt_client: Option<POINT>,
    ) -> Option<ContextMenuInfo> {
        for estado in self.estados.values() {
            if let Some(ref tab) = estado.tab_control
                && tab.hwnd == hwnd_tab
            {
                let tab_idx = match pt_client {
                    Some(pt) => tab.hit_test(pt.x, pt.y),
                    None => {
                        let sel = tab.get_selected_tab();
                        if sel >= 0 { Some(sel) } else { None }
                    }
                };
                return Some(ContextMenuInfo {
                    hwnd_parent: estado.hwnd,
                    tab_idx,
                    doc_hwnds: estado.doc_hwnds.clone(),
                    titulos_cache: estado.titulos_cache.clone(),
                    language: self.config.general.language.clone(),
                });
            }
        }
        None
    }

    /// Prepara os dados do menu de contexto para clique com o botão direito do mouse.
    pub(crate) fn preparar_rbutton_up(
        &self,
        hwnd_tab: HWND,
        x: i32,
        y: i32,
    ) -> Option<(POINT, ContextMenuInfo)> {
        let mut pt_screen = POINT { x, y };
        unsafe {
            let _ = ClientToScreen(hwnd_tab, &mut pt_screen);
        }
        self.obter_info_menu_contexto(hwnd_tab, Some(POINT { x, y }))
            .map(|info| (pt_screen, info))
    }

    /// Prepara os dados do menu de contexto para WM_CONTEXTMENU via coordenadas de tela.
    pub(crate) fn preparar_context_menu(
        &self,
        hwnd_tab: HWND,
        screen_x: i32,
        screen_y: i32,
    ) -> Option<(POINT, ContextMenuInfo)> {
        let pt_screen = POINT {
            x: screen_x,
            y: screen_y,
        };
        let mut pt_client = pt_screen;
        unsafe {
            let _ = ScreenToClient(hwnd_tab, &mut pt_client);
        }
        self.obter_info_menu_contexto(hwnd_tab, Some(pt_client))
            .map(|info| (pt_screen, info))
    }

    /// Prepara os dados do menu de contexto acionado via teclado (tecla Menu ou Shift+F10).
    pub(crate) fn preparar_context_menu_teclado(
        &self,
        hwnd_tab: HWND,
    ) -> Option<(POINT, ContextMenuInfo)> {
        let mut pt_screen = POINT::default();
        unsafe {
            let _ = GetCursorPos(&mut pt_screen);
        }
        self.obter_info_menu_contexto(hwnd_tab, None)
            .map(|info| (pt_screen, info))
    }

    /// Reordena uma aba em `ordem_global` via arrastar e largar e sincroniza todas as janelas.
    pub fn reordenar_aba(&mut self, de_idx: i32, para_idx: i32) -> bool {
        if !self.config.general.drag_drop_reorder {
            return false;
        }
        if de_idx < 0 || para_idx < 0 || de_idx == para_idx {
            return false;
        }
        let de = de_idx as usize;
        let para = para_idx as usize;
        if de >= self.ordem_global.len() || para >= self.ordem_global.len() {
            return false;
        }
        let item = self.ordem_global.remove(de);
        self.ordem_global.insert(para, item);

        let hwnds: Vec<HWND> = self.estados.keys().map(|&r| HWND(r as *mut _)).collect();
        for h in hwnds {
            let _ = self.sincronizar_janela(h);
        }
        true
    }

    /// Define ou limpa a etiqueta colorida individual de uma aba de documento.
    pub fn definir_etiqueta_cor_aba(&mut self, doc_hwnd: HWND, cor: Option<u32>) {
        match cor {
            Some(c) => {
                self.tab_colors.insert(doc_hwnd.0 as isize, c);
            }
            None => {
                self.tab_colors.remove(&(doc_hwnd.0 as isize));
            }
        }
        for estado in self.estados.values() {
            if let Some(ref tab) = estado.tab_control {
                tab.repaint();
            }
        }
    }
}

impl Drop for TabManager {
    fn drop(&mut self) {
        // NÃO chama cleanup() aqui!
        // A destruição de abas e remoção de hooks só deve ocorrer quando desativar_gerenciador_global() for explicitamente invocado.
    }
}

impl Default for TabManager {
    fn default() -> Self {
        Self::new()
    }
}

/// Constrói e exibe o menu de contexto FORA do lock global (`GLOBAL_TAB_MANAGER`).
/// Recebe uma cópia dos metadados capturados e executa todas as ações via PostMessage,
/// garantindo que nenhuma mensagem de janela precise do lock enquanto o menu modal está aberto.
fn exibir_menu_contexto_sem_lock(hwnd_tab: HWND, pt_screen: POINT, info: ContextMenuInfo) {
    let total_docs = info.doc_hwnds.len();
    let tab_idx = info.tab_idx;

    let (
        lbl_fechar,
        lbl_fechar_outras,
        lbl_fechar_direita,
        lbl_copiar_caminho,
        lbl_abrir_pasta,
        lbl_renomear,
        lbl_nova_aba,
        lbl_fechar_todas,
        lbl_cor_verde,
        lbl_cor_azul,
        lbl_cor_roxa,
        lbl_cor_vermelha,
        lbl_limpar_cor,
    ) = match info.language.as_str() {
        "en" => (
            w!("&Close Tab\tCtrl+W"),
            w!("Close &Other Tabs"),
            w!("Close Tabs to the &Right"),
            w!("&Copy File Path"),
            w!("&Open Containing Folder"),
            w!("&Rename and Save..."),
            w!("&New Tab\tCtrl+N"),
            w!("Close &All Tabs"),
            w!("Tab Color: &Green (white text)"),
            w!("Tab Color: &Blue (white text)"),
            w!("Tab Color: &Purple (white text)"),
            w!("Tab Color: &Red (white text)"),
            w!("C&lear Tab Color"),
        ),
        "es" => (
            w!("&Cerrar Pestaña\tCtrl+W"),
            w!("Cerrar &Otras Pestañas"),
            w!("Cerrar Pestañas a la &Derecha"),
            w!("&Copiar Ruta del Archivo"),
            w!("&Abrir Carpeta del Archivo"),
            w!("&Renombrar y Guardar..."),
            w!("&Nueva Pestaña\tCtrl+N"),
            w!("Cerrar &Todas las Pestañas"),
            w!("Color de Pestaña: &Verde (texto blanco)"),
            w!("Color de Pestaña: &Azul (texto blanco)"),
            w!("Color de Pestaña: &Morado (texto blanco)"),
            w!("Color de Pestaña: &Rojo (texto blanco)"),
            w!("&Quitar Etiqueta de Color"),
        ),
        _ => (
            w!("&Fechar Aba\tCtrl+W"),
            w!("Fechar &Outras Abas"),
            w!("Fechar Abas à &Direita"),
            w!("&Copiar Caminho do Arquivo"),
            w!("&Abrir Pasta do Arquivo"),
            w!("&Renomear e Salvar..."),
            w!("&Nova Aba\tCtrl+N"),
            w!("Fechar &Todas as Abas"),
            w!("Cor da Aba: &Verde (fonte branca)"),
            w!("Cor da Aba: A&zul (fonte branca)"),
            w!("Cor da Aba: &Roxa (fonte branca)"),
            w!("Cor da Aba: &Vermelha (fonte branca)"),
            w!("&Limpar Etiqueta Colorida"),
        ),
    };

    let cmd_val = unsafe {
        let hmenu = match CreatePopupMenu() {
            Ok(m) => m,
            Err(_) => return,
        };

        if let Some(idx) = tab_idx
            && (idx as usize) < total_docs
        {
            // Clicou sobre uma aba de documento válida
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_FECHAR, lbl_fechar);
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_FECHAR_OUTRAS, lbl_fechar_outras);
            if (idx as usize) + 1 < total_docs {
                let _ = AppendMenuW(hmenu, MF_STRING, IDM_FECHAR_DIREITA, lbl_fechar_direita);
            }
            let _ = AppendMenuW(hmenu, MF_SEPARATOR, 0, PCWSTR::null());
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_COPIAR_CAMINHO, lbl_copiar_caminho);
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_ABRIR_PASTA, lbl_abrir_pasta);
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_RENOMEAR_ABA, lbl_renomear);
            let _ = AppendMenuW(hmenu, MF_SEPARATOR, 0, PCWSTR::null());
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_NOVA_ABA, lbl_nova_aba);
            let _ = AppendMenuW(hmenu, MF_SEPARATOR, 0, PCWSTR::null());
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_COR_VERDE, lbl_cor_verde);
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_COR_AZUL, lbl_cor_azul);
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_COR_ROXA, lbl_cor_roxa);
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_COR_VERMELHA, lbl_cor_vermelha);
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_LIMPAR_COR_ABA, lbl_limpar_cor);
        } else {
            // Clicou na área vazia da barra ou na aba "+"
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_NOVA_ABA, lbl_nova_aba);
            if total_docs > 0 {
                let _ = AppendMenuW(hmenu, MF_SEPARATOR, 0, PCWSTR::null());
                let _ = AppendMenuW(hmenu, MF_STRING, IDM_FECHAR_TODAS, lbl_fechar_todas);
            }
            let _ = AppendMenuW(hmenu, MF_SEPARATOR, 0, PCWSTR::null());
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_COR_VERDE, lbl_cor_verde);
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_COR_AZUL, lbl_cor_azul);
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_COR_ROXA, lbl_cor_roxa);
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_COR_VERMELHA, lbl_cor_vermelha);
            let _ = AppendMenuW(hmenu, MF_STRING, IDM_LIMPAR_COR_ABA, lbl_limpar_cor);
        }

        let cmd = TrackPopupMenu(
            hmenu,
            TPM_RETURNCMD | TPM_RIGHTBUTTON,
            pt_screen.x,
            pt_screen.y,
            0,
            hwnd_tab,
            None,
        );
        let _ = DestroyMenu(hmenu);
        cmd.0 as usize
    };

    // Trata o comando escolhido usando apenas PostMessage (sem lock global)
    match cmd_val {
        IDM_FECHAR => {
            if let Some(idx) = tab_idx
                && (idx as usize) < total_docs
            {
                let doc = info.doc_hwnds[idx as usize];
                unsafe {
                    let _ = PostMessageW(
                        info.hwnd_parent,
                        WM_OFFICETAB_FECHAR_DOC,
                        WPARAM(doc.0 as usize),
                        LPARAM(0),
                    );
                }
            }
        }
        IDM_FECHAR_OUTRAS => {
            if let Some(idx) = tab_idx
                && (idx as usize) < total_docs
            {
                let manter = info.doc_hwnds[idx as usize];
                for &doc in &info.doc_hwnds {
                    if doc != manter {
                        unsafe {
                            let _ = PostMessageW(
                                info.hwnd_parent,
                                WM_OFFICETAB_FECHAR_DOC,
                                WPARAM(doc.0 as usize),
                                LPARAM(0),
                            );
                        }
                    }
                }
            }
        }
        IDM_FECHAR_DIREITA => {
            if let Some(idx) = tab_idx
                && (idx as usize) < total_docs
            {
                for &doc in info.doc_hwnds.iter().skip((idx as usize) + 1) {
                    unsafe {
                        let _ = PostMessageW(
                            info.hwnd_parent,
                            WM_OFFICETAB_FECHAR_DOC,
                            WPARAM(doc.0 as usize),
                            LPARAM(0),
                        );
                    }
                }
            }
        }
        IDM_COPIAR_CAMINHO => {
            if let Some(idx) = tab_idx
                && (idx as usize) < info.titulos_cache.len()
            {
                let titulo = &info.titulos_cache[idx as usize];
                let texto_copiar =
                    if let Some(caminho) = crate::utils::localizar_caminho_documento(titulo) {
                        caminho.display().to_string()
                    } else {
                        titulo.clone()
                    };
                let _ = crate::utils::copiar_para_clipboard(&texto_copiar);
                log_debug(&format!(
                    "Caminho/título copiado para clipboard: {}",
                    texto_copiar
                ));
            }
        }
        IDM_ABRIR_PASTA => {
            if let Some(idx) = tab_idx
                && (idx as usize) < info.titulos_cache.len()
            {
                let titulo = &info.titulos_cache[idx as usize];
                if let Some(caminho) = crate::utils::localizar_caminho_documento(titulo) {
                    let _ = crate::utils::abrir_pasta_no_explorer(&caminho);
                } else {
                    let doc_dir = crate::utils::obter_pasta_documentos_usuario();
                    let _ = crate::utils::abrir_pasta_no_explorer(&doc_dir);
                }
            }
        }
        IDM_NOVA_ABA => unsafe {
            let _ = PostMessageW(
                info.hwnd_parent,
                WM_OFFICETAB_NOVO_DOC,
                WPARAM(0),
                LPARAM(0),
            );
        },
        IDM_FECHAR_TODAS => {
            for &doc in &info.doc_hwnds {
                unsafe {
                    let _ = PostMessageW(
                        info.hwnd_parent,
                        WM_OFFICETAB_FECHAR_DOC,
                        WPARAM(doc.0 as usize),
                        LPARAM(0),
                    );
                }
            }
        }
        IDM_RENOMEAR_ABA => {
            if let Some(idx) = tab_idx
                && (idx as usize) < total_docs
            {
                let doc = info.doc_hwnds[idx as usize];
                unsafe {
                    let _ = PostMessageW(
                        info.hwnd_parent,
                        WM_OFFICETAB_RENOMEAR_DOC,
                        WPARAM(doc.0 as usize),
                        LPARAM(0),
                    );
                }
            }
        }
        IDM_COR_VERDE | IDM_COR_AZUL | IDM_COR_ROXA | IDM_COR_VERMELHA => {
            let cor = match cmd_val {
                IDM_COR_VERDE => 0x00107C41,
                IDM_COR_AZUL => 0x002B579A,
                IDM_COR_ROXA => 0x007719AA,
                _ => 0x00A4373A,
            };
            if let Some(idx) = tab_idx
                && (idx as usize) < total_docs
            {
                definir_etiqueta_cor_aba_global(info.doc_hwnds[idx as usize], Some(cor));
            } else {
                aplicar_cor_abas_personalizada_global(cor);
            }
        }
        IDM_LIMPAR_COR_ABA => {
            if let Some(idx) = tab_idx
                && (idx as usize) < total_docs
            {
                definir_etiqueta_cor_aba_global(info.doc_hwnds[idx as usize], None);
            }
        }
        _ => {}
    }
}

/// Recorta a janela do TabControl com `SetWindowRgn` exatamente no formato das abas
/// e do botão '+', tornando todo o restante do fundo da barra 100% transparente.
fn aplicar_regiao_transparente_abas(
    hwnd_tab: HWND,
    _app_tipo: TipoAppOffice,
    style: crate::theme::TabStyle,
) {
    unsafe {
        if hwnd_tab.is_invalid() || !IsWindow(hwnd_tab).as_bool() {
            return;
        }
        let mut rc_bar = RECT::default();
        if GetClientRect(hwnd_tab, &mut rc_bar).is_err() || rc_bar.bottom <= rc_bar.top {
            return;
        }

        let count = SendMessageW(
            hwnd_tab,
            windows::Win32::UI::Controls::TCM_GETITEMCOUNT,
            WPARAM(0),
            LPARAM(0),
        )
        .0 as i32;

        if count <= 0 {
            let empty = CreateRectRgn(0, 0, 0, 0);
            if !empty.is_invalid() && SetWindowRgn(hwnd_tab, empty, false) == 0 {
                let _ = DeleteObject(empty);
            }
            return;
        }

        let dpi_scale =
            |px: i32| -> i32 { crate::tab_control::calcular_altura_por_dpi(hwnd_tab, px) };
        let margin_v = dpi_scale(2).max(2);
        let margin_h = dpi_scale(2).max(1);
        let pill_top = rc_bar.top + margin_v;
        let pill_bottom = (rc_bar.bottom - margin_v).max(pill_top + 12);

        let rgn_total = CreateRectRgn(0, 0, 0, 0);
        if rgn_total.is_invalid() {
            return;
        }

        for i in 0..count {
            let mut item_rc = RECT::default();
            let _ = SendMessageW(
                hwnd_tab,
                crate::tab_control::TCM_GETITEMRECT,
                WPARAM(i as usize),
                LPARAM(&mut item_rc as *mut _ as isize),
            );
            let left = item_rc.left + margin_h;
            let right = (item_rc.right - margin_h).max(left + 12);

            let rgn_item: HRGN = match style {
                crate::theme::TabStyle::LeftRounded | crate::theme::TabStyle::RightRounded => {
                    // Clássico (Retangular) e Minimalista: recorte retangular para não cortar cantos nem a linha inferior
                    CreateRectRgn(left, pill_top, right + 1, pill_bottom + 1)
                }
                crate::theme::TabStyle::Edge => {
                    let radius = dpi_scale(10).max(8);
                    CreateRoundRectRgn(left, pill_top, right + 1, pill_bottom + 1, radius, radius)
                }
                crate::theme::TabStyle::RightAngle => {
                    let radius = dpi_scale(7).max(5);
                    CreateRoundRectRgn(left, pill_top, right + 1, pill_bottom + 1, radius, radius)
                }
                crate::theme::TabStyle::Chrome => {
                    let radius = dpi_scale(8).max(6);
                    CreateRoundRectRgn(left, pill_top, right + 1, pill_bottom + 1, radius, radius)
                }
            };

            if !rgn_item.is_invalid() {
                let _ = CombineRgn(rgn_total, rgn_total, rgn_item, RGN_OR);
                let _ = DeleteObject(rgn_item);
            }
        }

        // Após SetWindowRgn com sucesso, o sistema operacional assume a posse de rgn_total.
        // Usamos bRedraw = false para não disparar WM_ERASEBKGND/WM_PAINT síncronos enquanto
        // GLOBAL_TAB_MANAGER ainda estiver travado; a invalidação assíncrona abaixo redesenha
        // o pai e a barra imediatamente após a liberação do lock.
        if SetWindowRgn(hwnd_tab, rgn_total, false) == 0 {
            let _ = DeleteObject(rgn_total);
        } else {
            let _ = InvalidateRect(hwnd_tab, None, false);
            if let Ok(hwnd_pai) = GetParent(hwnd_tab)
                && !hwnd_pai.is_invalid()
            {
                // Invalida a faixa atrás do TabControl no pai para limpar resíduos ao alternar abas
                let mut rc_win = RECT::default();
                if GetWindowRect(hwnd_tab, &mut rc_win).is_ok() {
                    let mut pt1 = POINT {
                        x: rc_win.left,
                        y: rc_win.top,
                    };
                    let mut pt2 = POINT {
                        x: rc_win.right,
                        y: rc_win.bottom,
                    };
                    if ScreenToClient(hwnd_pai, &mut pt1).as_bool()
                        && ScreenToClient(hwnd_pai, &mut pt2).as_bool()
                    {
                        let rc_pai = RECT {
                            left: pt1.x,
                            top: pt1.y,
                            right: pt2.x,
                            bottom: pt2.y,
                        };
                        let _ = InvalidateRect(hwnd_pai, Some(&rc_pai), true);
                    }
                }
            }
        }
    }
}

/// Força pintura síncrona imediata dos TabControls SEMPRE FORA do lock global,
/// garantindo que `WM_PAINT` adquira `GLOBAL_TAB_MANAGER` sem falha (zero barra branca).
fn forcar_pintura_abas_fora_lock(tabs: &[HWND]) {
    unsafe {
        for &tab_hwnd in tabs {
            if !tab_hwnd.is_invalid()
                && IsWindow(tab_hwnd).as_bool()
                && IsWindowVisible(tab_hwnd).as_bool()
            {
                if let Ok(pai) = GetParent(tab_hwnd)
                    && !pai.is_invalid()
                {
                    pintar_faixa_fundo_pai(pai, None);
                }
                let _ = InvalidateRect(tab_hwnd, None, false);
                let _ = UpdateWindow(tab_hwnd);
            }
        }
    }
}

fn aplicar_cor_abas_personalizada_global(cor_base: u32) {
    let tabs = {
        if let Ok(mut guard) = GLOBAL_TAB_MANAGER.lock()
            && let Some(ref mut manager) = *guard
        {
            manager.aplicar_cor_abas_personalizada(cor_base);
            manager.listar_tabs_hwnds()
        } else {
            Vec::new()
        }
    };
    forcar_pintura_abas_fora_lock(&tabs);
}

fn definir_etiqueta_cor_aba_global(doc_hwnd: HWND, cor: Option<u32>) {
    let tabs = {
        if let Ok(mut guard) = GLOBAL_TAB_MANAGER.lock()
            && let Some(ref mut manager) = *guard
        {
            manager.definir_etiqueta_cor_aba(doc_hwnd, cor);
            manager.listar_tabs_hwnds()
        } else {
            Vec::new()
        }
    };
    forcar_pintura_abas_fora_lock(&tabs);
}

/// Reordena abas via arrastar e largar (chamado pelo TabControl subclassificado).
pub fn despachar_tab_reordenar(_hwnd_tab: HWND, de_idx: i32, para_idx: i32) -> bool {
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let (ok, tabs) = {
            if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
                && let Some(ref mut manager) = *guard
            {
                let moved = manager.reordenar_aba(de_idx, para_idx);
                let tabs = if moved {
                    manager.listar_tabs_hwnds()
                } else {
                    Vec::new()
                };
                (moved, tabs)
            } else {
                (false, Vec::new())
            }
        };
        if ok {
            forcar_pintura_abas_fora_lock(&tabs);
        }
        ok
    }))
    .unwrap_or(false)
}

// ---------------------------------------------------------------------------
// Singleton Global, Timer UI e WinEventHook
// ---------------------------------------------------------------------------

static GLOBAL_TAB_MANAGER: Mutex<Option<TabManager>> = Mutex::new(None);
static MONITORAMENTO_ATIVO: AtomicBool = AtomicBool::new(false);
static WINEVENT_HOOK: Mutex<Option<isize>> = Mutex::new(None);
static TIMER_UI_ID: Mutex<Option<usize>> = Mutex::new(None);

/// Informa se o gerenciador global de abas pode ser descarregado da memória sem risco de crash.
/// Utilizado diretamente por DllCanUnloadNow para garantir cleanup limpo e encerramento das threads.
pub fn pode_descarregar() -> bool {
    if MONITORAMENTO_ATIVO.load(Ordering::Acquire) {
        return false;
    }
    if let Ok(guard) = GLOBAL_TAB_MANAGER.lock()
        && let Some(ref manager) = *guard
    {
        return manager.estados.is_empty();
    }
    true
}

/// Verifica janelas periodicamente no loop da thread Office que inicializou o add-in.
/// O hook é o caminho principal; este timer cobre hooks indisponíveis e eventos perdidos.
unsafe extern "system" fn timer_ui_callback(_hwnd: HWND, _msg: u32, _id: usize, _time: u32) {
    if !MONITORAMENTO_ATIVO.load(Ordering::Acquire) {
        return;
    }
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let janelas = listar_janelas_processo();
        let tabs_novos = {
            let mut novos = Vec::new();
            if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
                && let Some(ref mut manager) = *guard
            {
                for (hwnd, _) in janelas {
                    if !manager.esta_monitorado(hwnd) {
                        let _ = manager.monitor_window(hwnd);
                        if let Some(tab_h) = manager.obter_tab_hwnd(hwnd) {
                            novos.push(tab_h);
                        }
                    }
                }
            }
            novos
        };
        if !tabs_novos.is_empty() {
            forcar_pintura_abas_fora_lock(&tabs_novos);
        }
    }));
}

/// Callback do WinEventHook — executado na thread de UI do processo que gerou o evento.
/// Blindado com catch_unwind para proteger a integridade do processo do Office.
unsafe extern "system" fn winevent_callback(
    _hook: HWINEVENTHOOK,
    _event: u32,
    hwnd: HWND,
    id_object: i32,
    _id_child: i32,
    _id_event_thread: u32,
    _dwms_event_time: u32,
) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        if id_object != 0 || hwnd.is_invalid() {
            return;
        }

        unsafe {
            if !IsWindowVisible(hwnd).as_bool() {
                return;
            }
        }

        let classe = extrair_classe_janela(hwnd);
        let tipo_app = obter_tipo_app(&classe);
        if !tipo_app.e_office() {
            return;
        }

        // Posta WM_OFFICETAB_INICIALIZAR de forma assíncrona para que a janela seja anexada
        // no loop de mensagens normal da UI, garantindo ZERO risco de deadlock de reentrância!
        unsafe {
            let _ = PostMessageW(hwnd, WM_OFFICETAB_INICIALIZAR, WPARAM(0), LPARAM(0));
        }
    }));
}

/// Instala WinEventHook para detectar novas janelas Office no processo atual.
fn instalar_winevent_hook() -> bool {
    let mut guard = WINEVENT_HOOK.lock().unwrap();
    if guard.is_some() {
        return true;
    }

    unsafe {
        // Intercepta eventos desde a criação (EVENT_OBJECT_CREATE = 0x8000) até a exibição (EVENT_OBJECT_SHOW = 0x8002)
        // para capturar instantaneamente novas janelas e pastas de trabalho do Office (Word, Excel, etc.).
        let hook = SetWinEventHook(
            EVENT_OBJECT_CREATE,
            EVENT_OBJECT_SHOW,
            windows::Win32::Foundation::HMODULE::default(),
            Some(winevent_callback),
            GetCurrentProcessId(),
            0,
            WINEVENT_OUTOFCONTEXT,
        );

        if !hook.is_invalid() {
            log_debug(&format!(
                "WinEventHook instalado: handle=0x{:x}",
                hook.0 as usize
            ));
            *guard = Some(hook.0 as usize as isize);
            true
        } else {
            log_debug("Falha ao instalar WinEventHook");
            false
        }
    }
}

fn desinstalar_winevent_hook() {
    let mut guard = WINEVENT_HOOK.lock().unwrap();
    if let Some(raw) = guard.take() {
        unsafe {
            let _ = UnhookWinEvent(HWINEVENTHOOK(raw as *mut _));
            log_debug("WinEventHook removido");
        }
    }
}

/// Anexa janelas já abertas diretamente na thread UI que recebeu OnConnection.
fn varrer_janelas_existentes() {
    let janelas = listar_janelas_processo();
    if janelas.is_empty() {
        return;
    }

    log_debug(&format!(
        "Varrendo {} janelas Office já abertas...",
        janelas.len()
    ));

    let tabs_novos = {
        let mut novos = Vec::new();
        if let Ok(mut guard) = GLOBAL_TAB_MANAGER.lock()
            && let Some(ref mut manager) = *guard
        {
            for (hwnd, _) in janelas {
                if !manager.esta_monitorado(hwnd) {
                    if let Err(error) = manager.monitor_window(hwnd) {
                        log_debug(&format!(
                            "Falha ao anexar janela inicial {hwnd:?}: {error:?}"
                        ));
                    } else if let Some(tab_h) = manager.obter_tab_hwnd(hwnd) {
                        novos.push(tab_h);
                    }
                }
            }
        }
        novos
    };
    if !tabs_novos.is_empty() {
        forcar_pintura_abas_fora_lock(&tabs_novos);
    }
}

/// Inicia o monitoramento completo do Office Tab
pub fn iniciar_thread_monitoramento() {
    if MONITORAMENTO_ATIVO.swap(true, Ordering::AcqRel) {
        return;
    }
    let _ = instalar_winevent_hook();

    // Timer de verificação periódico (250ms) na thread de UI como rede de proteção rápida
    unsafe {
        let mut guard = TIMER_UI_ID.lock().unwrap();
        if guard.is_none() {
            let tid = SetTimer(HWND::default(), 0, 250, Some(timer_ui_callback));
            if tid != 0 {
                *guard = Some(tid);
            }
        }
    }

    varrer_janelas_existentes();
}

pub fn obter_ou_criar_gerenciador() {
    let mut guard = GLOBAL_TAB_MANAGER.lock().unwrap();
    if guard.is_none() {
        *guard = Some(TabManager::new());
    }
    drop(guard);
    iniciar_thread_monitoramento();
}

// ---------------------------------------------------------------------------
// Despacho de eventos de janela (thread de UI do Office)
// ---------------------------------------------------------------------------

static ULTIMA_COR_OFFICE: AtomicU32 = AtomicU32::new(u32::MAX);

/// Lê um valor REG_DWORD de HKCU de forma segura.
fn ler_dword_hkcu(subkey: PCWSTR, valor: PCWSTR) -> Option<u32> {
    use windows::Win32::Foundation::WIN32_ERROR;
    use windows::Win32::System::Registry::{HKEY_CURRENT_USER, RRF_RT_DWORD, RegGetValueW};

    unsafe {
        let mut data = 0u32;
        let mut size = std::mem::size_of::<u32>() as u32;
        let status = RegGetValueW(
            HKEY_CURRENT_USER,
            subkey,
            valor,
            RRF_RT_DWORD,
            None,
            Some((&mut data as *mut u32).cast()),
            Some(&mut size),
        );
        if status == WIN32_ERROR(0) && size == std::mem::size_of::<u32>() as u32 {
            Some(data)
        } else {
            None
        }
    }
}

/// Consulta o tema oficial do Microsoft Office no Registro (`UI Theme`):
/// - `4` = Preto (Escuro), `3` = Cinza Escuro (Escuro)
/// - `0` = Colorido (Claro), `5` = Branco (Claro)
/// - `6` / `7` / ausente = segue `AppsUseLightTheme` do Windows.
///
/// Retorna `(office_escuro, fallback_colorref)`.
fn office_cor_tema_padrao() -> (bool, u32) {
    let ui_theme = ler_dword_hkcu(
        w!("Software\\Microsoft\\Office\\16.0\\Common"),
        w!("UI Theme"),
    );
    match ui_theme {
        Some(4) => (true, 0x001F1F1F),
        Some(3) => (true, 0x00363636),
        Some(0) | Some(5) => (false, 0x00F3F3F3),
        _ => {
            let apps_light = ler_dword_hkcu(
                w!("Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize"),
                w!("AppsUseLightTheme"),
            );
            if apps_light == Some(0) {
                (true, 0x001F1F1F)
            } else {
                (false, 0x00F3F3F3)
            }
        }
    }
}

/// Valida se um pixel COLORREF (0x00BBGGRR) amostrado representa um fundo neutro compatível
/// com o tema ativo do Office — rejeitando bordas/sombras da Ribbon (`0x828282`), banners
/// amarelos de notificação (`0xD6FAFF`) ou ícones coloridos.
fn pixel_compativel_com_tema_office(cr: u32, office_escuro: bool) -> bool {
    if cr == u32::MAX {
        return false;
    }
    let r = cr & 0xFF;
    let g = (cr >> 8) & 0xFF;
    let b = (cr >> 16) & 0xFF;
    let max_c = r.max(g).max(b);
    let min_c = r.min(g).min(b);
    // Fundo da Ribbon/barra do Office é sempre neutro (cinza/branco/preto); rejeita banners coloridos
    if max_c - min_c > 20 {
        return false;
    }
    let lum = (r * 299 + g * 587 + b * 114) / 1000;
    if office_escuro { lum <= 95 } else { lum >= 215 }
}

/// Amostra a cor real da interface do Office logo acima da barra de abas, validada contra
/// o tema oficial do Office no Registro para nunca confundir borda/sombra da Ribbon (`0x828282`)
/// ou banner amarelo com Modo Escuro.
unsafe fn amostrar_cor_office(hwnd_pai: HWND, y_base: i32, largura: i32) -> COLORREF {
    let (office_escuro, fallback_cr) = office_cor_tema_padrao();
    let mut cor_cached = ULTIMA_COR_OFFICE.load(Ordering::Relaxed);
    if !pixel_compativel_com_tema_office(cor_cached, office_escuro) {
        cor_cached = fallback_cr;
    }

    let pode_amostrar = unsafe {
        IsWindowVisible(hwnd_pai).as_bool()
            && !IsIconic(hwnd_pai).as_bool()
            && windows::Win32::UI::WindowsAndMessaging::GetForegroundWindow() == hwnd_pai
    };
    if pode_amostrar {
        let mut pts = [
            POINT {
                x: if largura > 120 { largura - 32 } else { 16 },
                y: (y_base - 12).max(8),
            },
            POINT {
                x: if largura > 120 { largura - 24 } else { 16 },
                y: (y_base - 24).max(8),
            },
            POINT {
                x: 16,
                y: (y_base - 24).max(8),
            },
        ];
        unsafe {
            let hdc_screen = GetDC(HWND::default());
            if !hdc_screen.is_invalid() {
                let mut encontrou_valido = false;
                for pt in &mut pts {
                    if ClientToScreen(hwnd_pai, pt).as_bool() {
                        let px = GetPixel(hdc_screen, pt.x, pt.y);
                        if pixel_compativel_com_tema_office(px.0, office_escuro) {
                            cor_cached = px.0;
                            ULTIMA_COR_OFFICE.store(px.0, Ordering::Relaxed);
                            encontrou_valido = true;
                            break;
                        }
                    }
                }
                if !encontrou_valido {
                    cor_cached = fallback_cr;
                    ULTIMA_COR_OFFICE.store(fallback_cr, Ordering::Relaxed);
                }
                let _ = ReleaseDC(HWND::default(), hdc_screen);
            }
        }
    }

    COLORREF(cor_cached)
}

/// Pinta a faixa atrás do TabControl diretamente no DC informado (ou obtido via GetDC)
/// usando `WS_CLIPCHILDREN` do pai para preservar todas as abas intactas.
fn pintar_faixa_fundo_pai(hwnd_pai: HWND, hdc_opt: Option<HDC>) {
    if hwnd_pai.is_invalid() {
        return;
    }
    let faixa_opt = {
        if let Ok(guard) = GLOBAL_TAB_MANAGER.try_lock()
            && let Some(ref manager) = *guard
            && let Some(estado) = manager.estados.get(&(hwnd_pai.0 as isize))
            && let Some(ref tab) = estado.tab_control
            && unsafe { IsWindowVisible(tab.hwnd).as_bool() }
        {
            let h = manager.obter_altura_barra(hwnd_pai);
            Some((estado.y_base, h, estado.ult_largura))
        } else {
            None
        }
    };

    if let Some((y_base, altura_barra, largura)) = faixa_opt
        && largura > 0
        && altura_barra > 0
    {
        unsafe {
            let cor_fundo = amostrar_cor_office(hwnd_pai, y_base, largura);
            let rc_faixa = RECT {
                left: 0,
                top: y_base.max(0),
                right: largura,
                bottom: y_base + altura_barra,
            };
            let (hdc, deve_liberar) = match hdc_opt {
                Some(h) if !h.is_invalid() => (h, false),
                _ => (GetDC(hwnd_pai), true),
            };
            if !hdc.is_invalid() {
                let brush = CreateSolidBrush(cor_fundo);
                let _ = FillRect(hdc, &rc_faixa, brush);
                let _ = DeleteObject(brush);
                if deve_liberar {
                    let _ = ReleaseDC(hwnd_pai, hdc);
                }
                log_debug(&format!(
                    "pintar_faixa_fundo_pai: HWND=0x{:X} y={} h={} cor=0x{:06X}",
                    hwnd_pai.0 as usize, y_base, altura_barra, cor_fundo.0
                ));
            }
        }
    }
}

/// Pinta a faixa atrás do TabControl na janela pai durante `WM_ERASEBKGND`.
pub fn despachar_erase_faixa_barra(hwnd_pai: HWND, hdc: HDC) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        if !hdc.is_invalid() {
            pintar_faixa_fundo_pai(hwnd_pai, Some(hdc));
        }
    }));
}

/// Chamado via WM_TIMER. Blindado com catch_unwind.
pub fn despachar_timer(hwnd: HWND) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let tab_novo_visivel = {
            if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
                && let Some(ref mut manager) = *guard
            {
                let antes_vis = manager
                    .obter_tab_hwnd(hwnd)
                    .map(|t| unsafe { IsWindowVisible(t).as_bool() })
                    .unwrap_or(false);
                let _ = manager.sincronizar_janela(hwnd);
                let depois = manager.obter_tab_hwnd(hwnd);
                let depois_vis = depois
                    .map(|t| unsafe { IsWindowVisible(t).as_bool() })
                    .unwrap_or(false);
                if !antes_vis && depois_vis {
                    depois
                } else {
                    None
                }
            } else {
                None
            }
        };
        if let Some(tab_h) = tab_novo_visivel {
            forcar_pintura_abas_fora_lock(&[tab_h]);
        }
    }));
}

/// Chamado via WM_SIZE. Blindado com catch_unwind.
pub fn despachar_size(hwnd: HWND) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let tab_opt = {
            if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
                && let Some(ref mut manager) = *guard
            {
                let _ = manager.sincronizar_janela(hwnd);
                manager.obter_tab_hwnd(hwnd)
            } else {
                None
            }
        };
        if let Some(tab_h) = tab_opt {
            forcar_pintura_abas_fora_lock(&[tab_h]);
        }
    }));
}

/// Chamado via WM_NOTIFY. Blindado com catch_unwind.
pub fn despachar_notify(hwnd: HWND, lparam: LPARAM) -> Option<LRESULT> {
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
            && let Some(ref mut manager) = *guard
        {
            return manager.processar_notify(hwnd, lparam);
        }
        None
    }))
    .unwrap_or(None)
}

/// Chamado pelo WM_PAINT do próprio TabControl (SysTabControl32).
/// No Excel (SDI), o WM_NOTIFY/NM_CUSTOMDRAW que o controle envia ao pai (XLMAIN)
/// é engolido pelo Excel antes da nossa subclasse vê-lo, então o desenho
/// customizado (×, título à esquerda, cores) nunca rodava. Aqui pintamos
/// manualmente reaproveitando processar_custom_draw com um NMCUSTOMDRAW sintetizado.
pub fn despachar_tab_paint(hwnd_tab: HWND, hdc: HDC, rc_paint: RECT) -> bool {
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        if let Ok(guard) = GLOBAL_TAB_MANAGER.try_lock()
            && let Some(ref manager) = *guard
        {
            manager.pintar_tab_control(hwnd_tab, hdc, rc_paint);
            return true;
        }
        false
    }))
    .unwrap_or(false)
}

/// Chamado via WM_DESTROY/WM_NCDESTROY. Blindado com catch_unwind.
/// Usa `try_lock` e executa `DestroyWindow`/`ShowWindow`/`SetForegroundWindow` FORA do lock
/// para eliminar qualquer risco de deadlock reentrante na thread de UI.
pub fn despachar_destroy(hwnd: HWND) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let actions_opt = {
            if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
                && let Some(ref mut manager) = *guard
            {
                manager.preparar_destroy(hwnd)
            } else {
                None
            }
        };
        if let Some(actions) = actions_opt {
            executar_destroy_actions_fora_lock(hwnd, actions);
        } else {
            unsafe {
                let _ = KillTimer(hwnd, OFFICETAB_TIMER_ID);
            }
        }
    }));
}

/// Chamado via WM_OFFICETAB_INICIALIZAR. Blindado com catch_unwind.
/// Executa chamadas Win32 síncronas de posicionamento/foco FORA de `GLOBAL_TAB_MANAGER`
/// para evitar deadlock reentrante e perda de eventos `WM_SIZE`/`WM_PAINT`.
pub fn despachar_inicializar(hwnd: HWND) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        log_debug(&format!(
            "despachar_inicializar (thread UI): HWND=0x{:X}",
            hwnd.0 as usize
        ));

        let existentes_opt = {
            if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock() {
                if guard.is_none() {
                    *guard = Some(TabManager::new());
                }
                if let Some(ref manager) = *guard
                    && !manager.esta_monitorado(hwnd)
                {
                    let existentes: Vec<HWND> = manager
                        .estados
                        .keys()
                        .copied()
                        .filter(|&raw| raw != (hwnd.0 as isize))
                        .map(|raw| HWND(raw as *mut _))
                        .collect();
                    Some(existentes)
                } else {
                    None
                }
            } else {
                None
            }
        };

        if let Some(existentes) = existentes_opt {
            // Sincroniza geometria a partir da primeira janela existente válida e não minimizada
            // FORA do lock global para evitar reentrância sob `GLOBAL_TAB_MANAGER`.
            for hwnd_existente in &existentes {
                unsafe {
                    if IsWindow(*hwnd_existente).as_bool() && !IsIconic(*hwnd_existente).as_bool() {
                        if IsZoomed(*hwnd_existente).as_bool() {
                            let _ = ShowWindow(hwnd, SW_MAXIMIZE);
                        } else {
                            let mut rc = RECT::default();
                            if GetWindowRect(*hwnd_existente, &mut rc).is_ok() {
                                let _ = SetWindowPos(
                                    hwnd,
                                    HWND::default(),
                                    rc.left,
                                    rc.top,
                                    rc.right - rc.left,
                                    rc.bottom - rc.top,
                                    SWP_NOZORDER,
                                );
                            }
                        }
                        break;
                    }
                }
            }

            unsafe {
                let _ = ShowWindow(hwnd, SW_SHOW);
                let _ = BringWindowToTop(hwnd);
                let _ = SetForegroundWindow(hwnd);
            }

            let (tab_opt, outros_recarregar) = {
                if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
                    && let Some(ref mut manager) = *guard
                {
                    let res = manager.monitor_window(hwnd);
                    log_debug(&format!(
                        "despachar_inicializar: monitor_window res={}",
                        res.is_ok()
                    ));
                    let tab = manager.obter_tab_hwnd(hwnd);
                    let outros: Vec<HWND> = manager
                        .estados
                        .keys()
                        .copied()
                        .filter(|&raw| raw != (hwnd.0 as isize))
                        .map(|raw| HWND(raw as *mut _))
                        .collect();
                    (tab, outros)
                } else {
                    (None, Vec::new())
                }
            };

            for hwnd_existente in outros_recarregar {
                unsafe {
                    let _ = PostMessageW(
                        hwnd_existente,
                        WM_OFFICETAB_RECARREGAR,
                        WPARAM(0),
                        LPARAM(0),
                    );
                }
            }

            if let Some(tab_h) = tab_opt {
                forcar_pintura_abas_fora_lock(&[tab_h]);
            }
        }
    }));
}

/// Chamado via WM_OFFICETAB_RECARREGAR. Blindado com catch_unwind.
pub fn despachar_recarregar(hwnd: HWND) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let (tab_opt, estilo_tema) = {
            if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
                && let Some(ref mut manager) = *guard
            {
                manager.recarregar_configuracao();
                let font_name = manager.config.theme.font_name.clone();
                let font_size = manager.config.theme.font_size;
                let estilo = manager.config.theme.style;
                if let Some(estado) = manager.estados.get_mut(&(hwnd.0 as isize)) {
                    estado.titulos_cache.clear();
                    if let Some(ref mut tab) = estado.tab_control {
                        tab.aplicar_fonte_tema(&font_name, font_size);
                    }
                }
                let _ = manager.sincronizar_janela(hwnd);
                (manager.obter_tab_hwnd(hwnd), estilo)
            } else {
                (None, crate::theme::TabStyle::Chrome)
            }
        };
        if let Some(tab_h) = tab_opt {
            let app_tipo = obter_tipo_app(&extrair_classe_janela(hwnd));
            aplicar_regiao_transparente_abas(tab_h, app_tipo, estilo_tema);
            forcar_pintura_abas_fora_lock(&[tab_h]);
        }
    }));
}

/// Chamado via WM_OFFICETAB_ALTERNAR na janela de DESTINO. Blindado com catch_unwind.
/// Executa a alternância do Modo Janela Única FORA do WM_NOTIFY de origem:
/// wParam carrega o HWND bruto da janela de origem que deve ser ocultada.
pub fn despachar_alternar(hwnd_alvo: HWND, hwnd_origem: HWND) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        log_debug(&format!(
            "despachar_alternar: origem=0x{:X} → destino=0x{:X}",
            hwnd_origem.0 as usize, hwnd_alvo.0 as usize
        ));
        let (tab_opt, estilo_tema) = {
            if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
                && let Some(ref mut manager) = *guard
            {
                let _ = manager.monitor_window(hwnd_alvo);
                manager.alternar_para_janela(hwnd_origem, hwnd_alvo);
                let _ = manager.sincronizar_janela(hwnd_alvo);
                (
                    manager.obter_tab_hwnd(hwnd_alvo),
                    manager.config.theme.style,
                )
            } else {
                (None, crate::theme::TabStyle::Chrome)
            }
        };
        // Pinta imediatamente FORA do lock global e garante região transparente atualizada
        if let Some(tab_h) = tab_opt {
            let app_tipo = obter_tipo_app(&extrair_classe_janela(hwnd_alvo));
            aplicar_regiao_transparente_abas(tab_h, app_tipo, estilo_tema);
            forcar_pintura_abas_fora_lock(&[tab_h]);
        }
    }));
}

/// Chamado via WM_OFFICETAB_FECHAR_DOC FORA do lock global. Blindado com catch_unwind.
/// No Excel, fecha exclusivamente a pasta de trabalho via COM `Workbooks(i).Close()`
/// sem nunca disparar `WM_CLOSE` no `XLMAIN` (que encerraria o processo Excel inteiro).
pub fn despachar_fechar_doc(hwnd_pai: HWND, doc_fechar: HWND) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        // 1. Extrai metadados com lock breve e solta o lock ANTES de invocar COM / fechar
        let (titulo_alvo, prox_opt, total_docs) = {
            let mut titulo = String::new();
            let mut prox = None;
            let mut total = 0usize;
            if let Ok(guard) = GLOBAL_TAB_MANAGER.try_lock()
                && let Some(ref manager) = *guard
            {
                total = manager.ordem_global.len();
                if let Some(estado) = manager.estados.get(&(hwnd_pai.0 as isize))
                    && let Some(idx) = estado.doc_hwnds.iter().position(|&h| h == doc_fechar)
                    && idx < estado.titulos_cache.len()
                {
                    titulo = estado.titulos_cache[idx].clone();
                }
                prox = manager
                    .ordem_global
                    .iter()
                    .copied()
                    .find(|&h| h != doc_fechar && unsafe { IsWindow(h).as_bool() });
            }
            if titulo.is_empty() {
                titulo = limpar_titulo_documento(&extrair_texto_janela(doc_fechar));
            }
            (titulo, prox, total)
        };

        let app_tipo = obter_tipo_app(&extrair_classe_janela(doc_fechar));
        log_debug(&format!(
            "despachar_fechar_doc: pai=0x{:X} alvo=0x{:X} titulo='{}' app={:?} total={} prox={:?}",
            hwnd_pai.0 as usize,
            doc_fechar.0 as usize,
            titulo_alvo,
            app_tipo,
            total_docs,
            prox_opt.map(|h| format!("0x{:X}", h.0 as usize))
        ));

        unsafe {
            // Para Excel, Word e PowerPoint: tenta fechar exclusivamente o documento via COM
            // (Workbooks(i).Close / Documents(i).Close / Presentations(i).Close), evitando
            // que WM_CLOSE no XLMAIN/OpusApp encerre o processo inteiro.
            if matches!(
                app_tipo,
                TipoAppOffice::Excel | TipoAppOffice::Word | TipoAppOffice::PowerPoint
            ) {
                if let Some(prox) = prox_opt
                    && doc_fechar == hwnd_pai
                {
                    let _ = ShowWindow(prox, SW_SHOW);
                    let _ = BringWindowToTop(prox);
                    let _ = SetForegroundWindow(prox);
                    let _ = UpdateWindow(prox);
                }

                let fechou_com = crate::com_addin_simple::fechar_documento_com(&titulo_alvo);
                if !fechou_com && app_tipo != TipoAppOffice::Excel && total_docs > 1 {
                    if !IsWindowVisible(doc_fechar).as_bool() && IsWindow(doc_fechar).as_bool() {
                        let _ = ShowWindow(doc_fechar, SW_SHOW);
                    }
                    let _ = PostMessageW(doc_fechar, WM_CLOSE, WPARAM(0), LPARAM(0));
                }

                if let Some(prox) = prox_opt
                    && IsWindow(prox).as_bool()
                {
                    let _ = ShowWindow(prox, SW_SHOW);
                    let _ = BringWindowToTop(prox);
                    let _ = SetForegroundWindow(prox);
                    let _ = PostMessageW(prox, WM_OFFICETAB_RECARREGAR, WPARAM(0), LPARAM(0));
                }
                return;
            }

            if let Some(prox) = prox_opt
                && doc_fechar == hwnd_pai
            {
                let _ = ShowWindow(prox, SW_SHOW);
                let _ = BringWindowToTop(prox);
                let _ = SetForegroundWindow(prox);
                let _ = UpdateWindow(prox);
            } else if !IsWindowVisible(doc_fechar).as_bool() && IsWindow(doc_fechar).as_bool() {
                let _ = ShowWindow(doc_fechar, SW_SHOW);
            }
            let _ = PostMessageW(doc_fechar, WM_CLOSE, WPARAM(0), LPARAM(0));
        }
    }));
}

/// Exibe uma janela modal nativa Win32 para digitar o novo nome da aba e salvar.
unsafe fn solicitar_novo_nome_aba(hwnd_pai: HWND, nome_atual: &str) -> Option<String> {
    use windows::Win32::Graphics::Gdi::{DEFAULT_GUI_FONT, GetStockObject};
    use windows::Win32::UI::Input::KeyboardAndMouse::EnableWindow;
    use windows::Win32::UI::WindowsAndMessaging::{
        CreateWindowExW, DefWindowProcW, DestroyWindow, DispatchMessageW, GetMessageW, HMENU, MSG,
        RegisterClassExW, TranslateMessage, WINDOW_EX_STYLE, WINDOW_STYLE, WM_COMMAND, WM_SETFONT,
        WNDCLASSEXW, WS_BORDER, WS_CAPTION, WS_CHILD, WS_POPUP, WS_SYSMENU, WS_TABSTOP, WS_VISIBLE,
    };

    const ID_EDIT_NOME: usize = 4101;
    const ID_BTN_SALVAR: usize = 4102;
    const ID_BTN_CANCELAR: usize = 4103;
    const WM_APP_CONFIRM: u32 = 0x8000 + 0x71;
    const WM_APP_CANCEL: u32 = 0x8000 + 0x72;

    static CLASSE_REGISTRADA: OnceLock<()> = OnceLock::new();
    let hinst = windows::Win32::Foundation::HINSTANCE::default();
    let cls_name = w!("OfficeTabRsRenameDlg");

    unsafe extern "system" fn dlg_proc(
        hwnd: HWND,
        msg: u32,
        wparam: WPARAM,
        lparam: LPARAM,
    ) -> LRESULT {
        match msg {
            WM_COMMAND => {
                let id = wparam.0 & 0xFFFF;
                if id == ID_BTN_SALVAR || id == 1 {
                    let _ = unsafe { PostMessageW(hwnd, WM_APP_CONFIRM, WPARAM(0), LPARAM(0)) };
                    return LRESULT(0);
                }
                if id == ID_BTN_CANCELAR || id == 2 {
                    let _ = unsafe { PostMessageW(hwnd, WM_APP_CANCEL, WPARAM(0), LPARAM(0)) };
                    return LRESULT(0);
                }
            }
            0x0010 /* WM_CLOSE */ => {
                let _ = unsafe { PostMessageW(hwnd, WM_APP_CANCEL, WPARAM(0), LPARAM(0)) };
                return LRESULT(0);
            }
            _ => {}
        }
        unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
    }

    CLASSE_REGISTRADA.get_or_init(|| unsafe {
        let wc = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            lpfnWndProc: Some(dlg_proc),
            hInstance: hinst,
            lpszClassName: cls_name,
            hbrBackground: windows::Win32::Graphics::Gdi::HBRUSH(16 as *mut _), // COLOR_BTNFACE + 1
            ..Default::default()
        };
        let _ = RegisterClassExW(&wc);
    });

    let dpi = crate::utils::get_dpi_for_window(hwnd_pai).max(96) as i32;
    let esc = |v: i32| -> i32 { (v * dpi + 48) / 96 };
    let w_dlg = esc(380);
    let h_dlg = esc(145);

    let mut rc_pai = RECT::default();
    unsafe {
        let _ = GetWindowRect(hwnd_pai, &mut rc_pai);
    }
    let x_dlg = rc_pai.left + ((rc_pai.right - rc_pai.left - w_dlg) / 2).max(0);
    let y_dlg = rc_pai.top + ((rc_pai.bottom - rc_pai.top - h_dlg) / 2).max(0);

    let dlg = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE(0x00000101), // WS_EX_DLGMODALFRAME | WS_EX_TOPMOST
            cls_name,
            w!("Renomear e Salvar Aba"),
            WINDOW_STYLE(WS_POPUP.0 | WS_CAPTION.0 | WS_SYSMENU.0 | WS_VISIBLE.0),
            x_dlg,
            y_dlg,
            w_dlg,
            h_dlg,
            hwnd_pai,
            HMENU::default(),
            hinst,
            None,
        )
    }
    .ok()?;

    let hfont = unsafe { GetStockObject(DEFAULT_GUI_FONT) };

    let lbl = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE(0),
            w!("STATIC"),
            w!("Novo nome do arquivo:"),
            WINDOW_STYLE(WS_CHILD.0 | WS_VISIBLE.0),
            esc(14),
            esc(14),
            esc(340),
            esc(20),
            dlg,
            HMENU::default(),
            hinst,
            None,
        )
    }
    .ok();

    let mut nome_utf16: Vec<u16> = nome_atual
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect();
    let edit = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE(0x00000200), // WS_EX_CLIENTEDGE
            w!("EDIT"),
            PCWSTR(nome_utf16.as_mut_ptr()),
            WINDOW_STYLE(WS_CHILD.0 | WS_VISIBLE.0 | WS_BORDER.0 | WS_TABSTOP.0 | 0x0080), // ES_AUTOHSCROLL
            esc(14),
            esc(38),
            esc(340),
            esc(24),
            dlg,
            HMENU(ID_EDIT_NOME as *mut _),
            hinst,
            None,
        )
    }
    .ok()?;

    let btn_ok = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE(0),
            w!("BUTTON"),
            w!("Salvar"),
            WINDOW_STYLE(WS_CHILD.0 | WS_VISIBLE.0 | WS_TABSTOP.0 | 0x0001), // BS_DEFPUSHBUTTON
            esc(184),
            esc(76),
            esc(80),
            esc(26),
            dlg,
            HMENU(ID_BTN_SALVAR as *mut _),
            hinst,
            None,
        )
    }
    .ok();

    let btn_cancel = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE(0),
            w!("BUTTON"),
            w!("Cancelar"),
            WINDOW_STYLE(WS_CHILD.0 | WS_VISIBLE.0 | WS_TABSTOP.0),
            esc(274),
            esc(76),
            esc(80),
            esc(26),
            dlg,
            HMENU(ID_BTN_CANCELAR as *mut _),
            hinst,
            None,
        )
    }
    .ok();

    unsafe {
        if !hfont.is_invalid() {
            for ctrl in [lbl, Some(edit), btn_ok, btn_cancel].into_iter().flatten() {
                let _ = SendMessageW(ctrl, WM_SETFONT, WPARAM(hfont.0 as usize), LPARAM(1));
            }
        }
        let _ = EnableWindow(hwnd_pai, false);
        let _ = SetFocus(edit);
        let _ = SendMessageW(edit, 0x00B1 /* EM_SETSEL */, WPARAM(0), LPARAM(-1));
    }

    let mut resultado: Option<String> = None;
    let mut msg = MSG::default();
    unsafe {
        while GetMessageW(&mut msg, HWND::default(), 0, 0).as_bool() {
            if msg.hwnd == dlg && msg.message == WM_APP_CONFIRM {
                let len = GetWindowTextW(edit, &mut [0u16; 1]);
                let _ = len;
                let mut buf = [0u16; 260];
                let n = GetWindowTextW(edit, &mut buf);
                let txt = String::from_utf16_lossy(&buf[..n as usize])
                    .trim()
                    .to_string();
                if !txt.is_empty() {
                    resultado = Some(txt);
                }
                break;
            }
            if msg.hwnd == dlg && msg.message == WM_APP_CANCEL {
                break;
            }
            if msg.message == 0x0100
            /* WM_KEYDOWN */
            {
                if msg.wParam.0 == 0x0D
                /* VK_RETURN */
                {
                    let _ = PostMessageW(dlg, WM_APP_CONFIRM, WPARAM(0), LPARAM(0));
                    continue;
                }
                if msg.wParam.0 == 0x1B
                /* VK_ESCAPE */
                {
                    let _ = PostMessageW(dlg, WM_APP_CANCEL, WPARAM(0), LPARAM(0));
                    continue;
                }
            }
            let _ = TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
        let _ = EnableWindow(hwnd_pai, true);
        let _ = DestroyWindow(dlg);
        let _ = SetForegroundWindow(hwnd_pai);
    }

    resultado
}

/// Chamado via WM_OFFICETAB_RENOMEAR_DOC FORA do lock global. Blindado com catch_unwind.
pub fn despachar_renomear_doc(hwnd_pai: HWND, doc_alvo: HWND) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let titulo_atual = {
            let mut titulo = String::new();
            if let Ok(guard) = GLOBAL_TAB_MANAGER.try_lock()
                && let Some(ref manager) = *guard
                && let Some(estado) = manager.estados.get(&(hwnd_pai.0 as isize))
                && let Some(idx) = estado.doc_hwnds.iter().position(|&h| h == doc_alvo)
                && idx < estado.titulos_cache.len()
            {
                titulo = estado.titulos_cache[idx].clone();
            }
            if titulo.is_empty() {
                titulo = limpar_titulo_documento(&extrair_texto_janela(doc_alvo));
            }
            titulo
        };

        if let Some(novo_nome) = unsafe { solicitar_novo_nome_aba(hwnd_pai, &titulo_atual) } {
            let pasta_padrao = crate::utils::obter_pasta_documentos_usuario();
            match crate::com_addin_simple::renomear_e_salvar_documento_com(
                &titulo_atual,
                &novo_nome,
                &pasta_padrao,
            ) {
                Ok(_) => unsafe {
                    let _ = PostMessageW(hwnd_pai, WM_OFFICETAB_RECARREGAR, WPARAM(0), LPARAM(0));
                },
                Err(err) => {
                    log_debug(&format!("despachar_renomear_doc erro: {}", err));
                    let mut msg_utf16: Vec<u16> =
                        format!("Não foi possível renomear e salvar:\n{}", err)
                            .encode_utf16()
                            .chain(std::iter::once(0))
                            .collect();
                    unsafe {
                        let _ = windows::Win32::UI::WindowsAndMessaging::MessageBoxW(
                            hwnd_pai,
                            PCWSTR(msg_utf16.as_mut_ptr()),
                            w!("OfficeTab-rs"),
                            windows::Win32::UI::WindowsAndMessaging::MB_OK
                                | windows::Win32::UI::WindowsAndMessaging::MB_ICONWARNING,
                        );
                    }
                }
            }
        }
    }));
}

/// Verifica se o clique esquerdo inicial (`WM_LBUTTONDOWN`) caiu sobre o botão de fechar ('×')
/// de alguma aba, permitindo suprimir `TCN_SELCHANGE` antes de fechar uma aba inativa.
pub fn despachar_tab_esta_no_fechar(hwnd_tab: HWND, x: i32, y: i32) -> bool {
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        if let Ok(guard) = GLOBAL_TAB_MANAGER.try_lock()
            && let Some(ref manager) = *guard
        {
            return manager.hit_test_botao_fechar(hwnd_tab, x, y).is_some();
        }
        false
    }))
    .unwrap_or(false)
}

/// Chamado quando o botão esquerdo do mouse é solto sobre o controle de abas (SysTabControl32). Blindado com catch_unwind.
pub fn despachar_tab_lbutton_up(hwnd_tab: HWND, x: i32, y: i32) -> bool {
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
            && let Some(ref mut manager) = *guard
        {
            return manager.tratar_lbutton_up(hwnd_tab, x, y);
        }
        false
    }))
    .unwrap_or(false)
}

/// Chamado quando o botão do meio do mouse é clicado sobre o controle de abas (SysTabControl32). Blindado com catch_unwind.
pub fn despachar_tab_mbutton_up(hwnd_tab: HWND, x: i32, y: i32) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
            && let Some(ref mut manager) = *guard
        {
            manager.tratar_mbutton_up(hwnd_tab, x, y);
        }
    }));
}

/// Chamado quando o botão direito do mouse é clicado sobre o controle de abas (SysTabControl32). Blindado com catch_unwind.
pub fn despachar_tab_rbutton_up(hwnd_tab: HWND, x: i32, y: i32) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let dados = {
            if let Ok(guard) = GLOBAL_TAB_MANAGER.try_lock()
                && let Some(ref manager) = *guard
            {
                manager.preparar_rbutton_up(hwnd_tab, x, y)
            } else {
                None
            }
        };
        if let Some((pt_screen, info)) = dados {
            exibir_menu_contexto_sem_lock(hwnd_tab, pt_screen, info);
        }
    }));
}

/// Chamado quando o menu de contexto é acionado sobre o controle de abas via coordenadas de tela. Blindado com catch_unwind.
pub fn despachar_tab_context_menu(hwnd_tab: HWND, screen_x: i32, screen_y: i32) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let dados = {
            if let Ok(guard) = GLOBAL_TAB_MANAGER.try_lock()
                && let Some(ref manager) = *guard
            {
                manager.preparar_context_menu(hwnd_tab, screen_x, screen_y)
            } else {
                None
            }
        };
        if let Some((pt_screen, info)) = dados {
            exibir_menu_contexto_sem_lock(hwnd_tab, pt_screen, info);
        }
    }));
}

/// Chamado quando o menu de contexto é acionado sobre o controle de abas via atalho de teclado. Blindado com catch_unwind.
pub fn despachar_tab_context_menu_teclado(hwnd_tab: HWND) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        let dados = {
            if let Ok(guard) = GLOBAL_TAB_MANAGER.try_lock()
                && let Some(ref manager) = *guard
            {
                manager.preparar_context_menu_teclado(hwnd_tab)
            } else {
                None
            }
        };
        if let Some((pt_screen, info)) = dados {
            exibir_menu_contexto_sem_lock(hwnd_tab, pt_screen, info);
        }
    }));
}

/// Chamado quando ocorre duplo clique sobre o controle de abas (SysTabControl32). Blindado com catch_unwind.
pub fn despachar_tab_lbutton_dblclk(hwnd_tab: HWND, x: i32, y: i32) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
            && let Some(ref mut manager) = *guard
        {
            manager.tratar_lbutton_dblclk(hwnd_tab, x, y);
        }
    }));
}

/// Chamado quando a roda do mouse é girada sobre o controle de abas. Blindado com catch_unwind.
pub fn despachar_tab_mousewheel(hwnd_tab: HWND, delta: i16) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
            && let Some(ref mut manager) = *guard
        {
            manager.tratar_mousewheel(hwnd_tab, delta);
        }
    }));
}

/// Chamado em WM_KEYDOWN na janela monitorada do Office para interceptar atalhos (Ctrl+Tab, Ctrl+W, Ctrl+T).
pub fn despachar_keydown(hwnd: HWND, vk: usize) -> bool {
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        if let Ok(mut guard) = GLOBAL_TAB_MANAGER.try_lock()
            && let Some(ref mut manager) = *guard
        {
            return manager.tratar_keydown(hwnd, vk);
        }
        false
    }))
    .unwrap_or(false)
}

/// Varre e anexa o gerenciamento às janelas ativas do Office.
pub fn varrer_e_anexar_janelas() {
    let janelas = listar_janelas_processo();
    if let Ok(mut guard) = GLOBAL_TAB_MANAGER.lock() {
        if guard.is_none() {
            *guard = Some(TabManager::new());
        }
        if let Some(ref mut manager) = *guard {
            for (hwnd, _) in janelas {
                let _ = manager.monitor_window(hwnd);
            }
        }
    }
}

/// Desativa completamente o gerenciamento global de abas, desconecta hooks e encerra threads.
pub fn desativar_gerenciador_global() {
    MONITORAMENTO_ATIVO.store(false, Ordering::SeqCst);
    desinstalar_winevent_hook();

    unsafe {
        let mut guard = TIMER_UI_ID.lock().unwrap();
        if let Some(tid) = guard.take() {
            let _ = KillTimer(HWND::default(), tid);
            log_debug("Timer de UI cancelado");
        }
    }

    if let Ok(mut guard) = GLOBAL_TAB_MANAGER.lock() {
        if let Some(ref mut manager) = *guard {
            manager.cleanup();
        }
        *guard = None;
    }
}

// ---------------------------------------------------------------------------
// Funções Auxiliares Win32
// ---------------------------------------------------------------------------

/// Chamado via WM_OFFICETAB_NOVO_DOC. Blindado com catch_unwind.
pub fn despachar_novo_doc(hwnd: HWND) {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        criar_novo_documento(hwnd);
    }));
}

fn criar_novo_documento(hwnd: HWND) {
    log_debug(&format!(
        "criar_novo_documento chamado para HWND=0x{:X}",
        hwnd.0 as usize
    ));

    // 1. Tentar criar via COM IDispatch (método oficial e confiável em qualquer idioma do Office)
    if crate::com_addin_simple::criar_documento_com() {
        log_debug("Documento criado nativamente via COM IDispatch com sucesso");
        // O WinEventHook vai capturar a nova janela e criar novo Estado independente
        return;
    }

    // 2. Fallback via teclado/mensagens Win32 adaptado para cada aplicativo Office
    let classe = extrair_classe_janela(hwnd);
    let tipo_app = obter_tipo_app(&classe);
    log_debug(&format!(
        "COM indisponível; tentando atalho de teclado para {:?}",
        tipo_app
    ));

    unsafe {
        if !hwnd.is_invalid() {
            let _ = SetForegroundWindow(hwnd);
            let _ = BringWindowToTop(hwnd);
            let area_doc = localizar_area_documento(hwnd);
            let foco_alvo = area_doc.unwrap_or(hwnd);
            let _ = SetFocus(foco_alvo);
        }

        match tipo_app {
            TipoAppOffice::Word => {
                // No Word PT-BR: Ctrl+O cria novo documento (Ctrl+N é negrito)
                keybd_event(VK_CONTROL.0 as u8, 0, Default::default(), 0);
                keybd_event(b'O', 0, Default::default(), 0);
                keybd_event(b'O', 0, KEYEVENTF_KEYUP, 0);
                keybd_event(VK_CONTROL.0 as u8, 0, KEYEVENTF_KEYUP, 0);
            }
            _ => {
                // No Excel, PowerPoint, Access, Project, Visio e Publisher:
                // Ctrl+N cria novo arquivo/pasta/apresentação/banco/projeto/diagrama
                keybd_event(VK_CONTROL.0 as u8, 0, Default::default(), 0);
                keybd_event(b'N', 0, Default::default(), 0);
                keybd_event(b'N', 0, KEYEVENTF_KEYUP, 0);
                keybd_event(VK_CONTROL.0 as u8, 0, KEYEVENTF_KEYUP, 0);
            }
        }
    }
}

/// Extrai o nome da classe de uma janela Win32.
pub fn extrair_classe_janela(hwnd: HWND) -> String {
    let mut buffer = [0u16; 256];
    let len = unsafe { GetClassNameW(hwnd, &mut buffer) };
    if len > 0 {
        OsString::from_wide(&buffer[..len as usize])
            .to_string_lossy()
            .to_string()
    } else {
        String::new()
    }
}

/// Extrai o título textual de uma janela Win32.
pub fn extrair_texto_janela(hwnd: HWND) -> String {
    let mut buffer = [0u16; 512];
    let len = unsafe { GetWindowTextW(hwnd, &mut buffer) };
    if len > 0 {
        OsString::from_wide(&buffer[..len as usize])
            .to_string_lossy()
            .to_string()
    } else {
        String::new()
    }
}

/// Limpa sufixos padrão do Office do título da janela para os 7 aplicativos suportados.
pub fn limpar_titulo_documento(titulo: &str) -> String {
    let mut limpo = titulo.trim();
    const SUFIXOS: &[&str] = &[
        " - Word",
        " - Excel",
        " - PowerPoint",
        " - Access",
        " - Project",
        " - Visio",
        " - Publisher",
        " [Modo de Compatibilidade]",
        " (Modo de Compatibilidade)",
        " [Compatibility Mode]",
        " (Compatibility Mode)",
        " [Somente Leitura]",
        " (Somente Leitura)",
        " [Read-Only]",
        " (Read-Only)",
        " [Modo de Exibição Protegida]",
        " (Modo de Exibição Protegida)",
        " [Protected View]",
        " (Protected View)",
        " - Salvo",
        " - Salvando...",
        " - Gravado",
        " - Gravando...",
        " - Saved",
        " - Saving...",
        " - Não Salvo",
        " - Não Gravado",
        " - Unsaved",
        " - Microsoft Word",
        " - Microsoft Excel",
        " - Microsoft PowerPoint",
        " - Microsoft Access",
        " - Microsoft Project",
        " - Microsoft Visio",
        " - Microsoft Publisher",
    ];

    let mut alterado = true;
    while alterado {
        alterado = false;
        for sufixo in SUFIXOS {
            if limpo.ends_with(sufixo) {
                limpo = limpo[..limpo.len() - sufixo.len()].trim();
                alterado = true;
            }
        }
    }

    if limpo.is_empty() {
        "Documento".to_string()
    } else {
        limpo.to_string()
    }
}

/// Lista todas as janelas Office do processo atual para os 7 aplicativos suportados (incluindo janelas ocultas no modo de janela única).
pub fn listar_janelas_processo() -> Vec<(HWND, String)> {
    let mut janelas: Vec<(HWND, String)> = Vec::new();
    unsafe {
        let _ = EnumWindows(
            Some(enum_proc_processo),
            LPARAM(&mut janelas as *mut _ as isize),
        );
    }
    janelas
}

unsafe extern "system" fn enum_proc_processo(hwnd: HWND, lparam: LPARAM) -> BOOL {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| unsafe {
        if !IsWindow(hwnd).as_bool() {
            return;
        }

        let mut pid = 0u32;
        GetWindowThreadProcessId(hwnd, Some(&mut pid));
        let current_pid = GetCurrentProcessId();

        if pid == current_pid {
            let class_name = extrair_classe_janela(hwnd);
            let tipo_app = obter_tipo_app(&class_name);

            // Filtrar apenas janelas do mesmo aplicativo do Office
            if tipo_app.e_office() {
                // Descartar janelas secundárias/popups (diálogos modais, menus suspensos)
                let owner = windows::Win32::UI::WindowsAndMessaging::GetWindow(
                    hwnd,
                    windows::Win32::UI::WindowsAndMessaging::GW_OWNER,
                );
                if let Ok(owner_hwnd) = owner
                    && !owner_hwnd.is_invalid()
                    && owner_hwnd.0 as usize != 0
                {
                    return;
                }

                let titulo = extrair_texto_janela(hwnd);
                // No Office, janelas principais de documentos possuem título não-vazio
                if titulo.trim().is_empty() {
                    return;
                }

                let mut rc = RECT::default();
                let _ = GetWindowRect(hwnd, &mut rc);
                let w = rc.right - rc.left;
                let h = rc.bottom - rc.top;

                let style = GetWindowLongPtrW(hwnd, GWL_STYLE) as u32;
                let is_document_style = (style
                    & (windows::Win32::UI::WindowsAndMessaging::WS_CAPTION.0
                        | windows::Win32::UI::WindowsAndMessaging::WS_THICKFRAME.0))
                    != 0;

                if ((w > 100 && h > 100)
                    || IsIconic(hwnd).as_bool()
                    || !IsWindowVisible(hwnd).as_bool())
                    && is_document_style
                {
                    let titulo_limpo = limpar_titulo_documento(&titulo);
                    let oculta_generica = !IsWindowVisible(hwnd).as_bool()
                        && !IsIconic(hwnd).as_bool()
                        && matches!(
                            titulo_limpo.as_str(),
                            "Word"
                                | "Excel"
                                | "PowerPoint"
                                | "Access"
                                | "Project"
                                | "Visio"
                                | "Publisher"
                                | "Documento"
                        );
                    if !oculta_generica {
                        let janelas = &mut *(lparam.0 as *mut Vec<(HWND, String)>);
                        janelas.push((hwnd, titulo_limpo));
                    }
                }
            }
        }
    }));
    BOOL(1)
}

fn listar_todas_janelas_office() -> Vec<JanelaDocumento> {
    let mut janelas: Vec<JanelaDocumento> = Vec::new();
    unsafe {
        let _ = EnumWindows(
            Some(enum_windows_proc),
            LPARAM(&mut janelas as *mut _ as isize),
        );
    }
    janelas
}

unsafe extern "system" fn enum_windows_proc(hwnd: HWND, lparam: LPARAM) -> BOOL {
    let _ = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| unsafe {
        if !IsWindowVisible(hwnd).as_bool() {
            return;
        }

        let class_name = extrair_classe_janela(hwnd);
        let tipo_app = obter_tipo_app(&class_name);

        if tipo_app.e_office() {
            let mut rc = RECT::default();
            let _ = GetWindowRect(hwnd, &mut rc);
            let w = rc.right - rc.left;
            let h = rc.bottom - rc.top;

            if w > 150 && h > 150 {
                let windows = &mut *(lparam.0 as *mut Vec<JanelaDocumento>);
                let titulo = extrair_texto_janela(hwnd);
                let titulo_final = if titulo.is_empty() {
                    "Documento".to_string()
                } else {
                    titulo
                };
                windows.push(JanelaDocumento {
                    hwnd,
                    titulo: titulo_final,
                    classe: class_name,
                });
            }
        }
    }));
    BOOL(1)
}

#[cfg(test)]
mod testes {
    use super::*;

    #[test]
    fn test_obter_altura_barra_padrao_e_personalizada() {
        let mut manager = TabManager::new();
        manager.config.general.tab_bar_height = 0;
        manager.config.theme.tab_height = 0;
        // Altura padrão do sistema
        assert_eq!(manager.obter_altura_barra(HWND::default()), 30);

        // Modifica altura geral
        manager.config.general.tab_bar_height = 34;
        assert_eq!(manager.obter_altura_barra(HWND::default()), 34);

        // Modifica com altura de tema
        manager.config.general.tab_bar_height = 0;
        manager.config.theme.tab_height = 30;
        assert_eq!(manager.obter_altura_barra(HWND::default()), 30);
    }

    #[test]
    fn test_obter_tipo_app_7_aplicativos() {
        assert_eq!(obter_tipo_app("OpusApp"), TipoAppOffice::Word);
        assert_eq!(obter_tipo_app("XLMAIN"), TipoAppOffice::Excel);
        assert_eq!(obter_tipo_app("EXCEL7"), TipoAppOffice::Excel);
        assert_eq!(obter_tipo_app("EXCEL2"), TipoAppOffice::Excel);
        assert_eq!(obter_tipo_app("PPTFrameClass"), TipoAppOffice::PowerPoint);
        assert_eq!(obter_tipo_app("PP9FrameClass"), TipoAppOffice::PowerPoint);
        assert_eq!(obter_tipo_app("PP10FrameClass"), TipoAppOffice::PowerPoint);
        assert_eq!(obter_tipo_app("MSACCESS"), TipoAppOffice::Access);
        assert_eq!(obter_tipo_app("OMain"), TipoAppOffice::Access);
        assert_eq!(obter_tipo_app("AccessApp"), TipoAppOffice::Access);
        assert_eq!(obter_tipo_app("PB"), TipoAppOffice::Project);
        assert_eq!(obter_tipo_app("WINPROJ"), TipoAppOffice::Project);
        assert_eq!(obter_tipo_app("VISIO"), TipoAppOffice::Visio);
        assert_eq!(obter_tipo_app("VISIOA"), TipoAppOffice::Visio);
        assert_eq!(obter_tipo_app("PUBLISHER"), TipoAppOffice::Publisher);
        assert_eq!(obter_tipo_app("MSPUB"), TipoAppOffice::Publisher);
        assert_eq!(obter_tipo_app("opusapp"), TipoAppOffice::Word);
        assert_eq!(obter_tipo_app("PBToolbar"), TipoAppOffice::Desconhecido);

        // Nomes amigáveis e flag de suporte
        assert!(TipoAppOffice::Word.e_office());
        assert_eq!(TipoAppOffice::Word.nome(), "Word");
        assert!(TipoAppOffice::Excel.e_office());
        assert_eq!(TipoAppOffice::Excel.nome(), "Excel");
        assert!(TipoAppOffice::PowerPoint.e_office());
        assert_eq!(TipoAppOffice::PowerPoint.nome(), "PowerPoint");
        assert!(TipoAppOffice::Access.e_office());
        assert_eq!(TipoAppOffice::Access.nome(), "Access");
        assert!(TipoAppOffice::Project.e_office());
        assert_eq!(TipoAppOffice::Project.nome(), "Project");
        assert!(TipoAppOffice::Visio.e_office());
        assert_eq!(TipoAppOffice::Visio.nome(), "Visio");
        assert!(TipoAppOffice::Publisher.e_office());
        assert_eq!(TipoAppOffice::Publisher.nome(), "Publisher");

        // Classe desconhecida
        let desc = obter_tipo_app("Notepad");
        assert!(!desc.e_office());
        assert_eq!(desc, TipoAppOffice::Desconhecido);
        assert_eq!(desc.nome(), "Desconhecido");
    }

    #[test]
    fn test_identificadores_menu_contexto_unicos() {
        let ids = [
            IDM_FECHAR,
            IDM_FECHAR_OUTRAS,
            IDM_FECHAR_DIREITA,
            IDM_COPIAR_CAMINHO,
            IDM_ABRIR_PASTA,
            IDM_NOVA_ABA,
            IDM_FECHAR_TODAS,
            IDM_COR_VERDE,
            IDM_COR_AZUL,
            IDM_COR_ROXA,
            IDM_COR_VERMELHA,
            IDM_LIMPAR_COR_ABA,
            IDM_RENOMEAR_ABA,
        ];
        let mut set = std::collections::HashSet::new();
        for &id in &ids {
            assert!(id > 0);
            assert!(set.insert(id), "ID duplicado no menu de contexto: {}", id);
        }
    }

    #[test]
    fn test_limpar_titulo_documento_7_aplicativos() {
        assert_eq!(
            limpar_titulo_documento("Proposta Comercial.docx - Word"),
            "Proposta Comercial.docx"
        );
        assert_eq!(
            limpar_titulo_documento("Planilha Orcamentaria.xlsx - Excel"),
            "Planilha Orcamentaria.xlsx"
        );
        assert_eq!(
            limpar_titulo_documento("Apresentacao.pptx - PowerPoint"),
            "Apresentacao.pptx"
        );
        assert_eq!(
            limpar_titulo_documento("BancoDados.accdb - Access"),
            "BancoDados.accdb"
        );
        assert_eq!(
            limpar_titulo_documento("Cronograma.mpp - Project"),
            "Cronograma.mpp"
        );
        assert_eq!(
            limpar_titulo_documento("Diagrama.vsdx - Visio"),
            "Diagrama.vsdx"
        );
        assert_eq!(
            limpar_titulo_documento("Folheto.pub - Publisher"),
            "Folheto.pub"
        );
        assert_eq!(
            limpar_titulo_documento("Documento Antigo.doc [Modo de Compatibilidade] - Word"),
            "Documento Antigo.doc"
        );
        assert_eq!(
            limpar_titulo_documento("Budget.xlsx [Compatibility Mode] - Excel"),
            "Budget.xlsx"
        );
        assert_eq!(
            limpar_titulo_documento("Pasta1.xlsx - Salvo - Excel"),
            "Pasta1.xlsx"
        );
        assert_eq!(
            limpar_titulo_documento("Relatorio.xlsx [Somente Leitura] - Excel"),
            "Relatorio.xlsx"
        );
        assert_eq!(
            limpar_titulo_documento("Relatorio.docx [Read-Only] - Word"),
            "Relatorio.docx"
        );
        assert_eq!(
            limpar_titulo_documento("Contrato.docx [Modo de Exibição Protegida] - Word"),
            "Contrato.docx"
        );
        assert_eq!(
            limpar_titulo_documento("Rascunho.docx - Não Salvo - Word"),
            "Rascunho.docx"
        );
        assert_eq!(limpar_titulo_documento(""), "Documento");
    }

    #[test]
    fn test_calcular_y_ribbon_com_dpi() {
        let y = calcular_y_ribbon(HWND::default());
        assert!(y >= 100, "Y ribbon deve ser maior que 100: {}", y);
    }

    #[test]
    fn test_calcular_altura_status_bar_default() {
        assert_eq!(calcular_altura_status_bar(HWND::default(), 600), 24);
    }

    #[test]
    fn test_pixel_compativel_com_tema_office() {
        // Modo Claro: aceita fundos neutros claros, rejeita sombra 0x828282 e banner amarelo 0xD6FAFF
        assert!(pixel_compativel_com_tema_office(0x00F3F3F3, false));
        assert!(pixel_compativel_com_tema_office(0x00FFFFFF, false));
        assert!(!pixel_compativel_com_tema_office(0x00828282, false));
        assert!(!pixel_compativel_com_tema_office(0x00D6FAFF, false));
        assert!(!pixel_compativel_com_tema_office(u32::MAX, false));

        // Modo Escuro: aceita cinza escuro / preto, rejeita branco e banner amarelo
        assert!(pixel_compativel_com_tema_office(0x001F1F1F, true));
        assert!(pixel_compativel_com_tema_office(0x00363636, true));
        assert!(!pixel_compativel_com_tema_office(0x00FFFFFF, true));
        assert!(!pixel_compativel_com_tema_office(0x00D6FAFF, true));
    }

    #[test]
    fn test_pode_descarregar_inicial() {
        desativar_gerenciador_global();
        assert!(pode_descarregar());
    }

    #[test]
    fn test_despacho_com_hwnd_invalido_sem_panico() {
        // Assegurar thread safety e ausência de pânico em HWNDs nulos/inválidos
        despachar_timer(HWND::default());
        despachar_size(HWND::default());
        despachar_notify(HWND::default(), LPARAM(0));
        despachar_destroy(HWND::default());
        despachar_inicializar(HWND::default());
        despachar_recarregar(HWND::default());
        despachar_tab_mbutton_up(HWND::default(), 0, 0);
        despachar_tab_rbutton_up(HWND::default(), 0, 0);
        despachar_tab_context_menu(HWND::default(), 0, 0);
        despachar_tab_context_menu_teclado(HWND::default());
        despachar_tab_lbutton_dblclk(HWND::default(), 0, 0);
        despachar_tab_mousewheel(HWND::default(), 120);
        assert!(!despachar_keydown(HWND::default(), 0x09));
    }

    #[test]
    fn test_tratar_mousewheel_e_keydown_sem_panico() {
        let mut manager = TabManager::new();
        // Não deve entrar em pânico mesmo com lista de estados vazia
        manager.tratar_mousewheel(HWND::default(), 120);
        manager.tratar_mousewheel(HWND::default(), -120);
        manager.tratar_lbutton_dblclk(HWND::default(), 10, 10);
        assert!(!manager.tratar_keydown(HWND::default(), 0x09));
        assert!(!manager.tratar_keydown(HWND::default(), b'W' as usize));
        assert!(!manager.tratar_keydown(HWND::default(), b'T' as usize));
    }
}
