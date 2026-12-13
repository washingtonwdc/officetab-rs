#![windows_subsystem = "windows"]
//! Editor moderno em Win32/Fluent Design para as preferências do OfficeTab Rs.

use std::ffi::c_void;
use std::panic::{AssertUnwindSafe, catch_unwind};
use std::sync::Mutex;

use windows::Win32::Foundation::{
    BOOL, COLORREF, FreeLibrary, HINSTANCE, HWND, LPARAM, LRESULT, RECT, WPARAM,
};
use windows::Win32::Graphics::Gdi::{
    BeginPaint, CLEARTYPE_QUALITY, CLIP_DEFAULT_PRECIS, CreateFontW, CreatePen, CreateSolidBrush,
    DEFAULT_CHARSET, DEFAULT_PITCH, DT_CENTER, DT_END_ELLIPSIS, DT_LEFT, DT_NOPREFIX,
    DT_SINGLELINE, DT_VCENTER, DeleteObject, DrawTextW, Ellipse, EndPaint, FW_BOLD, FW_NORMAL,
    FW_SEMIBOLD, FillRect, GetDC, GetDeviceCaps, GetMonitorInfoW, HBRUSH, HDC, HFONT,
    InvalidateRect, LOGPIXELSX, MONITOR_DEFAULTTONEAREST, MONITORINFO, MonitorFromWindow,
    OUT_DEFAULT_PRECIS, PAINTSTRUCT, PS_SOLID, ReleaseDC, RoundRect, SelectObject, SetBkMode,
    SetTextColor, TRANSPARENT,
};
use windows::Win32::System::LibraryLoader::{
    GetModuleFileNameW, GetModuleHandleW, GetProcAddress, LoadLibraryW,
};
use windows::Win32::UI::Controls::Dialogs::{
    GetOpenFileNameW, GetSaveFileNameW, OFN_FILEMUSTEXIST, OFN_HIDEREADONLY, OFN_OVERWRITEPROMPT,
    OFN_PATHMUSTEXIST, OPENFILENAMEW,
};
use windows::Win32::UI::Controls::{
    DRAWITEMSTRUCT, ICC_STANDARD_CLASSES, ICC_WIN95_CLASSES, INITCOMMONCONTROLSEX,
    InitCommonControlsEx, ODS_DISABLED, ODS_SELECTED,
};
use windows::Win32::UI::WindowsAndMessaging::{
    BS_OWNERDRAW, CB_ADDSTRING, CB_GETCURSEL, CB_RESETCONTENT, CB_SETCURSEL, CBN_SELCHANGE,
    CBS_DROPDOWNLIST, CreateWindowExW, DefWindowProcW, DispatchMessageW, ES_NUMBER, EnumWindows,
    GetClassNameW, GetClientRect, GetDlgItem, GetMessageW, GetWindowTextLengthW, GetWindowTextW,
    HICON, HMENU, HWND_TOP, ICON_BIG, ICON_SMALL, IDC_ARROW, IMAGE_ICON, IsDialogMessageW,
    LR_DEFAULTSIZE, LR_LOADFROMFILE, LoadCursorW, LoadImageW, MSG, PostMessageW, PostQuitMessage,
    RegisterClassW, SPI_GETWORKAREA, SW_HIDE, SW_SHOW, SWP_NOACTIVATE, SWP_NOZORDER,
    SYSTEM_PARAMETERS_INFO_UPDATE_FLAGS, SendMessageW, SetWindowPos, SetWindowTextW, ShowWindow,
    SystemParametersInfoW, TranslateMessage, WM_COMMAND, WM_CREATE, WM_CTLCOLORBTN,
    WM_CTLCOLOREDIT, WM_CTLCOLORLISTBOX, WM_CTLCOLORSTATIC, WM_DESTROY, WM_DPICHANGED, WM_DRAWITEM,
    WM_PAINT, WM_SETFONT, WM_SETICON, WNDCLASSW, WS_BORDER, WS_CAPTION, WS_CHILD, WS_MINIMIZEBOX,
    WS_OVERLAPPED, WS_SYSMENU, WS_TABSTOP, WS_VISIBLE,
};
use windows::core::{PCWSTR, w};

use officetab_rs::persistence::{
    OfficeTabConfig, export_config_to_file, import_config_from_file, load_effective_config,
    save_effective_config,
};
use officetab_rs::tab_manager::{OFFICE_WINDOW_CLASSES, WM_OFFICETAB_RECARREGAR};
use officetab_rs::theme::{TabOrientation, TabStyle, Theme};

const CLASS_NAME: PCWSTR = w!("OfficeTabRsModernConfigWindow");

// Dimensões base (96 DPI)
const WIN_W: i32 = 860;
const WIN_H: i32 = 660;
const SIDEBAR_W: i32 = 196;
const CONTENT_X: i32 = SIDEBAR_W + 24;
const CARD_W: i32 = WIN_W - CONTENT_X - 36;

// Navegação lateral
const ID_NAV_GERAL: i32 = 901;
const ID_NAV_APARENCIA: i32 = 902;
const ID_NAV_COMPORTAMENTO: i32 = 903;
const ID_NAV_SOBRE: i32 = 904;
const ID_TOGGLE_DARK_UI: i32 = 905;

// Controles de formulário
const ID_LBL_THEME: i32 = 1000;
const ID_THEME: i32 = 1001;
const ID_LBL_STYLE: i32 = 1002;
const ID_STYLE: i32 = 1003;
const ID_LBL_POSITION: i32 = 1004;
const ID_POSITION: i32 = 1005;
const ID_LBL_HEIGHT: i32 = 1006;
const ID_HEIGHT: i32 = 1007;
const ID_ADAPTIVE: i32 = 1008;

const ID_SHOW_CLOSE: i32 = 1010;
const ID_MULTILINE: i32 = 1011;
const ID_WHEEL_SCROLL: i32 = 1012;
const ID_DRAG_REORDER: i32 = 1013;

// Ações do rodapé
const ID_SAVE: i32 = 1020;
const ID_IMPORT: i32 = 1021;
const ID_EXPORT: i32 = 1022;
const ID_RESET: i32 = 1023;
const ID_CLOSE: i32 = 1024;

#[derive(Clone, Copy, PartialEq, Eq)]
enum Section {
    Geral,
    Aparencia,
    Comportamento,
    Sobre,
}

#[derive(Clone, Copy)]
struct Palette {
    bg_window: u32,
    bg_sidebar: u32,
    bg_card: u32,
    border_card: u32,
    divider: u32,
    text_primary: u32,
    text_secondary: u32,
    accent: u32,
    accent_pressed: u32,
    badge_bg: u32,
    badge_text: u32,
    nav_active_bg: u32,
    btn_sec_bg: u32,
    btn_sec_press: u32,
    btn_sec_border: u32,
    toggle_off_bg: u32,
    toggle_off_border: u32,
    toggle_off_knob: u32,
    input_bg: u32,
    success: u32,
    error: u32,
}

const PALETTE_LIGHT: Palette = Palette {
    bg_window: 0x00F3F3F3,
    bg_sidebar: 0x00ECEEF2,
    bg_card: 0x00FFFFFF,
    border_card: 0x00E0E3E8,
    divider: 0x00E4E6EB,
    text_primary: 0x001A1A1A,
    text_secondary: 0x005C5C5C,
    accent: 0x000067C0,
    accent_pressed: 0x00004C87,
    badge_bg: 0x00E1F0FC,
    badge_text: 0x00005FB8,
    nav_active_bg: 0x00E2E6EC,
    btn_sec_bg: 0x00FBFBFB,
    btn_sec_press: 0x00EAECEF,
    btn_sec_border: 0x00CFD4DC,
    toggle_off_bg: 0x00F4F4F4,
    toggle_off_border: 0x00868686,
    toggle_off_knob: 0x005C5C5C,
    input_bg: 0x00FFFFFF,
    success: 0x00107C10,
    error: 0x00C42B1C,
};

const PALETTE_DARK: Palette = Palette {
    bg_window: 0x00202020,
    bg_sidebar: 0x001B1B1B,
    bg_card: 0x002B2B2B,
    border_card: 0x003A3A3A,
    divider: 0x00333333,
    text_primary: 0x00F5F5F5,
    text_secondary: 0x00B8B8B8,
    accent: 0x004CC2FF,
    accent_pressed: 0x0038B0F0,
    badge_bg: 0x00223A4D,
    badge_text: 0x0074D0FF,
    nav_active_bg: 0x002F2F2F,
    btn_sec_bg: 0x00363636,
    btn_sec_press: 0x00424242,
    btn_sec_border: 0x004A4A4A,
    toggle_off_bg: 0x002D2D2D,
    toggle_off_border: 0x009A9A9A,
    toggle_off_knob: 0x00D0D0D0,
    input_bg: 0x00333333,
    success: 0x006CCB5F,
    error: 0x00FF99A4,
};

#[derive(Clone)]
struct FormState {
    config: OfficeTabConfig,
    section: Section,
    dark_ui: bool,
    adaptive: bool,
    show_close: bool,
    multiline: bool,
    wheel_scroll: bool,
    drag_reorder: bool,
    status_text: String,
    status_error: bool,
}

impl Default for FormState {
    fn default() -> Self {
        Self {
            config: OfficeTabConfig::default(),
            section: Section::Geral,
            dark_ui: false,
            adaptive: false,
            show_close: true,
            multiline: true,
            wheel_scroll: true,
            drag_reorder: true,
            status_text: String::new(),
            status_error: false,
        }
    }
}

struct UiResources {
    dpi: i32,
    font_title: HFONT,
    font_subtitle: HFONT,
    font_section: HFONT,
    font_body: HFONT,
    font_small: HFONT,
    brush_window: HBRUSH,
    brush_sidebar: HBRUSH,
    brush_card: HBRUSH,
    brush_input: HBRUSH,
}

unsafe impl Send for UiResources {}

impl Default for UiResources {
    fn default() -> Self {
        Self {
            dpi: 96,
            font_title: HFONT::default(),
            font_subtitle: HFONT::default(),
            font_section: HFONT::default(),
            font_body: HFONT::default(),
            font_small: HFONT::default(),
            brush_window: HBRUSH::default(),
            brush_sidebar: HBRUSH::default(),
            brush_card: HBRUSH::default(),
            brush_input: HBRUSH::default(),
        }
    }
}

static STATE: Mutex<Option<FormState>> = Mutex::new(None);
static UI_RES: Mutex<Option<UiResources>> = Mutex::new(None);

fn rgb_to_colorref(rgb: u32) -> COLORREF {
    let r = (rgb >> 16) & 0xFF;
    let g = (rgb >> 8) & 0xFF;
    let b = rgb & 0xFF;
    COLORREF((b << 16) | (g << 8) | r)
}

/// Retorna `true` se a cor RGB possuir luminância percebida escura (< 140).
fn cor_e_escura(rgb: u32) -> bool {
    let (r, g, b) = Theme::rgb_to_components(rgb);
    (r as u32 * 299 + g as u32 * 587 + b as u32 * 114) / 1000 < 140
}

fn wide(text: &str) -> Vec<u16> {
    text.encode_utf16().chain(std::iter::once(0)).collect()
}

fn scale(px: i32, dpi: i32) -> i32 {
    (px * dpi + 48) / 96
}

fn current_palette() -> Palette {
    let dark = STATE
        .lock()
        .ok()
        .and_then(|g| g.as_ref().map(|s| s.dark_ui))
        .unwrap_or(false);
    if dark { PALETTE_DARK } else { PALETTE_LIGHT }
}

fn enable_dpi_awareness() {
    unsafe {
        if let Ok(user32) = LoadLibraryW(w!("user32.dll")) {
            if let Some(proc) =
                GetProcAddress(user32, windows::core::s!("SetProcessDpiAwarenessContext"))
            {
                type SetDpiFn = unsafe extern "system" fn(isize) -> i32;
                let func: SetDpiFn = std::mem::transmute(proc);
                let _ = func(-4isize);
            }
            let _ = FreeLibrary(user32);
        }
    }
}

fn apply_dwm_attributes(hwnd: HWND, dark_ui: bool) {
    unsafe {
        if let Ok(dwmapi) = LoadLibraryW(w!("dwmapi.dll")) {
            if let Some(proc) = GetProcAddress(dwmapi, windows::core::s!("DwmSetWindowAttribute")) {
                type DwmSetAttrFn = unsafe extern "system" fn(HWND, u32, *const c_void, u32) -> i32;
                let func: DwmSetAttrFn = std::mem::transmute(proc);
                let round: u32 = 2; // DWMWCP_ROUND
                let _ = func(hwnd, 33, (&round as *const u32).cast(), 4);
                let dark_val: u32 = u32::from(dark_ui);
                let _ = func(hwnd, 20, (&dark_val as *const u32).cast(), 4); // DWMWA_USE_IMMERSIVE_DARK_MODE
                let pal = if dark_ui { PALETTE_DARK } else { PALETTE_LIGHT };
                let cap = rgb_to_colorref(pal.bg_window).0;
                let _ = func(hwnd, 35, (&cap as *const u32).cast(), 4);
                let txt = rgb_to_colorref(pal.text_primary).0;
                let _ = func(hwnd, 36, (&txt as *const u32).cast(), 4);
            }
            let _ = FreeLibrary(dwmapi);
        }
    }
}

/// Callback para notificar todas as janelas do Microsoft Office abertas sobre alteração de configuração.
unsafe extern "system" fn enum_notify_office_callback(hwnd: HWND, _lparam: LPARAM) -> BOOL {
    let mut buf = [0u16; 64];
    let len = unsafe { GetClassNameW(hwnd, &mut buf) };
    if len > 0 {
        let classe = String::from_utf16_lossy(&buf[..len as usize]);
        if OFFICE_WINDOW_CLASSES
            .iter()
            .any(|c| classe.eq_ignore_ascii_case(c))
        {
            unsafe {
                let _ = PostMessageW(hwnd, WM_OFFICETAB_RECARREGAR, WPARAM(0), LPARAM(0));
            }
        }
    }
    BOOL(1)
}

/// Envia `WM_OFFICETAB_RECARREGAR` para todas as instâncias ativas do Office aplicarem as mudanças em tempo real.
fn notify_office_windows() {
    unsafe {
        let _ = EnumWindows(Some(enum_notify_office_callback), LPARAM(0));
    }
}

unsafe fn create_ui_font(dpi: i32, pt_height: i32, weight: i32) -> HFONT {
    unsafe {
        let height = -scale(pt_height, dpi);
        let face = wide("Segoe UI");
        CreateFontW(
            height,
            0,
            0,
            0,
            weight,
            0,
            0,
            0,
            DEFAULT_CHARSET.0 as u32,
            OUT_DEFAULT_PRECIS.0 as u32,
            CLIP_DEFAULT_PRECIS.0 as u32,
            CLEARTYPE_QUALITY.0 as u32,
            DEFAULT_PITCH.0 as u32,
            PCWSTR(face.as_ptr()),
        )
    }
}

unsafe fn rebuild_brushes(res: &mut UiResources, pal: Palette) {
    unsafe {
        for b in [
            res.brush_window,
            res.brush_sidebar,
            res.brush_card,
            res.brush_input,
        ] {
            if !b.is_invalid() {
                let _ = DeleteObject(b);
            }
        }
        res.brush_window = CreateSolidBrush(rgb_to_colorref(pal.bg_window));
        res.brush_sidebar = CreateSolidBrush(rgb_to_colorref(pal.bg_sidebar));
        res.brush_card = CreateSolidBrush(rgb_to_colorref(pal.bg_card));
        res.brush_input = CreateSolidBrush(rgb_to_colorref(pal.input_bg));
    }
}

unsafe fn init_resources(hwnd: HWND, pal: Palette) -> UiResources {
    unsafe {
        let hdc = GetDC(hwnd);
        let dpi = if !hdc.is_invalid() {
            let d = GetDeviceCaps(hdc, LOGPIXELSX);
            let _ = ReleaseDC(hwnd, hdc);
            if d > 0 { d } else { 96 }
        } else {
            96
        };

        let mut res = UiResources {
            dpi,
            font_title: create_ui_font(dpi, 22, FW_BOLD.0 as i32),
            font_subtitle: create_ui_font(dpi, 13, FW_NORMAL.0 as i32),
            font_section: create_ui_font(dpi, 14, FW_SEMIBOLD.0 as i32),
            font_body: create_ui_font(dpi, 13, FW_NORMAL.0 as i32),
            font_small: create_ui_font(dpi, 12, FW_SEMIBOLD.0 as i32),
            ..Default::default()
        };
        rebuild_brushes(&mut res, pal);
        res
    }
}

unsafe fn free_resources(res: &UiResources) {
    unsafe {
        for f in [
            res.font_title,
            res.font_subtitle,
            res.font_section,
            res.font_body,
            res.font_small,
        ] {
            if !f.is_invalid() {
                let _ = DeleteObject(f);
            }
        }
        for b in [
            res.brush_window,
            res.brush_sidebar,
            res.brush_card,
            res.brush_input,
        ] {
            if !b.is_invalid() {
                let _ = DeleteObject(b);
            }
        }
    }
}

struct ControlSpec {
    class: PCWSTR,
    text: String,
    style: u32,
    id: i32,
    bounds: [i32; 4],
    font: HFONT,
}

unsafe fn add_control(parent: HWND, dpi: i32, spec: ControlSpec) -> HWND {
    unsafe {
        let text_w = wide(&spec.text);
        let hwnd = CreateWindowExW(
            Default::default(),
            spec.class,
            PCWSTR(text_w.as_ptr()),
            windows::Win32::UI::WindowsAndMessaging::WINDOW_STYLE(spec.style),
            scale(spec.bounds[0], dpi),
            scale(spec.bounds[1], dpi),
            scale(spec.bounds[2], dpi),
            scale(spec.bounds[3], dpi),
            parent,
            HMENU(spec.id as usize as *mut _),
            None,
            None,
        )
        .unwrap_or_default();

        if !hwnd.is_invalid() && !spec.font.is_invalid() {
            let _ = SendMessageW(hwnd, WM_SETFONT, WPARAM(spec.font.0 as usize), LPARAM(1));
        }
        hwnd
    }
}

fn style_labels() -> [(&'static str, TabStyle); 5] {
    [
        ("Chrome (Arredondado)", TabStyle::Chrome),
        ("Fluent (Windows 11)", TabStyle::Edge),
        ("Glass 3D (Vidro Fosco)", TabStyle::RightAngle),
        ("Clássico (Retangular)", TabStyle::LeftRounded),
        ("Minimalista (Linha Inferior)", TabStyle::RightRounded),
    ]
}

fn position_labels() -> [(&'static str, u32); 4] {
    [
        ("Superior (Topo)", 0),
        ("Inferior (Base)", 1),
        ("Esquerda", 2),
        ("Direita", 3),
    ]
}

fn set_status(hwnd: HWND, text: &str, is_error: bool) {
    if let Ok(mut st) = STATE.lock()
        && let Some(s) = st.as_mut()
    {
        s.status_text = text.to_string();
        s.status_error = is_error;
    }
    unsafe {
        let _ = InvalidateRect(hwnd, None, false);
    }
}

unsafe fn update_section_visibility(hwnd: HWND, section: Section) {
    unsafe {
        let show_appearance = matches!(section, Section::Geral | Section::Aparencia);
        let show_behavior = matches!(section, Section::Geral | Section::Comportamento);

        let appearance_ids = [
            ID_LBL_THEME,
            ID_THEME,
            ID_LBL_STYLE,
            ID_STYLE,
            ID_LBL_POSITION,
            ID_POSITION,
            ID_LBL_HEIGHT,
            ID_HEIGHT,
            ID_ADAPTIVE,
        ];
        let behavior_ids = [
            ID_SHOW_CLOSE,
            ID_MULTILINE,
            ID_WHEEL_SCROLL,
            ID_DRAG_REORDER,
        ];

        for id in appearance_ids {
            if let Ok(ctrl) = GetDlgItem(hwnd, id) {
                let _ = ShowWindow(ctrl, if show_appearance { SW_SHOW } else { SW_HIDE });
            }
        }
        for id in behavior_ids {
            if let Ok(ctrl) = GetDlgItem(hwnd, id) {
                let _ = ShowWindow(ctrl, if show_behavior { SW_SHOW } else { SW_HIDE });
            }
        }

        // Reposiciona os controles de comportamento quando estiver na aba Comportamento
        if let Ok(guard) = UI_RES.lock()
            && let Some(res) = guard.as_ref()
        {
            let dpi = res.dpi;
            let base_y = if section == Section::Comportamento {
                206
            } else {
                410
            };
            let positions = [
                (ID_SHOW_CLOSE, CONTENT_X + 16, base_y, 280, 28),
                (ID_MULTILINE, CONTENT_X + 314, base_y, 270, 28),
                (ID_WHEEL_SCROLL, CONTENT_X + 16, base_y + 38, 280, 28),
                (ID_DRAG_REORDER, CONTENT_X + 314, base_y + 38, 270, 28),
            ];
            for (id, x, y, w, h) in positions {
                if let Ok(ctrl) = GetDlgItem(hwnd, id) {
                    let _ = SetWindowPos(
                        ctrl,
                        HWND_TOP,
                        scale(x, dpi),
                        scale(y, dpi),
                        scale(w, dpi),
                        scale(h, dpi),
                        SWP_NOZORDER,
                    );
                }
            }
        }

        let _ = InvalidateRect(hwnd, None, true);
    }
}

unsafe fn populate_form(hwnd: HWND, config: &OfficeTabConfig) {
    unsafe {
        let combo_theme = GetDlgItem(hwnd, ID_THEME).unwrap_or_default();
        let _ = SendMessageW(combo_theme, CB_RESETCONTENT, WPARAM(0), LPARAM(0));
        let presets = Theme::presets();
        for preset in &presets {
            let label = wide(&preset.name);
            let _ = SendMessageW(combo_theme, CB_ADDSTRING, WPARAM(0), LPARAM(label.as_ptr() as isize));
        }
        let selected_theme = presets
            .iter()
            .position(|t| t.name.eq_ignore_ascii_case(&config.theme.name))
            .unwrap_or(0);
        let _ = SendMessageW(combo_theme, CB_SETCURSEL, WPARAM(selected_theme), LPARAM(0));

        let combo_style = GetDlgItem(hwnd, ID_STYLE).unwrap_or_default();
        let _ = SendMessageW(combo_style, CB_RESETCONTENT, WPARAM(0), LPARAM(0));
        let styles = style_labels();
        for (label, _) in &styles {
            let w = wide(label);
            let _ = SendMessageW(combo_style, CB_ADDSTRING, WPARAM(0), LPARAM(w.as_ptr() as isize));
        }
        let selected_style = styles
            .iter()
            .position(|(_, s)| *s == config.theme.style)
            .unwrap_or(0);
        let _ = SendMessageW(combo_style, CB_SETCURSEL, WPARAM(selected_style), LPARAM(0));

        let combo_pos = GetDlgItem(hwnd, ID_POSITION).unwrap_or_default();
        let _ = SendMessageW(combo_pos, CB_RESETCONTENT, WPARAM(0), LPARAM(0));
        let positions = position_labels();
        for (label, _) in &positions {
            let w = wide(label);
            let _ = SendMessageW(combo_pos, CB_ADDSTRING, WPARAM(0), LPARAM(w.as_ptr() as isize));
        }
        let selected_pos = positions
            .iter()
            .position(|(_, p)| *p == config.general.tab_position)
            .unwrap_or(0);
        let _ = SendMessageW(combo_pos, CB_SETCURSEL, WPARAM(selected_pos), LPARAM(0));

        let height = wide(&config.general.tab_bar_height.to_string());
        let _ = SetWindowTextW(GetDlgItem(hwnd, ID_HEIGHT).unwrap_or_default(), PCWSTR(height.as_ptr()));

        if let Ok(mut guard) = STATE.lock()
            && let Some(st) = guard.as_mut()
        {
            st.adaptive = config.general.adaptive_theme_by_app;
            st.show_close = config.general.show_close_button;
            st.multiline = config.general.multiline_tabs;
            st.wheel_scroll = config.general.mouse_wheel_scroll;
            st.drag_reorder = config.general.drag_drop_reorder;
        }
        let _ = InvalidateRect(hwnd, None, false);
    }
}

unsafe fn read_form_into_config(hwnd: HWND) -> Result<OfficeTabConfig, String> {
    unsafe {
        let height_hwnd = GetDlgItem(hwnd, ID_HEIGHT).unwrap_or_default();
        let length = GetWindowTextLengthW(height_hwnd).max(0) as usize;
        let mut value = vec![0u16; length + 1];
        GetWindowTextW(height_hwnd, &mut value);
        let height = String::from_utf16_lossy(&value[..length])
            .trim()
            .parse::<i32>()
            .map_err(|_| "A altura da barra deve ser um número inteiro.".to_string())?;
        if !(20..=64).contains(&height) {
            return Err("A altura da barra deve estar entre 20 e 64 px.".to_string());
        }

        let selected_theme = SendMessageW(
            GetDlgItem(hwnd, ID_THEME).unwrap_or_default(),
            CB_GETCURSEL,
            WPARAM(0),
            LPARAM(0),
        )
        .0;
        let presets = Theme::presets();
        let mut theme = presets
            .get(selected_theme.max(0) as usize)
            .cloned()
            .ok_or_else(|| "Selecione um tema válido.".to_string())?;

        let selected_style = SendMessageW(
            GetDlgItem(hwnd, ID_STYLE).unwrap_or_default(),
            CB_GETCURSEL,
            WPARAM(0),
            LPARAM(0),
        )
        .0;
        if let Some((_, style)) = style_labels().get(selected_style.max(0) as usize) {
            theme.style = *style;
        }

        let selected_pos = SendMessageW(
            GetDlgItem(hwnd, ID_POSITION).unwrap_or_default(),
            CB_GETCURSEL,
            WPARAM(0),
            LPARAM(0),
        )
        .0;
        let pos_val = position_labels()
            .get(selected_pos.max(0) as usize)
            .map(|(_, v)| *v)
            .unwrap_or(0);
        theme.orientation = TabOrientation::from_u32(pos_val);

        let mut guard = STATE
            .lock()
            .map_err(|_| "Estado interno bloqueado.".to_string())?;
        let st = guard
            .as_mut()
            .ok_or_else(|| "Estado não inicializado.".to_string())?;

        st.config.general.tab_bar_height = height;
        st.config.general.tab_position = pos_val;
        st.config.general.adaptive_theme_by_app = st.adaptive;
        st.config.general.show_close_button = st.show_close;
        st.config.general.multiline_tabs = st.multiline;
        st.config.general.mouse_wheel_scroll = st.wheel_scroll;
        st.config.general.drag_drop_reorder = st.drag_reorder;

        theme.show_close_button = st.show_close;
        theme.multiline = st.multiline;
        theme.tab_height = height;
        st.config.theme = theme;
        Ok(st.config.clone())
    }
}

unsafe fn current_preview_theme(hwnd: HWND) -> (Theme, bool) {
    unsafe {
        let selected_theme = SendMessageW(
            GetDlgItem(hwnd, ID_THEME).unwrap_or_default(),
            CB_GETCURSEL,
            WPARAM(0),
            LPARAM(0),
        )
        .0;
        let presets = Theme::presets();
        let mut theme = presets
            .get(selected_theme.max(0) as usize)
            .cloned()
            .unwrap_or_default();

        let selected_style = SendMessageW(
            GetDlgItem(hwnd, ID_STYLE).unwrap_or_default(),
            CB_GETCURSEL,
            WPARAM(0),
            LPARAM(0),
        )
        .0;
        if let Some((_, style)) = style_labels().get(selected_style.max(0) as usize) {
            theme.style = *style;
        }
        let (show_close, adaptive) = STATE
            .lock()
            .ok()
            .and_then(|g| g.as_ref().map(|s| (s.show_close, s.adaptive)))
            .unwrap_or((true, false));

        if adaptive || theme.name.eq_ignore_ascii_case("Light") {
            // Reflete a paleta adaptativa do Word na pré-visualização quando habilitada
            theme.bar_background = 0x00F5F6F8;
            theme.inactive_tab_bg = 0x00CDD4DE;
            theme.inactive_tab_text = 0x001B1A19;
            theme.active_tab_bg = 0x00185ABD;
            theme.active_tab_text = 0x00FFFFFF;
            theme.tab_border = 0x008DA9D4;
            theme.custom_accent_color = Some(0x00185ABD);
        }
        (theme, show_close)
    }
}

unsafe fn choose_json_file(hwnd: HWND, save: bool) -> Option<std::path::PathBuf> {
    let mut file = vec![0u16; 32768];
    let filter = wide("Configuração JSON (*.json)\0*.json\0Todos os arquivos\0*.*\0");
    let mut dialog = OPENFILENAMEW {
        lStructSize: std::mem::size_of::<OPENFILENAMEW>() as u32,
        hwndOwner: hwnd,
        lpstrFilter: PCWSTR(filter.as_ptr()),
        lpstrFile: windows::core::PWSTR(file.as_mut_ptr()),
        nMaxFile: file.len() as u32,
        Flags: if save {
            OFN_OVERWRITEPROMPT | OFN_PATHMUSTEXIST | OFN_HIDEREADONLY
        } else {
            OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST | OFN_HIDEREADONLY
        },
        ..Default::default()
    };
    let accepted = unsafe {
        if save {
            GetSaveFileNameW(&mut dialog).as_bool()
        } else {
            GetOpenFileNameW(&mut dialog).as_bool()
        }
    };
    if !accepted {
        return None;
    }
    let length = file.iter().position(|u| *u == 0).unwrap_or(file.len());
    Some(std::path::PathBuf::from(String::from_utf16_lossy(&file[..length])))
}

unsafe fn draw_card(hdc: HDC, dpi: i32, pal: Palette, left: i32, top: i32, width: i32, height: i32) {
    unsafe {
        let pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(pal.border_card));
        let brush = CreateSolidBrush(rgb_to_colorref(pal.bg_card));
        let op = SelectObject(hdc, pen);
        let ob = SelectObject(hdc, brush);
        let r = scale(10, dpi);
        let _ = RoundRect(
            hdc,
            scale(left, dpi),
            scale(top, dpi),
            scale(left + width, dpi),
            scale(top + height, dpi),
            r,
            r,
        );
        SelectObject(hdc, op);
        SelectObject(hdc, ob);
        let _ = DeleteObject(pen);
        let _ = DeleteObject(brush);
    }
}

unsafe fn draw_text_rect(hdc: HDC, text: &str, font: HFONT, color: u32, rect: RECT, flags: u32) {
    unsafe {
        let old_font = SelectObject(hdc, font);
        SetTextColor(hdc, rgb_to_colorref(color));
        SetBkMode(hdc, TRANSPARENT);
        let mut w = wide(text);
        let mut r = rect;
        let _ = DrawTextW(
            hdc,
            &mut w,
            &mut r,
            windows::Win32::Graphics::Gdi::DRAW_TEXT_FORMAT(flags | DT_NOPREFIX.0),
        );
        SelectObject(hdc, old_font);
    }
}

unsafe fn draw_tab_preview(hwnd: HWND, hdc: HDC, res: &UiResources, pal: Palette) {
    unsafe {
        let dpi = res.dpi;
        let (theme, show_close) = current_preview_theme(hwnd);

        draw_card(hdc, dpi, pal, CONTENT_X, 74, CARD_W, 88);

        draw_text_rect(
            hdc,
            "Pré-visualização ao vivo",
            res.font_small,
            pal.text_secondary,
            RECT {
                left: scale(CONTENT_X + 16, dpi),
                top: scale(82, dpi),
                right: scale(CONTENT_X + 300, dpi),
                bottom: scale(100, dpi),
            },
            (DT_LEFT | DT_VCENTER | DT_SINGLELINE).0,
        );

        let bar_rect = RECT {
            left: scale(CONTENT_X + 16, dpi),
            top: scale(104, dpi),
            right: scale(CONTENT_X + CARD_W - 16, dpi),
            bottom: scale(138, dpi),
        };
        let bar_brush = CreateSolidBrush(rgb_to_colorref(theme.bar_background));
        let bar_pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(theme.tab_border));
        let op = SelectObject(hdc, bar_pen);
        let ob = SelectObject(hdc, bar_brush);
        let _ = RoundRect(
            hdc,
            bar_rect.left,
            bar_rect.top,
            bar_rect.right,
            bar_rect.bottom,
            scale(6, dpi),
            scale(6, dpi),
        );
        SelectObject(hdc, op);
        SelectObject(hdc, ob);
        let _ = DeleteObject(bar_brush);
        let _ = DeleteObject(bar_pen);

        let tabs = [
            ("Relatório.docx", true),
            ("Orçamento.xlsx", false),
            ("Projeto.pptx", false),
        ];

        let mut x = scale(CONTENT_X + 24, dpi);
        let tab_w = scale(174, dpi);
        let tab_top = scale(108, dpi);
        let tab_bottom = scale(134, dpi);
        let accent_col = theme.custom_accent_color.unwrap_or(pal.accent);
        let tema_escuro = cor_e_escura(theme.bar_background);
        let line_accent = if tema_escuro && cor_e_escura(accent_col) {
            0x00FFFFFF
        } else {
            accent_col
        };

        for (idx, (title, active)) in tabs.iter().enumerate() {
            let bg = if *active { theme.active_tab_bg } else { theme.inactive_tab_bg };
            let tem_caixa = match theme.style {
                TabStyle::Chrome | TabStyle::Edge => *active,
                TabStyle::RightAngle | TabStyle::LeftRounded => true,
                TabStyle::RightRounded => false,
            };
            let fg = if !tem_caixa {
                // Texto desenhado diretamente sobre bar_background: garante alto contraste
                if tema_escuro {
                    if *active { 0x00FFFFFF } else { 0x00E6EAEF }
                } else if *active {
                    0x001A1A1A
                } else {
                    0x00444746
                }
            } else if *active {
                theme.active_tab_text
            } else {
                theme.inactive_tab_text
            };

            match theme.style {
                TabStyle::Chrome => {
                    if *active {
                        let r = scale(8, dpi);
                        let t_brush = CreateSolidBrush(rgb_to_colorref(bg));
                        let t_pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(theme.tab_border));
                        let op = SelectObject(hdc, t_pen);
                        let ob = SelectObject(hdc, t_brush);
                        let _ = RoundRect(hdc, x, tab_top, x + tab_w, tab_bottom + scale(4, dpi), r, r);
                        SelectObject(hdc, op);
                        SelectObject(hdc, ob);
                        let _ = DeleteObject(t_brush);
                        let _ = DeleteObject(t_pen);
                    } else if idx < tabs.len() - 1 {
                        let div_pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(theme.tab_border));
                        let op = SelectObject(hdc, div_pen);
                        let _ = RoundRect(
                            hdc,
                            x + tab_w + scale(2, dpi),
                            tab_top + scale(5, dpi),
                            x + tab_w + scale(3, dpi),
                            tab_bottom - scale(5, dpi),
                            0,
                            0,
                        );
                        SelectObject(hdc, op);
                        let _ = DeleteObject(div_pen);
                    }
                }
                TabStyle::Edge => {
                    // Fluent (Windows 11)
                    if *active {
                        let r = scale(8, dpi);
                        let sh_col = Theme::darken(theme.bar_background, 0.12);
                        let sh_pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(sh_col));
                        let sh_brush = CreateSolidBrush(rgb_to_colorref(sh_col));
                        let op = SelectObject(hdc, sh_pen);
                        let ob = SelectObject(hdc, sh_brush);
                        let _ = RoundRect(hdc, x + 1, tab_top + 2, x + tab_w - 1, tab_bottom + 1, r, r);
                        SelectObject(hdc, op);
                        SelectObject(hdc, ob);
                        let _ = DeleteObject(sh_brush);
                        let _ = DeleteObject(sh_pen);

                        let t_brush = CreateSolidBrush(rgb_to_colorref(bg));
                        let t_pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(theme.tab_border));
                        let op = SelectObject(hdc, t_pen);
                        let ob = SelectObject(hdc, t_brush);
                        let _ = RoundRect(hdc, x, tab_top, x + tab_w, tab_bottom - 1, r, r);
                        SelectObject(hdc, op);
                        SelectObject(hdc, ob);
                        let _ = DeleteObject(t_brush);
                        let _ = DeleteObject(t_pen);
                    } else if idx < tabs.len() - 1 {
                        let div_pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(theme.tab_border));
                        let op = SelectObject(hdc, div_pen);
                        let _ = RoundRect(
                            hdc,
                            x + tab_w + scale(2, dpi),
                            tab_top + scale(5, dpi),
                            x + tab_w + scale(3, dpi),
                            tab_bottom - scale(5, dpi),
                            0,
                            0,
                        );
                        SelectObject(hdc, op);
                        let _ = DeleteObject(div_pen);
                    }
                }
                TabStyle::RightAngle => {
                    // Glass 3D (Vidro Fosco): usa cores reais do tema com adaptação claro/escuro
                    let r = scale(7, dpi);
                    let glass_bg = if tema_escuro {
                        if *active {
                            Theme::interpolate_color(bg, accent_col, 0.25)
                        } else {
                            Theme::lighten(bg, 0.08)
                        }
                    } else if *active {
                        Theme::interpolate_color(accent_col, 0x00FFFFFF, 0.86)
                    } else {
                        Theme::interpolate_color(bg, 0x00FFFFFF, 0.35)
                    };
                    let glass_border = if *active {
                        if tema_escuro {
                            accent_col
                        } else {
                            Theme::interpolate_color(accent_col, 0x00FFFFFF, 0.55)
                        }
                    } else {
                        theme.tab_border
                    };
                    let t_brush = CreateSolidBrush(rgb_to_colorref(glass_bg));
                    let t_pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(glass_border));
                    let op = SelectObject(hdc, t_pen);
                    let ob = SelectObject(hdc, t_brush);
                    let _ = RoundRect(hdc, x, tab_top, x + tab_w, tab_bottom, r, r);
                    SelectObject(hdc, op);
                    SelectObject(hdc, ob);
                    let _ = DeleteObject(t_brush);
                    let _ = DeleteObject(t_pen);
                }
                TabStyle::LeftRounded => {
                    // Clássico (Retangular)
                    let t_brush = CreateSolidBrush(rgb_to_colorref(bg));
                    let t_pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(theme.tab_border));
                    let op = SelectObject(hdc, t_pen);
                    let ob = SelectObject(hdc, t_brush);
                    let _ = RoundRect(hdc, x, tab_top, x + tab_w, tab_bottom, 0, 0);
                    SelectObject(hdc, op);
                    SelectObject(hdc, ob);
                    let _ = DeleteObject(t_brush);
                    let _ = DeleteObject(t_pen);
                    if *active {
                        let classic_accent = if cor_e_escura(bg) && cor_e_escura(accent_col) {
                            0x00FFFFFF
                        } else {
                            accent_col
                        };
                        let top_brush = CreateSolidBrush(rgb_to_colorref(classic_accent));
                        let _ = FillRect(
                            hdc,
                            &RECT {
                                left: x,
                                top: tab_top,
                                right: x + tab_w,
                                bottom: tab_top + scale(3, dpi),
                            },
                            top_brush,
                        );
                        let _ = DeleteObject(top_brush);
                    }
                }
                TabStyle::RightRounded => {
                    // Minimalista (Linha Inferior)
                    if *active {
                        let line_pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(line_accent));
                        let line_brush = CreateSolidBrush(rgb_to_colorref(line_accent));
                        let op = SelectObject(hdc, line_pen);
                        let ob = SelectObject(hdc, line_brush);
                        let _ = RoundRect(
                            hdc,
                            x + scale(4, dpi),
                            tab_bottom - scale(3, dpi),
                            x + tab_w - scale(4, dpi),
                            tab_bottom,
                            scale(2, dpi),
                            scale(2, dpi),
                        );
                        SelectObject(hdc, op);
                        SelectObject(hdc, ob);
                        let _ = DeleteObject(line_brush);
                        let _ = DeleteObject(line_pen);
                    }
                }
            }

            draw_text_rect(
                hdc,
                title,
                res.font_small,
                fg,
                RECT {
                    left: x + scale(10, dpi),
                    top: tab_top,
                    right: x + tab_w - scale(if show_close { 24 } else { 10 }, dpi),
                    bottom: tab_bottom,
                },
                (DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS).0,
            );

            if show_close {
                draw_text_rect(
                    hdc,
                    "×",
                    res.font_small,
                    fg,
                    RECT {
                        left: x + tab_w - scale(22, dpi),
                        top: tab_top,
                        right: x + tab_w - scale(6, dpi),
                        bottom: tab_bottom,
                    },
                    (DT_CENTER | DT_VCENTER | DT_SINGLELINE).0,
                );
            }

            x += tab_w + scale(6, dpi);
        }

        draw_text_rect(
            hdc,
            "Word — Relatório.docx",
            res.font_small,
            pal.text_secondary,
            RECT {
                left: scale(CONTENT_X + 16, dpi),
                top: scale(140, dpi),
                right: scale(CONTENT_X + 320, dpi),
                bottom: scale(158, dpi),
            },
            (DT_LEFT | DT_VCENTER | DT_SINGLELINE).0,
        );
    }
}

unsafe fn draw_toggle_switch(dis: &DRAWITEMSTRUCT, res: &UiResources, pal: Palette, checked: bool) {
    unsafe {
        let hdc = dis.hDC;
        let rc = dis.rcItem;
        let dpi = res.dpi;

        FillRect(hdc, &rc, res.brush_card);

        let track_w = scale(38, dpi);
        let track_h = scale(20, dpi);
        let track_x = rc.left + scale(2, dpi);
        let track_y = rc.top + (rc.bottom - rc.top - track_h) / 2;

        let (bg, border, knob_col) = if checked {
            (pal.accent, pal.accent, 0x00FFFFFF)
        } else {
            (pal.toggle_off_bg, pal.toggle_off_border, pal.toggle_off_knob)
        };

        let pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(border));
        let brush = CreateSolidBrush(rgb_to_colorref(bg));
        let op = SelectObject(hdc, pen);
        let ob = SelectObject(hdc, brush);
        let _ = RoundRect(
            hdc,
            track_x,
            track_y,
            track_x + track_w,
            track_y + track_h,
            track_h,
            track_h,
        );
        SelectObject(hdc, op);
        SelectObject(hdc, ob);
        let _ = DeleteObject(pen);
        let _ = DeleteObject(brush);

        let knob_d = scale(12, dpi);
        let knob_y = track_y + (track_h - knob_d) / 2;
        let knob_x = if checked {
            track_x + track_w - knob_d - scale(4, dpi)
        } else {
            track_x + scale(4, dpi)
        };

        let k_pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(knob_col));
        let k_brush = CreateSolidBrush(rgb_to_colorref(knob_col));
        let op2 = SelectObject(hdc, k_pen);
        let ob2 = SelectObject(hdc, k_brush);
        let _ = Ellipse(hdc, knob_x, knob_y, knob_x + knob_d, knob_y + knob_d);
        SelectObject(hdc, op2);
        SelectObject(hdc, ob2);
        let _ = DeleteObject(k_pen);
        let _ = DeleteObject(k_brush);

        let len = GetWindowTextLengthW(dis.hwndItem).max(0) as usize;
        let mut buf = vec![0u16; len + 1];
        GetWindowTextW(dis.hwndItem, &mut buf);
        let text = String::from_utf16_lossy(&buf[..len]);

        draw_text_rect(
            hdc,
            &text,
            res.font_body,
            pal.text_primary,
            RECT {
                left: track_x + track_w + scale(10, dpi),
                top: rc.top,
                right: rc.right,
                bottom: rc.bottom,
            },
            (DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS).0,
        );
    }
}

unsafe fn draw_nav_button(dis: &DRAWITEMSTRUCT, res: &UiResources, pal: Palette, active: bool) {
    unsafe {
        let hdc = dis.hDC;
        let rc = dis.rcItem;
        let dpi = res.dpi;
        let pressed = (dis.itemState.0 & ODS_SELECTED.0) != 0;

        FillRect(hdc, &rc, res.brush_sidebar);

        if active || pressed {
            let bg = if active { pal.nav_active_bg } else { pal.btn_sec_press };
            let pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(bg));
            let brush = CreateSolidBrush(rgb_to_colorref(bg));
            let op = SelectObject(hdc, pen);
            let ob = SelectObject(hdc, brush);
            let r = scale(6, dpi);
            let _ = RoundRect(hdc, rc.left, rc.top, rc.right, rc.bottom, r, r);
            SelectObject(hdc, op);
            SelectObject(hdc, ob);
            let _ = DeleteObject(pen);
            let _ = DeleteObject(brush);
        }

        if active {
            let pill_pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(pal.accent));
            let pill_brush = CreateSolidBrush(rgb_to_colorref(pal.accent));
            let op = SelectObject(hdc, pill_pen);
            let ob = SelectObject(hdc, pill_brush);
            let pw = scale(3, dpi);
            let py = rc.top + scale(8, dpi);
            let pb = rc.bottom - scale(8, dpi);
            let _ = RoundRect(hdc, rc.left + scale(2, dpi), py, rc.left + scale(2, dpi) + pw, pb, pw, pw);
            SelectObject(hdc, op);
            SelectObject(hdc, ob);
            let _ = DeleteObject(pill_pen);
            let _ = DeleteObject(pill_brush);
        }

        let len = GetWindowTextLengthW(dis.hwndItem).max(0) as usize;
        let mut buf = vec![0u16; len + 1];
        GetWindowTextW(dis.hwndItem, &mut buf);
        let text = String::from_utf16_lossy(&buf[..len]);

        draw_text_rect(
            hdc,
            &text,
            if active { res.font_section } else { res.font_body },
            pal.text_primary,
            RECT {
                left: rc.left + scale(14, dpi),
                top: rc.top,
                right: rc.right - scale(8, dpi),
                bottom: rc.bottom,
            },
            (DT_LEFT | DT_VCENTER | DT_SINGLELINE).0,
        );
    }
}

unsafe fn draw_action_button(dis: &DRAWITEMSTRUCT, res: &UiResources, pal: Palette) {
    unsafe {
        let hdc = dis.hDC;
        let rc = dis.rcItem;
        let id = dis.CtlID as i32;
        let is_primary = id == ID_SAVE;
        let is_pressed = (dis.itemState.0 & ODS_SELECTED.0) != 0;
        let is_disabled = (dis.itemState.0 & ODS_DISABLED.0) != 0;

        let (bg, border, fg) = if is_primary {
            let bg = if is_pressed { pal.accent_pressed } else { pal.accent };
            let fg = if pal.accent == PALETTE_DARK.accent { 0x00111111 } else { 0x00FFFFFF };
            (bg, bg, fg)
        } else {
            let bg = if is_pressed { pal.btn_sec_press } else { pal.btn_sec_bg };
            let fg = if is_disabled { pal.text_secondary } else { pal.text_primary };
            (bg, pal.btn_sec_border, fg)
        };

        FillRect(hdc, &rc, res.brush_window);

        let pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(border));
        let brush = CreateSolidBrush(rgb_to_colorref(bg));
        let op = SelectObject(hdc, pen);
        let ob = SelectObject(hdc, brush);
        let r = scale(6, res.dpi);
        let _ = RoundRect(hdc, rc.left, rc.top, rc.right, rc.bottom, r, r);
        SelectObject(hdc, op);
        SelectObject(hdc, ob);
        let _ = DeleteObject(pen);
        let _ = DeleteObject(brush);

        let len = GetWindowTextLengthW(dis.hwndItem).max(0) as usize;
        let mut buf = vec![0u16; len + 1];
        GetWindowTextW(dis.hwndItem, &mut buf);
        let text = String::from_utf16_lossy(&buf[..len]);

        draw_text_rect(
            hdc,
            &text,
            if is_primary { res.font_section } else { res.font_body },
            fg,
            rc,
            (DT_CENTER | DT_VCENTER | DT_SINGLELINE).0,
        );
    }
}

unsafe fn paint_window(hwnd: HWND) {
    unsafe {
        let mut ps = PAINTSTRUCT::default();
        let hdc = BeginPaint(hwnd, &mut ps);
        if hdc.is_invalid() {
            return;
        }

        let pal = current_palette();
        let (section, status_text, status_error) = STATE
            .lock()
            .ok()
            .and_then(|g| {
                g.as_ref()
                    .map(|s| (s.section, s.status_text.clone(), s.status_error))
            })
            .unwrap_or((Section::Geral, String::new(), false));

        if let Ok(guard) = UI_RES.lock()
            && let Some(res) = guard.as_ref()
        {
            let dpi = res.dpi;
            let mut client = RECT::default();
            let _ = GetClientRect(hwnd, &mut client);
            FillRect(hdc, &client, res.brush_window);

            // Sidebar fundo + divisor vertical
            let sb_rect = RECT {
                left: 0,
                top: 0,
                right: scale(SIDEBAR_W, dpi),
                bottom: client.bottom,
            };
            FillRect(hdc, &sb_rect, res.brush_sidebar);

            let div_brush = CreateSolidBrush(rgb_to_colorref(pal.divider));
            let div_rect = RECT {
                left: scale(SIDEBAR_W, dpi),
                top: 0,
                right: scale(SIDEBAR_W + 1, dpi),
                bottom: client.bottom,
            };
            FillRect(hdc, &div_rect, div_brush);
            let _ = DeleteObject(div_brush);

            // Título na sidebar
            draw_text_rect(
                hdc,
                "Configurações",
                res.font_small,
                pal.text_secondary,
                RECT {
                    left: scale(18, dpi),
                    top: scale(18, dpi),
                    right: scale(SIDEBAR_W - 12, dpi),
                    bottom: scale(38, dpi),
                },
                (DT_LEFT | DT_VCENTER | DT_SINGLELINE).0,
            );

            // Cabeçalho principal
            draw_text_rect(
                hdc,
                "OfficeTab Rs",
                res.font_title,
                pal.text_primary,
                RECT {
                    left: scale(CONTENT_X, dpi),
                    top: scale(14, dpi),
                    right: scale(CONTENT_X + 160, dpi),
                    bottom: scale(44, dpi),
                },
                (DT_LEFT | DT_VCENTER | DT_SINGLELINE).0,
            );

            // Badge de versão
            let b_pen = CreatePen(PS_SOLID, 1, rgb_to_colorref(pal.badge_bg));
            let b_brush = CreateSolidBrush(rgb_to_colorref(pal.badge_bg));
            let op = SelectObject(hdc, b_pen);
            let ob = SelectObject(hdc, b_brush);
            let _ = RoundRect(
                hdc,
                scale(CONTENT_X + 146, dpi),
                scale(20, dpi),
                scale(CONTENT_X + 208, dpi),
                scale(40, dpi),
                scale(10, dpi),
                scale(10, dpi),
            );
            SelectObject(hdc, op);
            SelectObject(hdc, ob);
            let _ = DeleteObject(b_pen);
            let _ = DeleteObject(b_brush);

            draw_text_rect(
                hdc,
                concat!("v", env!("CARGO_PKG_VERSION")),
                res.font_small,
                pal.badge_text,
                RECT {
                    left: scale(CONTENT_X + 146, dpi),
                    top: scale(20, dpi),
                    right: scale(CONTENT_X + 208, dpi),
                    bottom: scale(40, dpi),
                },
                (DT_CENTER | DT_VCENTER | DT_SINGLELINE).0,
            );

            draw_text_rect(
                hdc,
                "Personalize a aparência e o comportamento das abas no Microsoft Office",
                res.font_subtitle,
                pal.text_secondary,
                RECT {
                    left: scale(CONTENT_X, dpi),
                    top: scale(44, dpi),
                    right: scale(CONTENT_X + CARD_W, dpi),
                    bottom: scale(66, dpi),
                },
                (DT_LEFT | DT_VCENTER | DT_SINGLELINE).0,
            );

            // Conteúdo por seção
            if section != Section::Sobre {
                draw_tab_preview(hwnd, hdc, res, pal);
            }

            if matches!(section, Section::Geral | Section::Aparencia) {
                draw_card(hdc, dpi, pal, CONTENT_X, 174, CARD_W, 182);
                draw_text_rect(
                    hdc,
                    "Aparência e Tema",
                    res.font_section,
                    pal.text_primary,
                    RECT {
                        left: scale(CONTENT_X + 16, dpi),
                        top: scale(184, dpi),
                        right: scale(CONTENT_X + 300, dpi),
                        bottom: scale(206, dpi),
                    },
                    (DT_LEFT | DT_VCENTER | DT_SINGLELINE).0,
                );
            }

            if matches!(section, Section::Geral | Section::Comportamento) {
                let card_y = if section == Section::Comportamento { 174 } else { 368 };
                draw_card(hdc, dpi, pal, CONTENT_X, card_y, CARD_W, 128);
                draw_text_rect(
                    hdc,
                    "Comportamento das Abas",
                    res.font_section,
                    pal.text_primary,
                    RECT {
                        left: scale(CONTENT_X + 16, dpi),
                        top: scale(card_y + 10, dpi),
                        right: scale(CONTENT_X + 300, dpi),
                        bottom: scale(card_y + 32, dpi),
                    },
                    (DT_LEFT | DT_VCENTER | DT_SINGLELINE).0,
                );
            }

            if section == Section::Sobre {
                draw_card(hdc, dpi, pal, CONTENT_X, 74, CARD_W, 210);
                draw_text_rect(
                    hdc,
                    "Sobre o OfficeTab Rs",
                    res.font_section,
                    pal.text_primary,
                    RECT {
                        left: scale(CONTENT_X + 16, dpi),
                        top: scale(86, dpi),
                        right: scale(CONTENT_X + 300, dpi),
                        bottom: scale(110, dpi),
                    },
                    (DT_LEFT | DT_VCENTER | DT_SINGLELINE).0,
                );

                let rows = [
                    ("Versão", concat!("v", env!("CARGO_PKG_VERSION"), " (Rust + Win32 Fluent)")),
                    ("Aplicativos compatíveis", "Word, Excel, PowerPoint, Access, Project, Visio, Publisher"),
                    ("Persistência", "Registro do Windows (HKCU\\Software\\OfficeTabRs) e JSON"),
                    ("Projeto", "OfficeTab Rs — Suplemento COM Nativo"),
                ];
                let mut ry = 122;
                for (k, v) in rows {
                    draw_text_rect(
                        hdc,
                        k,
                        res.font_small,
                        pal.text_secondary,
                        RECT {
                            left: scale(CONTENT_X + 16, dpi),
                            top: scale(ry, dpi),
                            right: scale(CONTENT_X + 190, dpi),
                            bottom: scale(ry + 24, dpi),
                        },
                        (DT_LEFT | DT_VCENTER | DT_SINGLELINE).0,
                    );
                    draw_text_rect(
                        hdc,
                        v,
                        res.font_body,
                        pal.text_primary,
                        RECT {
                            left: scale(CONTENT_X + 196, dpi),
                            top: scale(ry, dpi),
                            right: scale(CONTENT_X + CARD_W - 16, dpi),
                            bottom: scale(ry + 24, dpi),
                        },
                        (DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS).0,
                    );
                    ry += 34;
                }
            }

            // Linha divisória do rodapé
            let fdiv = CreateSolidBrush(rgb_to_colorref(pal.divider));
            FillRect(
                hdc,
                &RECT {
                    left: scale(SIDEBAR_W + 1, dpi),
                    top: scale(512, dpi),
                    right: client.right,
                    bottom: scale(513, dpi),
                },
                fdiv,
            );
            let _ = DeleteObject(fdiv);

            if !status_text.is_empty() {
                let col = if status_error { pal.error } else { pal.success };
                draw_text_rect(
                    hdc,
                    &status_text,
                    res.font_small,
                    col,
                    RECT {
                        left: scale(CONTENT_X, dpi),
                        top: scale(572, dpi),
                        right: scale(CONTENT_X + CARD_W, dpi),
                        bottom: scale(596, dpi),
                    },
                    (DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS).0,
                );
            }
        }

        let _ = EndPaint(hwnd, &ps);
    }
}

unsafe fn create_controls(hwnd: HWND, res: &UiResources) {
    unsafe {
        let dpi = res.dpi;
        let label_style = WS_CHILD.0 | WS_VISIBLE.0;
        let combo_style = WS_CHILD.0 | WS_VISIBLE.0 | WS_TABSTOP.0 | CBS_DROPDOWNLIST as u32;
        let owner_btn = WS_CHILD.0 | WS_VISIBLE.0 | WS_TABSTOP.0 | BS_OWNERDRAW as u32;

        // Sidebar
        let nav_items = [
            (ID_NAV_GERAL, "Geral", 48),
            (ID_NAV_APARENCIA, "Aparência e Tema", 88),
            (ID_NAV_COMPORTAMENTO, "Comportamento", 128),
            (ID_NAV_SOBRE, "Sobre", 168),
            (ID_TOGGLE_DARK_UI, "Modo Escuro / Claro", 522),
        ];
        for (id, label, y) in nav_items {
            let _ = add_control(
                hwnd,
                dpi,
                ControlSpec {
                    class: w!("BUTTON"),
                    text: label.into(),
                    style: owner_btn,
                    id,
                    bounds: [12, y, SIDEBAR_W - 24, 34],
                    font: res.font_body,
                },
            );
        }

        // Card Aparência
        let _ = add_control(
            hwnd,
            dpi,
            ControlSpec {
                class: w!("STATIC"),
                text: "Tema de cores".into(),
                style: label_style,
                id: ID_LBL_THEME,
                bounds: [CONTENT_X + 16, 214, 200, 18],
                font: res.font_small,
            },
        );
        let _ = add_control(
            hwnd,
            dpi,
            ControlSpec {
                class: w!("COMBOBOX"),
                text: String::new(),
                style: combo_style,
                id: ID_THEME,
                bounds: [CONTENT_X + 16, 236, 274, 260],
                font: res.font_body,
            },
        );

        let _ = add_control(
            hwnd,
            dpi,
            ControlSpec {
                class: w!("STATIC"),
                text: "Estilo das abas".into(),
                style: label_style,
                id: ID_LBL_STYLE,
                bounds: [CONTENT_X + 314, 214, 200, 18],
                font: res.font_small,
            },
        );
        let _ = add_control(
            hwnd,
            dpi,
            ControlSpec {
                class: w!("COMBOBOX"),
                text: String::new(),
                style: combo_style,
                id: ID_STYLE,
                bounds: [CONTENT_X + 314, 236, 270, 200],
                font: res.font_body,
            },
        );

        let _ = add_control(
            hwnd,
            dpi,
            ControlSpec {
                class: w!("STATIC"),
                text: "Posição da barra".into(),
                style: label_style,
                id: ID_LBL_POSITION,
                bounds: [CONTENT_X + 16, 278, 180, 18],
                font: res.font_small,
            },
        );
        let _ = add_control(
            hwnd,
            dpi,
            ControlSpec {
                class: w!("COMBOBOX"),
                text: String::new(),
                style: combo_style,
                id: ID_POSITION,
                bounds: [CONTENT_X + 16, 300, 180, 160],
                font: res.font_body,
            },
        );

        let _ = add_control(
            hwnd,
            dpi,
            ControlSpec {
                class: w!("STATIC"),
                text: "Altura (px)".into(),
                style: label_style,
                id: ID_LBL_HEIGHT,
                bounds: [CONTENT_X + 214, 278, 84, 18],
                font: res.font_small,
            },
        );
        let _ = add_control(
            hwnd,
            dpi,
            ControlSpec {
                class: w!("EDIT"),
                text: String::new(),
                style: WS_CHILD.0 | WS_VISIBLE.0 | WS_TABSTOP.0 | WS_BORDER.0 | ES_NUMBER as u32,
                id: ID_HEIGHT,
                bounds: [CONTENT_X + 214, 300, 76, 25],
                font: res.font_body,
            },
        );

        let _ = add_control(
            hwnd,
            dpi,
            ControlSpec {
                class: w!("BUTTON"),
                text: "Paleta adaptativa por app Office".into(),
                style: owner_btn,
                id: ID_ADAPTIVE,
                bounds: [CONTENT_X + 314, 298, 270, 28],
                font: res.font_body,
            },
        );

        // Card Comportamento (Toggle Switches owner-draw)
        for (id, text, x, y, w) in [
            (ID_SHOW_CLOSE, "Mostrar botão fechar (×) nas abas", CONTENT_X + 16, 410, 280),
            (ID_MULTILINE, "Permitir múltiplas linhas de abas", CONTENT_X + 314, 410, 270),
            (ID_WHEEL_SCROLL, "Rolar abas com a roda do mouse", CONTENT_X + 16, 448, 280),
            (ID_DRAG_REORDER, "Arrastar e soltar para reordenar", CONTENT_X + 314, 448, 270),
        ] {
            let _ = add_control(
                hwnd,
                dpi,
                ControlSpec {
                    class: w!("BUTTON"),
                    text: text.into(),
                    style: owner_btn,
                    id,
                    bounds: [x, y, w, 28],
                    font: res.font_body,
                },
            );
        }

        // Barra de ações inferior
        for (id, text, x, w, font) in [
            (ID_IMPORT, "Importar JSON...", CONTENT_X, 118, res.font_body),
            (ID_EXPORT, "Exportar JSON...", CONTENT_X + 126, 118, res.font_body),
            (ID_RESET, "Padrões", CONTENT_X + 252, 84, res.font_body),
            (ID_SAVE, "Salvar Configurações", CONTENT_X + 356, 160, res.font_section),
            (ID_CLOSE, "Fechar", CONTENT_X + 524, 76, res.font_body),
        ] {
            let _ = add_control(
                hwnd,
                dpi,
                ControlSpec {
                    class: w!("BUTTON"),
                    text: text.into(),
                    style: owner_btn,
                    id,
                    bounds: [x, 526, w, 34],
                    font,
                },
            );
        }

        // Centraliza na área de trabalho do monitor ativo respeitando SPI_GETWORKAREA
        let mut work = RECT::default();
        let hmon = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
        let mut mi = MONITORINFO {
            cbSize: std::mem::size_of::<MONITORINFO>() as u32,
            ..Default::default()
        };
        if GetMonitorInfoW(hmon, &mut mi).as_bool() {
            work = mi.rcWork;
        } else {
            let _ = SystemParametersInfoW(
                SPI_GETWORKAREA,
                0,
                Some((&mut work as *mut RECT).cast()),
                SYSTEM_PARAMETERS_INFO_UPDATE_FLAGS(0),
            );
        }
        let work_w = (work.right - work.left).max(640);
        let work_h = (work.bottom - work.top).max(480);
        let win_w = scale(WIN_W, dpi).min(work_w);
        let win_h = scale(WIN_H, dpi).min(work_h);
        let x = work.left + ((work_w - win_w) / 2).max(0);
        let y = work.top + ((work_h - win_h) / 2).max(0);
        let _ = SetWindowPos(hwnd, HWND_TOP, x, y, win_w, win_h, SWP_NOZORDER);
    }
}

unsafe fn window_proc_inner(hwnd: HWND, msg: u32, wparam: WPARAM, lparam: LPARAM) -> LRESULT {
    match msg {
        WM_CREATE => {
            unsafe {
                let pal = PALETTE_LIGHT;
                apply_dwm_attributes(hwnd, false);
                let mut exe_buf = vec![0u16; 1024];
                let len = GetModuleFileNameW(None, &mut exe_buf) as usize;
                if len > 0 {
                    let exe_path = std::path::PathBuf::from(String::from_utf16_lossy(&exe_buf[..len]));
                    if let Some(dir) = exe_path.parent() {
                        let ico_path = dir.join("officetab-config.ico");
                        if ico_path.exists() {
                            let ico_w = wide(&ico_path.to_string_lossy());
                            if let Ok(h) = LoadImageW(
                                None,
                                PCWSTR(ico_w.as_ptr()),
                                IMAGE_ICON,
                                0,
                                0,
                                LR_LOADFROMFILE | LR_DEFAULTSIZE,
                            ) {
                                let icon = HICON(h.0);
                                let _ = SendMessageW(hwnd, WM_SETICON, WPARAM(ICON_BIG as usize), LPARAM(icon.0 as isize));
                                let _ = SendMessageW(hwnd, WM_SETICON, WPARAM(ICON_SMALL as usize), LPARAM(icon.0 as isize));
                            }
                        }
                    }
                }
                let res = init_resources(hwnd, pal);
                create_controls(hwnd, &res);
                if let Ok(mut guard) = UI_RES.lock() {
                    *guard = Some(res);
                }
                let config = load_effective_config();
                if let Ok(mut guard) = STATE.lock() {
                    *guard = Some(FormState {
                        config: config.clone(),
                        ..Default::default()
                    });
                }
                populate_form(hwnd, &config);
                update_section_visibility(hwnd, Section::Geral);
            }
            LRESULT(0)
        }
        WM_DPICHANGED => {
            unsafe {
                let new_dpi = ((wparam.0 & 0xFFFF) as i32).max(96);
                let pal = current_palette();
                if let Ok(mut guard) = UI_RES.lock() {
                    if let Some(old_res) = guard.take() {
                        free_resources(&old_res);
                    }
                    let mut new_res = UiResources {
                        dpi: new_dpi,
                        font_title: create_ui_font(new_dpi, 22, FW_BOLD.0 as i32),
                        font_subtitle: create_ui_font(new_dpi, 13, FW_NORMAL.0 as i32),
                        font_section: create_ui_font(new_dpi, 14, FW_SEMIBOLD.0 as i32),
                        font_body: create_ui_font(new_dpi, 13, FW_NORMAL.0 as i32),
                        font_small: create_ui_font(new_dpi, 12, FW_SEMIBOLD.0 as i32),
                        ..Default::default()
                    };
                    rebuild_brushes(&mut new_res, pal);

                    let controls = [
                        (ID_NAV_GERAL, [12, 48, SIDEBAR_W - 24, 34], new_res.font_body),
                        (ID_NAV_APARENCIA, [12, 88, SIDEBAR_W - 24, 34], new_res.font_body),
                        (ID_NAV_COMPORTAMENTO, [12, 128, SIDEBAR_W - 24, 34], new_res.font_body),
                        (ID_NAV_SOBRE, [12, 168, SIDEBAR_W - 24, 34], new_res.font_body),
                        (ID_TOGGLE_DARK_UI, [12, 522, SIDEBAR_W - 24, 34], new_res.font_body),
                        (ID_LBL_THEME, [CONTENT_X + 16, 214, 200, 18], new_res.font_small),
                        (ID_THEME, [CONTENT_X + 16, 236, 274, 260], new_res.font_body),
                        (ID_LBL_STYLE, [CONTENT_X + 314, 214, 200, 18], new_res.font_small),
                        (ID_STYLE, [CONTENT_X + 314, 236, 270, 200], new_res.font_body),
                        (ID_LBL_POSITION, [CONTENT_X + 16, 278, 180, 18], new_res.font_small),
                        (ID_POSITION, [CONTENT_X + 16, 300, 180, 160], new_res.font_body),
                        (ID_LBL_HEIGHT, [CONTENT_X + 214, 278, 84, 18], new_res.font_small),
                        (ID_HEIGHT, [CONTENT_X + 214, 300, 76, 25], new_res.font_body),
                        (ID_ADAPTIVE, [CONTENT_X + 314, 298, 270, 28], new_res.font_body),
                        (ID_IMPORT, [CONTENT_X, 526, 118, 34], new_res.font_body),
                        (ID_EXPORT, [CONTENT_X + 126, 526, 118, 34], new_res.font_body),
                        (ID_RESET, [CONTENT_X + 252, 526, 84, 34], new_res.font_body),
                        (ID_SAVE, [CONTENT_X + 356, 526, 160, 34], new_res.font_section),
                        (ID_CLOSE, [CONTENT_X + 524, 526, 76, 34], new_res.font_body),
                    ];
                    for (id, b, f) in controls {
                        if let Ok(ctrl) = GetDlgItem(hwnd, id) {
                            let _ = SendMessageW(ctrl, WM_SETFONT, WPARAM(f.0 as usize), LPARAM(0));
                            let _ = SetWindowPos(
                                ctrl,
                                HWND_TOP,
                                scale(b[0], new_dpi),
                                scale(b[1], new_dpi),
                                scale(b[2], new_dpi),
                                scale(b[3], new_dpi),
                                SWP_NOZORDER | SWP_NOACTIVATE,
                            );
                        }
                    }
                    for id in [ID_SHOW_CLOSE, ID_MULTILINE, ID_WHEEL_SCROLL, ID_DRAG_REORDER] {
                        if let Ok(ctrl) = GetDlgItem(hwnd, id) {
                            let _ = SendMessageW(ctrl, WM_SETFONT, WPARAM(new_res.font_body.0 as usize), LPARAM(0));
                        }
                    }
                    *guard = Some(new_res);
                }

                let sec = STATE
                    .lock()
                    .ok()
                    .and_then(|g| g.as_ref().map(|s| s.section))
                    .unwrap_or(Section::Geral);
                update_section_visibility(hwnd, sec);

                if lparam.0 != 0 {
                    let suggested = &*(lparam.0 as *const RECT);
                    let _ = SetWindowPos(
                        hwnd,
                        HWND_TOP,
                        suggested.left,
                        suggested.top,
                        suggested.right - suggested.left,
                        suggested.bottom - suggested.top,
                        SWP_NOZORDER | SWP_NOACTIVATE,
                    );
                }
                let _ = InvalidateRect(hwnd, None, true);
            }
            LRESULT(0)
        }
        WM_PAINT => {
            unsafe { paint_window(hwnd) };
            LRESULT(0)
        }
        WM_CTLCOLORSTATIC | WM_CTLCOLORBTN => {
            unsafe {
                let hdc = HDC(wparam.0 as *mut _);
                let pal = current_palette();
                SetBkMode(hdc, TRANSPARENT);
                SetTextColor(hdc, rgb_to_colorref(pal.text_secondary));
                if let Ok(guard) = UI_RES.lock()
                    && let Some(res) = guard.as_ref()
                {
                    return LRESULT(res.brush_card.0 as isize);
                }
                DefWindowProcW(hwnd, msg, wparam, lparam)
            }
        }
        WM_CTLCOLOREDIT | WM_CTLCOLORLISTBOX => {
            unsafe {
                let hdc = HDC(wparam.0 as *mut _);
                let pal = current_palette();
                SetBkMode(hdc, TRANSPARENT);
                SetTextColor(hdc, rgb_to_colorref(pal.text_primary));
                if let Ok(guard) = UI_RES.lock()
                    && let Some(res) = guard.as_ref()
                {
                    return LRESULT(res.brush_input.0 as isize);
                }
                DefWindowProcW(hwnd, msg, wparam, lparam)
            }
        }
        WM_DRAWITEM => {
            unsafe {
                let dis = &*(lparam.0 as *const DRAWITEMSTRUCT);
                let id = dis.CtlID as i32;
                let pal = current_palette();
                if let Ok(guard) = UI_RES.lock()
                    && let Some(res) = guard.as_ref()
                {
                    let state_snap = STATE.lock().ok().and_then(|g| g.clone()).unwrap_or_default();
                    match id {
                        ID_NAV_GERAL => draw_nav_button(dis, res, pal, state_snap.section == Section::Geral),
                        ID_NAV_APARENCIA => draw_nav_button(dis, res, pal, state_snap.section == Section::Aparencia),
                        ID_NAV_COMPORTAMENTO => draw_nav_button(dis, res, pal, state_snap.section == Section::Comportamento),
                        ID_NAV_SOBRE => draw_nav_button(dis, res, pal, state_snap.section == Section::Sobre),
                        ID_TOGGLE_DARK_UI => draw_nav_button(dis, res, pal, false),
                        ID_ADAPTIVE => draw_toggle_switch(dis, res, pal, state_snap.adaptive),
                        ID_SHOW_CLOSE => draw_toggle_switch(dis, res, pal, state_snap.show_close),
                        ID_MULTILINE => draw_toggle_switch(dis, res, pal, state_snap.multiline),
                        ID_WHEEL_SCROLL => draw_toggle_switch(dis, res, pal, state_snap.wheel_scroll),
                        ID_DRAG_REORDER => draw_toggle_switch(dis, res, pal, state_snap.drag_reorder),
                        _ => draw_action_button(dis, res, pal),
                    }
                    return LRESULT(1);
                }
                LRESULT(0)
            }
        }
        WM_COMMAND => {
            let id = (wparam.0 & 0xFFFF) as i32;
            let code = ((wparam.0 >> 16) & 0xFFFF) as u32;
            unsafe {
                if (id == ID_THEME || id == ID_STYLE) && code == CBN_SELCHANGE {
                    let _ = InvalidateRect(hwnd, None, false);
                    return LRESULT(0);
                }

                match id {
                    ID_NAV_GERAL | ID_NAV_APARENCIA | ID_NAV_COMPORTAMENTO | ID_NAV_SOBRE => {
                        let sec = match id {
                            ID_NAV_APARENCIA => Section::Aparencia,
                            ID_NAV_COMPORTAMENTO => Section::Comportamento,
                            ID_NAV_SOBRE => Section::Sobre,
                            _ => Section::Geral,
                        };
                        if let Ok(mut guard) = STATE.lock()
                            && let Some(st) = guard.as_mut()
                        {
                            st.section = sec;
                        }
                        update_section_visibility(hwnd, sec);
                    }
                    ID_TOGGLE_DARK_UI => {
                        let mut dark_now = false;
                        if let Ok(mut guard) = STATE.lock()
                            && let Some(st) = guard.as_mut()
                        {
                            st.dark_ui = !st.dark_ui;
                            dark_now = st.dark_ui;
                        }
                        let pal = if dark_now { PALETTE_DARK } else { PALETTE_LIGHT };
                        apply_dwm_attributes(hwnd, dark_now);
                        if let Ok(mut rguard) = UI_RES.lock()
                            && let Some(res) = rguard.as_mut()
                        {
                            rebuild_brushes(res, pal);
                        }
                        let _ = InvalidateRect(hwnd, None, true);
                    }
                    ID_ADAPTIVE | ID_SHOW_CLOSE | ID_MULTILINE | ID_WHEEL_SCROLL | ID_DRAG_REORDER => {
                        if let Ok(mut guard) = STATE.lock()
                            && let Some(st) = guard.as_mut()
                        {
                            match id {
                                ID_ADAPTIVE => st.adaptive = !st.adaptive,
                                ID_SHOW_CLOSE => st.show_close = !st.show_close,
                                ID_MULTILINE => st.multiline = !st.multiline,
                                ID_WHEEL_SCROLL => st.wheel_scroll = !st.wheel_scroll,
                                ID_DRAG_REORDER => st.drag_reorder = !st.drag_reorder,
                                _ => {}
                            }
                        }
                        let _ = InvalidateRect(hwnd, None, false);
                    }
                    ID_SAVE => match read_form_into_config(hwnd).and_then(|cfg| save_effective_config(&cfg).map_err(|e| e.to_string())) {
                        Ok(()) => {
                            notify_office_windows();
                            set_status(hwnd, "✓ Configurações salvas e aplicadas às janelas do Office.", false);
                        }
                        Err(err) => set_status(hwnd, &format!("✕ {err}"), true),
                    },
                    ID_RESET => {
                        let defaults = OfficeTabConfig::default();
                        populate_form(hwnd, &defaults);
                        set_status(hwnd, "Padrões restaurados no formulário (clique em Salvar para aplicar).", false);
                    }
                    ID_EXPORT => {
                        if let Some(path) = choose_json_file(hwnd, true) {
                            match read_form_into_config(hwnd).and_then(|cfg| export_config_to_file(&cfg, &path).map_err(|e| e.to_string())) {
                                Ok(()) => set_status(hwnd, "✓ Configuração exportada para JSON.", false),
                                Err(err) => set_status(hwnd, &format!("✕ {err}"), true),
                            }
                        }
                    }
                    ID_IMPORT => {
                        if let Some(path) = choose_json_file(hwnd, false) {
                            match import_config_from_file(&path) {
                                Ok(imported) => {
                                    if let Err(err) = save_effective_config(&imported) {
                                        set_status(hwnd, &format!("✕ {err}"), true);
                                    } else {
                                        if let Ok(mut guard) = STATE.lock()
                                            && let Some(st) = guard.as_mut()
                                        {
                                            st.config = imported.clone();
                                        }
                                        populate_form(hwnd, &imported);
                                        notify_office_windows();
                                        set_status(hwnd, "✓ Configuração importada, salva e aplicada.", false);
                                    }
                                }
                                Err(err) => set_status(hwnd, &format!("✕ {err}"), true),
                            }
                        }
                    }
                    ID_CLOSE => {
                        let _ = windows::Win32::UI::WindowsAndMessaging::DestroyWindow(hwnd);
                    }
                    _ => {}
                }
            }
            LRESULT(0)
        }
        WM_DESTROY => {
            if let Ok(mut state) = STATE.lock() {
                *state = None;
            }
            if let Ok(mut guard) = UI_RES.lock()
                && let Some(res) = guard.take()
            {
                unsafe { free_resources(&res) };
            }
            unsafe { PostQuitMessage(0) };
            LRESULT(0)
        }
        _ => unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) },
    }
}

unsafe extern "system" fn window_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match catch_unwind(AssertUnwindSafe(|| unsafe {
        window_proc_inner(hwnd, msg, wparam, lparam)
    })) {
        Ok(result) => result,
        Err(_) => unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) },
    }
}

fn main() {
    enable_dpi_awareness();
    unsafe {
        let icc = INITCOMMONCONTROLSEX {
            dwSize: std::mem::size_of::<INITCOMMONCONTROLSEX>() as u32,
            dwICC: ICC_STANDARD_CLASSES | ICC_WIN95_CLASSES,
        };
        let _ = InitCommonControlsEx(&icc);

        let Ok(module) = GetModuleHandleW(None) else {
            return;
        };
        let instance = HINSTANCE(module.0);
        let cursor = LoadCursorW(None, IDC_ARROW).unwrap_or_default();
        let class = WNDCLASSW {
            lpfnWndProc: Some(window_proc),
            hInstance: instance,
            hCursor: cursor,
            lpszClassName: CLASS_NAME,
            ..Default::default()
        };
        if RegisterClassW(&class) == 0 {
            return;
        }

        let style = WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU | WS_MINIMIZEBOX;
        let Ok(hwnd) = CreateWindowExW(
            Default::default(),
            CLASS_NAME,
            w!("OfficeTab Rs — Configurações"),
            style,
            100,
            100,
            WIN_W,
            WIN_H,
            None,
            None,
            instance,
            None,
        ) else {
            return;
        };

        let _ = ShowWindow(hwnd, SW_SHOW);

        let mut message = MSG::default();
        while GetMessageW(&mut message, HWND::default(), 0, 0).as_bool() {
            if !IsDialogMessageW(hwnd, &message).as_bool() {
                let _ = TranslateMessage(&message);
                let _ = DispatchMessageW(&message);
            }
        }
    }
}
