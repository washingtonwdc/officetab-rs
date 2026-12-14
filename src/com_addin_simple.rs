// Implementacao binaria exata de IDTExtensibility2 e IClassFactory para o Microsoft Office.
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
//! Implementacao binaria exata de IDTExtensibility2 e IClassFactory para o Microsoft Office.
#![allow(non_snake_case)]

use std::ffi::c_void;
use std::sync::Mutex;
use std::sync::atomic::{AtomicU32, Ordering};

use windows::Win32::Foundation::{BOOL, SysStringLen};
use windows::Win32::System::Com::{
    DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPPARAMS, IClassFactory, IClassFactory_Impl, IDispatch,
};
use windows::Win32::System::Variant::{VT_BSTR, VT_DISPATCH, VT_I2, VT_I4, VariantClear};
use windows::core::{
    BSTR, Error, GUID, HRESULT, IUnknown, Interface, PCWSTR, Result, VARIANT, implement, w,
};

/// Guarda RAII que garante a chamada a `VariantClear` ao sair de escopo,
/// evitando vazamentos de `IDispatch` ou `BSTR` em retornos antecipados ou pânicos.
struct VariantGuard(VARIANT);

impl VariantGuard {
    fn new() -> Self {
        Self(VARIANT::default())
    }

    fn as_mut(&mut self) -> &mut VARIANT {
        &mut self.0
    }

    fn as_ptr(&self) -> *const VARIANT {
        &self.0
    }
}

impl Drop for VariantGuard {
    fn drop(&mut self) {
        unsafe {
            let _ = VariantClear(&mut self.0);
        }
    }
}

/// Lê uma `BSTR` bruta respeitando seu comprimento real via `SysStringLen`.
///
/// # Safety
/// `ptr` deve ser um ponteiro válido para `BSTR` alocada pelo COM/Automation.
unsafe fn ler_bstr_completa(ptr: *const u16) -> String {
    if ptr.is_null() {
        return String::new();
    }
    let len = unsafe { SysStringLen(std::mem::transmute::<&*const u16, &BSTR>(&ptr)) as usize };
    if len == 0 {
        return String::new();
    }
    let slice = unsafe { std::slice::from_raw_parts(ptr, len) };
    String::from_utf16_lossy(slice)
}

/// GUIDs oficiais de classes e interfaces do Microsoft Office
pub const ADDIN_CLSID: GUID = GUID::from_u128(0x9a1929ef_1495_413e_993c_326dd15e35df);
pub const ADDIN_PROG_ID: &str = "OfficeTabRs.Connect";

pub const IID_IDISPATCH: GUID = GUID::from_u128(0x00020400_0000_0000_c000_000000000046);
pub const IID_IDTEXTENSIBILITY2: GUID = GUID::from_u128(0xb65ad801_abaf_11d0_bb8b_00a0c90f2744);

static OFFICE_APP_DISPATCH: Mutex<Option<usize>> = Mutex::new(None);

pub fn salvar_application_dispatch(raw_ptr: *mut c_void) {
    if raw_ptr.is_null() {
        return;
    }
    let old_opt = unsafe {
        let unk = std::mem::ManuallyDrop::new(std::mem::transmute_copy::<*mut c_void, IUnknown>(
            &raw_ptr,
        ));
        let cloned = (*unk).clone();
        let raw = cloned.into_raw();
        if let Ok(mut guard) = OFFICE_APP_DISPATCH.lock() {
            guard.replace(raw as usize)
        } else {
            let _ = IUnknown::from_raw(raw);
            return;
        }
    };
    // Libera referência antiga FORA do lock para evitar deadlock por reentrância COM
    if let Some(old_ptr) = old_opt {
        unsafe {
            let _ = IUnknown::from_raw(old_ptr as *mut c_void);
        }
    }
    crate::tab_manager::log_debug("salvar_application_dispatch: salvo com sucesso");
}

pub fn liberar_application_dispatch() {
    let ptr_opt = if let Ok(mut guard) = OFFICE_APP_DISPATCH.lock() {
        guard.take()
    } else {
        None
    };
    if let Some(ptr_val) = ptr_opt {
        unsafe {
            let _ = IUnknown::from_raw(ptr_val as *mut c_void);
            crate::tab_manager::log_debug("liberar_application_dispatch: liberado com sucesso");
        }
    }
}

/// Obtém uma instância `IDispatch` com referência própria (`AddRef`) enquanto o lock está ativo,
/// evitando use-after-free caso `liberar_application_dispatch` execute concorrentemente.
fn obter_app_dispatch() -> Option<IDispatch> {
    let guard = OFFICE_APP_DISPATCH.lock().ok()?;
    let raw_ptr = (*guard)? as *mut c_void;
    if raw_ptr.is_null() {
        return None;
    }
    unsafe {
        let disp = std::mem::ManuallyDrop::new(std::mem::transmute_copy::<*mut c_void, IDispatch>(
            &raw_ptr,
        ));
        Some((*disp).clone())
    }
}

pub fn criar_documento_com() -> bool {
    let app = match obter_app_dispatch() {
        Some(a) => a,
        None => {
            crate::tab_manager::log_debug("criar_documento_com: OFFICE_APP_DISPATCH é None");
            return false;
        }
    };

    unsafe {
        // Nomes das coleções de documentos nos principais apps Office:
        // Word -> "Documents"
        // Excel -> "Workbooks"
        // PowerPoint -> "Presentations"
        // Project -> "Projects"
        let colecoes = [
            w!("Documents"),
            w!("Workbooks"),
            w!("Presentations"),
            w!("Projects"),
        ];

        for nome in colecoes {
            let mut dispid_col = 0i32;
            let hr = app.GetIDsOfNames(&GUID::zeroed(), &nome, 1, 0, &mut dispid_col);
            if hr.is_err() {
                continue;
            }

            let dp = DISPPARAMS::default();
            let mut result_col = VariantGuard::new();
            let hr_col = app.Invoke(
                dispid_col,
                &GUID::zeroed(),
                0,
                DISPATCH_PROPERTYGET,
                &dp,
                Some(result_col.as_mut()),
                None,
                None,
            );
            if hr_col.is_err() {
                continue;
            }

            #[repr(C)]
            struct RawVariant {
                vt: u16,
                r1: u16,
                r2: u16,
                r3: u16,
                pdisp_val: *mut c_void,
                extra: usize,
            }
            let raw = result_col.as_ptr() as *const RawVariant;
            if (*raw).vt == VT_DISPATCH.0 && !(*raw).pdisp_val.is_null() {
                let col = std::mem::ManuallyDrop::new(std::mem::transmute_copy::<
                    *mut c_void,
                    IDispatch,
                >(&(*raw).pdisp_val));
                let mut add_id = 0i32;
                let add_name = w!("Add");
                let hr_add_name = col.GetIDsOfNames(&GUID::zeroed(), &add_name, 1, 0, &mut add_id);
                let mut sucesso = false;
                if hr_add_name.is_ok() {
                    let mut result_doc = VariantGuard::new();
                    let hr_add = col.Invoke(
                        add_id,
                        &GUID::zeroed(),
                        0,
                        DISPATCH_METHOD,
                        &dp,
                        Some(result_doc.as_mut()),
                        None,
                        None,
                    );

                    if hr_add.is_ok() {
                        crate::tab_manager::log_debug(
                            "criar_documento_com: Novo documento criado com SUCESSO via COM!",
                        );
                        sucesso = true;
                    } else {
                        crate::tab_manager::log_debug(&format!(
                            "criar_documento_com: Invoke(Add) falhou: {:?}",
                            hr_add
                        ));
                    }
                } else {
                    crate::tab_manager::log_debug(&format!(
                        "criar_documento_com: GetIDsOfNames(Add) falhou: {:?}",
                        hr_add_name
                    ));
                }

                if sucesso {
                    return true;
                }
            }
        }

        crate::tab_manager::log_debug("criar_documento_com: nenhuma colecao Office respondeu");
        false
    }
}

/// Normaliza nomes de documentos/pastas de trabalho para comparação tolerante.
fn normalizar_nome_workbook(nome: &str) -> String {
    let mut s = nome.trim().to_ascii_lowercase();
    for sufixo in [
        " - somente leitura",
        " [somente leitura]",
        " [read-only]",
        " [modo de compatibilidade]",
        " [compatibility mode]",
        " - salvo",
        " - saved",
    ] {
        if let Some(base) = s.strip_suffix(sufixo) {
            s = base.trim().to_string();
        }
    }
    for ext in [
        ".xlsx", ".xlsm", ".xlsb", ".xls", ".csv", ".ods", ".docx", ".docm", ".doc", ".rtf",
        ".pptx", ".pptm", ".ppt", ".mpp", ".mpt",
    ] {
        if let Some(base) = s.strip_suffix(ext) {
            s = base.to_string();
            break;
        }
    }
    s
}

/// Fecha exclusivamente o documento/pasta/apresentação correspondente a `titulo_alvo`
/// via COM (`Workbooks(i).Close()`, `Documents(i).Close()`, `Presentations(i).Close()`),
/// sem nunca encerrar o processo inteiro do aplicativo Office.
pub fn fechar_documento_com(titulo_alvo: &str) -> bool {
    let app = match obter_app_dispatch() {
        Some(a) => a,
        None => {
            crate::tab_manager::log_debug("fechar_documento_com: OFFICE_APP_DISPATCH é None");
            return false;
        }
    };

    #[repr(C)]
    union VariantData {
        ptr: *mut c_void,
        bstr: *const u16,
        i32_val: i32,
        i16_val: i16,
    }

    #[repr(C)]
    struct RawVariant {
        vt: u16,
        r1: u16,
        r2: u16,
        r3: u16,
        data: VariantData,
        extra: usize,
    }

    unsafe {
        let colecoes = [
            w!("Workbooks"),
            w!("Documents"),
            w!("Presentations"),
            w!("Projects"),
        ];
        let dp_vazio = DISPPARAMS::default();

        for nome_col in colecoes {
            let mut dispid_wbs = 0i32;
            if app
                .GetIDsOfNames(&GUID::zeroed(), &nome_col, 1, 0, &mut dispid_wbs)
                .is_err()
            {
                continue;
            }

            let mut res_wbs = VariantGuard::new();
            if app
                .Invoke(
                    dispid_wbs,
                    &GUID::zeroed(),
                    0,
                    DISPATCH_PROPERTYGET,
                    &dp_vazio,
                    Some(res_wbs.as_mut()),
                    None,
                    None,
                )
                .is_err()
            {
                continue;
            }

            let raw_wbs = res_wbs.as_ptr() as *const RawVariant;
            if (*raw_wbs).vt != VT_DISPATCH.0 || (*raw_wbs).data.ptr.is_null() {
                continue;
            }

            let wbs = std::mem::ManuallyDrop::new(
                std::mem::transmute_copy::<*mut c_void, IDispatch>(&(*raw_wbs).data.ptr),
            );

            // Obter Count
            let mut dispid_count = 0i32;
            let nome_count = w!("Count");
            let mut count = 0i32;
            if wbs
                .GetIDsOfNames(&GUID::zeroed(), &nome_count, 1, 0, &mut dispid_count)
                .is_ok()
            {
                let mut res_count = VariantGuard::new();
                if wbs
                    .Invoke(
                        dispid_count,
                        &GUID::zeroed(),
                        0,
                        DISPATCH_PROPERTYGET,
                        &dp_vazio,
                        Some(res_count.as_mut()),
                        None,
                        None,
                    )
                    .is_ok()
                {
                    let rc = res_count.as_ptr() as *const RawVariant;
                    if (*rc).vt == VT_I4.0 {
                        count = (*rc).data.i32_val;
                    } else if (*rc).vt == VT_I2.0 {
                        count = (*rc).data.i16_val as i32;
                    }
                }
            }

            crate::tab_manager::log_debug(&format!(
                "fechar_documento_com: buscando '{}' entre {} itens",
                titulo_alvo, count
            ));

            if count <= 0 {
                continue;
            }

            let mut dispid_item = 0i32;
            let nome_item = w!("Item");
            if wbs
                .GetIDsOfNames(&GUID::zeroed(), &nome_item, 1, 0, &mut dispid_item)
                .is_err()
            {
                continue;
            }

            let alvo_norm = normalizar_nome_workbook(titulo_alvo);
            let mut fechou = false;

            for idx in 1..=count {
                let mut arg_idx = VariantGuard::new();
                {
                    let raw_arg = arg_idx.as_mut() as *mut VARIANT as *mut RawVariant;
                    (*raw_arg).vt = VT_I4.0;
                    (*raw_arg).data.i32_val = idx;
                }
                let dp_item = DISPPARAMS {
                    rgvarg: arg_idx.as_mut() as *mut VARIANT,
                    cArgs: 1,
                    ..Default::default()
                };

                let mut res_wb = VariantGuard::new();
                let hr_item = wbs.Invoke(
                    dispid_item,
                    &GUID::zeroed(),
                    0,
                    DISPATCH_PROPERTYGET | DISPATCH_METHOD,
                    &dp_item,
                    Some(res_wb.as_mut()),
                    None,
                    None,
                );

                if hr_item.is_err() {
                    continue;
                }

                let raw_wb = res_wb.as_ptr() as *const RawVariant;
                if (*raw_wb).vt != VT_DISPATCH.0 || (*raw_wb).data.ptr.is_null() {
                    continue;
                }

                let wb = std::mem::ManuallyDrop::new(std::mem::transmute_copy::<
                    *mut c_void,
                    IDispatch,
                >(&(*raw_wb).data.ptr));

                let mut wb_name = String::new();
                let mut dispid_name = 0i32;
                let nome_prop = w!("Name");
                if wb
                    .GetIDsOfNames(&GUID::zeroed(), &nome_prop, 1, 0, &mut dispid_name)
                    .is_ok()
                {
                    let mut res_name = VariantGuard::new();
                    if wb
                        .Invoke(
                            dispid_name,
                            &GUID::zeroed(),
                            0,
                            DISPATCH_PROPERTYGET,
                            &dp_vazio,
                            Some(res_name.as_mut()),
                            None,
                            None,
                        )
                        .is_ok()
                    {
                        let rn = res_name.as_ptr() as *const RawVariant;
                        if (*rn).vt == VT_BSTR.0 && !(*rn).data.bstr.is_null() {
                            wb_name = ler_bstr_completa((*rn).data.bstr);
                        }
                    }
                }

                let wb_norm = normalizar_nome_workbook(&wb_name);
                let corresponde = wb_name.eq_ignore_ascii_case(titulo_alvo)
                    || (!alvo_norm.is_empty() && wb_norm == alvo_norm);

                crate::tab_manager::log_debug(&format!(
                    "fechar_documento_com: idx={} name='{}' (norm='{}') alvo_norm='{}' match={}",
                    idx, wb_name, wb_norm, alvo_norm, corresponde
                ));

                if corresponde {
                    let mut dispid_close = 0i32;
                    let nome_close = w!("Close");
                    if wb
                        .GetIDsOfNames(&GUID::zeroed(), &nome_close, 1, 0, &mut dispid_close)
                        .is_ok()
                    {
                        let mut res_close = VariantGuard::new();
                        let hr_close = wb.Invoke(
                            dispid_close,
                            &GUID::zeroed(),
                            0,
                            DISPATCH_METHOD,
                            &dp_vazio,
                            Some(res_close.as_mut()),
                            None,
                            None,
                        );
                        if hr_close.is_ok() {
                            crate::tab_manager::log_debug(&format!(
                                "fechar_documento_com: '{}' fechado com SUCESSO via COM!",
                                wb_name
                            ));
                            fechou = true;
                        } else {
                            crate::tab_manager::log_debug(&format!(
                                "fechar_documento_com: Invoke(Close) falhou: {:?}",
                                hr_close
                            ));
                        }
                    }
                    break;
                }
            }

            if fechou {
                return true;
            }
        }

        false
    }
}

/// Renomeia e salva o documento/pasta/apresentação correspondente a `titulo_alvo`
/// via COM (`SaveAs` / `SaveAs2`), mantendo a pasta atual se já salvo ou usando `pasta_fallback`.
pub fn renomear_e_salvar_documento_com(
    titulo_alvo: &str,
    novo_nome: &str,
    pasta_fallback: &std::path::Path,
) -> std::result::Result<String, String> {
    let nome_limpo = novo_nome.trim();
    if nome_limpo.is_empty() {
        return Err("O novo nome não pode estar vazio.".to_string());
    }

    let app =
        obter_app_dispatch().ok_or_else(|| "Instância COM do Office indisponível.".to_string())?;

    #[repr(C)]
    union VariantData {
        ptr: *mut c_void,
        bstr: *const u16,
        i32_val: i32,
        i16_val: i16,
    }

    #[repr(C)]
    struct RawVariant {
        vt: u16,
        r1: u16,
        r2: u16,
        r3: u16,
        data: VariantData,
        extra: usize,
    }

    unsafe {
        let colecoes = [
            (w!("Workbooks"), ".xlsx", w!("SaveAs")),
            (w!("Documents"), ".docx", w!("SaveAs2")),
            (w!("Presentations"), ".pptx", w!("SaveAs")),
            (w!("Projects"), ".mpp", w!("SaveAs")),
        ];
        let dp_vazio = DISPPARAMS::default();

        for (nome_col, ext_padrao, metodo_save) in colecoes {
            let mut dispid_wbs = 0i32;
            if app
                .GetIDsOfNames(&GUID::zeroed(), &nome_col, 1, 0, &mut dispid_wbs)
                .is_err()
            {
                continue;
            }

            let mut res_wbs = VariantGuard::new();
            if app
                .Invoke(
                    dispid_wbs,
                    &GUID::zeroed(),
                    0,
                    DISPATCH_PROPERTYGET,
                    &dp_vazio,
                    Some(res_wbs.as_mut()),
                    None,
                    None,
                )
                .is_err()
            {
                continue;
            }

            let raw_wbs = res_wbs.as_ptr() as *const RawVariant;
            if (*raw_wbs).vt != VT_DISPATCH.0 || (*raw_wbs).data.ptr.is_null() {
                continue;
            }

            let wbs = std::mem::ManuallyDrop::new(
                std::mem::transmute_copy::<*mut c_void, IDispatch>(&(*raw_wbs).data.ptr),
            );

            let mut dispid_count = 0i32;
            let nome_count = w!("Count");
            let mut count = 0i32;
            if wbs
                .GetIDsOfNames(&GUID::zeroed(), &nome_count, 1, 0, &mut dispid_count)
                .is_ok()
            {
                let mut res_count = VariantGuard::new();
                if wbs
                    .Invoke(
                        dispid_count,
                        &GUID::zeroed(),
                        0,
                        DISPATCH_PROPERTYGET,
                        &dp_vazio,
                        Some(res_count.as_mut()),
                        None,
                        None,
                    )
                    .is_ok()
                {
                    let rc = res_count.as_ptr() as *const RawVariant;
                    if (*rc).vt == VT_I4.0 {
                        count = (*rc).data.i32_val;
                    } else if (*rc).vt == VT_I2.0 {
                        count = (*rc).data.i16_val as i32;
                    }
                }
            }

            if count <= 0 {
                continue;
            }

            let mut dispid_item = 0i32;
            let nome_item = w!("Item");
            if wbs
                .GetIDsOfNames(&GUID::zeroed(), &nome_item, 1, 0, &mut dispid_item)
                .is_err()
            {
                continue;
            }

            let alvo_norm = normalizar_nome_workbook(titulo_alvo);

            for idx in 1..=count {
                let mut arg_idx = VariantGuard::new();
                {
                    let raw_arg = arg_idx.as_mut() as *mut VARIANT as *mut RawVariant;
                    (*raw_arg).vt = VT_I4.0;
                    (*raw_arg).data.i32_val = idx;
                }
                let dp_item = DISPPARAMS {
                    rgvarg: arg_idx.as_mut() as *mut VARIANT,
                    cArgs: 1,
                    ..Default::default()
                };

                let mut res_wb = VariantGuard::new();
                let hr_item = wbs.Invoke(
                    dispid_item,
                    &GUID::zeroed(),
                    0,
                    DISPATCH_PROPERTYGET | DISPATCH_METHOD,
                    &dp_item,
                    Some(res_wb.as_mut()),
                    None,
                    None,
                );

                if hr_item.is_err() {
                    continue;
                }

                let raw_wb = res_wb.as_ptr() as *const RawVariant;
                if (*raw_wb).vt != VT_DISPATCH.0 || (*raw_wb).data.ptr.is_null() {
                    continue;
                }

                let wb = std::mem::ManuallyDrop::new(std::mem::transmute_copy::<
                    *mut c_void,
                    IDispatch,
                >(&(*raw_wb).data.ptr));

                let read_bstr_prop = |prop: PCWSTR| -> String {
                    let mut dispid = 0i32;
                    if wb
                        .GetIDsOfNames(&GUID::zeroed(), &prop, 1, 0, &mut dispid)
                        .is_err()
                    {
                        return String::new();
                    }
                    let mut res = VariantGuard::new();
                    let mut out = String::new();
                    if wb
                        .Invoke(
                            dispid,
                            &GUID::zeroed(),
                            0,
                            DISPATCH_PROPERTYGET,
                            &dp_vazio,
                            Some(res.as_mut()),
                            None,
                            None,
                        )
                        .is_ok()
                    {
                        let r = res.as_ptr() as *const RawVariant;
                        if (*r).vt == VT_BSTR.0 && !(*r).data.bstr.is_null() {
                            out = ler_bstr_completa((*r).data.bstr);
                        }
                    }
                    out
                };

                let wb_name = read_bstr_prop(w!("Name"));
                let wb_norm = normalizar_nome_workbook(&wb_name);
                let corresponde = wb_name.eq_ignore_ascii_case(titulo_alvo)
                    || (!alvo_norm.is_empty() && wb_norm == alvo_norm);

                if !corresponde {
                    continue;
                }

                let wb_path = read_bstr_prop(w!("Path"));
                let pasta_destino = if !wb_path.trim().is_empty() {
                    std::path::PathBuf::from(wb_path.trim())
                } else {
                    pasta_fallback.to_path_buf()
                };

                let ext_atual = std::path::Path::new(&wb_name)
                    .extension()
                    .and_then(|e| e.to_str())
                    .map(|e| format!(".{}", e))
                    .unwrap_or_else(|| ext_padrao.to_string());

                const EXTENSOES_OFFICE: &[&str] = &[
                    "xlsx", "xlsm", "xlsb", "xls", "csv", "ods", "docx", "docm", "doc", "rtf",
                    "pptx", "pptm", "ppt", "mpp", "mpt",
                ];
                let ja_tem_ext_office = std::path::Path::new(nome_limpo)
                    .extension()
                    .and_then(|e| e.to_str())
                    .is_some_and(|e| {
                        EXTENSOES_OFFICE
                            .iter()
                            .any(|ext| ext.eq_ignore_ascii_case(e))
                    });
                let arquivo_final = if ja_tem_ext_office {
                    nome_limpo.to_string()
                } else {
                    format!("{}{}", nome_limpo, ext_atual)
                };
                let caminho_final = pasta_destino.join(&arquivo_final);
                let caminho_str = caminho_final.to_string_lossy().to_string();

                let mut dispid_save = 0i32;
                let got_save = wb
                    .GetIDsOfNames(&GUID::zeroed(), &metodo_save, 1, 0, &mut dispid_save)
                    .is_ok()
                    || wb
                        .GetIDsOfNames(&GUID::zeroed(), &w!("SaveAs"), 1, 0, &mut dispid_save)
                        .is_ok();

                let mut resultado: std::result::Result<String, String> =
                    Err("Método SaveAs indisponível.".to_string());
                if got_save {
                    let utf16: Vec<u16> = caminho_str.encode_utf16().collect();
                    let bstr = windows::core::BSTR::from_wide(&utf16)
                        .map_err(|e| format!("Falha ao alocar BSTR: {:?}", e))?;
                    let mut arg_path = VariantGuard::new();
                    {
                        let raw_arg = arg_path.as_mut() as *mut VARIANT as *mut RawVariant;
                        (*raw_arg).vt = VT_BSTR.0;
                        // Transfere a propriedade do BSTR (ponteiro real SysAllocString ou null) para `arg_path`;
                        // VariantGuard libera via VariantClear.
                        (*raw_arg).data.bstr = std::mem::transmute::<BSTR, *const u16>(bstr);
                    }
                    let dp_save = DISPPARAMS {
                        rgvarg: arg_path.as_mut() as *mut VARIANT,
                        cArgs: 1,
                        ..Default::default()
                    };
                    let mut res_save = VariantGuard::new();
                    let hr_save = wb.Invoke(
                        dispid_save,
                        &GUID::zeroed(),
                        0,
                        DISPATCH_METHOD,
                        &dp_save,
                        Some(res_save.as_mut()),
                        None,
                        None,
                    );
                    if hr_save.is_ok() {
                        crate::tab_manager::log_debug(&format!(
                            "renomear_e_salvar_documento_com: salvo em '{}'",
                            caminho_str
                        ));
                        resultado = Ok(caminho_str);
                    } else {
                        resultado = Err(format!("Falha ao salvar via COM: {:?}", hr_save));
                    }
                }

                return resultado;
            }

            return Err("Documento correspondente não encontrado.".to_string());
        }

        Err("Aplicativo Office sem coleção COM suportada.".to_string())
    }
}

const S_OK: HRESULT = HRESULT(0);
const E_NOTIMPL: HRESULT = HRESULT(0x80004001u32 as i32);
const E_NOINTERFACE: HRESULT = HRESULT(0x80004002u32 as i32);
const E_POINTER: HRESULT = HRESULT(0x80004003u32 as i32);
const CLASS_E_NOAGGREGATION: HRESULT = HRESULT(0x80040110u32 as i32);
const CLASS_E_CLASSNOTAVAILABLE: HRESULT = HRESULT(0x80040111u32 as i32);
const DISP_E_UNKNOWNNAME: HRESULT = HRESULT(0x80020006u32 as i32);
const DISP_E_MEMBERNOTFOUND: HRESULT = HRESULT(0x80020003u32 as i32);

static OBJETOS_ATIVOS: AtomicU32 = AtomicU32::new(0);
static BLOQUEIOS_SERVIDOR: AtomicU32 = AtomicU32::new(0);

/// Tabela de funções (Vtable) binária do IDTExtensibility2 (herdeira de IDispatch).
/// A ordem e tipos dos 12 métodos correspondem rigorosamente ao ABI COM do Office.
#[repr(C)]
pub struct IDTExtensibility2_Vtbl {
    // IUnknown (slots 0..2)
    pub QueryInterface:
        unsafe extern "system" fn(*mut c_void, *const GUID, *mut *mut c_void) -> HRESULT,
    pub AddRef: unsafe extern "system" fn(*mut c_void) -> u32,
    pub Release: unsafe extern "system" fn(*mut c_void) -> u32,

    // IDispatch (slots 3..6)
    pub GetTypeInfoCount: unsafe extern "system" fn(*mut c_void, *mut u32) -> HRESULT,
    pub GetTypeInfo: unsafe extern "system" fn(*mut c_void, u32, u32, *mut *mut c_void) -> HRESULT,
    pub GetIDsOfNames: unsafe extern "system" fn(
        *mut c_void,
        *const GUID,
        *const PCWSTR,
        u32,
        u32,
        *mut i32,
    ) -> HRESULT,
    pub Invoke: unsafe extern "system" fn(
        *mut c_void,
        i32,
        *const GUID,
        u32,
        u16,
        *const c_void,
        *mut c_void,
        *mut c_void,
        *mut u32,
    ) -> HRESULT,

    // IDTExtensibility2 (slots 7..11)
    pub OnConnection: unsafe extern "system" fn(
        *mut c_void,
        *mut c_void, // Application (IDispatch*)
        i32,         // ConnectMode
        *mut c_void, // AddInInst (IDispatch*)
        *mut *mut c_void,
    ) -> HRESULT,
    pub OnDisconnection: unsafe extern "system" fn(
        *mut c_void,
        i32, // RemoveMode
        *mut *mut c_void,
    ) -> HRESULT,
    pub OnAddInsUpdate: unsafe extern "system" fn(*mut c_void, *mut *mut c_void) -> HRESULT,
    pub OnStartupComplete: unsafe extern "system" fn(*mut c_void, *mut *mut c_void) -> HRESULT,
    pub OnBeginShutdown: unsafe extern "system" fn(*mut c_void, *mut *mut c_void) -> HRESULT,
}

#[repr(C)]
struct AddinInstance {
    lp_vtbl: *const IDTExtensibility2_Vtbl,
    ref_count: AtomicU32,
    instancia: Mutex<Option<crate::implementation::OfficeTab>>,
}

impl Drop for AddinInstance {
    fn drop(&mut self) {
        if let Ok(mut lock) = self.instancia.lock()
            && let Some(app) = lock.take()
        {
            liberar_application_dispatch();
            app.shutdown();
        }
    }
}

// Implementações C-ABI para a Vtable
unsafe extern "system" fn addin_query_interface(
    this: *mut c_void,
    riid: *const GUID,
    ppv: *mut *mut c_void,
) -> HRESULT {
    if ppv.is_null() || riid.is_null() || this.is_null() {
        return E_POINTER;
    }
    unsafe { *ppv = std::ptr::null_mut() };

    let iid = unsafe { &*riid };
    if *iid == IUnknown::IID || *iid == IID_IDISPATCH || *iid == IID_IDTEXTENSIBILITY2 {
        unsafe {
            addin_add_ref(this);
            *ppv = this;
        }
        S_OK
    } else {
        E_NOINTERFACE
    }
}

unsafe extern "system" fn addin_add_ref(this: *mut c_void) -> u32 {
    if this.is_null() {
        return 0;
    }
    let instance = unsafe { &*(this as *const AddinInstance) };
    instance.ref_count.fetch_add(1, Ordering::Relaxed) + 1
}

unsafe extern "system" fn addin_release(this: *mut c_void) -> u32 {
    if this.is_null() {
        return 0;
    }
    let instance_ptr = this as *mut AddinInstance;
    let old_count = unsafe { (*instance_ptr).ref_count.fetch_sub(1, Ordering::Release) };
    if old_count == 1 {
        std::sync::atomic::fence(Ordering::Acquire);
        drop(unsafe { Box::from_raw(instance_ptr) });
        // Decrementa somente após destruir a instância para evitar DllCanUnloadNow prematuro
        OBJETOS_ATIVOS.fetch_sub(1, Ordering::AcqRel);
        0
    } else {
        old_count - 1
    }
}

unsafe extern "system" fn addin_get_type_info_count(
    _this: *mut c_void,
    pctinfo: *mut u32,
) -> HRESULT {
    if !pctinfo.is_null() {
        unsafe { *pctinfo = 0 };
    }
    S_OK
}

unsafe extern "system" fn addin_get_type_info(
    _this: *mut c_void,
    _itinfo: u32,
    _lcid: u32,
    pptinfo: *mut *mut c_void,
) -> HRESULT {
    if !pptinfo.is_null() {
        unsafe { *pptinfo = std::ptr::null_mut() };
    }
    E_NOTIMPL
}

unsafe extern "system" fn addin_get_ids_of_names(
    _this: *mut c_void,
    _riid: *const GUID,
    _rgsznames: *const PCWSTR,
    cnames: u32,
    _lcid: u32,
    rgdispid: *mut i32,
) -> HRESULT {
    const DISPID_UNKNOWN: i32 = -1;
    if !rgdispid.is_null() && cnames > 0 {
        unsafe {
            for i in 0..cnames as usize {
                *rgdispid.add(i) = DISPID_UNKNOWN;
            }
        }
    }
    DISP_E_UNKNOWNNAME
}

unsafe extern "system" fn addin_invoke(
    _this: *mut c_void,
    _dispidmember: i32,
    _riid: *const GUID,
    _lcid: u32,
    _wflags: u16,
    _pdispparams: *const c_void,
    _pvarresult: *mut c_void,
    _pexcepinfo: *mut c_void,
    _puargerr: *mut u32,
) -> HRESULT {
    DISP_E_MEMBERNOTFOUND
}

unsafe extern "system" fn addin_on_connection(
    this: *mut c_void,
    application: *mut c_void,
    connect_mode: i32,
    _add_in_inst: *mut c_void,
    _custom: *mut *mut c_void,
) -> HRESULT {
    if this.is_null() {
        return E_POINTER;
    }
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        crate::tab_manager::log_debug(&format!("addin_on_connection: mode={}", connect_mode));
        salvar_application_dispatch(application);
        let instance = unsafe { &*(this as *const AddinInstance) };
        let app = crate::implementation::OfficeTab::new();
        if let Err(e) = app.initialize() {
            crate::tab_manager::log_debug(&format!(
                "addin_on_connection: initialize falhou: {:?}",
                e
            ));
            return e.code();
        }
        let anterior = if let Ok(mut lock) = instance.instancia.lock() {
            lock.replace(app)
        } else {
            app.shutdown();
            return HRESULT(0x80004005u32 as i32);
        };
        if let Some(old_app) = anterior {
            old_app.shutdown();
        }
        S_OK
    }))
    .unwrap_or(HRESULT(0x80004005u32 as i32))
}

unsafe extern "system" fn addin_on_disconnection(
    this: *mut c_void,
    _remove_mode: i32,
    _custom: *mut *mut c_void,
) -> HRESULT {
    if this.is_null() {
        return E_POINTER;
    }
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        crate::tab_manager::log_debug(&format!(
            "addin_on_disconnection: remove_mode={}",
            _remove_mode
        ));
        liberar_application_dispatch();
        let instance = unsafe { &*(this as *const AddinInstance) };
        if let Ok(mut lock) = instance.instancia.lock()
            && let Some(app) = lock.take()
        {
            app.shutdown();
        }
        S_OK
    }))
    .unwrap_or(HRESULT(0x80004005u32 as i32))
}

unsafe extern "system" fn addin_on_add_ins_update(
    _this: *mut c_void,
    _custom: *mut *mut c_void,
) -> HRESULT {
    S_OK
}

unsafe extern "system" fn addin_on_startup_complete(
    _this: *mut c_void,
    _custom: *mut *mut c_void,
) -> HRESULT {
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        crate::tab_manager::log_debug("addin_on_startup_complete: OK (monitoramento REA ativo)");
        S_OK
    }))
    .unwrap_or(HRESULT(0x80004005u32 as i32))
}

unsafe extern "system" fn addin_on_begin_shutdown(
    this: *mut c_void,
    _custom: *mut *mut c_void,
) -> HRESULT {
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
        crate::tab_manager::log_debug("addin_on_begin_shutdown");
        liberar_application_dispatch();
        if !this.is_null() {
            let instance = unsafe { &*(this as *const AddinInstance) };
            if let Ok(mut lock) = instance.instancia.lock()
                && let Some(app) = lock.take()
            {
                app.shutdown();
            }
        }
        S_OK
    }))
    .unwrap_or(HRESULT(0x80004005u32 as i32))
}

static ADDIN_VTBL: IDTExtensibility2_Vtbl = IDTExtensibility2_Vtbl {
    QueryInterface: addin_query_interface,
    AddRef: addin_add_ref,
    Release: addin_release,
    GetTypeInfoCount: addin_get_type_info_count,
    GetTypeInfo: addin_get_type_info,
    GetIDsOfNames: addin_get_ids_of_names,
    Invoke: addin_invoke,
    OnConnection: addin_on_connection,
    OnDisconnection: addin_on_disconnection,
    OnAddInsUpdate: addin_on_add_ins_update,
    OnStartupComplete: addin_on_startup_complete,
    OnBeginShutdown: addin_on_begin_shutdown,
};

/// Guarda RAII que contabiliza objetos COM ativos (incluindo `IClassFactory`) para `DllCanUnloadNow`.
struct ContagemObjetoAtivo;

impl ContagemObjetoAtivo {
    fn new() -> Self {
        OBJETOS_ATIVOS.fetch_add(1, Ordering::AcqRel);
        Self
    }
}

impl Drop for ContagemObjetoAtivo {
    fn drop(&mut self) {
        OBJETOS_ATIVOS.fetch_sub(1, Ordering::AcqRel);
    }
}

#[implement(IClassFactory)]
struct FabricaSuplemento {
    _ativo: ContagemObjetoAtivo,
}

impl IClassFactory_Impl for FabricaSuplemento_Impl {
    fn CreateInstance(
        &self,
        externo: Option<&IUnknown>,
        riid: *const GUID,
        ppv: *mut *mut c_void,
    ) -> Result<()> {
        if ppv.is_null() || riid.is_null() {
            return Err(Error::from(E_POINTER));
        }

        unsafe { *ppv = std::ptr::null_mut() };

        if externo.is_some() {
            return Err(Error::from(CLASS_E_NOAGGREGATION));
        }

        OBJETOS_ATIVOS.fetch_add(1, Ordering::AcqRel);
        let instance = Box::new(AddinInstance {
            lp_vtbl: &ADDIN_VTBL,
            ref_count: AtomicU32::new(1),
            instancia: Mutex::new(None),
        });

        let raw = Box::into_raw(instance) as *mut c_void;
        let hr = unsafe { addin_query_interface(raw, riid, ppv) };
        unsafe { addin_release(raw) };

        if hr.0 == 0 {
            Ok(())
        } else {
            Err(Error::from(hr))
        }
    }

    fn LockServer(&self, bloquear: BOOL) -> Result<()> {
        if bloquear.as_bool() {
            BLOQUEIOS_SERVIDOR.fetch_add(1, Ordering::AcqRel);
        } else {
            let _ = BLOQUEIOS_SERVIDOR.try_update(Ordering::AcqRel, Ordering::Acquire, |total| {
                total.checked_sub(1)
            });
        }
        Ok(())
    }
}

fn consultar_interface<T: Interface>(
    objeto: &T,
    riid: *const GUID,
    ppv: *mut *mut c_void,
) -> Result<()> {
    let desconhecido = objeto.cast::<IUnknown>()?;
    unsafe {
        (Interface::vtable(&desconhecido).QueryInterface)(desconhecido.as_raw(), riid, ppv).ok()
    }
}

/// Retorna a fábrica de classe solicitada pelo carregador COM.
///
/// # Safety
/// Os ponteiros `rclsid`, `riid` e `ppv` devem ser válidos ou nulos.
pub unsafe fn get_class_object(
    rclsid: *const GUID,
    riid: *const GUID,
    ppv: *mut *mut c_void,
) -> Result<()> {
    if rclsid.is_null() || riid.is_null() || ppv.is_null() {
        return Err(Error::from(E_POINTER));
    }

    unsafe { *ppv = std::ptr::null_mut() };
    if unsafe { *rclsid } != ADDIN_CLSID {
        return Err(Error::from(CLASS_E_CLASSNOTAVAILABLE));
    }

    let fabrica: IClassFactory = FabricaSuplemento {
        _ativo: ContagemObjetoAtivo::new(),
    }
    .into();
    consultar_interface(&fabrica, riid, ppv)
}

/// Indica se o COM pode descarregar a DLL sem invalidar objetos vivos e garantindo cleanup de threads.
pub fn can_unload_now() -> bool {
    OBJETOS_ATIVOS.load(Ordering::Acquire) == 0
        && BLOQUEIOS_SERVIDOR.load(Ordering::Acquire) == 0
        && crate::tab_manager::pode_descarregar()
}
