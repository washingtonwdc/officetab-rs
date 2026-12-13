// Registro COM e integração com Microsoft Office no Registro do Windows.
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
//! Registro COM e integração com Microsoft Office no Registro do Windows.

use std::path::PathBuf;
use windows::Win32::Foundation::WIN32_ERROR;
use windows::Win32::System::Registry::{
    HKEY, HKEY_CURRENT_USER, REG_DWORD, REG_OPEN_CREATE_OPTIONS, REG_SAM_FLAGS, REG_SZ,
    RegCloseKey, RegCreateKeyExW, RegDeleteTreeW, RegSetValueExW,
};
use windows::core::{PCWSTR, Result};

const ADDIN_PROG_ID: &str = crate::com_addin_simple::ADDIN_PROG_ID;
const ADDIN_DESC: &str = "Office Tab Rust";
const LOAD_BEHAVIOR: u32 = 3; // 3 = Carregar na inicialização do Office

/// Formata `crate::com_addin_simple::ADDIN_CLSID` como `{xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx}`
/// evitando duplicação manual do GUID no registro.
fn formatar_clsid() -> String {
    let g = crate::com_addin_simple::ADDIN_CLSID;
    format!(
        "{{{:08x}-{:04x}-{:04x}-{:02x}{:02x}-{:02x}{:02x}{:02x}{:02x}{:02x}{:02x}}}",
        g.data1,
        g.data2,
        g.data3,
        g.data4[0],
        g.data4[1],
        g.data4[2],
        g.data4[3],
        g.data4[4],
        g.data4[5],
        g.data4[6],
        g.data4[7],
    )
}

const OFFICE_APPS: &[&str] = &[
    "Word",
    "Excel",
    "PowerPoint",
    "Access",
    "Project",
    "Visio",
    "Publisher",
];

fn registry_error(status: WIN32_ERROR) -> windows::core::Error {
    windows::core::HRESULT::from_win32(status.0).into()
}

fn criar_chave(hkey_raiz: HKEY, subkey: &str) -> Result<HKEY> {
    unsafe {
        let subkey_utf16: Vec<u16> = subkey.encode_utf16().chain(std::iter::once(0)).collect();
        let mut hkey_resultado = HKEY::default();

        let status = RegCreateKeyExW(
            hkey_raiz,
            PCWSTR(subkey_utf16.as_ptr()),
            0,
            None,
            REG_OPEN_CREATE_OPTIONS(0),
            REG_SAM_FLAGS(0x00020006), // KEY_WRITE | KEY_READ
            None,
            &mut hkey_resultado,
            None,
        );

        if status != WIN32_ERROR(0) {
            return Err(registry_error(status));
        }

        Ok(hkey_resultado)
    }
}

fn definir_valor_string(hkey: HKEY, nome: Option<&str>, valor: &str) -> Result<()> {
    unsafe {
        let nome_utf16: Option<Vec<u16>> =
            nome.map(|n| n.encode_utf16().chain(std::iter::once(0)).collect());
        let nome_ptr = nome_utf16
            .as_ref()
            .map(|v| PCWSTR(v.as_ptr()))
            .unwrap_or_else(PCWSTR::null);

        let mut val_utf16: Vec<u16> = valor.encode_utf16().chain(std::iter::once(0)).collect();
        let bytes_len = val_utf16.len() * 2;

        let status = RegSetValueExW(
            hkey,
            nome_ptr,
            0,
            REG_SZ,
            Some(std::slice::from_raw_parts(
                val_utf16.as_mut_ptr() as *const u8,
                bytes_len,
            )),
        );

        if status != WIN32_ERROR(0) {
            return Err(registry_error(status));
        }

        Ok(())
    }
}

fn definir_valor_dword(hkey: HKEY, nome: &str, valor: u32) -> Result<()> {
    unsafe {
        let nome_utf16: Vec<u16> = nome.encode_utf16().chain(std::iter::once(0)).collect();
        let bytes = valor.to_ne_bytes();

        let status = RegSetValueExW(
            hkey,
            PCWSTR(nome_utf16.as_ptr()),
            0,
            REG_DWORD,
            Some(&bytes),
        );

        if status != WIN32_ERROR(0) {
            return Err(registry_error(status));
        }

        Ok(())
    }
}

/// Registra o servidor COM no escopo do usuário atual (HKCU).
pub fn register_server() -> Result<()> {
    let clsid_str = formatar_clsid();
    let dll_path = crate::utils::get_current_module_path()
        .unwrap_or_else(|_| PathBuf::from("officetab_rs.dll"));
    let dll_path_str = dll_path.to_string_lossy().to_string();

    struct RegKey(HKEY);
    impl Drop for RegKey {
        fn drop(&mut self) {
            unsafe {
                let _ = RegCloseKey(self.0);
            }
        }
    }

    // 1. Registrar ProgID em HKCU\Software\Classes\OfficeTabRs.Connect
    let k_progid = RegKey(criar_chave(
        HKEY_CURRENT_USER,
        &format!("Software\\Classes\\{}", ADDIN_PROG_ID),
    )?);
    definir_valor_string(k_progid.0, None, ADDIN_DESC)?;

    let k_progid_clsid = RegKey(criar_chave(
        HKEY_CURRENT_USER,
        &format!("Software\\Classes\\{}\\CLSID", ADDIN_PROG_ID),
    )?);
    definir_valor_string(k_progid_clsid.0, None, &clsid_str)?;

    // 2. Registrar CLSID em HKCU\Software\Classes\CLSID\{GUID}
    let k_clsid = RegKey(criar_chave(
        HKEY_CURRENT_USER,
        &format!("Software\\Classes\\CLSID\\{}", clsid_str),
    )?);
    definir_valor_string(k_clsid.0, None, ADDIN_DESC)?;
    definir_valor_string(k_clsid.0, Some("ProgID"), ADDIN_PROG_ID)?;

    let k_clsid_progid = RegKey(criar_chave(
        HKEY_CURRENT_USER,
        &format!("Software\\Classes\\CLSID\\{}\\ProgID", clsid_str),
    )?);
    definir_valor_string(k_clsid_progid.0, None, ADDIN_PROG_ID)?;

    let k_inproc = RegKey(criar_chave(
        HKEY_CURRENT_USER,
        &format!("Software\\Classes\\CLSID\\{}\\InprocServer32", clsid_str),
    )?);
    definir_valor_string(k_inproc.0, None, &dll_path_str)?;
    definir_valor_string(k_inproc.0, Some("ThreadingModel"), "Apartment")?;

    // 3. Registrar Add-in para todos os 7 aplicativos Office (Word, Excel, PowerPoint, Access, Project, Visio, Publisher)
    for app in OFFICE_APPS {
        let subkey = format!(
            "Software\\Microsoft\\Office\\{}\\Addins\\{}",
            app, ADDIN_PROG_ID
        );
        let k_addin = RegKey(criar_chave(HKEY_CURRENT_USER, &subkey)?);
        definir_valor_string(k_addin.0, Some("FriendlyName"), ADDIN_DESC)?;
        definir_valor_string(k_addin.0, Some("Description"), ADDIN_DESC)?;
        definir_valor_dword(k_addin.0, "LoadBehavior", LOAD_BEHAVIOR)?;
        definir_valor_dword(k_addin.0, "CommandLineSafe", 0)?;
    }

    Ok(())
}

fn apagar_arvore_registro(subkey: &str) -> Result<()> {
    const ERROR_FILE_NOT_FOUND: WIN32_ERROR = WIN32_ERROR(2);
    const ERROR_PATH_NOT_FOUND: WIN32_ERROR = WIN32_ERROR(3);

    let utf16: Vec<u16> = subkey.encode_utf16().chain(std::iter::once(0)).collect();
    let status = unsafe { RegDeleteTreeW(HKEY_CURRENT_USER, PCWSTR(utf16.as_ptr())) };
    if status == WIN32_ERROR(0) || status == ERROR_FILE_NOT_FOUND || status == ERROR_PATH_NOT_FOUND
    {
        Ok(())
    } else {
        Err(registry_error(status))
    }
}

/// Remove as entradas do servidor COM e suplemento do Registro do Windows.
pub fn unregister_server() -> Result<()> {
    let clsid_str = formatar_clsid();

    // Remover ProgID
    apagar_arvore_registro(&format!("Software\\Classes\\{}", ADDIN_PROG_ID))?;

    // Remover CLSID
    apagar_arvore_registro(&format!("Software\\Classes\\CLSID\\{}", clsid_str))?;

    // Remover dos aplicativos Office
    for app in OFFICE_APPS {
        apagar_arvore_registro(&format!(
            "Software\\Microsoft\\Office\\{}\\Addins\\{}",
            app, ADDIN_PROG_ID
        ))?;
    }

    Ok(())
}
