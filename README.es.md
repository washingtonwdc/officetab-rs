# OfficeTab-rs 📑✨

<p align="center"><a href="README.md">🇧🇷 Português</a> | <a href="README.en.md">🇺🇸 English</a> | <b>🇪🇸 Español</b></p>

> **Complemento COM nativo en Rust que añade una interfaz de documentos con pestañas (TDI), ultrarrápida y sin parpadeos, a toda la suite Microsoft Office.**

[![Descarga Directa v0.3.1](https://img.shields.io/badge/Descarga_Directa-v0.3.1_(Setup_x64)-blue?style=for-the-badge&logo=windows)](https://github.com/washingtonwdc/officetab-rs/releases/latest)
[![Licencia](https://img.shields.io/badge/Licencia-Apache_2.0-blue.svg?style=for-the-badge)](LICENSE)
[![Rust](https://img.shields.io/badge/Rust-2024-orange.svg?style=for-the-badge&logo=rust)](https://www.rust-lang.org/)
[![Microsoft Office](https://img.shields.io/badge/Office-2016_%7C_2019_%7C_2021_%7C_365-green.svg?style=for-the-badge)](https://www.office.com/)

---

### 🎨 Galería Visual — Pestañas Reales en Office y Configurador Fluent Design

| Pestañas Reales en Microsoft Word | Pestañas Reales en Microsoft Excel |
| :---: | :---: |
| ![Pestañas en Microsoft Word](docs/images/word-tabs.png) | ![Pestañas en Microsoft Excel](docs/images/excel-tabs.png) |

| Los 5 Estilos de Pestañas (Chrome, Fluent, Glass 3D, Clásico y Minimalista) | Panel de Configuración Moderno (Modo Claro/Oscuro y Vista Previa en Vivo) |
| :---: | :---: |
| ![Estilos de Pestañas de OfficeTab-rs](docs/images/tab-styles.jpg) | ![Configurador Fluent Design de OfficeTab-rs](docs/images/configurator-fluent.jpg) |

---

## Índice

- [Visión General](#-visión-general)
- [Novedades de la v0.3.1](#-novedades-de-la-v031)
- [Características Principales](#-características-principales)
- [Suite Microsoft Office Compatible](#-suite-microsoft-office-compatible)
- [Atajos e Interacciones](#-atajos-e-interacciones)
- [Instalación](#-instalación)
- [Compilación y Desarrollo](#-compilación-y-desarrollo)
- [Diagnóstico y Depuración](#-diagnóstico-y-depuración)
- [Arquitectura del Proyecto](#-arquitectura-del-proyecto)
- [Hoja de Ruta y Cómo Ayudar](#-hoja-de-ruta-y-cómo-ayudar)
- [Documentación Adicional](#-documentación-adicional)
- [Licencia](#-licencia)

---

## 📌 Visión General

**OfficeTab-rs** es un complemento COM (*in-process DLL*) escrito 100% en **Rust** sobre las APIs nativas Win32 (`windows-rs`), diseñado para transformar la navegación entre documentos en Microsoft Office en una experiencia fluida al estilo navegador — con alto rendimiento, renderizado GDI con *double-buffering* (cero *flicker*), seguridad de memoria e integración nativa mediante COM (`IDispatch`).

---

## 🆕 Novedades de la v0.3.1

La versión **0.3.1** presenta un panel de configuración completamente rediseñado en **Windows 11 Fluent Design**, **recarga en tiempo real**, **5 estilos de pestañas configurables**, **adaptación automática al Modo Oscuro de Office** y **soporte multilingüe (PT-BR, EN, ES)**.

<details>
<summary>Haz clic para ver los detalles técnicos de la v0.3.1</summary>

- **Configurador Windows 11 Fluent Design (`officetab-config.exe`):** barra lateral (*sidebar*), cambio entre modo claro y oscuro, *toggle switches* modernos, vista previa en vivo fiel al tema, soporte dinámico multimonitor/DPI (`WM_DPICHANGED`) y navegación por teclado (`IsDialogMessageW`).
- **Recarga en Tiempo Real en Office:** al guardar o importar configuraciones, todas las ventanas abiertas de Office reciben `WM_OFFICETAB_RECARREGAR` y aplican inmediatamente el nuevo tema, estilo, idioma y fuente sin reiniciar la aplicación.
- **5 Estilos Visuales de Pestañas:** elige entre **Chrome** (redondeado moderno), **Fluent** (elevado con acento), **Glass 3D** (profundidad adaptable para temas claros y oscuros), **Clásico** (rectangular tradicional) y **Minimalista** (línea inferior limpia), con recorte `SetWindowRgn` alineado al estilo activo.
- **Adaptación Automática al Modo Oscuro de Office:** detección automática de la cinta (Ribbon) oscura de Office para garantizar un contraste perfecto en textos, bordes y botón `+` incluso cuando se usa un tema claro.
- **Soporte Multilingüe (`pt`, `en`, `es`):** selector de idioma con cambio en vivo en el configurador y traducción automática de tooltips y menú contextual de las pestañas en Office.
- **Estabilidad COM, Win32 y Persistencia:** guards RAII para `VARIANT` (`VariantClear`), `HKEY` (`RegCloseKey`) y `LoadLibraryW`/`FreeLibrary`, escritura atómica de archivos JSON portátiles, sincronización completa de favoritos en el Registro y validación de arquitectura PE en el instalador.

</details>

---

## ✨ Características Principales

### 🗂️ Gestión de Múltiples Archivos en Una Sola Ventana
- **Modo Ventana Única (Single Window Mode):** mantiene una única ventana visible en pantalla y en la barra de tareas mientras alternas entre documentos abiertos en Word, Excel, PowerPoint y demás aplicaciones de la suite.
- **Orden Global Estable (`ordem_global`):** todas las ventanas comparten exactamente el mismo orden de pestañas — al hacer clic en una pestaña, permanece en su posición y se destaca como activa.

### 🌐 Flujo de Trabajo al Estilo Navegador
- **Cambio en 1 Clic:** cambio inmediato con repintado forzado fuera del lock global (cero retraso y cero pantalla blanca).
- **Cierre Seguro Nativo vía COM:** al cerrar una pestaña con el botón `×` (con tooltip traducido), clic central o `Ctrl+W`, el complemento invoca `Workbooks(i).Close()`, `Documents(i).Close()` o `Presentations(i).Close()` directamente vía COM, cerrando únicamente el archivo seleccionado sin cerrar toda la aplicación.
- **Renombrar y Guardar Directamente desde la Pestaña:** usa **Renombrar y Guardar...** en el menú contextual para guardar el documento activo con un nuevo nombre mediante COM (`SaveAs`), manteniendo el foco y la sincronización.
- **Creación Rápida:** haz clic en el botón `+` o doble clic en el área libre de la barra para abrir un nuevo documento vía COM.

### 📑 Agrupación Flexible con Arrastrar y Soltar
- **Arrastrar y Soltar (`Drag-and-Drop`) en la Barra:** arrastra cualquier pestaña horizontalmente para reordenar y organizar tus archivos por proyecto o prioridad en tiempo real.

### 🏷️ Etiquetas de Color Inteligentes
- **Color Individual por Pestaña:** haz clic derecho sobre cualquier pestaña para asignar una etiqueta de color (`Verde`, `Azul`, `Morado`, `Rojo` o `Limpiar Color`), facilitando la identificación visual instantánea entre decenas de archivos.
- **Persistencia de Tema y Acento:** admite temas claros/oscuros, colores personalizados y guardado de `CustomAccentColor` en el Registro de Windows (`HKCU`) o en archivo JSON portátil.

### 🎨 Diseño Adaptativo y Cero Parpadeo
- **Identidad Visual por Aplicación:** insignia nativa a la izquierda de cada pestaña (`W`, `X`, `P`, `A`, `J`, `V`, `B`), pestaña activa resaltada con la fuente y tamaño del tema, y ancho cómodo para mostrar nombres completos.
- **Fondo Transparente Sincronizado con el Tema de Office:** muestreo automático del color real de la interfaz de Office (`amostrar_cor_office`) combinado con recorte `SetWindowRgn` y *double-buffering* GDI (`CreateCompatibleDC` + `BitBlt`), eliminando franjas blancas y parpadeos.
- **Detección Inteligente de Pantalla de Inicio y Backstage:** oculta automáticamente la barra en la pantalla de inicio, en el menú *Archivo* (Backstage) y en el modo presentación de PowerPoint.

---

## 🧩 Suite Microsoft Office Compatible

El registro COM activa automáticamente el complemento (`OfficeTabRs.Connect`, `LoadBehavior = 3`) en las **7 aplicaciones** de la suite, todas compatibles con los **5 estilos configurables** y **paleta adaptativa por aplicación**:

| Aplicación | Clase Principal | Insignia | Estilo Visual de Pestaña |
| :--- | :--- | :---: | :--- |
| **Microsoft Word** | `OpusApp` | `W` (Azul) | 5 estilos configurables + paleta adaptativa |
| **Microsoft Excel** | `XLMAIN` | `X` (Verde) | 5 estilos configurables + paleta adaptativa |
| **Microsoft PowerPoint** | `PPTFrameClass` | `P` (Naranja) | 5 estilos configurables + paleta adaptativa |
| **Microsoft Access** | `OMain` | `A` (Burdeos) | 5 estilos configurables + paleta adaptativa |
| **Microsoft Project** | `JWinProj` / `WINPROJ` | `J` (Verde) | 5 estilos configurables + paleta adaptativa |
| **Microsoft Visio** | `VISIOA` | `V` (Azul) | 5 estilos configurables + paleta adaptativa |
| **Microsoft Publisher** | `MSPUB` | `B` (Verde azulado) | 5 estilos configurables + paleta adaptativa |

---

## ⌨️ Atajos e Interacciones

| Acción | Atajo / Gesto |
| :--- | :--- |
| Cambiar a la pestaña siguiente | `Ctrl + Tab` o rueda del ratón sobre la barra |
| Cambiar a la pestaña anterior | `Ctrl + Shift + Tab` o rueda del ratón |
| Crear nuevo documento | Botón `+`, doble clic en la barra o `Ctrl + T` |
| Cerrar solo la pestaña actual | Botón `×`, clic central, `Ctrl + W` o `Ctrl + F4` |
| Reordenar pestañas | Arrastrar y soltar (`Drag-and-Drop`) horizontalmente |
| Etiquetas de color y más acciones | Clic derecho sobre la pestaña (Cerrar Otras, Cerrar a la Derecha, Copiar Ruta, Abrir Carpeta, Color de Pestaña) |

---

## 🚀 Instalación

### Opción 1: Instalador Gráfico de Windows (Recomendado)
Descarga y ejecuta el instalador Inno Setup desde [**Releases (`OfficeTab-rs-Setup-v0.3.1.exe`)**](https://github.com/washingtonwdc/officetab-rs/releases/latest):
- Instala la DLL COM x64 (`officetab_rs.dll`), el configurador (`officetab-config.exe`) y el icono oficial (`officetab-config.ico`).
- Registra automáticamente el complemento en las 7 aplicaciones de Office y limpia entradas antiguas en *Elementos deshabilitados (Resiliency)*.

### Opción 2: Script en 1 Clic (`Instalar.bat` / PowerShell)
```powershell
# Instalar y registrar el complemento COM
.\Instalar-OfficeTab.ps1

# Verificar integridad y registro COM
.\Testar-OfficeTab.ps1

# Desinstalación limpia
.\Desinstalar-OfficeTab.ps1
```
También puedes hacer doble clic en [`Instalar.bat`](Instalar.bat), [`Configurar.bat`](Configurar.bat), [`Testar.bat`](Testar.bat) o [`Desinstalar.bat`](Desinstalar.bat).

> Consulta la guía detallada en [`GUIA_INSTALADORES.md`](GUIA_INSTALADORES.md).

---

## 🛠️ Compilación y Desarrollo

### Requisitos Previos
- Windows 10 u 11 (x64)
- Microsoft Office 2016, 2019, 2021 o Microsoft 365 (x64)
- [Rust Toolchain](https://rustup.rs/) (edición 2024)
- [Inno Setup 6](https://jrsoftware.org/isinfo.php) (opcional, solo para generar el instalador `.exe`)

### Comandos de Verificación y Compilación
```powershell
# Clonar el repositorio
git clone https://github.com/washingtonwdc/officetab-rs.git
cd officetab-rs

# Validación estricta de calidad (0 warnings)
cargo clippy --all-targets -- -W clippy::all

# Ejecutar toda la suite de pruebas (52 pruebas unitarias)
cargo test --workspace

# Generar binarios optimizados de producción (target\release\officetab_rs.dll y officetab-config.exe)
cargo build --release --lib --bin officetab-config

# Generar el instalador gráfico Windows con Inno Setup 6 (salida en dist\OfficeTab-rs-Setup-v0.3.1.exe)
& "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" installer.iss
```

---

## 🔍 Diagnóstico y Depuración

Para mantener la máxima fluidez en el hilo de UI de Office, el registro de logs en disco está **desactivado por defecto**.

Si necesitas investigar algún comportamiento en un entorno específico, define la variable de entorno `OFFICETAB_DEBUG=1` antes de abrir Office:

```powershell
$env:OFFICETAB_DEBUG = "1"
```

Con la variable activa, el complemento guarda eventos de diagnóstico en `officetab.log` en el mismo directorio que `officetab_rs.dll`.

---

## 🏗️ Arquitectura del Proyecto

```text
officetab-rs/
├── src/
│   ├── lib.rs                 # Exportaciones COM (DllGetClassObject, DllCanUnloadNow, DllRegisterServer)
│   ├── com_addin_simple.rs    # ABI binario IDTExtensibility2/IClassFactory, VariantGuard y automatización COM
│   ├── tab_manager.rs         # Ciclo de vida Win32, Modo Ventana Única, 5 estilos, i18n, Modo Oscuro de Office
│   ├── tab_control.rs         # Subclassing de SysTabControl32, drag-and-drop, WM_ERASEBKGND y DPI
│   ├── subclass.rs            # Subclassing de ventanas Office y despacho diferido de mensajes WM_APP
│   ├── theme.rs               # Paletas, presets y utilidades GDI
│   ├── persistence.rs         # Persistencia en el Registro (HKCU) con RAII y modo portátil JSON atómico
│   ├── utils.rs               # Utilidades de DPI, rutas de documentos y portapapeles
│   ├── implementation.rs      # Orquestación de inicio y cierre del complemento
│   ├── license.rs             # Módulo de persistencia y validación offline de licencia
│   └── config_main.rs         # Configurador gráfico Fluent Design (officetab-config.exe)
├── docs/
│   ├── images/                # Capturas e icono oficial usados en la documentación
│   ├── API.md                 # Referencia de la API pública en Rust
│   └── DEVELOPER_GUIDE.md     # Guía técnica de arquitectura y mantenimiento
├── build.rs                   # Script de compilación (embebe icono y manifiesto en el configurador)
├── installer.iss              # Script del instalador Inno Setup 6
├── officetab-config.ico       # Icono oficial de la aplicación y del instalador
├── officetab-config.manifest  # Manifiesto Win32 (Common Controls v6 + PerMonitorV2 DPI)
├── Instalar-OfficeTab.ps1     # Script automatizado de instalación y registro COM
├── Desinstalar-OfficeTab.ps1  # Script de eliminación limpia
├── Testar-OfficeTab.ps1       # Script de diagnóstico y verificación de integridad
└── Cargo.toml                 # Manifiesto del paquete y features Win32
```

---

## 🤝 Hoja de Ruta y Cómo Ayudar

**OfficeTab-rs** es un proyecto independiente de código abierto y la participación de la comunidad marca la diferencia:

- **Prueba en distintas versiones de Office:** pruébalo en Office 2016, 2019, 2021 y Microsoft 365 (temas Claro, Multicolor, Gris Oscuro y Negro) y reporta cualquier incompatibilidad.
- **Abre Issues con logs de diagnóstico:** al encontrar un error, activa `$env:OFFICETAB_DEBUG = "1"`, reproduce el problema y adjunta `officetab.log` en el Issue.
- **Contribuye con código y traducciones:** ¡los Pull Requests para nuevos idiomas, mejoras de accesibilidad, posicionamiento lateral/inferior de la barra de pestañas y nuevos presets de temas son muy bienvenidos! Consulta [`CONTRIBUTING.md`](CONTRIBUTING.md).

---

## 📚 Documentación Adicional

- [**Registro de Cambios (`CHANGELOG.md`)**](CHANGELOG.md)
- [**Referencia de la API (`docs/API.md`)**](docs/API.md)
- [**Guía del Desarrollador (`docs/DEVELOPER_GUIDE.md`)**](docs/DEVELOPER_GUIDE.md)
- [**Guía de Instaladores (`GUIA_INSTALADORES.md`)**](GUIA_INSTALADORES.md)
- [**Cómo Contribuir (`CONTRIBUTING.md`)**](CONTRIBUTING.md)

---

## 📜 Licencia

Distribuido bajo la licencia **[Apache License 2.0](LICENSE)**.  
Implementación independiente de código abierto, sin ningún código propietario de terceros.
