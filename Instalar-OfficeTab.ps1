# ==============================================================================
# Instalar-OfficeTab.ps1
# Script de instalacao e registro do suplemento COM Office Tab (Rust)
# ==============================================================================

[CmdletBinding()]
param(
    [string]$DllPath = ""
)

$ErrorActionPreference = "Stop"

if (-not $DllPath) {
    $candidatos = @(
        (Join-Path $PSScriptRoot "officetab_rs.dll"),
        (Join-Path $PSScriptRoot "target\release\officetab_rs.dll")
    )
    foreach ($cand in $candidatos) {
        if (Test-Path $cand) {
            $DllPath = $cand
            break
        }
    }
}

Write-Host "=== Instalacao do Office Tab Pro (Rust) ===" -ForegroundColor Cyan

# 1. Validar existencia do binario da DLL
if ([string]::IsNullOrWhiteSpace($DllPath) -or -not (Test-Path -LiteralPath $DllPath)) {
    Write-Error "Arquivo DLL nao encontrado em '$DllPath'. Compile o projeto antes com 'cargo build --release'."
    exit 1
}

$FullPath = (Resolve-Path -LiteralPath $DllPath).Path
Write-Host "[OK] DLL localizada: $FullPath" -ForegroundColor Green

# Verificar arquitetura PE da DLL (x86 vs x64) e compatibilidade com o Office instalado
try {
    $bytes = [System.IO.File]::ReadAllBytes($FullPath)
    if ($bytes.Length -ge 64) {
        $peOffset = [BitConverter]::ToInt32($bytes, 60)
        if ($peOffset -gt 0 -and ($peOffset + 6) -le $bytes.Length) {
            $machine = [BitConverter]::ToUInt16($bytes, $peOffset + 4)
            $dllArch = switch ($machine) {
                0x8664 { "x64" }
                0x014c { "x86" }
                0xAA64 { "ARM64" }
                default { "desconhecida (0x$($machine.ToString('X4')))" }
            }
            Write-Host "[INFO] Arquitetura da DLL: $dllArch" -ForegroundColor Cyan

            $c2rPlatform = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" -Name "Platform" -ErrorAction SilentlyContinue).Platform
            if (-not $c2rPlatform) {
                $c2rPlatform = (Get-ItemProperty -Path "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun\Configuration" -Name "Platform" -ErrorAction SilentlyContinue).Platform
            }
            if ($c2rPlatform -and (($c2rPlatform -eq "x86" -and $dllArch -eq "x64") -or ($c2rPlatform -eq "x64" -and $dllArch -eq "x86"))) {
                Write-Warning "Incompatibilidade de arquitetura detectada: Office instalado e '$c2rPlatform', mas a DLL e '$dllArch'. O suplemento nao carregara no Office."
            }
        }
    }
} catch {
    Write-Warning "Nao foi possivel inspecionar a arquitetura PE da DLL: $_"
}

# Limpar chaves legadas com conflito se existirem no escopo do usuario
Remove-Item -Path "HKCU:\Software\Classes\OfficeTabs.Connect" -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item -Path "HKCU:\Software\Classes\CLSID\{1c8ba3cd-5248-4611-8a6e-8ccbaf89b651}" -Recurse -Force -ErrorAction SilentlyContinue
foreach ($OldApp in @("Word", "Excel", "PowerPoint", "Access", "Project", "Visio", "Publisher")) {
    Remove-Item -Path "HKCU:\Software\Microsoft\Office\$OldApp\Addins\OfficeTabs.Connect" -Recurse -Force -ErrorAction SilentlyContinue
}

$ProgId = "OfficeTabRs.Connect"
$Clsid = "{9a1929ef-1495-413e-993c-326dd15e35df}"
$Descricao = "Office Tab Rust"
$Aplicativos = @("Word", "Excel", "PowerPoint", "Access", "Project", "Visio", "Publisher")

# 2. Registrar ProgID em HKCU:\Software\Classes
$ProgIdPath = "HKCU:\Software\Classes\$ProgId"
New-Item -Path $ProgIdPath -Force | Out-Null
Set-ItemProperty -Path $ProgIdPath -Name "(Default)" -Value $Descricao

$ProgIdClsidPath = "$ProgIdPath\CLSID"
New-Item -Path $ProgIdClsidPath -Force | Out-Null
Set-ItemProperty -Path $ProgIdClsidPath -Name "(Default)" -Value $Clsid
Write-Host "[OK] ProgID '$ProgId' registrado em HKCU:\Software\Classes" -ForegroundColor Green

# 3. Registrar CLSID e InprocServer32 em HKCU:\Software\Classes\CLSID
$ClsidPath = "HKCU:\Software\Classes\CLSID\$Clsid"
New-Item -Path $ClsidPath -Force | Out-Null
Set-ItemProperty -Path $ClsidPath -Name "(Default)" -Value $Descricao
Set-ItemProperty -Path $ClsidPath -Name "ProgID" -Value $ProgId

$ClsidProgIdPath = "$ClsidPath\ProgID"
New-Item -Path $ClsidProgIdPath -Force | Out-Null
Set-ItemProperty -Path $ClsidProgIdPath -Name "(Default)" -Value $ProgId

$InprocPath = "$ClsidPath\InprocServer32"
New-Item -Path $InprocPath -Force | Out-Null
Set-ItemProperty -Path $InprocPath -Name "(Default)" -Value $FullPath
Set-ItemProperty -Path $InprocPath -Name "ThreadingModel" -Value "Apartment"
Write-Host "[OK] CLSID '$Clsid' apontando para '$FullPath' com ThreadingModel Apartment" -ForegroundColor Green

# 4. Registrar Suplemento nos Aplicativos do Microsoft Office
foreach ($App in $Aplicativos) {
    $AddinPath = "HKCU:\Software\Microsoft\Office\$App\Addins\$ProgId"
    New-Item -Path $AddinPath -Force | Out-Null
    Set-ItemProperty -Path $AddinPath -Name "FriendlyName" -Value $Descricao
    Set-ItemProperty -Path $AddinPath -Name "Description" -Value $Descricao
    Set-ItemProperty -Path $AddinPath -Name "LoadBehavior" -Value 3 -Type DWord
    Set-ItemProperty -Path $AddinPath -Name "CommandLineSafe" -Value 0 -Type DWord
    Write-Host "[OK] Suplemento registrado para Microsoft $App (LoadBehavior=3)" -ForegroundColor Green
}

# 5. Limpar entradas em Itens Desabilitados (Resiliency) do Office (versoes 14.0, 15.0 e 16.0)
foreach ($VersaoOffice in @("14.0", "15.0", "16.0")) {
    foreach ($App in $Aplicativos) {
        $ResiliencyPath = "HKCU:\Software\Microsoft\Office\$VersaoOffice\$App\Resiliency\DisabledItems"
        if (Test-Path $ResiliencyPath) {
            $props = Get-ItemProperty $ResiliencyPath
            $props.PSObject.Properties | Where-Object { $_.Name -notin @("PSPath", "PSParentPath", "PSChildName", "PSDrive", "PSProvider") } | ForEach-Object {
                $val = $_.Value
                if ($val -is [byte[]]) {
                    $str = [System.Text.Encoding]::Unicode.GetString($val)
                    if ($str -match "officetab" -or $str -match "OfficeTabs") {
                        Remove-ItemProperty -Path $ResiliencyPath -Name $_.Name -Force
                        Write-Host "[OK] Removido da lista de Itens Desabilitados do Microsoft $App $VersaoOffice (ID $($_.Name))" -ForegroundColor Yellow
                    }
                }
            }
        }
    }
}

# 6. Verificar se processos do Office estao abertos
$processosAbertos = Get-Process winword, excel, powerpnt, msaccess, winproj, visio, mspub -ErrorAction SilentlyContinue
if ($processosAbertos) {
    Write-Host "`n[AVISO] Aplicativos do Office foram detectados em execucao ($($processosAbertos.ProcessName -join ', '))." -ForegroundColor Yellow
    Write-Host "Feche e reabra os aplicativos do Office para que o novo suplemento seja carregado." -ForegroundColor Yellow
}

Write-Host "`n[SUCESSO] Office Tab Pro (Rust) instalado e ativado com sucesso no perfil do usuario!" -ForegroundColor Green

