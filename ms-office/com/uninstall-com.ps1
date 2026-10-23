# uninstall-com.ps1 -- unregister the COM add-in and remove the deployed assembly.
# Reversible: build-com.ps1 re-registers it.  ASCII-only; no %VAR% syntax.
$ErrorActionPreference = 'Continue'
# project root = TWO levels up from this script (<root>\com\uninstall-com.ps1 -> <root>);
# one level would give ...\com and double every path (com\com\...).
# $MyInvocation (not $PSScriptRoot) -- the latter is empty on PowerShell 2.0.
$base = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$log = $base + '\com\_uninstall.log'
function L($m) { $m | Add-Content -Path $log -Encoding UTF8 }
Set-Content -Path $log -Value ('=== uninstall-com ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + ' ===') -Encoding UTF8

$clsid  = '{7A2E5C31-9B4D-4E7A-8F1B-2C3D4E5F6A70}'
$progId = 'CustomToolbar2.Connect'
$oldProgId = 'ClassicToolbar.Connect'

if (Get-Process WINWORD,EXCEL,POWERPNT -ErrorAction SilentlyContinue) {
    L 'WARNING: Office is running -- close Word/Excel/PowerPoint first (the DLL is locked)'
}

# 1) add-in registration for the three hosts
foreach ($app in @('Word','Excel','PowerPoint')) {
    $k = 'HKCU:\Software\Microsoft\Office\' + $app + '\Addins\' + $progId
    if (Test-Path $k) { try { Remove-Item $k -Recurse -Force -ErrorAction Stop; L ('removed add-in key: ' + $app) } catch { L ('failed: ' + $app + ' - ' + $_.Exception.Message) } }
    else { L ('add-in key not present: ' + $app) }
}

# 2) ProgID (default value + CLSID subkey) and CLSID
$k2 = 'HKCU:\Software\Classes\' + $progId
if (Test-Path $k2) { try { Remove-Item $k2 -Recurse -Force -ErrorAction Stop; L 'removed ProgID key' } catch { L ('failed ProgID: ' + $_.Exception.Message) } }
$k3 = 'HKCU:\Software\Classes\CLSID\' + $clsid
if (Test-Path $k3) { try { Remove-Item $k3 -Recurse -Force -ErrorAction Stop; L 'removed CLSID key' } catch { L ('failed CLSID: ' + $_.Exception.Message) } }
# the 32-bit registry view (32-bit Office reads COM classes from here -- see build-com.ps1)
$k4 = 'HKCU:\Software\Classes\WOW6432Node\CLSID\' + $clsid
if (Test-Path $k4) { try { Remove-Item $k4 -Recurse -Force -ErrorAction Stop; L 'removed CLSID key (WOW6432Node)' } catch { L ('failed CLSID/32: ' + $_.Exception.Message) } }

# 3) deployed assembly (keep a backup next to it)
$appDir = Join-Path $env:APPDATA 'CustomToolbar2'
$dll = Join-Path $appDir 'CustomToolbar2.dll'
if (Test-Path $dll) {
    $bak = Join-Path $base 'com\_uninstalled'
    if (-not (Test-Path $bak)) { New-Item -ItemType Directory -Path $bak -Force | Out-Null }
    try {
        Copy-Item $dll (Join-Path $bak 'CustomToolbar2.dll') -Force
        Remove-Item $dll -Force -ErrorAction Stop
        L 'deployed DLL removed (backup kept in com\_uninstalled)'
    } catch { L ('could not remove DLL: ' + $_.Exception.Message) }
} else { L 'deployed DLL not present' }

L ('still present? CLSID=' + (Test-Path $k3) + '  CLSID/32=' + (Test-Path $k4) + '  ProgID=' + (Test-Path $k2) + '  DLL=' + (Test-Path $dll))

# 旧目录（产品改名前的 ClassicToolbar）如果有残留，一并清掉
$oldDir = Join-Path $env:APPDATA 'ClassicToolbar'
if (Test-Path $oldDir) { try { Remove-Item $oldDir -Recurse -Force; L 'removed old app dir: ClassicToolbar' } catch { } }
L '=== done ==='
