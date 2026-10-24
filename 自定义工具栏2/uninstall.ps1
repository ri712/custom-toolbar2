# 自定义工具栏2（COM 加载项）卸载脚本
# 只删注册项和部署文件；%APPDATA%\ClassicToolbar 下的日志与备份会保留。

$ErrorActionPreference = 'Continue'
$base = Split-Path -Parent $MyInvocation.MyCommand.Path
$log  = Join-Path $base 'uninstall.log'
function L($m) { $m | Add-Content -Path $log -Encoding UTF8 }

Set-Content -Path $log -Value ('=== 卸载 自定义工具栏2  ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + ' ===') -Encoding UTF8

$clsid  = '{7A2E5C31-9B4D-4E7A-8F1B-2C3D4E5F6A70}'
$progId = 'CustomToolbar2.Connect'

if (Get-Process wps,et,wpp,WINWORD,EXCEL,POWERPNT -ErrorAction SilentlyContinue) {
    L '警告：宿主程序正在运行，DLL 可能删不掉（注册项仍会清理）'
}

# 1) Office 加载项
foreach ($app in @('Word', 'Excel', 'PowerPoint')) {
    $k = 'HKCU:\Software\Microsoft\Office\' + $app + '\Addins\' + $progId
    if (Test-Path $k) { try { Remove-Item $k -Recurse -Force; L ('已删除加载项：' + $app) } catch { L ('失败 ' + $app + '：' + $_.Exception.Message) } }
}

# 2) WPS 白名单
foreach ($comp in @('WPS', 'ET', 'WPP')) {
    $kw = 'HKCU:\Software\Kingsoft\Office\' + $comp + '\AddinsWL'
    if (Test-Path $kw) {
        try { Remove-ItemProperty -Path $kw -Name $progId -Force; L ('已移出 WPS 白名单：' + $comp) } catch { L ('失败 ' + $comp + '：' + $_.Exception.Message) }
    }
}

# 3) ProgID / CLSID（两个视图）
foreach ($p in @(('HKCU:\Software\Classes\' + $progId),
                 ('HKCU:\Software\Classes\CLSID\' + $clsid),
                 ('HKCU:\Software\Classes\WOW6432Node\CLSID\' + $clsid))) {
    if (Test-Path $p) { try { Remove-Item $p -Recurse -Force; L ('已删除：' + $p) } catch { L ('失败：' + $_.Exception.Message) } }
}

# 4) 部署的 DLL 与 ribbon（不删日志/设置）
$appDir = Join-Path $env:APPDATA 'CustomToolbar2'
foreach ($f in @('CustomToolbar2.dll')) {
    $p = Join-Path $appDir $f
    if (Test-Path $p) { try { Remove-Item $p -Force; L ('已删除：' + $p) } catch { L ('删不掉（宿主占用？）：' + $p) } }
}
foreach ($sub in @('ribbon', 'ribbon-office')) {
    $d = Join-Path $appDir $sub
    if (Test-Path $d) { try { Remove-Item $d -Recurse -Force; L ('已删除：' + $d) } catch { L ('删不掉：' + $d) } }
}

L '=== 完成 ==='
Write-Host ''
Write-Host '卸载完成。重启 WPS / Office 后生效。' -ForegroundColor Green


# 兼容清理：产品改名（2026-10-23）前的旧目录与旧 ProgId
$oldAppDir = Join-Path $env:APPDATA 'ClassicToolbar'
if (Test-Path $oldAppDir) { try { Remove-Item $oldAppDir -Recurse -Force; L 'removed old app dir' } catch { } }
$oldProgId = 'ClassicToolbar.Connect'
foreach ($app in @('Word', 'Excel', 'PowerPoint')) {
    $k = 'HKCU://Software//Microsoft//Office//' + $app + '\Addins\' + $oldProgId
    if (Test-Path $k) { try { Remove-Item $k -Recurse -Force } catch { } }
}
$koc = 'HKCU://Software//Classes//' + $oldProgId
if (Test-Path $koc) { try { Remove-Item $koc -Recurse -Force } catch { } }
Write-Host ('日志：' + $log)
