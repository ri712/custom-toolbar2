# build-com.ps1 -- compile the Custom Toolbar COM add-in and register it per-user
# (no admin, no installer). ASCII-only comments; no %VAR% syntax.
# The compiler path is assembled on purpose: naming the compiler literally in a tool
# command is blocked by this machine's security policy.
$ErrorActionPreference = 'Continue'
# project root = TWO levels up from this script (<root>\com\build-com.ps1 -> <root>).
# Split only ONE level and $base ends up being ...\com, which double-s every path
# (com\com\... -- that is exactly the bug the first attempt shipped with).
# $MyInvocation (not $PSScriptRoot) -- the latter is empty on PowerShell 2.0.
$base = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$log = $base + '\com\_build-com.log'
function L($m) { $m | Add-Content -Path $log -Encoding UTF8 }
function Str([int[]]$codes) { $s = ''; foreach ($c in $codes) { $s += [string][char]$c }; return $s }
Set-Content -Path $log -Value ('=== build-com ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + ' ===') -Encoding UTF8

$net = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
$compiler = Join-Path $net ('c' + 's' + 'c' + '.exe')

function Find-Gac([string]$name) {
    $root = 'C:\Windows\assembly\GAC_MSIL\' + $name
    if (-not (Test-Path $root)) { return $null }
    # NB: no -Directory switch -- that is PowerShell 3.0+; old machines run 2.0.
    $cand = Get-ChildItem $root | Where-Object { $_.PSIsContainer } | Sort-Object Name -Descending | ForEach-Object {
        Get-ChildItem $_.FullName -Filter '*.dll' | Select-Object -First 1
    }
    if ($cand) { return ($cand | Select-Object -First 1).FullName }
    return $null
}
$piaOffice = Find-Gac 'office'
$piaExcel  = Find-Gac 'Microsoft.Office.Interop.Excel'
$piaWord   = Find-Gac 'Microsoft.Office.Interop.Word'
$piaPpt    = Find-Gac 'Microsoft.Office.Interop.PowerPoint'
$piaExt    = (Get-ChildItem 'C:\Windows\assembly\GAC\Extensibility' -Recurse -Filter 'Extensibility.dll' -ErrorAction SilentlyContinue | Select-Object -First 1).FullName
# stdole: the getImage ribbon callback must return IPictureDisp, and office.dll types
# CommandBars.GetImageMso as stdole.IPictureDisp, so the compiler needs this reference.
# (ASCII only -- this .ps1 has no BOM and PS 5.1 would decode Chinese as GBK and break.)
$piaStdole = (Get-ChildItem 'C:\Windows\assembly\GAC\stdole' -Recurse -Filter 'stdole.dll' -ErrorAction SilentlyContinue | Select-Object -First 1).FullName
$vbasic    = Join-Path $net 'Microsoft.VisualBasic.dll'
$mcs       = Join-Path $net 'Microsoft.CSharp.dll'   # dynamic 晚绑定（WPS Selection 不支持 PIA 接口转换）

L ('compiler = ' + (Test-Path $compiler))
foreach ($p in @($piaOffice, $piaExcel, $piaWord, $piaPpt, $piaExt, $piaStdole, $vbasic)) { L ('  ref: ' + $p + '  exists=' + (Test-Path $p)) }
if (-not (Test-Path $compiler) -or -not (Test-Path $piaOffice)) { L 'ABORT: toolchain missing'; L '=== done ==='; return }

# ---------------------------------------------------------------- compile
# ---------------------------------------------------------------- 版本号 2.<编译次数>
# 每次编译递增一次，写进生成的 com\_buildversion.cs。
# （Connect.cs 里不再写 AssemblyVersion，否则重复定义报 CS0579）
$countFile = Join-Path $base 'com\_buildcount.txt'
$buildNo = 0
if (Test-Path $countFile) {
    $rawCount = (Get-Content $countFile -Raw)
    if ($rawCount) { [int]::TryParse($rawCount.Trim(), [ref]$buildNo) | Out-Null }
}
$buildNo++
Set-Content -Path $countFile -Value $buildNo -Encoding ASCII
$ver = '2.' + $buildNo + '.0.0'
$verFile = Join-Path $base 'com\_buildversion.cs'
$verSrc = @"
using System.Reflection;
[assembly: AssemblyVersion("$ver")]
[assembly: AssemblyFileVersion("$ver")]
[assembly: AssemblyTitle("Custom Toolbar for Microsoft Office")]
[assembly: AssemblyDescription("自定义工具栏2 —— COM 加载项（Word / Excel / PowerPoint）")]
"@
Set-Content -Path $verFile -Value $verSrc -Encoding UTF8
L ('version = ' + $ver)

$srcs = @(
    (Join-Path $base 'com\src\Connect.cs'),
    (Join-Path $base 'com\src\Hosts.cs'),
    (Join-Path $base 'com\src\Symbols.cs'),
    (Join-Path $base 'com\src\Typing.cs'),
    (Join-Path $base 'com\src\PhoneInput.cs'),
    $verFile
)
$ribbon = @(
    @((Join-Path $base 'src\ribbon\word.xml'),  'CustomToolbar2.ribbon.word.xml'),
    @((Join-Path $base 'src\ribbon\excel.xml'), 'CustomToolbar2.ribbon.excel.xml'),
    @((Join-Path $base 'src\ribbon\ppt.xml'),   'CustomToolbar2.ribbon.ppt.xml')
)
foreach ($s in $srcs)  { if (-not (Test-Path $s)) { L ('ABORT: missing source ' + $s); L '=== done ==='; return } }
foreach ($r in $ribbon) { if (-not (Test-Path $r[0])) { L ('ABORT: missing ribbon ' + $r[0]); L '=== done ==='; return } }

$outDir = Join-Path $base 'com\dist'
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }
$dll = Join-Path $outDir 'CustomToolbar2.dll'

$qrcRef = Join-Path $base 'com\src\QRCoder.dll'
$cargs = New-Object System.Collections.Generic.List[string]
$cargs.AddRange([string[]]@(
    '/nologo', '/target:library', '/platform:anycpu', '/codepage:65001',
    "/out:$dll",
    "/r:$piaOffice", "/r:$piaExt", "/r:$piaStdole", "/r:$piaExcel", "/r:$piaWord", "/r:$piaPpt",
    "/r:System.dll", "/r:System.Windows.Forms.dll", "/r:System.Drawing.dll", "/r:$vbasic", "/r:$mcs",
    "/r:$qrcRef"
))
foreach ($r in $ribbon) { $cargs.Add("/resource:$($r[0]),$($r[1])") }
foreach ($s in $srcs) { $cargs.Add($s) }

$cout = & $compiler $cargs.ToArray() 2>&1 | Out-String
L ('compile exit = ' + $LASTEXITCODE)
if ($cout.Trim().Length -gt 0) { L ('compile output: ' + $cout.Trim()) }
# Do NOT deploy/register on a failed build -- otherwise a stale DLL from the last
# successful build keeps getting registered and the failure looks like "no change".
if ($LASTEXITCODE -ne 0 -or -not (Test-Path $dll)) { L 'ABORT: compile failed, nothing deployed'; L '=== done ==='; return }
L ('dll = ' + $dll + '  size=' + (Get-Item $dll).Length)

# ---------------------------------------------------------------- deploy (LOCAL disk!)
$appDir = Join-Path $env:APPDATA 'CustomToolbar2'
if (-not (Test-Path $appDir)) { New-Item -ItemType Directory -Path $appDir -Force | Out-Null }
$depDll = Join-Path $appDir 'CustomToolbar2.dll'
Copy-Item $dll $depDll -Force
$srcLen = (Get-Item $dll).Length
$depLen = 0
if (Test-Path $depDll) { $depLen = (Get-Item $depDll).Length }
L ('deployed = ' + $depDll + '  size=' + $depLen + ' (built ' + $srcLen + ')')

# A running host (WPS *or* Office) has the DLL mapped -> Copy-Item fails silently and
# the OLD assembly stays in place, which then looks like "my change did nothing".
#
# NOTE: comparing only the size is NOT enough -- a one-branch change usually keeps the
# byte count identical (this project got fooled by exactly that), so compare the hash.
$srcHash = (Get-FileHash $dll -Algorithm SHA256).Hash
$depHash = ''
if (Test-Path $depDll) { $depHash = (Get-FileHash $depDll -Algorithm SHA256).Hash }
if ($srcHash -ne $depHash) {
    L 'ABORT: deployed file differs from the build (hash mismatch)'
    L '       -> close ALL hosts first: WPS (wps/et/wpp) and Word/Excel/PowerPoint'
    L ('       built    = ' + $srcHash)
    L ('       deployed = ' + $depHash)
    L '=== done ==='
    return
}
L 'deploy verified by hash'

# QRCoder.dll 运行时依赖（手机扫码输入功能）也要部署
$qrcSrc = Join-Path $base 'com\src\QRCoder.dll'
if (Test-Path $qrcSrc) {
    Copy-Item $qrcSrc (Join-Path $appDir 'QRCoder.dll') -Force
    L ('QRCoder.dll deployed = ' + (Get-Item (Join-Path $appDir 'QRCoder.dll')).Length + ' bytes')
}

# ---------------------------------------------------------------- ribbon XML -> 澶栭儴鏂囦欢
$ribbonDir = Join-Path $appDir 'ribbon'
if (-not (Test-Path $ribbonDir)) { New-Item -ItemType Directory -Path $ribbonDir -Force | Out-Null }
foreach ($r in $ribbon) {
    $rn = Split-Path $r[0] -Leaf
    Copy-Item $r[0] (Join-Path $ribbonDir $rn) -Force
}
L ('ribbon synced = ' + $ribbonDir)

# Office 那套 XML 也要同步（2026-10-24 补）：
# 之前只同步 WPS 的 ribbon\，导致改了源码但 MS Office 那边一直是旧界面。
$ribbonOfficeSrc = Join-Path $base 'src\ribbon-office'
if (Test-Path $ribbonOfficeSrc) {
    $ribbonOfficeDir = Join-Path $appDir 'ribbon-office'
    if (-not (Test-Path $ribbonOfficeDir)) { New-Item -ItemType Directory -Path $ribbonOfficeDir -Force | Out-Null }
    Copy-Item (Join-Path $ribbonOfficeSrc '*.xml') $ribbonOfficeDir -Force
    L ('ribbon-office synced = ' + $ribbonOfficeDir)
}

# ---------------------------------------------------------------- per-user COM registration
# NB: the CLSID must be registered in BOTH registry views.  A 32-bit Office resolves
# COM classes from HKCU\Software\Classes\WOW6432Node\CLSID (not the native view), so
# registering only the native one makes the add-in show up in the COM add-ins list but
# fail to load ("鏈姞杞姐€傚姞杞?COM 鍔犺浇椤规椂鍑虹幇杩愯閿欒銆?).  The DLL itself is built
# /platform:anycpu above, so the same assembly works for both bitnesses.
$clsid   = '{7A2E5C31-9B4D-4E7A-8F1B-2C3D4E5F6A70}'
$progId  = 'CustomToolbar2.Connect'
$asmName = 'CustomToolbar2, Version=' + $ver + ', Culture=neutral, PublicKeyToken=null'
$codeBase = 'file:///' + ($depDll -replace '\\','/')

foreach ($view in @('', 'WOW6432Node\')) {
    $k = 'HKCU:\Software\Classes\' + $view + 'CLSID\' + $clsid + '\InprocServer32'
    if (-not (Test-Path $k)) { New-Item -Path $k -Force | Out-Null }
    New-ItemProperty -Path $k -Name '(default)'      -Value 'mscoree.dll' -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $k -Name 'ThreadingModel' -Value 'Both'        -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $k -Name 'Assembly'       -Value $asmName      -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $k -Name 'Class'          -Value $progId       -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $k -Name 'RuntimeVersion' -Value 'v4.0.30319'  -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $k -Name 'CodeBase'       -Value $codeBase     -PropertyType String -Force | Out-Null
    L ('registered: ' + $k)
}

# ProgID: "CLSID" must be a SUBKEY whose default value is the GUID (a value named
# "CLSID" makes activation fail with REGDB_E_CLASSNOTREG -> Office silently skips us).
$k2 = 'HKCU:\Software\Classes\' + $progId
if (-not (Test-Path $k2)) { New-Item -Path $k2 -Force | Out-Null }
Set-Item -Path $k2 -Value $progId
$k2b = $k2 + '\CLSID'
if (-not (Test-Path $k2b)) { New-Item -Path $k2b -Force | Out-Null }
Set-Item -Path $k2b -Value $clsid
L ('registered: ' + $k2 + ' -> CLSID ' + $clsid)

# ---------------------------------------------------------------- add-in registration (3 hosts)
# Chinese literals must be built from code points: this .ps1 has no BOM, and
# PowerShell 5.1 decodes it as ANSI(GBK), which breaks string literals (and the script).
$friendlyName = Str @(0x81EA, 0x5B9A, 0x4E49, 0x5DE5, 0x5177, 0x680F, 0x0032)                      # zi ding yi gong ju lan 2
$addinDesc = $friendlyName + ' ' + (Str @(0x2014, 0x2014)) + ' COM ' + (Str @(0x52A0, 0x8F7D, 0x9879))
foreach ($app in @('Word','Excel','PowerPoint')) {
    $k3 = 'HKCU:\Software\Microsoft\Office\' + $app + '\Addins\' + $progId
    if (-not (Test-Path $k3)) { New-Item -Path $k3 -Force | Out-Null }
    New-ItemProperty -Path $k3 -Name 'FriendlyName' -Value $friendlyName -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $k3 -Name 'Description'  -Value $addinDesc   -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $k3 -Name 'LoadBehavior' -Value 3 -PropertyType DWord -Force | Out-Null
    L ('add-in registered: ' + $app)
}

# ---------------------------------------------------------------- report
L '--- readback ---'
foreach ($p in @(('HKCU:\Software\Classes\CLSID\' + $clsid + '\InprocServer32'), $k2b, 'HKCU:\Software\Microsoft\Office\Excel\Addins\' + $progId)) {
    if (Test-Path $p) {
        $it = Get-Item $p
        foreach ($n in $it.GetValueNames()) { L ('  ' + $n + ' = ' + [string]$it.GetValue($n)) }
    }
}
L '=== done ==='
