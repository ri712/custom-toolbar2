# 自定义工具栏2（COM 加载项）安装脚本
# 装到当前用户，不需要管理员权限。
#
# 做四件事：
#   1. 把 DLL 和两套 ribbon 复制到 %APPDATA%\CustomToolbar2
#   2. 注册 COM 类（HKCU，32/64 两个注册表视图都写 —— 少写一个会出现
#      "能出现在加载项列表里但加载失败"）
#   3. 在 MS Office 的 Word/Excel/PowerPoint 下登记加载项
#   4. 把 ProgID 加进 WPS 的 COM 加载项白名单（WPS 只加载白名单里的加载项）

$ErrorActionPreference = 'Continue'
$base = Split-Path -Parent $MyInvocation.MyCommand.Path
$log  = Join-Path $base 'install.log'
function L($m) { $m | Add-Content -Path $log -Encoding UTF8 }

Set-Content -Path $log -Value ('=== 安装 自定义工具栏2  ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + ' ===') -Encoding UTF8

$clsid   = '{7A2E5C31-9B4D-4E7A-8F1B-2C3D4E5F6A70}'
$progId  = 'CustomToolbar2.Connect'
$asmName = 'CustomToolbar2, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null'
$friendly = '自定义工具栏2'

# ---------- 0) 提示：宿主在运行会锁住 DLL ----------
$busy = Get-Process wps,et,wpp,WINWORD,EXCEL,POWERPNT -ErrorAction SilentlyContinue
if ($busy) {
    L ('警告：以下程序正在运行，建议先关闭再安装：' + (($busy | ForEach-Object { $_.ProcessName }) -join ', '))
    Write-Host '注意：检测到 WPS / Office 正在运行，建议先全部关闭再安装。' -ForegroundColor Yellow
}

# ---------- 1) 复制文件 ----------
$appDir = Join-Path $env:APPDATA 'CustomToolbar2'
if (-not (Test-Path $appDir)) { New-Item -ItemType Directory -Path $appDir -Force | Out-Null }

# ---------- 0.5) 旧目录迁移（ClassicToolbar -> CustomToolbar2）----------
# 2026-10-23 产品改名：部署目录从 %APPDATA%\ClassicToolbar 挪到 %APPDATA%\CustomToolbar2。
# 旧目录里的用户设置（自动切换开关）要搬过来；符号注册表数据也要迁移；
# 迁移完删除旧目录，避免两套并存。
$oldDir = Join-Path $env:APPDATA 'ClassicToolbar'
if (Test-Path $oldDir) {
    foreach ($f in (Get-ChildItem $oldDir -Filter 'auto-show-tab-*.txt' -ErrorAction SilentlyContinue)) {
        Copy-Item $f.FullName (Join-Path $appDir $f.Name) -Force
    }
    L '已迁移设置文件（自动切换开关）'
    $oldSym = 'HKCU:\Software\VB and VBA Program Settings\ClassicToolbar\Symbols'
    $newSym = 'HKCU:\Software\VB and VBA Program Settings\CustomToolbar2\Symbols'
    if ((Test-Path $oldSym) -and -not (Test-Path $newSym)) {
        try {
            Copy-Item $oldSym $newSym
            L '已迁移符号栏注册表数据'
        } catch { L ('符号迁移失败（不影响安装）：' + $_.Exception.Message) }
    }
    try { Remove-Item $oldDir -Recurse -Force; L '已删除旧目录 %APPDATA%\ClassicToolbar' } catch { L ('旧目录删除失败：' + $_.Exception.Message) }
}


$src = Join-Path $base '自定义工具栏2'
# 自适应包结构（2026-10-24）：
#   新版包：install.ps1 在包根，文件在子目录「自定义工具栏2」下   → 用子目录
#   Gitee 包：install.ps1 本身就在「自定义工具栏2」里              → 用自己所在目录
# 不判断的话，从 Gitee 下载后直接跑会找不到 DLL（Copy-Item 静默失败）。
if (-not (Test-Path (Join-Path $src 'CustomToolbar2.dll'))) {
    $src = $base
    L ('未找到子目录，改用脚本所在目录作为源：' + $src)
}
Copy-Item (Join-Path $src 'CustomToolbar2.dll') (Join-Path $appDir 'CustomToolbar2.dll') -Force
# QRCoder.dll：手机扫码输入的运行时依赖（所有机器都需要，无条件复制）
$qrcSrc = Join-Path $src 'QRCoder.dll'
if (Test-Path $qrcSrc) {
    Copy-Item $qrcSrc (Join-Path $appDir 'QRCoder.dll') -Force
    L ('QRCoder.dll 已复制')
}
if (-not (Test-Path (Join-Path $appDir 'QRCoder.dll'))) {
    L '⚠️ 警告：QRCoder.dll 未就位——手机扫码输入将无法使用（二维码生成依赖此库）'
    Write-Host '警告：QRCoder.dll 未复制成功，手机扫码输入将不可用！' -ForegroundColor Yellow
}
foreach ($sub in @('ribbon', 'ribbon-office')) {
    $d = Join-Path $appDir $sub
    if (-not (Test-Path $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
    Copy-Item (Join-Path (Join-Path $src $sub) '*.xml') $d -Force
}
$depDll = Join-Path $appDir 'CustomToolbar2.dll'

# 程序集版本从 DLL 实际读取（2026-10-24，2026-10-30 改文件版本）：
# 版本号是 2.<编译次数>，每次编译会变，硬编码会导致注册表的 Assembly 值对不上，
# CLR 加载失败（症状：加载项显示「未加载。加载 COM 项时出现运行错误」）。
# ⚠️ 不能用 GetAssemblyName：目标机器的 PowerShell 2.0 跑在 CLR 2.0 上，
#    读 CLR 4 的 DLL 会报「生成此程序集的运行时比当前加载的运行时新」（Win7 实测），
#    然后沿用默认 1.0.0.0 —— 还是加载失败。改读 PE 文件版本（VersionInfo），
#    它由 Windows 资源 API 提供，跟 PowerShell 用哪个 CLR 无关。
#    （编译时 AssemblyVersion 与 AssemblyFileVersion 相同，两者一致。）
try
{
    if (Test-Path $depDll)
    {
        $fv = (Get-Item $depDll).VersionInfo.FileVersion
        if ($fv)
        {
            $asmName = 'CustomToolbar2, Version=' + $fv + ', Culture=neutral, PublicKeyToken=null'
            L ('程序集版本（从 DLL 文件版本读取）：' + $fv)
        }
    }
}
catch { L ('读取程序集版本失败，沿用默认：' + $_.Exception.Message) }

L ('已复制到：' + $appDir)

# Office 主互操作程序集（PIA）。
# 判定标准不是「装没装 Office」，而是 **GAC 里有没有 15.0 的 PIA** ——
# 加载项编译引用的就是 15.0，CLR 按强名称严格匹配版本：
#   · Office 2013/2016：GAC 自带 15.0        → 不用复制
#   · Office 2003     ：GAC 最多只有 11.0    → 必须复制我们带的 15.0
#     （2026-10-30 Win7 实测：2003 也注册 Word.Application，旧判定「装了 Office」
#      会误跳过复制，PIA 缺失 → COM 类创建失败 → WPS 报「启用失败」）
#   · 只装 WPS        ：GAC 里什么都没有     → 同上，必须复制
$depDir = Join-Path $src '依赖'
$gacHas15 = Test-Path 'C:\Windows\assembly\GAC_MSIL\Microsoft.Office.Interop.Word\15.0.0.0__71e9bce111e9429c'
if ($gacHas15) {
    L 'GAC 里有 15.0 PIA —— 跳过 PIA 复制，并清理目录里可能残留的旧 PIA'
    foreach ($f in (Get-ChildItem $appDir -Filter '*.dll' -ErrorAction SilentlyContinue)) {
        if ($f.Name -ne 'CustomToolbar2.dll') { try { Remove-Item $f.FullName -Force } catch { } }
    }
} elseif (Test-Path $depDir) {
    $depFiles = Get-ChildItem $depDir -Filter *.dll
    Copy-Item (Join-Path $depDir '*.dll') $appDir -Force
    L ('GAC 里没有 15.0 PIA —— 已复制 PIA 依赖：' + $depFiles.Count + ' 个')
} else {
    L '警告：包内没有「依赖」目录，且 GAC 里没有 15.0 PIA —— 加载会失败'
}

# 解除"来自网络/压缩包"的锁定标记。
# 未解除时 .NET 可能拒绝加载程序集，表现为同样的"启用失败"。
$unblocked = 0
foreach ($f in (Get-ChildItem $appDir -Filter *.dll -ErrorAction SilentlyContinue)) {
    try { Unblock-File -Path $f.FullName -ErrorAction Stop; $unblocked++ } catch { }
}
L ('已解除文件锁定标记：' + $unblocked + ' 个')

# 复制校验：宿主在运行时 Copy-Item 会**静默失败**，留下旧的 DLL ——
# 用户会以为装了新版、其实跑的是旧版（本项目踩过）。
$srcLen = (Get-Item (Join-Path $src 'CustomToolbar2.dll')).Length
$depLen = 0
if (Test-Path $depDll) { $depLen = (Get-Item $depDll).Length }
if ($srcLen -ne $depLen) {
    L ('错误：DLL 复制失败（源 ' + $srcLen + ' 字节，目标 ' + $depLen + ' 字节）—— 宿主可能还开着，请关掉后重装')
    Write-Host ('DLL 复制失败：源 ' + $srcLen + ' 字节、目标 ' + $depLen + ' 字节。' ) -ForegroundColor Red
    Write-Host '请关闭所有 WPS / Office 窗口后重新运行。' -ForegroundColor Red
    Write-Host ''
    exit 1
}
L ('DLL 复制校验通过：' + $depLen + ' 字节')

# ---------- 1.5) 旧 ProgId 迁移 ----------
# 以前键名叫 ClassicToolbar.Connect，2026-10-23 改为 CustomToolbar2.Connect。
# 这里把旧键清掉（加载项登记 + WPS 白名单），避免新旧两个名字同时出现。
$oldProgId = 'ClassicToolbar.Connect'
foreach ($app in @('Word', 'Excel', 'PowerPoint')) {
    $k = 'HKCU:\Software\Microsoft\Office\' + $app + '\Addins\' + $oldProgId
    if (Test-Path $k) { try { Remove-Item $k -Recurse -Force; L ('已移除旧加载项键：' + $app) } catch { } }
}
foreach ($comp in @('WPS', 'ET', 'WPP')) {
    $kw = 'HKCU:\Software\Kingsoft\Office\' + $comp + '\AddinsWL'
    if (Test-Path $kw) {
        # 先确认属性存在再删：Remove-ItemProperty 对「属性不存在」抛的是
        # 非终止性错误，try/catch 拦不住，全新安装的机器会刷三行红字。
        $exists = Get-ItemProperty -Path $kw -Name $oldProgId -ErrorAction SilentlyContinue
        if ($exists) {
            try { Remove-ItemProperty -Path $kw -Name $oldProgId -Force -ErrorAction Stop; L ('已移除旧 WPS 白名单：' + $comp) } catch { }
        }
    }
}

   $koc = 'HKCU:\Software\Classes\' + $oldProgId
   if (Test-Path $koc) { try { Remove-Item $koc -Recurse -Force; L '已移除旧 ProgID 类键' } catch { } }

# ---------- 2) 注册 COM 类 ----------
# 2026-10-30 改用 .NET 自带 RegAsm（Win7+PS2/CLR2 实测）：
#   手写注册表项（default/ThreadingModel/Assembly/Class/RuntimeVersion/CodeBase）
#   在 Win7 上 COM 激活报 0x80070002 —— Fusion 日志显示根本没走到程序集绑定，
#   是缺了 RegAsm 写的辅助键；用 RegAsm 注册后 cscript 激活立即成功。
#   RegAsm 由 CLR4 运行，顺带验证了 DLL 与依赖可加载，失败时还会报具体原因。
# 64 位 + 32 位各跑一次：WPS 多为 32 位进程，读 WOW6432Node 视图。
# RegAsm 在管理员下写 HKLM、普通权限写 HKCU，两种情况 HKCR 合并视图都有效。
$regasmOk = 0
$dllPath = Join-Path $src 'CustomToolbar2.dll'
foreach ($ra in @('C:\Windows\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe',
                  'C:\Windows\Microsoft.NET\Framework\v4.0.30319\RegAsm.exe')) {
    if (Test-Path $ra) {
        $out = & $ra /codebase $dllPath 2>&1
        L ('RegAsm(' + $ra + ') exit=' + $LASTEXITCODE)
        if ($LASTEXITCODE -eq 0) { $regasmOk++ }
        else { L ('RegAsm 输出：' + ($out -join ' | ')) }
    } else {
        L ('找不到 ' + $ra)
    }
}

if ($regasmOk -lt 1) {
    # ---------- 兜底：RegAsm 全失败才手写注册表项 ----------
    L 'RegAsm 全部失败 —— 回退手写注册表项'
    $codeBase = 'file:///' + ($depDll -replace '\\', '/')
    foreach ($view in @('', 'WOW6432Node\')) {
        $k = 'HKCU:\Software\Classes\' + $view + 'CLSID\' + $clsid + '\InprocServer32'
        if (-not (Test-Path $k)) { New-Item -Path $k -Force | Out-Null }
        New-ItemProperty -Path $k -Name '(default)'      -Value 'mscoree.dll'   -PropertyType String -Force | Out-Null
        New-ItemProperty -Path $k -Name 'ThreadingModel' -Value 'Both'          -PropertyType String -Force | Out-Null
        New-ItemProperty -Path $k -Name 'Assembly'       -Value $asmName        -PropertyType String -Force | Out-Null
        New-ItemProperty -Path $k -Name 'Class'          -Value $progId         -PropertyType String -Force | Out-Null
        New-ItemProperty -Path $k -Name 'RuntimeVersion' -Value 'v4.0.30319'    -PropertyType String -Force | Out-Null
        New-ItemProperty -Path $k -Name 'CodeBase'       -Value $codeBase       -PropertyType String -Force | Out-Null
        L ('已注册 CLSID：' + $k)
    }
}
else {
    L ('RegAsm 注册成功（' + $regasmOk + '/2）')
}

# ---------- 3) ProgID（"CLSID" 必须是子键，值名不能叫 CLSID） ----------
$k2 = 'HKCU:\Software\Classes\' + $progId
if (-not (Test-Path $k2)) { New-Item -Path $k2 -Force | Out-Null }
Set-Item -Path $k2 -Value $progId
$k2b = $k2 + '\CLSID'
if (-not (Test-Path $k2b)) { New-Item -Path $k2b -Force | Out-Null }
Set-Item -Path $k2b -Value $clsid
L ('已注册 ProgID：' + $progId)

# ---------- 4) MS Office 三宿主 ----------
foreach ($app in @('Word', 'Excel', 'PowerPoint')) {
    $k3 = 'HKCU:\Software\Microsoft\Office\' + $app + '\Addins\' + $progId
    if (-not (Test-Path $k3)) { New-Item -Path $k3 -Force | Out-Null }
    New-ItemProperty -Path $k3 -Name 'FriendlyName' -Value $friendly -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $k3 -Name 'Description'  -Value ($friendly + ' —— COM 加载项') -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $k3 -Name 'LoadBehavior' -Value 3 -PropertyType DWord -Force | Out-Null
    L ('已登记 Office 加载项：' + $app)
}

# ---------- 5) WPS 白名单 ----------
# WPS 只加载白名单里登记过的 COM 加载项（键名是 ProgID，值为空表示不限制版本）
foreach ($comp in @('WPS', 'ET', 'WPP')) {
    $kw = 'HKCU:\Software\Kingsoft\Office\' + $comp + '\AddinsWL'
    if (-not (Test-Path $kw)) { New-Item -Path $kw -Force | Out-Null }
    New-ItemProperty -Path $kw -Name $progId -Value '' -PropertyType String -Force | Out-Null
    L ('已加入 WPS 白名单：' + $comp)
}

# ---------- 5.5) 从 WPS 黑名单/崩溃列表摘除自己 ----------
# WPS 会把加载失败的加载项记进 AddinsBL（黑名单）/AddinsCL —— 黑名单**优先于白名单**，
# 一旦进去，重装多少次都没用（2026-10-31 Win7 实测：DLL 替换竞争导致 ET 崩一次后，
# ET 把加载项拉黑 → 选项卡消失、GetCustomUI 不再被调，而文字组件不受影响）。
# 所以每次安装都把自己从三个组件的 BL/CL 里摘出来。
foreach ($comp in @('WPS', 'ET', 'WPP')) {
    foreach ($list in @('AddinsBL', 'AddinsCL')) {
        $kb = 'HKCU:\Software\Kingsoft\Office\' + $comp + '\' + $list
        $ib = Get-Item $kb -ErrorAction SilentlyContinue
        if ($ib) {
            foreach ($n in $ib.GetValueNames()) {
                if ($n -eq $progId) {
                    try { Remove-ItemProperty -Path $kb -Name $n -Force; L ('已从黑名单移除：' + $comp + '\' + $list) } catch { }
                }
            }
        }
    }
}

# ---------- 6) 回读 ----------
L '--- 回读 ---'
L ('  CLSID 存在：' + (Test-Path ('HKCU:\Software\Classes\CLSID\' + $clsid)))
L ('  ProgID 存在：' + (Test-Path $k2))
$lb = (Get-ItemProperty ('HKCU:\Software\Microsoft\Office\Excel\Addins\' + $progId) -ErrorAction SilentlyContinue).LoadBehavior
L ('  Excel 加载项 LoadBehavior：' + [string]$lb)
# 白名单存的是**值名**（不是子键）—— 所以要用 Get-ItemProperty 查，不能用 Test-Path
$wlName = (Get-ItemProperty 'HKCU:\Software\Kingsoft\Office\ET\AddinsWL' -Name $progId -ErrorAction SilentlyContinue)
L ('  WPS(ET) 白名单：' + [string](-not ($null -eq $wlName)))
L ('  DLL 存在：' + (Test-Path $depDll))
L '=== 完成 ==='

Write-Host ''
Write-Host '安装完成。' -ForegroundColor Green
Write-Host '请重启 WPS / Word / Excel / PowerPoint，打开一个文档后查看「自定义工具栏2」选项卡。'
Write-Host ''
Write-Host ('详细日志：' + $log)
