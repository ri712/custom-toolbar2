# 自定义工具栏2（Custom Toolbar 2）

**在 Microsoft Word 中：**

![Microsoft Word](docs/images/word.png)

**在 WPS 文字中：**

![WPS 文字](docs/images/wps.png)

---

给 **WPS Office** 和 **Microsoft Office** 加一个「**自定义工具栏2**」选项卡的 C# COM 加载项。

把常用命令集中到一排按钮上，免去在多个选项卡之间来回切换。

---

## 支持范围

| 宿主 | 组件 | 状态 |
|---|---|---|
| **WPS Office** | 文字 / 表格 / 演示 | ✓ |
| **Microsoft Office** | Word / Excel / PowerPoint | ✓ |

> WPS 与 Office 用的是**两套不同的界面定义**（两者对 CustomUI 的严格程度不同），
> 加载项会在运行时按宿主自动选择，无需手动配置。

---

## 功能

**常用**
新建 / 打开 / 保存 / 打印预览 / 页面设置 / 剪切 / 复制 / 粘贴 / 格式刷 / 撤消 / 恢复 / 全选 / 增删行列

**格式**
字体、字号下拉；加粗 / 倾斜 / 下划线；左对齐 / 居中 / 右对齐 / 两端对齐；上标 / 下标；段落设置

**颜色**
字体颜色、填充色

**符号栏**
常用中文符号一键插入，支持「增加 / 修改」自定义符号表

**设置**
「自动切换」开关 —— 打开文档时是否自动切到本选项卡（WPS 与 Office 分别记忆）

### 格式刷

- **单击**：刷一次
- **双击**：进入连续模式，可连续刷多处；**再点一下按钮**退出
  （原生按钮靠 Esc 退出，自定义按钮只能这样模拟）

### 手机扫码输入

把手机当键盘/相机用：电脑弹出二维码，手机扫码打开网页，
打字**实时**出现在文档光标处，还能从相册选图插入。

- 支持中文输入法、退格、在已输入文字的中间修改，电脑端同步精确到字符
- **Excel**：选中单元格时，格内容显示到手机输入框，可直接编辑同步回格；
  选中多个单元格时输入框锁定（不能插入）；合并单元格按单格处理
- **Word/WPS 文字**：选中文字时载入手机输入框可编辑；取消选择后清空，
  打字追加到光标处
- **插入图片**：手机相册/拍照，自动缩放，支持一次多选；Excel 里连续插图自动横向排开
- 换行正常插入（Word/PPT 变段落换行；Excel 进单元格并自动开启换行显示）
- 电脑上用键盘/鼠标移动光标后，手机输入框自动清空，切换到新位置
- 插入的文字和图片都可以 **Ctrl+Z 撤销**
- 网址固定（IP/token 持久化在本机），手机可保存书签直接访问
- 要求手机与电脑在**同一局域网**；服务只在本机运行、不经过外网
- **运行日志默认关闭**：需要诊断时在 `%APPDATA%\CustomToolbar2\` 下新建空文件
  `debug-log.txt` 即开启（删除即停），详见使用说明

---

## 快速安装（用现成的包）

1. 把 `自定义工具栏2` 整个文件夹拷到目标机器（位置随意）
2. **关掉所有 WPS / Office 窗口**
3. 双击「**一键安装.bat**」
4. 重启 WPS / Word / Excel / PowerPoint，**打开一个文档**
5. 功能区里应出现「自定义工具栏2」选项卡

卸载：双击「一键卸载.bat」。

**不需要管理员权限** —— 全部写在 `HKCU` 当前用户下。

---

## 依赖

- **.NET Framework 4.x** —— Windows 10 及以上系统自带
- **Microsoft Office 主互操作程序集（PIA）** —— 安装包内已附带（`自定义工具栏2\依赖\`），
  无需单独安装 Office

> 第二个依赖容易被忽略：加载项编译时引用了 `office.dll`、`Microsoft.Office.Interop.*`
> 等 PIA。装了 Microsoft Office 的机器 GAC 里本来就有；但**只装 WPS、没有 MS Office**
> 的机器上没有 —— 缺少时 COM 类创建失败，WPS 会提示
> 「**加载项存在问题，启用失败**」。所以包里带了一份，安装时一并复制。

---

## 从源码构建

需要 .NET Framework 4.x 的 `csc.exe`（Windows 自带，无需安装 SDK）。

```powershell
cd ms-office\com
powershell -NoProfile -ExecutionPolicy Bypass -File build-com.ps1
```

脚本会依次：编译 → 部署到 `%APPDATA%\CustomToolbar2\` → 注册 COM 类 →
在 Office 三宿主登记 → 同步两套 ribbon XML。

> ⚠️ 构建前**关掉 WPS / Office**：DLL 被占用时 `Copy-Item` 会静默失败，
> 脚本已加"部署后比对大小"的保护。

卸载源码版的注册项：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File uninstall-com.ps1
```

---

## 目录说明

```
自定义工具栏2\               ← 成品（可直接安装，不用编译）
  CustomToolbar2.dll
  QRCoder.dll             手机扫码输入的二维码库（MIT）
  ribbon\*.xml            WPS 用的界面定义
  ribbon-office\*.xml     MS Office 用的界面定义
  install.ps1 / uninstall.ps1
  一键安装.bat / 一键卸载.bat
  使用说明.txt

ms-office\                ← 源码
  com\src\*.cs            C# 源码（Connect / Hosts / Symbols / Typing / PhoneInput）
  com\build-com.ps1       构建 + 部署 + 注册
  src\ribbon\*.xml        界面定义源文件（编译时打进去）
  安装说明.md             维护者文档：踩过的坑与结论
  用户手册.md             使用者文档
```

---

## 界面定义可以热改

加载项**优先读取外部 XML**（`%APPDATA%\CustomToolbar2\ribbon\*.xml`），
没有才退回内嵌资源。

所以调整按钮文字、顺序这类改动，**改外部 XML + 重启宿主即可**，不必重新编译。

> 改了之后记得把改动同步回 `src\ribbon\`，否则下次编译会覆盖回去。

---

## 已知限制

- **WPS 里 `ActivateTab` 无效** —— 宿主接受调用但不执行，所以「自动切换」开关
  在 WPS 里可能看不出差别（Office 里正常）
- **Microsoft Office 的字体下拉是原生控件** —— 宽度由宿主决定，偏宽；
  WPS 那边用的是自绘下拉，宽度可控
- **格式刷的连续模式是模拟的** —— 按 Esc 退不掉，要再点一次按钮
- **手机扫码输入**：要求手机与电脑同一局域网；Excel 里文字的撤销粒度是
  「整格替换」（Word/PPT 逐步可撤销）；电脑防火墙首次可能弹允许框，点允许即可
- **Outlook 等其它宿主未测试**（只做了 Word / Excel / PowerPoint 与 WPS 三组件）

---

## 许可

本项目采用 **MIT License**，见 [LICENSE](LICENSE)。

简单说：
- ✓ 可以自由使用、复制、修改、合并、分发（含商用）
- ✓ 可以闭源二次开发，唯需在副本中保留原版权与许可声明
- ✗ 作者不承担任何担保与责任（软件按「现状」提供）

Copyright (c) 2026 ri712
