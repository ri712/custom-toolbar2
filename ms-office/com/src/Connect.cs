// 自定义工具栏2 (Custom Toolbar for Microsoft Office) —— COM 加载项
//
// 为什么是 COM 而不是 VBA 加载宏（2026-10-13 决定，实测依据）：
//   * COM 加载项的选项卡会出现在「文件 → 选项 → 自定义功能区」列表里（可勾选/隐藏），
//     VBA 加载宏（customUI 部件）不会；
//   * WPS 只加载"白名单里登记过"的 COM 加载项，所以本加载项**不会**被 WPS 加载
//     （VBA 加载宏放在 XLSTART 里则会被 WPS 兼容模式扫到）。
//
// 注册（按用户，无需管理员）：见同目录 build-com.ps1。
// 功能区 XML 直接复用 src\ribbon\*.xml（编译成嵌入资源），保持与 VBA 版同一份来源。

using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Extensibility;                  // IDTExtensibility2
using Office = Microsoft.Office.Core;  // IRibbonExtensibility / IRibbonControl / IRibbonUI
using Excel = Microsoft.Office.Interop.Excel;
using Word = Microsoft.Office.Interop.Word;
using Ppt = Microsoft.Office.Interop.PowerPoint;

// 程序集版本 / 标题 / 描述由 build-com.ps1 生成到 com\_buildversion.cs（2026-10-24）：
//   版本号格式 2.<编译次数>，每次 build 自动递增。
// 这里不要再写 AssemblyVersion —— 会和生成的重复定义，编译报 CS0579。

namespace CustomToolbar2
{
    [ComVisible(true)]
    [Guid("7A2E5C31-9B4D-4E7A-8F1B-2C3D4E5F6A70")]
    [ProgId("CustomToolbar2.Connect")]
    // 不要用 ClassInterfaceType.None：功能区回调（OnAddinLoad/OnMso/...）不属于任何接口，
    // None 模式下 IDispatch 找不到它们，Office 会静默地一个都不调用（选项卡却照常渲染）。
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Connect : IDTExtensibility2, Office.IRibbonExtensibility
    {
        // ---------------------------------------------------------------- 状态
        // 每次编译改这个标记 —— 用来判断宿主跑的到底是哪一版 DLL。
        // 教训：DLL 文件换了但宿主进程还映射着旧 DLL，会被误判成"改了没生效"。
        internal const string BuildTag = "2026-12-27 连续格式刷修好防抖+对象模型";
        private HostAdapter mHost;
        private Office.IRibbonUI mRibbon;
        private static Connect _instance;                            // 静态钩子回调用（访问实例字段）
        private static bool mPainterSticky;                          // 静态（鼠标钩子与按钮回调共用）

        // 符号栏
        private List<string> mList;
        private bool mEditMode;
        private List<string> mBackup;
        private bool mHasBackup;
        private int mPick = -1;
        private int mClickIdx;
        private DateTime mClickTime = DateTime.MinValue;
        private const double DblClickSec = 0.35;

        // 格式组按下态缓存
        private static readonly string[] FmtIds = new string[]
        {
            "fmtBold", "fmtItalic", "fmtUnderline",
            "fmtAlignLeft", "fmtAlignCenter", "fmtAlignRight", "fmtAlignJustify",
            "fmtSuper", "fmtSub",
            "fmtMerge",                  // 仅 Excel：合并居中
            "cmdFormatPainter",           // 格式刷（自定义开关按钮，靠这里刷新按下态）
            "tblDraw", "tblEraser"       // 仅 Word：绘制表格 / 橡皮擦
        };
        private static readonly string[] FmtTags = new string[]
        {
            "Bold", "Italic", "Underline",
            "AlignLeft", "AlignCenter", "AlignRight", "AlignJustify",
            "Superscript", "Subscript",
               "MergeCenter",
               "FormatPainter",
               "TableDrawTable", "TableEraser"
           };
        // ⚠️ 原来写死 new bool[12]，而 FmtIds 有 13 项（加「橡皮擦」时没同步扩容）——
        //    循环到第 13 项就越界抛异常，被外层 catch 静默吞掉，
        //    导致 RefreshFmtState 后面所有刷新（字体/字号/对齐）全部失效。
        //    改成按 FmtIds.Length 自动定长，以后加按钮不会再踩。
        private readonly bool[] mFmtState = new bool[FmtIds.Length];
        // 分页预览（Excel）：回调是 GetPageBreakPressed，不进上面的 tag 循环，单独缓存
        private bool mPageBreakState;
        private bool mPageBreakSeen;
        private bool mFmtSeen;
        private bool mFmtEntryLogged;
        // 格式刷"连续模式"（模拟原生双击保持）
        private DateTime mPainterClickAt = DateTime.MinValue;
        // mPainterSticky 已移到上方静态字段
        // 连续格式刷监视器：只在"选区真的变了"之后才重新计时，
        // 不能像旧版那样每次 RefreshFmtState 都重置防抖（那会被高频字体/字号轮询
        // 无限推迟，导致 PasteFormat 永远等不到 260ms 静默窗口）。
        private static System.Threading.Timer _painterWatchTimer;
        private static readonly object _painterLock = new object();
        private static int _painterLastChangeTick;
        private static string _painterLastSelKey;
        private static bool _painterApplied;
        private const int PainterIdleMs = 260;   // 松手后再静默这么久才粘贴

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int vKey);
        // 字体/字号下拉标签的缓存（只在值真变了才 Invalidate，避免闪烁）
        private string mLastFont;
        private double mLastSize = -1;
        // 单元格对齐画廊（Word）：当前高亮的项，-1 = 不在表格里/取值不确定，单独缓存
        private int mAlignState = -1;
        private bool mAlignSeen;
        // 同一按钮的可用态：光标不在表格里时整个画廊置灰
        private bool mAlignEnabled;

        // 撤消 / 恢复的可用态（2026-10-14：用户要求"实时更新状态"= 该置灰时置灰）。
        // 撤销栈**没有任何可订阅的事件**，宿主也不给我们通知，所以只能靠一个 UI 线程
        // 定时器轮询 GetEnabledMso，并且**只在状态真的变了的时候**才 InvalidateControl
        // （每次 tick 都无条件 Invalidate 会让按钮闪烁、并拖慢整个功能区重绘）。
        // 定时器同时是"永久禁用"这个历史陷阱的解药：即使首次求值求错了，
        // 最多 400ms 后就会被纠正回来。
        private static readonly string[] UndoIds = new string[] { "cmdUndo", "cmdRedo" };
        private static readonly string[] UndoTags = new string[] { "Undo", "Redo" };
        private readonly bool[] mUndoState = new bool[2];
        private bool mUndoSeen;
        private System.Windows.Forms.Timer mUndoTimer;
        // 400ms 太慢：光标移动后字体/字号要等半秒才跟上（用户反馈"反应慢"）。
        // 这些调用都是进程内 COM，150ms 一轮没什么负担。
        private const int UndoPollMs = 150;

        // ---------------------------------------------------------------- IDTExtensibility2
        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            try
            {
                mHost = CreateAdapter(Application);
                _instance = this;
                _hiddenHostKind = (mHost == null) ? HostKind.Word : mHost.Kind;
                Log("=== DLL 版本: " + BuildTag + " ===");
                Log("OnConnection host=" + (mHost == null ? "unknown" : mHost.Kind.ToString()));
                if (mHost != null) { mHost.HookEvents(OnHostSelectionChanged); }
                StartUndoTimer();
                // ⚠️ 全局 WH_MOUSE_LL / WH_KEYBOARD_LL 钩子不常驻：常驻会让系统每次鼠标移动
                //    都回调进本进程（.NET 侧 JIT/GC 一忙就拖慢鼠标，启动期尤其明显——
                //    用户反馈"启动三件套时晃鼠标卡顿，禁用加载项消失"）。
                //    改成只在连续格式刷激活期间按需安装（见 OnFormatPainter）。
            }
            catch (Exception ex) { Log("OnConnection failed: " + ex.Message); }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            StopUndoTimer();
            StopPainterWatch();
            try { if (mHost != null) { mHost.EndPainter(); } } catch { }
            UninstallMouseHook();
            UninstallKeyboardHook();
            mPainterSticky = false;
            mHost = null; mRibbon = null; _instance = null;
            Log("OnDisconnection");
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }

        private static HostAdapter CreateAdapter(object application)
        {
            // 用接口转换（QI）判宿主：COM 对象的 GetType() 只会给出 __ComObject。
            try { return new ExcelHost((Excel.Application)application); } catch { }
            try { return new WordHost((Word.Application)application); } catch { }
            try { return new PptHost((Ppt.Application)application); } catch { }
            return null;
        }

        // ---------------------------------------------------------------- IRibbonExtensibility

        // 用 Application.Path 区分 WPS 与 MS Office。
        // （两宿主的 Application.Name 都是 "Microsoft Excel"，不能用；
        //   读不到 Path 时按 **Office** 处理 —— 用那份保守的 XML，宁可少功能也别丢 tab。）
        private bool IsWpsHost()
        {
            string pth = "";
            string ver = "";
            try { pth = mHost == null ? "" : (mHost.AppPath ?? ""); } catch { }
            try { ver = mHost == null ? "" : (mHost.AppVersion ?? ""); } catch { }

            string low = pth.ToLowerInvariant();
            bool wps = low.Contains("kingsoft") || low.Contains("wps office");

            // ⚠️ WPS **表格** 的 Application.Path 实测取得到、但**不含 kingsoft**
            //    （它整体模仿 Excel，连 Path 都报 Office 的路径）→ 光看 Path 会误判成 Office。
            //    所以再按版本号判一次：WPS 自报 12.0（兼容 Office 2007），MS Office 2016+ 是 16.0。
            if (!wps && (ver.StartsWith("12.") || ver.StartsWith("11.") || ver.StartsWith("10.")))
            { wps = true; }

            Log("IsWpsHost: path=[" + pth + "] version=[" + ver + "] -> " + (wps ? "WPS" : "Office"));
            return wps;
        }

        public string GetCustomUI(string RibbonID)
        {
            string res = "CustomToolbar2.ribbon.word.xml";
            string host = "word";
            string id = RibbonID == null ? "" : RibbonID;
            if (id.IndexOf("Excel", StringComparison.OrdinalIgnoreCase) >= 0) { res = "CustomToolbar2.ribbon.excel.xml"; host = "excel"; }
            else if (id.IndexOf("PowerPoint", StringComparison.OrdinalIgnoreCase) >= 0) { res = "CustomToolbar2.ribbon.ppt.xml"; host = "ppt"; }

            // ⚠️ 优先读**外部 XML 文件**：%APPDATA%\CustomToolbar2\ribbon\<host>.xml
            //
            //    为什么：ribbon 是内嵌资源，改一次就得重新编译 DLL —— 而编译又要求
            //    关掉宿主（DLL 被映射着，Copy-Item 会静默失败）。改个按钮宽度要走
            //    "关 WPS → 编译 → 开 WPS" 这一整套，迭代成本太高。
            //    改成外部文件优先之后就只需要**重启宿主**，不必编译。
            //
            //    没找到外部文件（或为空）就退回内嵌资源 —— 发布时靠这个兜底。
            try
            {
                // ⚠️ 分两套：WPS 与 MS Office 的 CustomUI 严格程度不同 ——
                //    同一份 XML，WPS 接受、Office 会整份拒收（且静默）。
                //    WPS   → ribbon\         （编译时从 src 同步，功能最新）
                //    Office→ ribbon-office\  （放"已验证可用"的那份，编译不覆盖）
                string sub = IsWpsHost() ? "ribbon" : "ribbon-office";
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "CustomToolbar2", sub);
                string ext = Path.Combine(dir, host + ".xml");
                if (File.Exists(ext))
                {
                    string txt = File.ReadAllText(ext, System.Text.Encoding.UTF8);
                    if (txt.Trim().Length > 0)
                    {
                        Log("GetCustomUI " + id + " -> 外部文件 " + ext + " (" + txt.Length + " 字符)");
                        return txt;
                    }
                    Log("外部 XML 为空，退回内嵌资源：" + ext);
                }
                else
                {
                    Log("外部 XML 不存在，用内嵌资源：" + ext);
                }
            }
            catch (Exception ex) { Log("读外部 XML 失败，用内嵌资源: " + ex.Message); }

            try
            {
                Assembly asm = Assembly.GetExecutingAssembly();
                using (Stream s = asm.GetManifestResourceStream(res))
                {
                    if (s == null) { Log("resource missing: " + res); return ""; }
                    using (StreamReader r = new StreamReader(s, System.Text.Encoding.UTF8))
                    { return r.ReadToEnd(); }
                }
            }
            catch (Exception ex) { Log("GetCustomUI failed: " + ex.Message); return ""; }
        }

        // ---------------------------------------------------------------- 功能区加载 / 通用命令
        public void OnAddinLoad(Office.IRibbonUI ribbon)
        {
            mRibbon = ribbon;
            LoadHiddenCmds();   // 载入持久化的隐藏按钮设置
            Log("OnAddinLoad");

            // 让宿主一打开就切到本加载项的选项卡。
            // ⚠️ 立刻调用可能太早（功能区还没建好）→ 再延后补一次。
            // ⚠️ WPS 未必实现了 IRibbonUI.ActivateTab —— 成败都写日志，一眼能看出来。
            // 实测：立刻调用会抛 E_FAIL（功能区还没建好）；
            //       300ms 时"调用成功"但界面没反应 —— 说明那时功能区仍未渲染完。
            //       于是把重试推到 1s / 2.5s（用户此时已经在看界面了）。
            if (AutoShowEnabled())
            {
                ActivateOurTab("OnAddinLoad");
                try
                {
                    Defer.Run(() => ActivateOurTab("延迟 1000ms"), 1000);
                    Defer.Run(() => ActivateOurTab("延迟 2500ms"), 2500);
                }
                catch { }
            }
            else
            {
                Log("OnAddinLoad: 自动切换已关闭（开关在「常用」组）");
            }
            RefreshBar();
            RefreshFmtState();
            // 首次求值：把撤消/恢复的可用态读准，然后由定时器负责后续变化。
            PollUndoRedo();
            StartUndoTimer();
        }

        // 撤消 / 恢复：自定义按钮 → ExecuteMso 转发（转发前再查一次可用态，防御性）。
        // 可用态由 GetUndoEnabled / GetRedoEnabled + 400ms 轮询提供，见 UndoIds 处注释。
        // 大写金额：把选中的数字转成人民币大写，追加到数字后面。
        // 位置约定：Word/PPT 紧跟选区；Excel 写到右边一格（不破坏原数值）。
        public void OnCapitalAmount(Office.IRibbonControl control)
        {
            try
            {
                if (mHost == null) { Log("OnCapitalAmount: 无宿主"); return; }
                decimal v;
                if (!mHost.TryGetSelectedAmount(out v))
                {
                    Log("OnCapitalAmount: 选区里没读到数字");
                    HintFocusBridge.FocusDoc = () => { try { if (mHost != null) { mHost.FocusDocument(); } } catch { } };
                    new HintForm("选中数字格（最多两格）：单格 → 大写插到最前；双格 → 写到无数字的格。").Show();
                    return;
                }
                string cn = Rmb.Upper(v);
                mHost.AppendCapitalAmount(cn);
                Log("OnCapitalAmount: " + v.ToString(System.Globalization.CultureInfo.InvariantCulture) + " -> " + cn);
            }
            catch (Exception ex) { Log("OnCapitalAmount failed: " + ex.Message); }
        }

        // 字体颜色：专用处理器。
        //
        // 为什么不用 OnMso：它有一道 `if (GetEnabledMso(tag)) ExecuteMso(tag)` 的预判，
        // 而 GetEnabledMso 在本项目里**有不可靠的记录**（Redo 就不跟随真实状态）。
        // WPS 演示里点「字体颜色」没反应，就是卡在这一步或命令名不对 —— 无法区分。
        //
        // 这里把几个候选命令的可用性**全部写进日志**，再执行可用的那个；
        // 一个都不可用时也照常尝试第一个，不让预判单独决定成败。
        public void OnFontColor(Office.IRibbonControl control)
        {
            try
            {
                if (mHost == null || mHost.Bars == null) { Log("OnFontColor: 无 CommandBars"); return; }
                string[] ids = { "FontColorPicker", "FontColor" };
                string pick = null;
                foreach (var id in ids)
                {
                    bool en = false;
                    try { en = Convert.ToBoolean(mHost.Bars.GetEnabledMso(id)); }
                    catch (Exception e) { Log("OnFontColor: " + id + " GetEnabledMso 异常: " + e.Message); }
                    Log("OnFontColor: " + id + " enabled=" + en);
                    if (en && pick == null) { pick = id; }
                }
                if (pick == null) { pick = ids[0]; Log("OnFontColor: 都不可用，仍尝试 " + pick); }
                mHost.Bars.ExecuteMso(pick);
                Log("OnFontColor: 已执行 " + pick);
            }
            catch (Exception ex) { Log("OnFontColor failed: " + ex.Message); }
        }

        // ---------------- 「打开时自动切换选项卡」开关 ----------------
        // 设置存成一个小文件（不用注册表，跟着加载项目录走）：
        //   %APPDATA%\CustomToolbar2\auto-show-tab.txt   内容 "1"/"0"
        // 文件不存在时按**开**处理（保持既有行为）。
        // **WPS 与 MS Office 各存各的**（用户要求分别控制）：
        //   auto-show-tab-wps.txt    /  auto-show-tab-office.txt
        // 由 IsWpsHost() 决定读写哪一份；文件不存在时按"开"处理。
        private string AutoShowHostKey() { return IsWpsHost() ? "wps" : "office"; }
        private static string AutoShowFile(string hostKey)
        {
            return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "CustomToolbar2", "auto-show-tab-" + hostKey + ".txt");
        }
        private bool AutoShowEnabled()
        {
            try
            {
                string f = AutoShowFile(AutoShowHostKey());
                if (!File.Exists(f)) { return true; }
                return File.ReadAllText(f).Trim() != "0";
            }
            catch { return true; }
        }
        private void SetAutoShow(bool on)
        {
            try
            {
                string key = AutoShowHostKey();
                File.WriteAllText(AutoShowFile(key), on ? "1" : "0");
                Log("SetAutoShow: " + key + " -> " + (on ? "1" : "0"));
            }
            catch (Exception ex) { Log("SetAutoShow failed: " + ex.Message); }
        }

        // toggleButton 的 getPressed
        public bool GetAutoShowPressed(Office.IRibbonControl control) { return AutoShowEnabled(); }

        // ⚠️ toggleButton 的 onAction 必读 **(control, pressed)** 两个参数
        public void OnToggleAutoShow(Office.IRibbonControl control, bool pressed)
        {
            SetAutoShow(pressed);
            Log("OnToggleAutoShow: 自动切换 -> " + (pressed ? "开" : "关"));
            try { if (mRibbon != null) { mRibbon.InvalidateControl("cmdAutoShowTab"); } } catch { }
            // 刚打开开关时立刻切过去，让用户马上看到效果
            if (pressed) { ActivateOurTab("开关打开"); }
        }

        // 切到本加载项的选项卡。宿主要是不支持，会抛异常 —— 记日志，不打扰用户。
        private const string OurTabId = "tabCustomToolbar2";
        private void ActivateOurTab(string why)
        {
            if (mRibbon == null) { Log("ActivateTab(" + why + "): ribbonUI 为空"); return; }
            try
            {
                mRibbon.ActivateTab(OurTabId);
                Log("ActivateTab(" + why + "): 已调用 " + OurTabId);
            }
            catch (Exception ex) { Log("ActivateTab(" + why + ") 失败: " + ex.Message); }
        }

        public void OnMso(Office.IRibbonControl control)
        {
            try
            {
                if (mHost == null || mHost.Bars == null) { return; }
                // Excel/WPS 表格的 SelectAll 不是有效 mso 命令（实测 GetEnabledMso 返回 False、
                // ExecuteMso 报 E_FAIL）→ 走对象模型选整张工作表；其他宿主继续走 mso。
                if (control.Tag == "SelectAll" && mHost.SelectAll())
                {
                    PollUndoRedo();
                    return;
                }
                if (Convert.ToBoolean(mHost.Bars.GetEnabledMso(control.Tag)))
                { mHost.Bars.ExecuteMso(control.Tag); }
                // 执行"撤消"时取消连续格式刷（避免撤销后又继续自动粘贴格式）
                if (control.Tag == "Undo") { CancelPainterOnUndo("撤消按钮"); }
                // 执行完立刻刷新一次（等宿主真正提交；万一早了一步，定时器 400ms 内会补上）
                PollUndoRedo();
            }
            catch (Exception ex) { Log("OnMso failed: " + ex.Message); }
        }

        // ============================================================
        // 字体 / 字号：自绘下拉
        //
        // 为什么自绘：宿主原生 <comboBox idMso="Font"> 的宽度由宿主决定，
        // 而 **WPS 无视 sizeString**（和它无视 showImage 是同一个毛病），
        // 结果字体下拉占了半行。
        //
        // 为什么用 <dropDown> 而不是 <comboBox>：comboBox 有"自由输入状态" ——
        // 用户选过一次之后宿主就保留那段文字、不再调 getText，Invalidate 也清不掉
        // （JS 版为此改用 menu，结论记在 MEMORY）。dropDown 是纯列表，没有这个状态。
        //
        // 标签走 **getLabel**：它对任意字符串都生效（不限于列表里已有的值），
        // 所以文档里用了列表外的字体也能如实显示。
        // ============================================================

        private static string[] sFonts;

        // 常用中文字体排前面（系统字体按名字排会很乱）
        private static readonly string[] FONT_HEAD = {
            "宋体", "黑体", "楷体", "仿宋", "微软雅黑", "等线",
            "华文中宋", "新宋体", "幼圆", "隶书", "Times New Roman", "Arial"
        };
        private static readonly string[] CN_SIZES = {
            "初号", "小初", "一号", "小一", "二号", "小二", "三号", "小三",
            "四号", "小四", "五号", "小五", "六号", "小六", "七号", "八号"
        };
        private static readonly double[] CN_PTS = {
            42, 36, 26, 24, 22, 18, 16, 15, 14, 12, 10.5, 9, 7.5, 6.5, 5.5, 5
        };
        private static readonly double[] NUM_SIZES = {
            8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 28, 32, 36, 48, 72
        };

        /// 系统已安装字体 + 常用字体（惰性构建：读系统字体有开销）。
        private static string[] FontList()
        {
            if (sFonts != null) { return sFonts; }
            try
            {
                var list = new System.Collections.Generic.List<string>();
                foreach (var h in FONT_HEAD) { list.Add(h); }
                foreach (System.Drawing.FontFamily f in System.Drawing.FontFamily.Families)
                {
                    string n = null;
                    try { n = f.GetName(0x0804); } catch { }          // 0x0804 = 简体中文
                    if (string.IsNullOrEmpty(n)) { try { n = f.Name; } catch { } }
                    if (!string.IsNullOrEmpty(n) && !list.Contains(n)) { list.Add(n); }
                }
                sFonts = list.ToArray();
            }
            catch { sFonts = FONT_HEAD; }
            return sFonts;
        }

        private string CurFont()
        {
            try { return mHost == null ? "" : (mHost.GetFontName() ?? ""); } catch { return ""; }
        }

        // 标签固定显示「字体」——当前值由下拉框自己显示（getSelectedItemIndex）。
        // 用户明确要求左边是固定词，不是一个会变的字体名。
        // 同字号：标签带当前字体名，否则 WPS 演示里下拉框不刷新。
        // 同字号：固定显示「字体」，当前字体由下拉框显示。
        // 有效字体列表 = 本机字体 + 当前缺失字体（2026-10-30）：
        // 文档可能指定本机没装的字体（如「方正小标宋」），WPS 文字下它不在
        // FontList() 里 → getSelectedItemIndex 返回 -1 → 下拉框显示空白
        // （Word 的 word.xml 是另一套用法，没这个现象）。
        // 把当前字体动态追加到列表末尾，选中态就能正常显示；光标离开后自动消失。
        private string[] EffectiveFontList()
        {
            var L = FontList();
            string cur = CurFont();
            if (!string.IsNullOrEmpty(cur))
            {
                bool found = false;
                foreach (string s in L)
                {
                    if (string.Equals(s, cur, StringComparison.OrdinalIgnoreCase)) { found = true; break; }
                }
                if (!found)
                {
                    var l2 = new string[L.Length + 1];
                    Array.Copy(L, l2, L.Length);
                    l2[L.Length] = cur;
                    return l2;
                }
            }
            return L;
        }

        public string GetFontLabel(Office.IRibbonControl c)
        {
            return "字体";
        }
        public int GetFontCount(Office.IRibbonControl c) { return EffectiveFontList().Length; }
        public string GetFontItemLabel(Office.IRibbonControl c, int index)
        {
            var L = EffectiveFontList();
            return (index >= 0 && index < L.Length) ? L[index] : "";
        }
        public int GetFontSelectedIndex(Office.IRibbonControl c)
        {
            try
            {
                string cur = CurFont();
                if (string.IsNullOrEmpty(cur)) { return -1; }
                var L = EffectiveFontList();
                for (int i = 0; i < L.Length; i++)
                {
                    if (string.Equals(L[i], cur, StringComparison.OrdinalIgnoreCase)) { return i; }
                }
                // 走到这里说明宿主返回的字体名连"动态追加"都没覆盖到（异常情况），留日志
                Log("GetFontSelectedIndex: 当前字体不在列表（含追加项）: [" + cur + "]");
            }
            catch { }
            return -1;
        }
        // ⚠️ 参数个数必须和控件类型匹配，否则宿主**静默不调用**（日志里一条都没有）。
        //    dropDown 与 gallery 同族，按 (control, id, index) 声明才被调用。
        public string GetFontItemID(Office.IRibbonControl c, int index)
        {
            var L = FontList();
            return (index >= 0 && index < L.Length) ? L[index] : "";
        }
        public void OnPickFontFromList(Office.IRibbonControl c, string id, int index)
        {
            try
            {
                string name = id;
                if (string.IsNullOrEmpty(name)) { name = GetFontItemID(c, index); }
                if (mHost == null || string.IsNullOrEmpty(name)) { return; }
                mHost.SetFontName(name);
                Log("OnPickFontFromList: " + name + " (index=" + index + ")");
                // ⚠️ 选完**必须主动刷新**：getLabel 只在 InvalidateControl 时才重算，
                //    否则标签会停在旧字体上（框里变了、左边文字没变）。
                try { if (mRibbon != null) { mRibbon.InvalidateControl("fontBox"); } } catch { }
                mLastFont = null;      // 让 RefreshFmtState 下一轮重新比对
            }
            catch (Exception ex) { Log("OnPickFontFromList failed: " + ex.Message); }
        }

        // ---------------- 字号 ----------------

        private double CurSize()
        {
            try { return mHost == null ? 0 : mHost.GetFontSize(); } catch { return 0; }
        }
        private static int SizeCount() { return CN_SIZES.Length + NUM_SIZES.Length; }
        private static double SizeAt(int i)
        {
            return (i < CN_SIZES.Length) ? CN_PTS[i] : NUM_SIZES[i - CN_SIZES.Length];
        }
        private static string SizeText(int i)
        {
            return (i < CN_SIZES.Length) ? CN_SIZES[i] : NUM_SIZES[i - CN_SIZES.Length].ToString("0.##");
        }

        // 同理：标签固定「字号」，当前字号由下拉框显示。
        // WPS 演示的 <dropDown> 收到 Invalidate 后**不重新查询选中项**（Office 会），
        // 所以下拉框里显示的永远是旧值。唯一可靠的刷新途径是让**标签**带当前值——
        // 标签在每次 InvalidateControl 时都会重新求值。
        // 标签固定显示「字号」——当前值由下拉框自己显示（getSelectedItemIndex）。
        // 之前试过标签带值，但和下拉框重复了；现在凭 Invalidate() 下拉框已能正常刷新，
        // 所以回到固定标签，界面更干净。
        public string GetSizeLabel(Office.IRibbonControl c)
        {
            return "字号";
        }
        private static string FormatSizeText(double pt)
        {
            string s = (Math.Abs(pt - Math.Round(pt)) < 0.01)
                ? ((int)Math.Round(pt)).ToString()
                : pt.ToString("0.#");
            return s;
        }
        // 当前字号如果不在标准列表里（如 60pt），下拉框会因为"没有匹配项"显示空白。
        // 这里把它动态追加到列表末尾（索引 = SizeCount()），让下拉框能显示当前值。
        private static bool InSizeList(double pt)
        {
            for (int i = 0; i < SizeCount(); i++)
            {
                if (Math.Abs(SizeAt(i) - pt) < 0.01) { return true; }
            }
            return false;
        }

        private double CustomSize()
        {
            double cur = CurSize();
            if (cur > 0 && !InSizeList(cur)) { return cur; }
            return 0;
        }

        public int GetSizeCount(Office.IRibbonControl c)
        {
            return SizeCount() + (CustomSize() > 0 ? 1 : 0);
        }
        public string GetSizeItemLabel(Office.IRibbonControl c, int index)
        {
            if (index < 0) { return ""; }
            if (index >= SizeCount())
            {
                double cs = CustomSize();
                return cs > 0 ? FormatSizeText(cs) : "";
            }
            return SizeText(index);
        }
        public int GetSizeSelectedIndex(Office.IRibbonControl c)
        {
            try
            {
                double cur = CurSize();
                if (cur <= 0) { return -1; }
                for (int i = 0; i < SizeCount(); i++)
                {
                    if (Math.Abs(SizeAt(i) - cur) < 0.01) { return i; }
                }
                // 不在标准列表里 → 指向末尾那个动态项
                return SizeCount();
            }
            catch { }
            return -1;
        }
        public string GetSizeItemID(Office.IRibbonControl c, int index)
        {
            return (index >= 0 && index < SizeCount()) ? SizeText(index) : "";
        }
        public void OnPickSizeFromList(Office.IRibbonControl c, string id, int index)
        {
            try
            {
                if (mHost == null) { return; }
                string text = id;
                if (string.IsNullOrEmpty(text)) { text = GetSizeItemID(c, index); }
                // id 是显示文本（"二号" 或 "12"），要换回磅值
                for (int i = 0; i < SizeCount(); i++)
                {
                    if (SizeText(i) == text)
                    {
                        mHost.SetFontSize(SizeAt(i));
                        Log("OnPickSizeFromList: " + text + " -> " + SizeAt(i) + "pt");
                        try { if (mRibbon != null) { mRibbon.InvalidateControl("sizeBox"); } } catch { }
                        mLastSize = -1;
                        return;
                    }
                }
                double pt;
                if (double.TryParse(text, out pt))
                {
                    mHost.SetFontSize(pt);
                    Log("OnPickSizeFromList: " + pt + "pt");
                    try { if (mRibbon != null) { mRibbon.InvalidateControl("sizeBox"); } } catch { }
                    mLastSize = -1;
                }
            }
            catch (Exception ex) { Log("OnPickSizeFromList failed: " + ex.Message); }
        }

        // ---------------- 格式刷：标签式按下态 ----------------
        // ⚠️ 不用 <toggleButton>：**实测 WPS 不触发 toggleButton 的 onAction**
        //    （改成普通 <button> 后功能立刻正常）。所以按下态改用"改标签"表达 ——
        //    标签走 getLabel，由 InvalidateControl 驱动，不依赖那个坏掉的 onAction。
        public string GetFormatPainterLabel(Office.IRibbonControl c)
        {
            return mPainterSticky ? "▶格式刷" : "格式刷";
        }

        // Office 那份 XML 用 <toggleButton>，按下态走 getPressed（真正的高亮按下态）。
        public bool GetFormatPainterPressed(Office.IRibbonControl c)
        {
            return mPainterSticky;
        }

        // <toggleButton> 的 onAction 签名是 (IRibbonControl, bool)，
        // 内部仍统一走 OnFormatPainter（状态由 mPainterSticky 自己翻转）。
        public void OnFormatPainterToggle(Office.IRibbonControl control, bool pressed)
        {
            OnFormatPainter(control);
        }

        // 连续格式刷（Word / Excel / PowerPoint 三宿主操作方式一致）：
        //   点一下进入连续模式 → 反复选目标、松左键后稍停自动刷 → 右键 / 再点 / 撤销退出。
        //   底层按宿主各自实现：Word=CopyFormat/PasteFormat，Excel=Copy+PasteSpecial(xlPasteFormats)，
        //   PPT=文本属性快照 + Shape.PickUp()/Apply()。
        public void OnFormatPainter(Office.IRibbonControl control)
        {
            try
            {
                if (mHost == null || mHost.Bars == null) { Log("OnFormatPainter: 无 CommandBars"); return; }
                if (!mHost.SupportsPainter())
                {
                    mHost.Bars.ExecuteMso("FormatPainter");
                    return;
                }

                // 只有选中了格式源（Word 文字 / Excel 单元格 / PPT 文本或形状）才允许激活
                bool turningOn = !mPainterSticky;
                if (turningOn && !mHost.HasSelectedText())
                {
                    Log("OnFormatPainter: 未选中格式源，不激活");
                    try { if (mRibbon != null) { mRibbon.InvalidateControl("cmdFormatPainter"); } } catch { }
                    return;
                }

                mPainterSticky = turningOn;
                Log("OnFormatPainter: 点击 → 连续模式 " + (mPainterSticky ? "ON" : "OFF"));
                if (!mPainterSticky)
                {
                    StopPainterWatch();
                    mHost.EndPainter();
                    UninstallMouseHook();
                    UninstallKeyboardHook();
                    Typing.PressVirtualKey(0x1B);                    // Esc
                }
                else
                {
                    // 只在连续模式期间安装全局鼠标/键盘钩子（右键/撤销取消用），
                    // 退出后立刻卸载，平时系统鼠标输入不经过本进程。
                    InstallMouseHook();
                    InstallKeyboardHook();
                    // 三宿主都走对象模型（Word CopyFormat / Excel Copy+PasteSpecial / PPT 属性+PickUp）
                    bool ok = mHost.CopyFormatForPainter();
                    Log("OnFormatPainter: 已复制格式 (" + (ok ? mHost.Kind.ToString() : "失败") + ")");
                    lock (_painterLock)
                    {
                        _painterLastSelKey = mHost.GetSelectionKey();
                        _painterLastChangeTick = Environment.TickCount;
                        _painterApplied = false;
                    }
                    StartPainterWatch();
                }
                Log("OnFormatPainter: 连续=" + mPainterSticky);
                try { if (mRibbon != null) { mRibbon.InvalidateControl("cmdFormatPainter"); } } catch { }
            }
            catch (Exception ex) { Log("OnFormatPainter failed: " + ex.Message); }
            RefreshFmtState();
        }

        // 只在选区**真的变化**时记录时间戳；选区没变就什么都不做，
        // 避免 RefreshFmtState 的高频轮询无限推迟粘贴。
        private void RearmPainterIfSticky()
        {
            if (!mPainterSticky || mHost == null || !mHost.SupportsPainter()) { return; }
            try
            {
                string key = mHost.GetSelectionKey();
                lock (_painterLock)
                {
                    if (key == _painterLastSelKey) { return; }
                    _painterLastSelKey = key;
                    _painterLastChangeTick = Environment.TickCount;
                    _painterApplied = false;
                }
            }
            catch (Exception ex) { Log("RearmPainterIfSticky failed: " + ex.Message); }
        }

        private static void StartPainterWatch()
        {
            try
            {
                if (_painterWatchTimer != null) { return; }
                _painterWatchTimer = new System.Threading.Timer(PainterWatchTick, null, 100, 100);
            }
            catch (Exception ex) { Log("StartPainterWatch failed: " + ex.Message); }
        }

        private static void StopPainterWatch()
        {
            try
            {
                if (_painterWatchTimer != null) { _painterWatchTimer.Dispose(); _painterWatchTimer = null; }
            }
            catch { }
            lock (_painterLock) { _painterApplied = false; }
        }

        // 线程池轮询：选区稳定 PainterIdleMs 后应用一次格式，然后等下一次选区变化。
        private static void PainterWatchTick(object state)
        {
            try
            {
                Connect inst = _instance;
                if (inst == null || !mPainterSticky || inst.mHost == null || !inst.mHost.SupportsPainter()) { return; }
                // 左键还按着（用户正在拖动选区）→ 绝不能粘贴，并把静默起点后移到松手之后
                if ((GetAsyncKeyState(0x01) & 0x8000) != 0)
                {
                    lock (_painterLock) { _painterLastChangeTick = Environment.TickCount; }
                    return;
                }
                bool shouldApply = false;
                lock (_painterLock)
                {
                    if (!_painterApplied && (Environment.TickCount - _painterLastChangeTick) >= PainterIdleMs)
                    {
                        string cur = inst.mHost.GetSelectionKey();
                        if (cur == _painterLastSelKey)
                        {
                            shouldApply = true;
                            _painterApplied = true;
                        }
                        else
                        {
                            _painterLastSelKey = cur;
                            _painterLastChangeTick = Environment.TickCount;
                        }
                    }
                }
                if (shouldApply)
                {
                    bool ok = inst.mHost.PasteFormatForPainter();
                    Log("OnFormatPainter: 连续模式 → 已粘贴格式 (" +
                        (ok ? inst.mHost.Kind.ToString() : "失败") + ")");
                }
            }
            catch (Exception ex) { Log("PainterWatchTick failed: " + ex.Message); }
        }

        // ---------------------------------------------------------------- 单元格对齐方式（Word 画廊）
        // 2026-10-14：用户先要"下拉按钮"，再要"以图标显示"，所以做成 <gallery>。
        // 图标是**自己画的**：CommandBars.GetImageMso 在本机对任何 idMso 都报
        // E_UNEXPECTED（连 Bold 都取不到），拿不到原生图标，于是按原生那套
        // （方框 + 两条蓝线，线的位置表示对齐方式）现画，见 AlignIcon。
        private const string AlignGalleryId = "galCellAlign";
        private static readonly string[] AlignIds = new string[]
        {
            "galCellAlignTopLeft", "galCellAlignTopCenter", "galCellAlignTopRight",
            "galCellAlignMiddleLeft", "galCellAlignMiddleCenter", "galCellAlignMiddleRight",
            "galCellAlignBottomLeft", "galCellAlignBottomCenter", "galCellAlignBottomRight"
        };
        private static readonly string[] AlignTags = new string[]
        {
            "TableCellAlignTopLeft", "TableCellAlignTopCenter", "TableCellAlignTopRight",
            "TableCellAlignMiddleLeft", "TableCellAlignMiddleCenter", "TableCellAlignMiddleRight",
            "TableCellAlignBottomLeft", "TableCellAlignBottomCenter", "TableCellAlignBottomRight"
        };
        private static readonly string[] AlignLabels = new string[]
        {
            "靠上左对齐", "靠上居中对齐", "靠上右对齐",
            "中部左对齐", "水平居中", "中部右对齐",
            "靠下左对齐", "靠下居中对齐", "靠下右对齐"
        };
        private static System.Drawing.Bitmap[] sAlignIcons;

        // AxHost.GetIPictureDispFromPicture 是 protected static，必须派生一个类才能用
        internal sealed class PictureConverter : System.Windows.Forms.AxHost
        {
            private PictureConverter() : base(string.Empty) { }
            public static stdole.IPictureDisp Convert(System.Drawing.Image image)
            {
                return (stdole.IPictureDisp)GetIPictureDispFromPicture(image);
            }
        }

        private static int AlignIndexOf(string id)
        {
            if (string.IsNullOrEmpty(id)) { return -1; }
            for (int i = 0; i < AlignIds.Length; i++) { if (AlignIds[i] == id) { return i; } }
            return -1;
        }

        // 按 16px 网格画，再按 size 等比放大；方框 + 两条蓝线（上线长、下线短），
        // 线的纵向位置 = 靠上/中部/靠下，横向位置 = 左/居中/右。
        private static System.Drawing.Bitmap AlignIcon(int index, int size)
        {
            int row = index / 3;
            int col = index % 3;
            float s = size / 16f;

            System.Drawing.Bitmap bmp = new System.Drawing.Bitmap(size, size);
            using (System.Drawing.Graphics g = System.Drawing.Graphics.FromImage(bmp))
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.Clear(System.Drawing.Color.Transparent);

                System.Drawing.Pen border = new System.Drawing.Pen(System.Drawing.Color.FromArgb(150, 150, 150), 1f * s);
                System.Drawing.SolidBrush brush = new System.Drawing.SolidBrush(System.Drawing.Color.FromArgb(68, 114, 196));

                // 方框留的空白尽量小，把中间让给两条蓝线 —— inset 太大时
                // 上/中/下三行几乎没位移空间，三排会长得一模一样（2026-10-14 返工的原因）。
                float cx0 = 1.2f * s, cy0 = 1.2f * s;
                float cx1 = size - 1.2f * s, cy1 = size - 1.2f * s;
                g.DrawRectangle(border, cx0, cy0, cx1 - cx0, cy1 - cy0);

                // 方框内的可用区域
                float pad = 1.7f * s;
                float innerLeft = cx0 + pad;
                float innerTop = cy0 + pad;
                float innerW = (cx1 - cx0) - pad * 2f;
                float innerH = (cy1 - cy0) - pad * 2f;

                float lw1 = 6.2f * s, lw2 = 3.6f * s;
                float lh = 1.6f * s, gap = 1.3f * s;
                float blockH = lh * 2f + gap;

                // 纵向上：第一行贴顶、第三行贴底，中间一行才居中
                float top;
                if (row == 0) { top = innerTop; }
                else if (row == 2) { top = innerTop + innerH - blockH; }
                else { top = innerTop + (innerH - blockH) / 2f; }

                float left1, left2;
                if (col == 0) { left1 = innerLeft; left2 = innerLeft; }
                else if (col == 1)
                {
                    left1 = innerLeft + (innerW - lw1) / 2f;
                    left2 = innerLeft + (innerW - lw2) / 2f;
                }
                else
                {
                    left1 = innerLeft + innerW - lw1;
                    left2 = innerLeft + innerW - lw2;
                }

                g.FillRectangle(brush, left1, top, lw1, lh);
                g.FillRectangle(brush, left2, top + lh + gap, lw2, lh);

                brush.Dispose(); border.Dispose();
            }
            return bmp;
        }

        // ================= 催 UI 重绘 =================
        // WPS 的 ribbon 是 DirectUI 渲染：Invalidate() 只标记 dirty，
        // 真正重绘要等下一帧，而 WPS 在没有输入事件时会省掉这一帧 ——
        // 表现就是「晃一下鼠标才更新」。
        // 这里给前台窗口补发一个 WM_MOUSEMOVE（坐标用当前鼠标位置，
        // 不改变任何状态，只是制造一次输入事件）。只在值真变了时调用。
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool PostMessage(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool GetCursorPos(out POINT lpPoint);
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        // WH_MOUSE_LL 钩子：连续格式刷模式下，右键任意位置取消（原生靠 Esc，这里更顺手）
        [System.Runtime.InteropServices.DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, LowLevelMouseProc lpfn, IntPtr hMod, uint dwThreadId);
        [System.Runtime.InteropServices.DllImport("user32.dll", SetLastError = true)]
        private static extern bool UnhookWindowsHookEx(IntPtr hhk);
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);
        [System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet = System.Runtime.InteropServices.CharSet.Auto)]
        private static extern IntPtr GetModuleHandle(string lpModuleName);

        private delegate IntPtr LowLevelMouseProc(int nCode, IntPtr wParam, IntPtr lParam);
        private static LowLevelMouseProc _mouseProc;
        private static IntPtr _mouseHook = IntPtr.Zero;
        private const int WH_MOUSE_LL = 14;
        private const int WM_LBUTTONDOWN = 0x0201;
        private const int WM_RBUTTONDOWN = 0x0204;
        private const int WM_RBUTTONUP = 0x0205;
        private static bool _painterRightClickCanceling;   // 配对吞掉这次右键的 DOWN/UP

        // ---- MSAA：识别鼠标下的「撤消」按钮（覆盖 Word 左上角快速访问工具栏 QAT）----
        [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)]
        private struct MSLLHOOKSTRUCT
        {
            public POINT pt;
            public uint mouseData;
            public uint flags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [System.Runtime.InteropServices.ComImport]
        [System.Runtime.InteropServices.Guid("618736E0-3C3D-11CF-810C-00AA00389B71")]
        [System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIDispatch)]
        private interface IAccessible
        {
            [System.Runtime.InteropServices.DispId(30003)]
            string get_accName(object varChild);
            [System.Runtime.InteropServices.DispId(30016)]
            object accParent { get; }
        }

        [System.Runtime.InteropServices.DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromPoint(POINT pt,
            [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Interface)] out IAccessible ppacc,
            [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.Struct)] out object pvarChild);

        private static bool IsUndoButtonAtPoint(POINT pt)
        {
            try
            {
                IAccessible acc;
                object child;
                int hr = AccessibleObjectFromPoint(pt, out acc, out child);
                if (hr != 0 || acc == null) { return false; }
                for (int i = 0; i < 3 && acc != null; i++)
                {
                    string name = "";
                    try { name = acc.get_accName(child) ?? ""; } catch { }
                    if (name.IndexOf("撤消", StringComparison.Ordinal) >= 0 ||
                        name.IndexOf("撤销", StringComparison.Ordinal) >= 0 ||
                        name.IndexOf("Undo", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        Log("IsUndoButtonAtPoint: 命中 [" + name + "]");
                        return true;
                    }
                    try { acc = acc.accParent as IAccessible; child = 0; } catch { break; }
                }
            }
            catch (Exception ex) { Log("IsUndoButtonAtPoint failed: " + ex.Message); }
            return false;
        }

        private static IntPtr MouseHookProc(int nCode, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (nCode >= 0 && mPainterSticky && wParam == (IntPtr)WM_LBUTTONDOWN)
                {
                    // 点 QAT / 任意「撤消」按钮时也退出连续格式刷（不吞左键，撤销照常执行）
                    var ms = (MSLLHOOKSTRUCT)System.Runtime.InteropServices.Marshal.PtrToStructure(
                        lParam, typeof(MSLLHOOKSTRUCT));
                    if (IsUndoButtonAtPoint(ms.pt))
                    {
                        CancelPainterOnUndo("撤消按钮(MSAA)");
                    }
                }
                if (nCode >= 0 && mPainterSticky && wParam == (IntPtr)WM_RBUTTONDOWN)
                {
                    // 右键取消连续格式刷，并吞掉这次右键消息（不弹右键菜单）
                    mPainterSticky = false;
                    _painterRightClickCanceling = true;
                    StopPainterWatch();
                    try { if (_instance != null && _instance.mHost != null) { _instance.mHost.EndPainter(); } } catch { }
                    try { if (_instance != null && _instance.mHost != null && _instance.mHost.Bars != null) { Typing.PressVirtualKey(0x1B); } } catch { }  // Esc
                    Log("OnFormatPainter: 右键 → 连续模式 OFF（已吞右键菜单）");
                    try { if (_instance != null && _instance.mRibbon != null) { _instance.mRibbon.InvalidateControl("cmdFormatPainter"); } } catch { }
                    // 钩子不能马上卸：还要靠它吞掉这次右键的 UP（右键菜单在 UP 时触发）。
                    // 兜底 1.2 秒后卸载；正常由 UP 分支立即安排卸载。
                    Defer.Run(() => { UninstallMouseHook(); UninstallKeyboardHook(); }, 1200);
                    return new IntPtr(1);   // WH_MOUSE_LL 返回非 0 = 不再传给目标窗口
                }
                if (nCode >= 0 && _painterRightClickCanceling && wParam == (IntPtr)WM_RBUTTONUP)
                {
                    _painterRightClickCanceling = false;
                    Defer.Run(() => { UninstallMouseHook(); UninstallKeyboardHook(); }, 50);
                    return new IntPtr(1);   // UP 也吞掉，避免个别程序在 UP 时弹菜单
                }
            }
            catch { }
            return CallNextHookEx(_mouseHook, nCode, wParam, lParam);
        }

        private static void InstallMouseHook()
        {
            try
            {
                if (_mouseHook != IntPtr.Zero) { return; }
                _mouseProc = new LowLevelMouseProc(MouseHookProc);
                using (var mod = System.Diagnostics.Process.GetCurrentProcess().MainModule)
                {
                    _mouseHook = SetWindowsHookEx(WH_MOUSE_LL, _mouseProc, GetModuleHandle(mod.ModuleName), 0);
                }
                Log("mouse hook installed for painter cancel");
            }
            catch (Exception ex) { Log("InstallMouseHook failed: " + ex.Message); }
        }

        private static void UninstallMouseHook()
        {
            try
            {
                if (_mouseHook != IntPtr.Zero) { UnhookWindowsHookEx(_mouseHook); _mouseHook = IntPtr.Zero; }
                _mouseProc = null;
                _painterRightClickCanceling = false;
            }
            catch { }
        }

        // ================= WH_KEYBOARD_LL：撤销时自动退出连续格式刷 =================
        // Ctrl+Z 是最常用的撤销途径；工具栏「撤消」按钮在 OnMso 里同样会取消。
        private const int WH_KEYBOARD_LL = 13;
        private const int WM_KEYDOWN = 0x0100;
        private const int WM_SYSKEYDOWN = 0x0104;
        private const int VK_CONTROL = 0x11;
        private const int VK_Z = 0x5A;

        [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)]
        private struct KBDLLHOOKSTRUCT
        {
            public uint vkCode;
            public uint scanCode;
            public uint flags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        private delegate IntPtr LowLevelKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);
        private static LowLevelKeyboardProc _keyboardProc;
        private static IntPtr _keyboardHook = IntPtr.Zero;

        [System.Runtime.InteropServices.DllImport("user32.dll", EntryPoint = "SetWindowsHookExW", SetLastError = true)]
        private static extern IntPtr SetWindowsHookExK(int idHook, LowLevelKeyboardProc lpfn, IntPtr hMod, uint dwThreadId);

        private static IntPtr KeyboardHookProc(int nCode, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (nCode >= 0 && mPainterSticky &&
                    (wParam == (IntPtr)WM_KEYDOWN || wParam == (IntPtr)WM_SYSKEYDOWN))
                {
                    var k = (KBDLLHOOKSTRUCT)System.Runtime.InteropServices.Marshal.PtrToStructure(
                        lParam, typeof(KBDLLHOOKSTRUCT));
                    if (k.vkCode == VK_Z && (GetAsyncKeyState(VK_CONTROL) & 0x8000) != 0)
                    {
                        CancelPainterOnUndo("Ctrl+Z");
                    }
                }
            }
            catch { }
            return CallNextHookEx(_keyboardHook, nCode, wParam, lParam);
        }

        private static void InstallKeyboardHook()
        {
            try
            {
                if (_keyboardHook != IntPtr.Zero) { return; }
                _keyboardProc = new LowLevelKeyboardProc(KeyboardHookProc);
                using (var mod = System.Diagnostics.Process.GetCurrentProcess().MainModule)
                {
                    _keyboardHook = SetWindowsHookExK(WH_KEYBOARD_LL, _keyboardProc,
                        GetModuleHandle(mod.ModuleName), 0);
                }
                Log("keyboard hook installed for painter undo cancel");
            }
            catch (Exception ex) { Log("InstallKeyboardHook failed: " + ex.Message); }
        }

        private static void UninstallKeyboardHook()
        {
            try
            {
                if (_keyboardHook != IntPtr.Zero) { UnhookWindowsHookEx(_keyboardHook); _keyboardHook = IntPtr.Zero; }
                _keyboardProc = null;
            }
            catch { }
        }

        // 撤销（Ctrl+Z 或点「撤消」按钮）时退出连续格式刷，不吞撤销消息
        private static void CancelPainterOnUndo(string source)
        {
            if (!mPainterSticky) { return; }
            mPainterSticky = false;
            StopPainterWatch();
            try { if (_instance != null && _instance.mHost != null) { _instance.mHost.EndPainter(); } } catch { }
            Log("OnFormatPainter: " + source + " → 连续模式 OFF");
            try { if (_instance != null && _instance.mRibbon != null) { _instance.mRibbon.InvalidateControl("cmdFormatPainter"); } } catch { }
            // 本方法可能在鼠标/键盘钩子回调里被调用，不能就地卸载钩子 → 延迟卸载
            Defer.Run(() => { UninstallMouseHook(); UninstallKeyboardHook(); }, 60);
        }

        [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)]
        private struct POINT { public int X; public int Y; }

        private static void NudgeUi()
        {
            try
            {
                IntPtr h = GetForegroundWindow();
                if (h == IntPtr.Zero) { return; }
                POINT p;
                if (!GetCursorPos(out p)) { return; }
                IntPtr lp = (IntPtr)((p.Y << 16) | (p.X & 0xFFFF));
                PostMessage(h, 0x0200, IntPtr.Zero, lp);   // WM_MOUSEMOVE
            }
            catch { }
        }

        // ================= 字体/字号按钮（2026-10-23 试过，当前未使用） =================
        // 背景：演示的 dropDown 不随光标刷新，曾改成按钮绕过，但按钮同样要等宿主
        // 的空闲周期（约 2 秒）才重绘。最终改回下拉框，与 Word/Excel 统一。
        // 这几个回调暂时保留，若将来需要「点击弹列表」可以直接复用。
        // 演示的 <dropDown> 不响应 Invalidate，选中项永远停在旧值。
        // 改成按钮：getLabel 每次刷新都重新求值 → 显示即时可靠；点击弹列表选择。
        public string GetFontButtonLabel(Office.IRibbonControl c)
        {
            string result = "字体";
            try
            {
                string f = CurFont();
                if (!string.IsNullOrEmpty(f)) { result = "字体：" + f; }
            }
            catch { }
            return result;
        }

        public string GetSizeButtonLabel(Office.IRibbonControl c)
        {
            string result = "字号";
            try
            {
                double sz = CurSize();
                if (sz > 0) { result = "字号：" + FormatSizeText(sz); }
            }
            catch { }
            return result;
        }

        public void OnFontButtonClick(Office.IRibbonControl c)
        {
            try
            {
                if (mHost == null) { return; }
                string cur = "";
                try { cur = mHost.GetFontName() ?? ""; } catch { }
                string[] fonts = FontList();

                using (System.Windows.Forms.Form f = new System.Windows.Forms.Form())
                {
                    f.Text = "选择字体";
                    f.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
                    f.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
                    f.MaximizeBox = false; f.MinimizeBox = false;
                    f.ClientSize = new System.Drawing.Size(300, 380);

                    System.Windows.Forms.ListBox lb = new System.Windows.Forms.ListBox();
                    lb.Left = 12; lb.Top = 12; lb.Width = 276; lb.Height = 300;
                    lb.Items.AddRange(fonts);
                    int idx = Array.IndexOf(fonts, cur);
                    if (idx >= 0) { lb.SelectedIndex = idx; lb.TopIndex = Math.Max(0, idx - 5); }
                    f.Controls.Add(lb);

                    System.Windows.Forms.Button ok = new System.Windows.Forms.Button();
                    ok.Text = "确定"; ok.Left = 132; ok.Top = 324; ok.Width = 72; ok.Height = 26;
                    ok.DialogResult = System.Windows.Forms.DialogResult.OK;
                    System.Windows.Forms.Button cancel = new System.Windows.Forms.Button();
                    cancel.Text = "取消"; cancel.Left = 216; cancel.Top = 324; cancel.Width = 72; cancel.Height = 26;
                    cancel.DialogResult = System.Windows.Forms.DialogResult.Cancel;
                    f.AcceptButton = ok; f.CancelButton = cancel;
                    f.Controls.Add(ok); f.Controls.Add(cancel);
                    lb.DoubleClick += (s2, e2) => { f.DialogResult = System.Windows.Forms.DialogResult.OK; f.Close(); };

                    if (f.ShowDialog() != System.Windows.Forms.DialogResult.OK) { return; }
                    if (lb.SelectedItem == null) { return; }
                    string pick = lb.SelectedItem.ToString();
                    mHost.SetFontName(pick);
                    Log("OnFontButtonClick: " + pick);
                    mLastFont = null;
                    try { if (mRibbon != null) { mRibbon.Invalidate(); } } catch { }
                }
            }
            catch (Exception ex) { Log("OnFontButtonClick failed: " + ex.Message); }
        }

        public void OnSizeButtonClick(Office.IRibbonControl c)
        {
            try
            {
                if (mHost == null) { return; }
                double cur = 0;
                try { cur = mHost.GetFontSize(); } catch { }

                // 列表 = 标准字号 + 当前值（若不在标准列表里）
                var names = new System.Collections.Generic.List<string>();
                var pts = new System.Collections.Generic.List<double>();
                for (int i = 0; i < SizeCount(); i++) { names.Add(SizeText(i)); pts.Add(SizeAt(i)); }
                if (cur > 0 && !InSizeList(cur))
                {
                    names.Add(FormatSizeText(cur));
                    pts.Add(cur);
                }

                using (System.Windows.Forms.Form f = new System.Windows.Forms.Form())
                {
                    f.Text = "选择字号";
                    f.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
                    f.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
                    f.MaximizeBox = false; f.MinimizeBox = false;
                    f.ClientSize = new System.Drawing.Size(240, 360);

                    System.Windows.Forms.ListBox lb = new System.Windows.Forms.ListBox();
                    lb.Left = 12; lb.Top = 12; lb.Width = 216; lb.Height = 280;
                    lb.Items.AddRange(names.ToArray());
                    int idx = pts.FindIndex(v => Math.Abs(v - cur) < 0.01);
                    if (idx >= 0) { lb.SelectedIndex = idx; lb.TopIndex = Math.Max(0, idx - 5); }
                    f.Controls.Add(lb);

                    // 也允许直接输入
                    System.Windows.Forms.TextBox tb = new System.Windows.Forms.TextBox();
                    tb.Left = 12; tb.Top = 300; tb.Width = 100;
                    tb.Text = cur > 0 ? FormatSizeText(cur) : "";
                    f.Controls.Add(tb);
                    f.Controls.Add(Dlbl("磅值", 120, 300));

                    System.Windows.Forms.Button ok = new System.Windows.Forms.Button();
                    ok.Text = "确定"; ok.Left = 72; ok.Top = 328; ok.Width = 72; ok.Height = 26;
                    ok.DialogResult = System.Windows.Forms.DialogResult.OK;
                    System.Windows.Forms.Button cancel = new System.Windows.Forms.Button();
                    cancel.Text = "取消"; cancel.Left = 156; cancel.Top = 328; cancel.Width = 72; cancel.Height = 26;
                    cancel.DialogResult = System.Windows.Forms.DialogResult.Cancel;
                    f.AcceptButton = ok; f.CancelButton = cancel;
                    f.Controls.Add(ok); f.Controls.Add(cancel);
                    lb.DoubleClick += (s2, e2) => { f.DialogResult = System.Windows.Forms.DialogResult.OK; f.Close(); };

                    if (f.ShowDialog() != System.Windows.Forms.DialogResult.OK) { return; }

                    // 优先用输入框的磅值，其次用列表选中项
                    double pt;
                    if (double.TryParse(tb.Text, out pt) && pt > 0)
                    {
                        mHost.SetFontSize(pt);
                        Log("OnSizeButtonClick: " + pt + "pt");
                    }
                    else if (lb.SelectedIndex >= 0 && lb.SelectedIndex < pts.Count)
                    {
                        mHost.SetFontSize(pts[lb.SelectedIndex]);
                        Log("OnSizeButtonClick: " + names[lb.SelectedIndex] + " -> " + pts[lb.SelectedIndex] + "pt");
                    }
                    else { return; }

                    mLastSize = -1;
                    try { if (mRibbon != null) { mRibbon.Invalidate(); } } catch { }
                }
            }
            catch (Exception ex) { Log("OnSizeButtonClick failed: " + ex.Message); }
        }

        // ================= 简版「字体设置 / 段落设置」对话框 =================
        // WPS 演示不支持 FontDialog / ParagraphDialog 这两个 mso 命令
        // （OnMso 会抛「值不在预期的范围内」），宿主也没有对应的 COM 对话框可用，
        // 所以这两个按钮在演示里改用自绘的简版对话框；Word/Excel 仍走原生对话框。
        private static System.Windows.Forms.Label Dlbl(string text, int x, int y)
        {
            System.Windows.Forms.Label l = new System.Windows.Forms.Label();
            l.Text = text; l.Left = x; l.Top = y; l.Width = 52; l.Height = 22;
            l.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            return l;
        }

        // WPS 演示**有**自己的字体对话框（截图确认过），只是命令名不叫标准的 FontDialog。
        // 这里先探测宿主能用的命令，能用就直接调原生对话框；都不行才退回自绘简版。
        private static readonly string[] FontDlgIds =
        {
            "FontDialog", "FontDialogEx", "FormatFont", "Font", "FontProps", "FontPicker",
            "ShowFontDialog", "CharacterDialog", "FormatCharacter",
        };
        private static bool sFontDlgProbed;
        private static string sFontDlgId;

        // 老式 CommandBars 的命令 id —— WPS 保留了这层兼容接口，mso 命令名认不出，
        // 但 legacy id 可以。id=75 是「字体」对话框（从 CommandBars 枚举日志里查到的：
        // "Equation Bar Popup Menu / id=75 / caption=字体(&F)..."）。
        private const int LegacyIdFontDialog = 75;

        // 不用 CommandBars.FindControl —— 它在 WPS 里抛 TargetInvocationException
        // （托管签名不确定，InvokeMember 也救不了）。直接遍历 CommandBars 自己找：
        // dump 日志证明「Shapes / id=75 / caption=字体(&F)...」能遍历到。
        // id > 0 按 Id 匹配；id <= 0 按 caption 前缀匹配（段落对话框的 id 是 -1）。
        private bool TryLegacyCommand(int id, string captionPrefix)
        {
            try
            {
                if (mHost == null || mHost.Bars == null) { Log("legacy: 无 CommandBars"); return false; }
                var bars = mHost.Bars;
                bool anyDisabled = false;
                for (int i = 1; i <= bars.Count; i++)
                {
                    Office.CommandBar bar = null;
                    try { bar = bars[i]; } catch { continue; }
                    int n = 0;
                    try { n = bar.Controls.Count; } catch { continue; }
                    for (int j = 1; j <= n; j++)
                    {
                        Office.CommandBarControl ctl = null;
                        try { ctl = bar.Controls[j]; } catch { continue; }
                        // Id 在 WPS 里不可靠（dump 能读到 75，但遍历时匹配不上），
                        // caption 才是稳的 —— 两者任一匹配即可。
                        bool match = false;
                        try { if (id > 0 && ctl.Id == id) { match = true; } } catch { }
                        if (!match && !string.IsNullOrEmpty(captionPrefix))
                        {
                            try
                            {
                                string cap = ctl.Caption;
                                if (!string.IsNullOrEmpty(cap) && cap.StartsWith(captionPrefix)) { match = true; }
                            }
                            catch { }
                        }
                        if (!match) { continue; }
                        // ⚠️ 不要用 Enabled 当门槛：没选中文本框时「字体」菜单项是灰的，
                        //    那样会静默跳过、最后报"没找到"（这轮就是这么卡的）。
                        //    匹配到就试执行，成败都记下来。
                        bool en = false;
                        try { en = ctl.Enabled; } catch { }
                        Log("legacy 命中: " + bar.Name + " / " + ctl.Caption + " enabled=" + en);
                        if (!en)
                        {
                            // 禁用说明当前没有可作用的对象（没选中文本框/文字）——
                            // 强执行只会拿到 E_FAIL，跳过继续找别的。
                            anyDisabled = true;
                            continue;
                        }
                        try
                        {
                            ctl.Execute();
                            Log("已执行 legacy 命令: " + bar.Name + " / " + ctl.Caption);
                            return true;
                        }
                        catch (Exception ex) { Log("legacy execute 失败: " + ex.Message); }
                    }
                }
                Log("legacy 命令不可用: id=" + id + " caption=" + captionPrefix + (anyDisabled ? " （命中项全为禁用：请先选中文本框/文字）" : " （未命中）"));
            }
            catch (Exception ex) { Log("TryLegacyCommand failed: " + ex.Message); }
            return false;
        }

        private bool TryHostDialog(string[] ids, string what)
        {
            if (mHost == null || mHost.Bars == null) { return false; }
            foreach (string id in ids)
            {
                bool en = false;
                try { en = Convert.ToBoolean(mHost.Bars.GetEnabledMso(id)); }
                catch (Exception ex) { Log(what + " probe " + id + " → 异常: " + ex.Message); continue; }
                Log(what + " probe " + id + " → enabled=" + en);
                if (en)
                {
                    try
                    {
                        mHost.Bars.ExecuteMso(id);
                        Log(what + " 使用原生命令: " + id);
                        return true;
                    }
                    catch (Exception ex) { Log(what + " execute " + id + " 失败: " + ex.Message); }
                }
            }
            return false;
        }

        // 把 CommandBars 里的控件倒进日志，用于找宿主的真实命令名（只做一次）
        private void DumpCommandBarsOnce()
        {
            if (sFontDlgProbed) { return; }
            sFontDlgProbed = true;
            try
            {
                var bars = mHost == null ? null : mHost.Bars;
                if (bars == null) { return; }
                Log("CommandBars 数量: " + bars.Count);
                for (int i = 1; i <= bars.Count && i <= 60; i++)
                {
                    try
                    {
                        var bar = bars[i];
                        Log("  [bar] " + bar.Name + "  (controls=" + bar.Controls.Count + ")");
                        for (int j = 1; j <= bar.Controls.Count && j <= 40; j++)
                        {
                            try
                            {
                                var ctl = bar.Controls[j];
                                string cap = "";
                                try { cap = ctl.Caption; } catch { }
                                if (!string.IsNullOrEmpty(cap) && (cap.Contains("字体") || cap.Contains("段落") || cap.Contains("字符")))
                                { Log("    [hit] " + bar.Name + " / id=" + ctl.Id + " / caption=" + cap); }
                            }
                            catch { }
                        }
                    }
                    catch { }
                }
            }
            catch (Exception ex) { Log("DumpCommandBarsOnce failed: " + ex.Message); }
        }

        public void OnFontDialogEx(Office.IRibbonControl c)
        {
            try
            {
                if (mHost == null) { return; }
                // 1) 先试 legacy 命令 id（WPS 演示的字体对话框走这条路能找到）
                bool hasTarget = false;
                try { hasTarget = mHost.GetFontName() != null || mHost.GetFontSize() > 0; } catch { }
                if (TryLegacyCommand(LegacyIdFontDialog, "字体")) { return; }
                // 没选中文本框时，「字体」命令在宿主的菜单里本来就是灰的 —— 提示用户先选，
                // 而不是塞给他一个自绘对话框。
                System.Windows.Forms.MessageBox.Show(
                    "请先选中文本框（或框里的文字），再点「字体设置」。",
                    "字体设置", System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Information);
                return;
                // 2) 再试 mso 命令名
                if (TryHostDialog(FontDlgIds, "字体对话框")) { return; }
                // 2) 退路：自绘简版
                DumpCommandBarsOnce();
                using (System.Windows.Forms.Form f = new System.Windows.Forms.Form())
                {
                    f.Text = "字体设置";
                    f.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
                    f.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
                    f.MaximizeBox = false; f.MinimizeBox = false;
                    f.ClientSize = new System.Drawing.Size(392, 210);

                    string curFont = "";
                    try { curFont = mHost.GetFontName() ?? ""; } catch { }
                    double curSize = 0;
                    try { curSize = mHost.GetFontSize(); } catch { }

                    // 字体
                    System.Windows.Forms.ComboBox cbFont = new System.Windows.Forms.ComboBox();
                    cbFont.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
                    cbFont.Left = 62; cbFont.Top = 14; cbFont.Width = 300;
                    string[] fonts = FontList();
                    cbFont.Items.AddRange(fonts);
                    int fi = Array.IndexOf(fonts, curFont);
                    if (fi >= 0) { cbFont.SelectedIndex = fi; }
                    else { cbFont.Items.Insert(0, curFont); cbFont.SelectedIndex = 0; }

                    // 字号
                    System.Windows.Forms.ComboBox cbSize = new System.Windows.Forms.ComboBox();
                    cbSize.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDown;
                    cbSize.Left = 62; cbSize.Top = 48; cbSize.Width = 120;
                    for (int i = 0; i < SizeCount(); i++) { cbSize.Items.Add(SizeText(i)); }
                    if (curSize > 0) { cbSize.Text = FormatSizeText(curSize); }

                    // 颜色（12 色块）
                    int picked = -1;
                    for (int i = 0; i < ColorRgb.Length; i++)
                    {
                        System.Windows.Forms.Button b = new System.Windows.Forms.Button();
                        int idx = i;
                        b.Left = 62 + (i % 6) * 44; b.Top = 84 + (i / 6) * 34;
                        b.Width = 38; b.Height = 28;
                        b.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
                        b.BackColor = System.Drawing.Color.FromArgb(255, (ColorRgb[i] >> 16) & 0xFF,
                                                                   (ColorRgb[i] >> 8) & 0xFF, ColorRgb[i] & 0xFF);
                        b.Click += (s2, e2) => { picked = idx; };
                        f.Controls.Add(b);
                    }

                    // 上标 / 下标
                    System.Windows.Forms.CheckBox chkSup = new System.Windows.Forms.CheckBox();
                    chkSup.Text = "上标"; chkSup.Left = 62; chkSup.Top = 158; chkSup.Width = 70;
                    System.Windows.Forms.CheckBox chkSub = new System.Windows.Forms.CheckBox();
                    chkSub.Text = "下标"; chkSub.Left = 150; chkSub.Top = 158; chkSub.Width = 70;
                    f.Controls.Add(chkSup); f.Controls.Add(chkSub);

                    // 确定 / 取消
                    System.Windows.Forms.Button ok = new System.Windows.Forms.Button();
                    ok.Text = "确定"; ok.Left = 214; ok.Top = 172; ok.Width = 72; ok.Height = 26;
                    ok.DialogResult = System.Windows.Forms.DialogResult.OK;
                    System.Windows.Forms.Button cancel = new System.Windows.Forms.Button();
                    cancel.Text = "取消"; cancel.Left = 294; cancel.Top = 172; cancel.Width = 72; cancel.Height = 26;
                    cancel.DialogResult = System.Windows.Forms.DialogResult.Cancel;
                    f.AcceptButton = ok; f.CancelButton = cancel;

                    f.Controls.Add(Dlbl("字体", 8, 14)); f.Controls.Add(cbFont);
                    f.Controls.Add(Dlbl("字号", 8, 48)); f.Controls.Add(cbSize);
                    f.Controls.Add(Dlbl("颜色", 8, 84));
                    f.Controls.Add(ok); f.Controls.Add(cancel);

                    if (f.ShowDialog() != System.Windows.Forms.DialogResult.OK) { return; }

                    // 应用
                    if (cbFont.SelectedIndex >= 0) { mHost.SetFontName(cbFont.Text); }
                    double pt;
                    if (double.TryParse(cbSize.Text, out pt) && pt > 0) { mHost.SetFontSize(pt); }
                    PptHost ppt = mHost as PptHost;
                    if (ppt != null)
                    {
                        if (picked >= 0) { ppt.SetFontColorRgb(ColorRgb[picked]); }
                        if (chkSup.Checked) { ppt.HandleToggle("Superscript", true); }
                        if (chkSub.Checked) { ppt.HandleToggle("Subscript", true); }
                    }
                    Log("OnFontDialogEx: " + cbFont.Text + " / " + cbSize.Text +
                        (picked >= 0 ? " / 色" + ColorNames[picked] : ""));
                    mLastFont = null; mLastSize = -1;
                    try { if (mRibbon != null) { mRibbon.Invalidate(); } } catch { }
                }
            }
            catch (Exception ex) { Log("OnFontDialogEx failed: " + ex.Message); }
        }

        public void OnParaDialogEx(Office.IRibbonControl c)
        {
            try
            {
                PptHost ppt = mHost as PptHost;
                if (ppt == null) { return; }
                if (TryLegacyCommand(-1, "段落")) { return; }
                string[] paraIds = { "ParagraphDialog", "FormatParagraph", "Paragraph", "ParagraphProps", "ParagraphDialogEx" };
                if (TryHostDialog(paraIds, "段落对话框")) { return; }
                using (System.Windows.Forms.Form f = new System.Windows.Forms.Form())
                {
                    f.Text = "段落设置";
                    f.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
                    f.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
                    f.MaximizeBox = false; f.MinimizeBox = false;
                    f.ClientSize = new System.Drawing.Size(300, 132);

                    string[] names = { "左对齐", "居中", "右对齐", "两端对齐" };
                    string[] tags  = { "AlignLeft", "AlignCenter", "AlignRight", "AlignJustify" };
                    System.Windows.Forms.RadioButton[] rbs = new System.Windows.Forms.RadioButton[4];
                    bool? cur = ppt.GetTogglePressed("AlignLeft");
                    for (int i = 0; i < 4; i++)
                    {
                        rbs[i] = new System.Windows.Forms.RadioButton();
                        rbs[i].Text = names[i];
                        rbs[i].Left = 20 + (i % 2) * 130;
                        rbs[i].Top = 18 + (i / 2) * 30;
                        rbs[i].Width = 120;
                        if (i == 0) { rbs[i].Checked = true; }
                        f.Controls.Add(rbs[i]);
                    }

                    System.Windows.Forms.Button ok = new System.Windows.Forms.Button();
                    ok.Text = "确定"; ok.Left = 130; ok.Top = 92; ok.Width = 72; ok.Height = 26;
                    ok.DialogResult = System.Windows.Forms.DialogResult.OK;
                    System.Windows.Forms.Button cancel = new System.Windows.Forms.Button();
                    cancel.Text = "取消"; cancel.Left = 210; cancel.Top = 92; cancel.Width = 72; cancel.Height = 26;
                    cancel.DialogResult = System.Windows.Forms.DialogResult.Cancel;
                    f.AcceptButton = ok; f.CancelButton = cancel;
                    f.Controls.Add(ok); f.Controls.Add(cancel);

                    if (f.ShowDialog() != System.Windows.Forms.DialogResult.OK) { return; }
                    for (int i = 0; i < 4; i++)
                    {
                        if (rbs[i].Checked) { ppt.HandleToggle(tags[i], true); Log("OnParaDialogEx: " + tags[i]); break; }
                    }
                    try { if (mRibbon != null) { mRibbon.Invalidate(); } } catch { }
                }
            }
            catch (Exception ex) { Log("OnParaDialogEx failed: " + ex.Message); }
        }

        // ================= 字体颜色色板（12 色） =================
        // WPS 演示不提供 FontColorPicker，只能自己画色块、直接改 TextRange.Font.Color.RGB。
        // 取微软 Office「标准色」第一排的常见色，6 列 2 行。
        private static readonly int[] ColorRgb =
        {
            0x000000, 0xC00000, 0xFF0000, 0xFFC000, 0xFFFF00, 0x92D050,
            0x00B050, 0x00B0F0, 0x0070C0, 0x7030A0, 0xFFFFFF, 0x808080,
        };
        private static readonly string[] ColorNames =
        {
            "黑", "深红", "红", "橙", "黄", "浅绿",
            "绿", "浅蓝", "蓝", "紫", "白", "灰",
        };
        private static System.Drawing.Bitmap[] sColorIcons;

        private static System.Drawing.Bitmap ColorIcon(int rgb, int size)
        {
            System.Drawing.Bitmap bmp = new System.Drawing.Bitmap(size, size);
            using (System.Drawing.Graphics g = System.Drawing.Graphics.FromImage(bmp))
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.None;
                g.Clear(System.Drawing.Color.Transparent);
                System.Drawing.Rectangle r = new System.Drawing.Rectangle(2, 2, size - 5, size - 5);
                using (System.Drawing.SolidBrush b = new System.Drawing.SolidBrush(
                           System.Drawing.Color.FromArgb(255, (rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF)))
                using (System.Drawing.Pen pen = new System.Drawing.Pen(System.Drawing.Color.FromArgb(140, 140, 140)))
                {
                    g.FillRectangle(b, r);
                    g.DrawRectangle(pen, r);
                }
            }
            return bmp;
        }

        public int GetColorCount(Office.IRibbonControl control) { return ColorRgb.Length; }
        public string GetColorItemID(Office.IRibbonControl control, int index)
        {
            return (index >= 0 && index < ColorRgb.Length) ? "col" + index : null;
        }
        public string GetColorItemLabel(Office.IRibbonControl control, int index)
        {
            return (index >= 0 && index < ColorNames.Length) ? ColorNames[index] : null;
        }
        public stdole.IPictureDisp GetColorItemImage(Office.IRibbonControl control, int index)
        {
            try
            {
                if (index < 0 || index >= ColorRgb.Length) { return null; }
                if (sColorIcons == null) { sColorIcons = new System.Drawing.Bitmap[ColorRgb.Length]; }
                if (sColorIcons[index] == null) { sColorIcons[index] = ColorIcon(ColorRgb[index], 32); }
                return PictureConverter.Convert(sColorIcons[index]);
            }
            catch (Exception ex) { Log("GetColorItemImage failed: " + ex.Message); return null; }
        }

        public void OnPickColor(Office.IRibbonControl control, string id, int index)
        {
            try
            {
                if (mHost == null || index < 0 || index >= ColorRgb.Length) { return; }
                PptHost ppt = mHost as PptHost;
                if (ppt != null) { ppt.SetFontColorRgb(ColorRgb[index]); }
                Log("OnPickColor: " + ColorNames[index] + " = 0x" + ColorRgb[index].ToString("X6"));
            }
            catch (Exception ex) { Log("OnPickColor failed: " + ex.Message); }
        }

        public stdole.IPictureDisp GetAlignItemImage(Office.IRibbonControl control, int index)
        {
            try
            {
                if (index < 0 || index >= AlignIds.Length) { return null; }
                if (sAlignIcons == null) { sAlignIcons = new System.Drawing.Bitmap[AlignIds.Length]; }
                if (sAlignIcons[index] == null) { sAlignIcons[index] = AlignIcon(index, 32); }
                return PictureConverter.Convert(sAlignIcons[index]);
            }
            catch (Exception ex) { Log("GetAlignItemImage failed: " + ex.Message); return null; }
        }

        public int GetAlignItemCount(Office.IRibbonControl control) { return AlignIds.Length; }

        // 单元格对齐画廊（Word 专有）：光标不在表格里时置灰（2026-10-15 应要求）。
        // ⚠️ 挂 getEnabled 本身不危险，「挂了却没人刷新」才危险 —— 刷新在 RefreshFmtState()，
        // 它已经被宿主选区事件调着，且只在状态真变了时才 InvalidateControl。
        public bool GetAlignEnabled(Office.IRibbonControl control)
        {
            try
            {
                WordHost wh = mHost as WordHost;
                if (wh == null) { return false; }
                return wh.InTableCell();
            }
            catch { return false; }
        }

        // 画廊的"当前选中项"：把光标所在单元格的对齐方式映射到 0..8，
        // 这项会被宿主画上按下/选中效果；返回 -1 表示不高亮任何一项。
        // 刷新时机见 RefreshFmtState()（选区事件 + 我们自己点完都走那儿）。
        public int GetAlignSelectedIndex(Office.IRibbonControl control)
        {
            try
            {
                WordHost wh = mHost as WordHost;
                if (wh == null) { return -1; }
                return wh.GetCellAlignIndex();
            }
            catch { return -1; }
        }

        public string GetAlignItemID(Office.IRibbonControl control, int index)
        {
            if (index < 0 || index >= AlignIds.Length) { return string.Empty; }
            return AlignIds[index];
        }

        public string GetAlignItemLabel(Office.IRibbonControl control, int index)
        {
            if (index < 0 || index >= AlignLabels.Length) { return string.Empty; }
            return AlignLabels[index];
        }

        // gallery 的 onAction 收 (control, selectedId, selectedIndex)；
        // 优先按 id 认，认不出再退回下标，两种都给兜住。
        // 2026-10-25 改为：先走 COM 对象模型（WordHost.SetCellAlign）——
        // WPS 文字不认 mso 的 TableCellAlign*（GetEnabledMso 抛「值不在预期的范围内」，
        // 异常把这里整个拦断，表现为"点了没反应"）；对象模型 Word/WPS 都支持。
        // 对象模型失败（不在表格等）才退回 mso 命令。
        public void OnAlignPick(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            try
            {
                int i = AlignIndexOf(selectedId);
                if (i < 0 && selectedIndex >= 0 && selectedIndex < AlignTags.Length) { i = selectedIndex; }
                if (i < 0) { Log("OnAlignPick: unknown item id=" + selectedId + " idx=" + selectedIndex); return; }

                bool done = false;
                WordHost wh = mHost as WordHost;
                if (wh != null) { done = wh.SetCellAlign(i); }

                if (!done && mHost != null && mHost.Bars != null)
                {
                    if (Convert.ToBoolean(mHost.Bars.GetEnabledMso(AlignTags[i])))
                    {
                        mHost.Bars.ExecuteMso(AlignTags[i]);
                        done = true;
                    }
                }

                if (done) { Log("cell align -> " + AlignTags[i]); }
                else { Log("OnAlignPick: 未能设置 idx=" + i + "（不在表格里？）"); }
                // 和 OnFmtToggle 一样：改完状态得自己刷一次，否则高亮停在旧项
                RefreshFmtState();
            }
            catch (Exception ex) { Log("OnAlignPick failed: " + ex.Message); }
        }

        // ---------------------------------------------------------------- 撤消 / 恢复可用态
        private bool GetMsoEnabled(string tag)
        {
            try
            {
                if (mHost == null || mHost.Bars == null) { return true; }
                return Convert.ToBoolean(mHost.Bars.GetEnabledMso(tag));
            }
            catch (Exception ex) { Log("GetEnabledMso(" + tag + ") failed: " + ex.Message); return true; }
        }

        // 功能区回调：直接读宿主，不读缓存 —— 缓存只用来决定"要不要 Invalidate"。
        public bool GetUndoEnabled(Office.IRibbonControl control) { return GetMsoEnabled("Undo"); }
        public bool GetRedoEnabled(Office.IRibbonControl control) { return GetMsoEnabled("Redo"); }

        // 「保存」按钮：文件未修改或无文档时置灰（2026-11-02 用户要求）。
        // 数据源演进：2.182 用 .Saved → Excel 模态对话框期间轮询崩进程（当时无闸门）；
        // 2.183 改 GetEnabledMso("FileSave") → 不崩但实测**恒亮不变灰**（该查询在此环境
        // 给不出文档脏态）；2.184 加了 IsBusy 闸门（对话框期间轮询完全静默）→
        // .Saved 的崩溃条件已不存在，**换回语义准确的 .Saved**（2.185）。
        // 若 WPS 文字的 Document.Saved 行为异常（恒灰/恒亮），再按宿主分支处理。
        public bool GetSaveEnabled(Office.IRibbonControl control)
        {
            try { return mHost != null && mHost.IsDirty(); } catch { return false; }
        }

        private bool mSaveSeen;
        private bool mSaveState;

        private void PollSaveState()
        {
            try
            {
                bool dirty = mHost != null && mHost.IsDirty();
                if (!mSaveSeen || dirty != mSaveState)
                {
                    mSaveState = dirty;
                    try { mRibbon.InvalidateControl("cmdFileSave"); } catch { }
                    Log("save state dirty = " + dirty);
                }
                mSaveSeen = true;
            }
            catch (Exception ex) { Log("PollSaveState failed: " + ex.Message); }
        }

        // 「手机扫码输入」：启动局域网 HTTP 服务 + 二维码弹窗
        public void OnPhoneInput(Office.IRibbonControl control)
        {
            try
            {
                if (mHost == null)
                {
                    MessageBox.Show("请先打开一个文档", "手机扫码输入",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                string accent = "2B579A";                        // Word / WPS 文字 → 蓝
                if (mHost.Kind == HostKind.Excel) { accent = "217346"; }        // Excel / WPS 表格 → 绿
                if (mHost.Kind == HostKind.PowerPoint) { accent = "D24726"; }   // PPT / WPS 演示 → 橙
                // 点击按钮瞬间的鼠标位置 ≈ 按钮位置 → 弹窗出现在按钮下方
                PhoneInput.SetAnchor(Cursor.Position);
                PhoneInput.FocusDocAfterClose = () =>
                {
                    try { if (mHost != null) { mHost.FocusDocument(); } } catch { }   // 失焦关闭后焦点回文档（用户要求）
                };
                string err = PhoneInput.Start(accent);
                if (err != null)
                {
                    MessageBox.Show("启动失败：" + err, "手机扫码输入",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                else
                {
                    PhoneInput.ActivateForm();   // 服务已在运行时，把（可能已隐藏的）弹窗恢复/置前
                }
            }
            catch (Exception ex) { Log("OnPhoneInput failed: " + ex.Message); }
        }

        // 边框和底纹：打开 Word 对应对话框（用户要求）
        public void OnBordersShading(Office.IRibbonControl control)
        {
            try
            {
                if (mHost == null) { Log("OnBordersShading: 无宿主"); return; }
                mHost.ShowBordersShadingDialog();
            }
            catch (Exception ex) { Log("OnBordersShading failed: " + ex.Message); }
        }

        // 行距浮窗（Word）：按钮下方出现，下拉/设置值立即生效；再点按钮或失焦关闭。
        // ⚠️ XML 里是 toggleButton——回调签名必须带 pressed 参数（v2.2 记忆：签名
        //    不匹配时宿主静默不调用，浮窗就不会出现）
        public void OnLineSpacing(Office.IRibbonControl control, bool pressed)
        {
            try
            {
                if (mHost == null) { Log("OnLineSpacing: 无宿主"); return; }
                Func<Tuple<int, double>> getCur = () =>
                {
                    int r; double v;
                    if (mHost.GetLineSpacing(out r, out v)) { return Tuple.Create(r, v); }
                    return Tuple.Create(0, 12.0);
                };
                Action<int, double> apply = (rule, value) => mHost.ApplyLineSpacing(rule, value);
                Action refresh = () =>
                {
                    try { if (mRibbon != null) { mRibbon.InvalidateControl("cmdLineSpacing"); } } catch { }
                    try { mHost.FocusDocument(); }                 // 浮窗关闭后焦点回文档（用户要求）
                    catch { }
                };
                LineSpacingForm.Toggle(getCur, apply, refresh);   // 显示/关闭（含失焦）都刷新按钮按下态
            }
            catch (Exception ex) { Log("OnLineSpacing failed: " + ex.Message); }
        }

        // ============ 隐藏按钮功能 ============
        private static readonly HashSet<string> _hiddenCmds = new HashSet<string>();
        private static HostKind _hiddenHostKind = HostKind.Word;   // 宿主类型（静态，给 HiddenKeyPath 用）

        // 隐藏状态按宿主隔离：三宿主共用同名 id（cmdFileNew 等），存一个键会互相覆盖
        private static string HiddenKeyPath
        {
            get
            {
                string host = (_hiddenHostKind == HostKind.Excel) ? "Excel" :
                    (_hiddenHostKind == HostKind.PowerPoint) ? "PPT" : "Word";
                return "Software\\VB and VBA Program Settings\\CustomToolbar2\\Hidden\\" + host;
            }
        }

        private static void LoadHiddenCmds()
        {
            _hiddenCmds.Clear();
            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(HiddenKeyPath))
                {
                    if (key == null) { return; }
                    foreach (var name in key.GetValueNames()) { if (name != "__migrated" && key.GetValue(name) != null) { _hiddenCmds.Add(name); } }
                }
                // 迁移：若旧版（无宿主子键）有数据且本宿主子键为空，搬过来一次（只搬一次）
                using (var oldKey = Microsoft.Win32.Registry.CurrentUser.OpenSubKey("Software\\VB and VBA Program Settings\\CustomToolbar2\\Hidden"))
                using (var newKey = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(HiddenKeyPath))
                {
                    if (oldKey != null && newKey.GetValue("__migrated") == null)
                    {
                        foreach (var name in oldKey.GetValueNames())
                        {
                            if (name != "__migrated" && oldKey.GetValue(name) != null && newKey.GetValue(name) == null)
                            {
                                newKey.SetValue(name, oldKey.GetValue(name));
                                _hiddenCmds.Add(name);
                            }
                        }
                        newKey.SetValue("__migrated", 1);          // 标记：避免清空后下次又搬旧数据
                    }
                }
            }
            catch (Exception ex) { Log("LoadHiddenCmds failed: " + ex.Message); }
        }

        internal static void SetCmdHidden(string id, bool hidden)
        {
            try
            {
                if (hidden) { _hiddenCmds.Add(id); } else { _hiddenCmds.Remove(id); }
                using (var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(HiddenKeyPath))
                {
                    if (hidden) { key.SetValue(id, 1); } else { key.DeleteValue(id, false); }
                }
                Log("SetCmdHidden " + HiddenKeyPath + " " + id + "=" + (hidden ? "1" : "0"));
            }
            catch (Exception ex) { Log("SetCmdHidden failed: " + ex.Message); }
        }

        // 每个自定义按钮的可见性回调（被勾选隐藏的返回 false）
        public bool IsCmdVisible(Office.IRibbonControl control)
        {
            return !_hiddenCmds.Contains(control.Id);
        }

        // 组 → 成员映射（用于「隐藏整组」判断）
        internal static readonly Dictionary<string, string[]> GroupMembers = new Dictionary<string, string[]>
        {
            { "grpCommon", new[] { "cmdFileNew", "cmdFileOpen", "cmdFileSave", "cmdPrintPreviewAndPrint", "cmdPageSetupDialog", "cmdCut", "cmdCopy", "cmdPaste", "cmdFormatPainter", "cmdUndo", "cmdRedo", "cmdSelectAll", "cmdCapital", "cmdPhoneInput",
                                   "cmdFilePrintPreview", "cmdPageSetup", "cmdViewPageBreak", "cmdInsRowBelow", "cmdInsColRight",
                                   "mnuInsertRC",
                                   "cmdCustomSlideSize" } },
            { "grpFmt", new[] { "fontBox", "sizeBox", "cmdFontDialog", "fmtBold", "fmtItalic", "fmtUnderline", "fmtAlignLeft", "fmtAlignCenter", "fmtAlignRight", "fmtAlignJustify", "fmtSuper", "fmtSub", "cmdLineSpacing", "cmdBordersShading", "cmdParagraphDialog",
                                   "cmdFormatCellsDialog", "fmtBold", "fmtItalic", "fmtUnderline", "fmtAlignLeft", "fmtAlignCenter", "fmtAlignRight", "fmtAlignJustify", "fmtSuper", "fmtSub", "fmtMerge", "cmdRowHeight", "cmdColumnWidth", "mnuBorder", "fontBox", "sizeBox", "Font", "FontSize",
                                   "cmdFontDialog", "cmdParagraphDialog" } },
            { "grpColor", new[] { "__grpColor" } },                 // 颜色组：原生取色器无成员级回调，用哨兵 id 控制整组隐藏
            { "grpSym", new[] { "__grpSym" } },                     // 符号栏：槽位按钮归符号配置管（GetSymVisible），用哨兵 id 整体隐藏
        };

        // 组级可见性：组内成员全部被隐藏时整组消失
        public bool IsGroupVisible(Office.IRibbonControl control)
        {
            string[] members;
            if (!GroupMembers.TryGetValue(control.Id, out members)) { return true; }
            foreach (var m in members) { if (!_hiddenCmds.Contains(m)) { return true; } }
            return false;
        }

        // 判断某组是否已全部隐藏（对话框刷新组复选框状态用）
        internal static bool IsGroupAllHidden(string groupId)
        {
            foreach (var m in GroupMembers[groupId]) { if (!_hiddenCmds.Contains(m)) { return false; } }
            return true;
        }

        // 判断某组是否一个都没隐藏
        internal static bool IsGroupNoneHidden(string groupId)
        {
            foreach (var m in GroupMembers[groupId]) { if (_hiddenCmds.Contains(m)) { return false; } }
            return true;
        }

        // 「隐藏按钮…」对话框：列出除符号栏/设置组外的所有按钮，勾选=隐藏，即时生效
        public void OnHideButtons(Office.IRibbonControl control)
        {
            try
            {
                LoadHiddenCmds();
                var list = BuildHostList();
                System.IntPtr ownerHwnd = (mHost != null) ? mHost.GetActiveHwnd() : System.IntPtr.Zero;
                HiddenButtonsDialogHost.Show(list, _hiddenCmds, (id, hide) =>
                {
                    SetCmdHidden(id, hide);
                    try { if (mRibbon != null) { mRibbon.Invalidate(); } } catch { }   // 全部刷新，即时生效
                }, IsGroupAllHidden, IsGroupNoneHidden, ownerHwnd);
            }
            catch (Exception ex) { Log("OnHideButtons failed: " + ex.Message); }
        }

        private List<KeyValuePair<string, string>> BuildHostList()
        {
            if (mHost == null) { return BuildWordList(); }
            switch (mHost.Kind)
            {
                case HostKind.Excel: return BuildExcelList();
                case HostKind.PowerPoint: return BuildPptList();
                default: return BuildWordList();
            }
        }

        private List<KeyValuePair<string, string>> BuildWordList()
        {
            bool office = (mHost != null && mHost.Kind == HostKind.Word && !IsWpsHost());
            string fontId = office ? "Font" : "fontBox";           // Office 用原生 comboBox idMso，WPS 用自定义 dropDown
            string sizeId = office ? "FontSize" : "sizeBox";
            var list = new List<KeyValuePair<string, string>>
            {
                    new KeyValuePair<string, string>("cmdFileNew", "新建"),
                    new KeyValuePair<string, string>("cmdFileOpen", "打开"),
                    new KeyValuePair<string, string>("cmdFileSave", "保存"),
                    new KeyValuePair<string, string>("cmdPrintPreviewAndPrint", "打印/预览"),
                    new KeyValuePair<string, string>("cmdPageSetupDialog", "页面设置"),
                    new KeyValuePair<string, string>("cmdCut", "剪切"),
                    new KeyValuePair<string, string>("cmdCopy", "复制"),
                    new KeyValuePair<string, string>("cmdPaste", "粘贴"),
                    new KeyValuePair<string, string>("cmdFormatPainter", "格式刷"),
                    new KeyValuePair<string, string>("cmdUndo", "撤消"),
                    new KeyValuePair<string, string>("cmdRedo", "恢复"),
                    new KeyValuePair<string, string>("cmdSelectAll", "全选"),
                    new KeyValuePair<string, string>("tblDraw", "绘制表格"),
                    new KeyValuePair<string, string>("tblEraser", "橡皮擦"),
                    new KeyValuePair<string, string>("galCellAlign", "单元格对齐方式"),
                    new KeyValuePair<string, string>("cmdCapital", "大写金额"),
                    new KeyValuePair<string, string>("cmdPhoneInput", "手机扫码输入"),
                    new KeyValuePair<string, string>(fontId, "字体框"),
                    new KeyValuePair<string, string>(sizeId, "字号框"),
                    new KeyValuePair<string, string>("cmdFontDialog", "字体设置"),
                    new KeyValuePair<string, string>("fmtBold", "加粗"),
                    new KeyValuePair<string, string>("fmtItalic", "倾斜"),
                    new KeyValuePair<string, string>("fmtUnderline", "下划线"),
                    new KeyValuePair<string, string>("fmtAlignLeft", "左对齐"),
                    new KeyValuePair<string, string>("fmtAlignCenter", "居中"),
                    new KeyValuePair<string, string>("fmtAlignRight", "右对齐"),
                    new KeyValuePair<string, string>("fmtAlignJustify", "两端对齐"),
                    new KeyValuePair<string, string>("fmtSuper", "上标"),
                    new KeyValuePair<string, string>("fmtSub", "下标"),
                    new KeyValuePair<string, string>("cmdLineSpacing", "调整行距"),
                    new KeyValuePair<string, string>("cmdBordersShading", "边框和底纹"),
                    new KeyValuePair<string, string>("cmdClearFormatting", "清除格式"),   // Word 专有：OnMso 转发 ClearFormatting
                    new KeyValuePair<string, string>("cmdParagraphDialog", "段落设置"),
                };
            return list;
        }

        private List<KeyValuePair<string, string>> BuildPptList()
        {
            bool office = (mHost != null && mHost.Kind == HostKind.PowerPoint && !IsWpsHost());
            string fontId = office ? "Font" : "fontBox";           // Office 用原生 comboBox idMso，WPS 用自定义 dropDown
            string sizeId = office ? "FontSize" : "sizeBox";
            var list = new List<KeyValuePair<string, string>>
            {
                new KeyValuePair<string, string>("cmdFileNew", "新建"),
                new KeyValuePair<string, string>("cmdFileOpen", "打开"),
                new KeyValuePair<string, string>("cmdFileSave", "保存"),
                new KeyValuePair<string, string>("cmdFilePrintPreview", "打印/预览"),
                new KeyValuePair<string, string>("cmdCustomSlideSize", "幻灯片大小"),
                new KeyValuePair<string, string>("cmdCut", "剪切"),
                new KeyValuePair<string, string>("cmdCopy", "复制"),
                new KeyValuePair<string, string>("cmdPaste", "粘贴"),
                new KeyValuePair<string, string>("cmdFormatPainter", "格式刷"),
                new KeyValuePair<string, string>("cmdUndo", "撤消"),
                new KeyValuePair<string, string>("cmdRedo", "恢复"),
                new KeyValuePair<string, string>("cmdSelectAll", "全选"),
                new KeyValuePair<string, string>("cmdCapital", "大写金额"),
                new KeyValuePair<string, string>("cmdPhoneInput", "手机扫码输入"),
                new KeyValuePair<string, string>("cmdFontDialog", "字体设置"),
                new KeyValuePair<string, string>(fontId, "字体"),
                new KeyValuePair<string, string>(sizeId, "字号"),
                new KeyValuePair<string, string>("fmtBold", "加粗"),
                new KeyValuePair<string, string>("fmtItalic", "倾斜"),
                new KeyValuePair<string, string>("fmtUnderline", "下划线"),
                new KeyValuePair<string, string>("fmtAlignLeft", "左对齐"),
                new KeyValuePair<string, string>("fmtAlignCenter", "居中"),
                new KeyValuePair<string, string>("fmtAlignRight", "右对齐"),
                new KeyValuePair<string, string>("fmtAlignJustify", "两端对齐"),
                new KeyValuePair<string, string>("fmtSuper", "上标"),
                new KeyValuePair<string, string>("fmtSub", "下标"),
                new KeyValuePair<string, string>("cmdParagraphDialog", "段落设置"),
            };
            return list;
        }

        private List<KeyValuePair<string, string>> BuildExcelList()
        {
            bool office = (mHost != null && mHost.Kind == HostKind.Excel && !IsWpsHost());
            string fontId = office ? "Font" : "fontBox";           // Office 用原生 comboBox idMso，WPS 用自定义 dropDown
            string sizeId = office ? "FontSize" : "sizeBox";
            var list = new List<KeyValuePair<string, string>>
            {
                new KeyValuePair<string, string>("cmdFileNew", "新建"),
                new KeyValuePair<string, string>("cmdFileOpen", "打开"),
                new KeyValuePair<string, string>("cmdFileSave", "保存"),
                new KeyValuePair<string, string>("cmdFilePrintPreview", "打印"),
                new KeyValuePair<string, string>("cmdPageSetup", "预览"),
                new KeyValuePair<string, string>("cmdViewPageBreak", "分页预览"),
                new KeyValuePair<string, string>("cmdCut", "剪切"),
                new KeyValuePair<string, string>("cmdCopy", "复制"),
                new KeyValuePair<string, string>("cmdPaste", "粘贴"),
                new KeyValuePair<string, string>("cmdFormatPainter", "格式刷"),
                new KeyValuePair<string, string>("cmdUndo", "撤消"),
                new KeyValuePair<string, string>("cmdRedo", "恢复"),
                new KeyValuePair<string, string>("cmdSelectAll", "全选"),
                new KeyValuePair<string, string>("mnuInsertRC", "增加行或列"),
                new KeyValuePair<string, string>("cmdCapital", "大写金额"),
                new KeyValuePair<string, string>("cmdPhoneInput", "手机扫码输入"),
                new KeyValuePair<string, string>(fontId, "字体"),
                new KeyValuePair<string, string>(sizeId, "字号"),
                new KeyValuePair<string, string>("cmdFormatCellsDialog", "单元格格式"),
                new KeyValuePair<string, string>("fmtBold", "加粗"),
                new KeyValuePair<string, string>("fmtItalic", "倾斜"),
                new KeyValuePair<string, string>("fmtUnderline", "下划线"),
                new KeyValuePair<string, string>("fmtAlignLeft", "左对齐"),
                new KeyValuePair<string, string>("fmtAlignCenter", "居中"),
                new KeyValuePair<string, string>("fmtAlignRight", "右对齐"),
                new KeyValuePair<string, string>("fmtAlignJustify", "两端对齐"),
                new KeyValuePair<string, string>("fmtSuper", "上标"),
                new KeyValuePair<string, string>("fmtSub", "下标"),
                new KeyValuePair<string, string>("fmtMerge", "合并居中"),
                new KeyValuePair<string, string>("cmdRowHeight", "行高"),
                new KeyValuePair<string, string>("cmdColumnWidth", "列宽"),
                new KeyValuePair<string, string>("mnuBorder", "边框"),
            };
            return list;
        }

        // 行距按钮的按下效果：浮窗显示中 = 按下（toggleButton getPressed）
        public bool GetLineSpacingPressed(Office.IRibbonControl control)
        {
            return LineSpacingForm.IsVisible;
        }

        private bool _phoneSeen;
        private string _phoneLastAddr;         // Excel：上次检测到的选区地址（换格检测）

        // Excel 选区探测（dynamic 晚绑定，绕开 PIA 接口 QI 失败）：
        //   选中单个单元格 → true + 地址/坐标/内容
        //   选中多个单元格（连续用冒号、Ctrl 多选用逗号 → 以 Count>1 判定）→ true + cellText=null
        //   选中图形（无 Address 属性）→ false
        private bool PhoneExcelProbe(out float left, out float top, out string addr, out string cellText)
        {
            left = 0f; top = 0f; addr = ""; cellText = null;
            try
            {
                dynamic sel = appExcel().Selection;              // 晚绑定，不做 PIA 接口转换
                try { addr = sel.Address; }                      // Picture 对象没有 Address → 抛
                catch { return false; }
                left = (float)sel.Left;
                top = (float)sel.Top;
                int cnt = 1;
                bool hasMerged = false;                          // 选区含合并格 → 当单格处理
                try
                {
                    cnt = (int)sel.Count;
                    hasMerged = (bool)sel.MergeCells;
                }
                catch { }
                bool multi = (cnt > 1) && !hasMerged;            // 含合并格不算多格
                if (!multi)                                      // 单格/合并格才读内容（多格不载入）
                {
                    // ⚠️ 合并格的 Selection 是多格区域，其 .Text 返回空——
                    // 必须读 ActiveCell.Text（Excel 对合并格的 ActiveCell = 左上格，单格，Text 正常）
                    try { cellText = Convert.ToString(appExcel().ActiveCell.Text) ?? ""; } catch { }
                }
                return true;
            }
            catch { return false; }
        }

        private Microsoft.Office.Interop.Excel.Application appExcel()
        {
            return ((ExcelHost)mHost).App;
        }

        private Microsoft.Office.Interop.Word.Application appWord()
        {
            return ((WordHost)mHost).App;
        }

        private Microsoft.Office.Interop.PowerPoint.Application appPpt()
        {
            return ((PptHost)mHost).App;
        }

        private int _pptLastStart = -1;               // PPT 光标位置（变化检测用，触发会话重置）
        // 手机会话的虚拟光标状态（在「会话文本流」中的位置；模拟输入后宿主光标停在此处）
        private static int _phoneSessionLen;   // 会话已插入的字符总数
        private static int _phoneVirtualPos;   // 虚拟光标位置（0..sessionLen）

        // 宿主选区/光标变化（用户键盘/鼠标移动）事件回调：递增手机会话代数 + 常规刷新
        private void OnHostSelectionChanged()
        {
            PhoneInput.BumpSelectionSeq();
            RefreshAll();
        }

        // 线程池内：把虚拟光标移动到 target 的方向键收集进 INPUT 列表
        private void CollectMove(List<Typing.INPUT> inputs, int target)
        {
            while (_phoneVirtualPos > target)
            {
                Typing.AppendVirtualKey(inputs, 0x25);      // ←
                _phoneVirtualPos--;
            }
            while (_phoneVirtualPos < target)
            {
                Typing.AppendVirtualKey(inputs, 0x27);      // →
                _phoneVirtualPos++;
            }
        }

        // 合并相邻碎片 op（快速打字/删除会产生大量 1 字符碎片）：
        // 纯删除链（Pos 递减相邻）合并 Del；纯追加链（Pos 递增相邻）合并文本。
        private List<PhoneInput.PhoneOp> MergeOps(List<PhoneInput.PhoneOp> ops)
        {
            List<PhoneInput.PhoneOp> merged = new List<PhoneInput.PhoneOp>();
            foreach (PhoneInput.PhoneOp op in ops)
            {
                if (op.ImagePath != null) { merged.Add(op); continue; }
                PhoneInput.PhoneOp last = merged.Count > 0 ? merged[merged.Count - 1] : null;
                if (last != null && last.ImagePath == null && !last.MoveOnly && !op.MoveOnly)
                {
                    // 纯追加：last 在 pos 处插入 ins，op 接着在 pos+len 处插入 ins2
                    if (last.Del == 0 && op.Del == 0 && last.Insert != null &&
                        last.Pos + last.Insert.Length == op.Pos)
                    {
                        last.Insert += op.Insert;
                        continue;
                    }
                    // 纯删除链：last 在 pos+del 处向左删 del 个，op 接着再向左删（位置相邻）
                    if (op.Del > 0 && op.Insert != null && op.Insert.Length == 0 &&
                        last.Insert != null && last.Insert.Length == 0 &&
                        last.Pos == op.Pos + op.Del)
                    {
                        last.Del += op.Del;
                        continue;
                    }
                }
                merged.Add(op);
            }
            return merged;
        }

        // 主线程轮询里消费手机端实时输入的操作队列（文本/退格/光标移动/图片）
        private void TryConsumePhoneOps()
        {
            try
            {
                // Excel：轮询检测选中单元格变化（部分宿主的 SheetSelectionChange 事件
                // 不可靠）—— 换格即重置会话并递增代数，让手机清空后跟随新格
                if (mHost.Kind == HostKind.Word)
                {
                    // Word：有选中文本 → 载入显示；无选中/空选区 → null（手机清空）
                    try
                    {
                        dynamic sel = appWord().Selection;
                        int type = (int)sel.Type;
                        string txt = null;
                        // ⚠️ 只排除光标折叠（wdSelectionIP=1）—— WPS 的其它 Type 值与 Word
                        //    可能有差异，只要选区里有文本（且不是 IP 的单字符回显）就载入
                        string t = (Convert.ToString(sel.Text) ?? "").TrimEnd('\r');
                        if (type != 1 && t.Length > 0) { txt = t; }
                        PhoneInput.CellText = txt;
                    }
                    catch { }
                }
                if (mHost.Kind == HostKind.PowerPoint)
                {
                    // PPT：选中文本（TextRange 可访问且非空）→ 载入；其它 → null（清空）。
                    // ⚠️ 不判 Type（WPS 演示的枚举值与 PowerPoint 可能有差异）；
                    //    变化检测：CellText 变化即 bump——PC 编辑/选字检测；打字的回传值
                    //    与 CellText 一致，不会误 bump。不依赖 WPS 不可靠的选区事件。
                    try
                    {
                        dynamic sel = appPpt().ActiveWindow.Selection;
                        string txt = null;
                        int start = -1;
                        try
                        {
                            string t = (Convert.ToString(sel.TextRange.Text) ?? "").TrimEnd('\r');
                            start = (int)sel.TextRange.Start;
                            if (t.Length > 0) { txt = t; }
                        }
                        catch { }
                        // 变化检测：CellText 或光标位置（TextRange.Start）变化即 bump——
                        // 位置变化（光标换位置）也要重置（层叠基准随 Reset 清零）；
                        // 打字的回传值与 CellText 一致，不会误 bump。不依赖 WPS 不可靠的选区事件。
                        if (PhoneInput.CellText != txt || _pptLastStart != start)
                        {
                            _pptLastStart = start;
                            PhoneInput.CellText = txt;
                            PhoneInput.BumpSelectionSeq();
                            Connect.Log("phone ppt sel: text.len=" +
                                (txt == null ? -1 : txt.Length) + " start=" + start);
                        }
                    }
                    catch { }
                }
                if (mHost.Kind == HostKind.Excel)
                {
                    float l, t;
                    string addr, cellText;
                    if (PhoneExcelProbe(out l, out t, out addr, out cellText))
                    {
                        ExcelHost eh = mHost as ExcelHost;
                        if (eh != null) { eh.RememberAnchor(l, t); }
                        if (_phoneLastAddr != null && addr != _phoneLastAddr)
                        {
                            // ⚠️ 模拟编辑的 Enter 会让活动格瞬时下移、随后序列内 ↑ 回位——
                            //    这个 150ms 窗口里的 addr 变化不是用户换格，忽略（回位后
                            //    addr 恢复原值，与缓存相同则不触发重置），否则手机输入框
                            //    会被误清空（用户感知：光标跳到下方格、无法继续输入）
                            if (PhoneInput.IsSuppressActive) { return; }
                            mHost.ResetPhoneSession();
                            // ⚠️ 顺序关键：先发布格内容，再递增 seq —— 保证 /state 读到的
                            //    seq 与 text 永远配套（否则手机会载入「新 seq + 旧内容」并卡住）
                            PhoneInput.CellText = cellText;     // 单格→内容（可空串）；多格→null（清空）
                            PhoneInput.BumpSelectionSeq();      // 手机清空并载入新格内容
                            Connect.Log("phone excel cell: " + addr + " text.len=" +
                                (cellText == null ? -1 : cellText.Length) + " locked=" +
                                (cellText == null ? "Y" : "N"));
                        }
                        _phoneLastAddr = addr;
                    }
                }
                List<PhoneInput.PhoneOp> ops = PhoneInput.TakeOps();
                if (ops == null || ops.Count == 0) { return; }
                ops = MergeOps(ops);
                PhoneInput.BringHostToFront();
                PhoneInput.SuppressBump(600);               // 对象模型替换/重选会触发选区事件，抑制
                // 模拟输入本身也会触发选区事件 —— 抑制窗内不递增代数（避免误清空手机输入框）
                PhoneInput.SuppressBump(ops.Count * 60 + 800);
                int applied = 0;
                // 🔴 实时输入改用**对象模型直接编辑**（不再模拟按键）：
                //    模拟退格/方向键在宿主忙时会被丢弃（漏删/删错位置的根因），
                //    对象模型编辑精确、可撤销、且必须主线程（STA）执行。
                foreach (PhoneInput.PhoneOp op in ops)
                {
                    // op 发起后用户又移动了光标 → 代数已变 → 会话锚作废，这条过期丢弃
                    if (op.Seq != PhoneInput.SelectionSeq)
                    {
                        mHost.ResetPhoneSession();
                        continue;
                    }
                    // Excel 多格选中/无法定位时锁定：文字与图片都不插入
                    if (mHost.Kind == HostKind.Excel && PhoneInput.CellLocked) { continue; }
                    if (op.ImagePath != null)
                    {
                        if (mHost.InsertImage(op.ImagePath))
                        {
                            try { File.Delete(op.ImagePath); } catch { }
                        }
                        continue;
                    }
                    // 换行：Word/PPT 的 \n 转成 \r（段落换行）；Excel 保留 \n 进单元格值
                    string ins = op.Insert;
                    if (ins != null && ins.Length > 0 && mHost.Kind != HostKind.Excel)
                    {
                        ins = ins.Replace("\r\n", "\r").Replace('\n', '\r');
                    }
                    // Excel 多格选中/无法定位时锁定：网页不能插入任何文字（图片不受影响）
                    if (mHost.Kind == HostKind.Excel && PhoneInput.CellLocked) { continue; }
                    string nv;
                    if (mHost.PhoneTextOp(op.Pos, op.Del, ins, out nv))
                    {
                        if (nv != null) { PhoneInput.CellText = nv; }   // 编辑后的格内容回传手机（镜像一致）
                        applied++;
                    }
                }
                if (applied > 0) { Connect.Log("phone ops applied: " + applied); }
            }
            catch (Exception ex) { Log("TryConsumePhoneOps failed: " + ex.Message); }
        }

        private void PollUndoRedo()
        {
            try
            {
                if (mRibbon == null) { return; }
                for (int i = 0; i < UndoIds.Length; i++)
                {
                    bool st = GetMsoEnabled(UndoTags[i]);
                    if (!mUndoSeen || st != mUndoState[i])
                    {
                        mUndoState[i] = st;
                        try { mRibbon.InvalidateControl(UndoIds[i]); } catch { }
                        Log("undo state " + UndoTags[i] + " = " + st);
                    }
                }
                mUndoSeen = true;
                PollSaveState();          // 保存按钮状态与 undo/redo 同一 150ms 轮询
                TryConsumePhoneOps();      // 手机扫码输入的实时操作（若有）
            }
            catch (Exception ex) { Log("PollUndoRedo failed: " + ex.Message); }
        }

        private void StartUndoTimer()
        {
            try
            {
                if (mUndoTimer != null) { return; }
                mUndoTimer = new System.Windows.Forms.Timer();
                // 首次 Tick 延后 800ms：避开宿主启动最忙的阶段（刚启动就高频 COM 轮询
                // 会拖慢宿主/功能区构建）。第一次 Tick 后恢复 150ms 正常节奏。
                mUndoTimer.Interval = 800;
                bool first = true;
                mUndoTimer.Tick += (s, e) =>
                {
                    if (first) { first = false; mUndoTimer.Interval = UndoPollMs; }
                    RefreshAll();
                };
                mUndoTimer.Start();
                Log("undo/redo poll timer started (" + UndoPollMs + "ms, first delay 800ms)");
            }
            catch (Exception ex) { Log("StartUndoTimer failed: " + ex.Message); }
        }

        private void StopUndoTimer()
        {
            try { if (mUndoTimer != null) { mUndoTimer.Stop(); mUndoTimer.Dispose(); } } catch { }
            mUndoTimer = null;
        }

        // 宿主事件（选区变化等）统一走这里：格式按下态 + 撤消/恢复可用态一起刷
        private void RefreshAll()
        {
            // 🔴 宿主忙（模态对话框等）时立即返回、不发任何 COM 调用：
            //    timer tick 和全部宿主事件都汇聚到这里，一个闸门全覆盖。
            //    背景：Excel 模态对话框期间的 COM 调用会导致卡死/崩溃（2026-11-02）。
            //    关闭对话框后 Ready 恢复 true，下一轮 150ms 自动补齐状态。
            if (mHost != null && mHost.IsBusy()) { return; }
            RefreshFmtState();
            PollUndoRedo();
        }

        // ---------------------------------------------------------------- 格式组开关按钮
        public bool GetFmtPressed(Office.IRibbonControl control)
        {
            try
            {
                PptHost ppt = mHost as PptHost;
                if (ppt != null)
                {
                    bool? pv = ppt.GetTogglePressed(control.Tag);
                    if (pv.HasValue) { return pv.Value; }
                }
                if (mHost == null || mHost.Bars == null) { return false; }
                return Convert.ToBoolean(mHost.Bars.GetPressedMso(control.Tag));
            }
            catch { return false; }
        }

        public void OnFmtToggle(Office.IRibbonControl control, bool pressed)
        {
            try
            {
                // WPS 演示不支持 Align* / Superscript / Subscript 这几个 mso 命令，
                // 由宿主自己调 COM 处理（Bold/Italic/Underline 仍走 mso）。
                PptHost ppt = mHost as PptHost;
                if (ppt != null && ppt.HandleToggle(control.Tag, pressed)) { }
                else if (mHost != null && mHost.Bars != null)
                {
                    if (Convert.ToBoolean(mHost.Bars.GetEnabledMso(control.Tag)))
                    { mHost.Bars.ExecuteMso(control.Tag); }
                }
            }
            catch (Exception ex) { Log("OnFmtToggle failed: " + ex.Message); }
            RefreshFmtState();
        }

        // 选区变化时只对"状态真的变了"的按钮做 Invalidate
        // 有些 tag 只存在于特定宿主（Excel 的合并居中、Word 的表格工具），
        // 在不存在的宿主上查 GetPressedMso 会报错，直接跳过。
        private bool FmtAppliesToHost(int i)
        {
            switch (FmtIds[i])
            {
                case "fmtMerge": return mHost is ExcelHost;
                case "tblDraw":
                case "tblEraser": return mHost is WordHost;
                default: return true;
            }
        }

        private void RefreshFmtState()
        {
            // ⚠️ 这个方法原来整个包在一个 try/catch 里 —— 前面任何一处抛异常都会被静默吞掉，
            //    后面的字体/字号、对齐画廊全都执行不到（排查"没反应"时吃过这个亏）。
            //    现在拆成三段独立 try，并且**把异常写进日志**。
            if (!mFmtEntryLogged) { mFmtEntryLogged = true; Log("RefreshFmtState: 首次进入"); }

            try
            {
                if (mRibbon == null || mHost == null || mHost.Bars == null) { return; }

                // ---- 1) 格式开关的按下态 ----
                for (int i = 0; i < FmtIds.Length; i++)
                {
                    if (!FmtAppliesToHost(i)) { continue; }
                    bool st = false;
                    // 演示下 Align*/Superscript/Subscript 的 mso 查询会抛异常，
                    // 先问宿主；返回 null 才回退到 mso。
                    PptHost ph = mHost as PptHost;
                    bool? hv = ph != null ? ph.GetTogglePressed(FmtTags[i]) : null;
                    if (hv.HasValue) { st = hv.Value; }
                    else { try { st = Convert.ToBoolean(mHost.Bars.GetPressedMso(FmtTags[i])); } catch { } }
                    if (!mFmtSeen || st != mFmtState[i])
                    {
                        mFmtState[i] = st;
                        try { mRibbon.InvalidateControl(FmtIds[i]); } catch { }
                    }
                }
                mFmtSeen = true;

                // 分页预览开关（Excel 专有）
                if (mHost is ExcelHost)
                {
                    bool pb = mHost.GetPageBreakPressed();
                    if (!mPageBreakSeen || pb != mPageBreakState)
                    {
                        mPageBreakState = pb;
                        try { mRibbon.InvalidateControl("cmdViewPageBreak"); } catch { }
                    }
                    mPageBreakSeen = true;
                }
            }
            catch (Exception ex) { Log("RefreshFmtState/格式开关: " + ex.Message); }

            // ---- 2) 字体 / 字号下拉（全宿主，独立 try，不受上面影响）----
            try
            {
                if (mRibbon != null)
                {
                    string fn = CurFont();
                    if (fn != mLastFont)
                    {
                        mLastFont = fn;
                        Log("font -> [" + fn + "]");
                        try { mRibbon.InvalidateControl("fontBox"); } catch { }
                        // 立即 Invalidate 太早：宿主选区还没稳定，下拉框会缓存旧值 ——
                        // 表现为「同一位置要点两次才刷新」。延后 80ms 再整体刷一次。
                        // 防抖：等 120ms 确认值**稳定**了再整体重建。
                        // 中途又变 → 这次作废，由新值自己重新计时 —— 这样不会出现
                        // 「时而快时而慢、偶尔要点两次」的竞态。
                        Defer.Run(() =>
                        {
                            if (CurFont() == fn)
                            {
                                Log("font 稳定，重建功能区 [" + fn + "]");
                                try { if (mRibbon != null) { mRibbon.Invalidate(); } } catch { }
                                try { System.Windows.Forms.Application.DoEvents(); } catch { }
                                NudgeUi();
                            }
                        }, 120);
                    }
                    double fs = CurSize();
                    if (fs != mLastSize)
                    {
                        mLastSize = fs;
                        Log("size -> [" + fs + "]");
                        try { mRibbon.InvalidateControl("sizeBox"); } catch { }
                        // 立即 Invalidate 太早：宿主选区还没稳定，下拉框会缓存旧值 ——
                        // 表现为「同一位置要点两次才刷新」。延后 80ms 再整体刷一次。
                        // 防抖：等 120ms 确认值**稳定**了再整体重建。
                        // 中途又变 → 这次作废，由新值自己重新计时 —— 这样不会出现
                        // 「时而快时而慢、偶尔要点两次」的竞态。
                        Defer.Run(() =>
                        {
                            if (CurSize() == fs)
                            {
                                Log("size 稳定，重建功能区 [" + fs + "]");
                                try { if (mRibbon != null) { mRibbon.Invalidate(); } } catch { }
                                try { System.Windows.Forms.Application.DoEvents(); } catch { }
                                NudgeUi();
                            }
                        }, 120);
                    }
                }
                RearmPainterIfSticky();
            }
            catch (Exception ex) { Log("RefreshFmtState/字体字号: " + ex.Message); }

            // ---- 3) 单元格对齐画廊（Word 专有）----
            try
            {
                if (mHost is WordHost)
                {
                    WordHost wh = (WordHost)mHost;
                    int ai = wh.GetCellAlignIndex();
                    bool en = wh.InTableCell();
                    if (!mAlignSeen || ai != mAlignState || en != mAlignEnabled)
                    {
                        mAlignState = ai;
                        mAlignEnabled = en;
                        try { mRibbon.InvalidateControl(AlignGalleryId); } catch { }
                    }
                    mAlignSeen = true;
                }
            }
            catch (Exception ex) { Log("RefreshFmtState/对齐: " + ex.Message); }
        }

        // ---------------------------------------------------------------- 表格专有
        public bool GetPageBreakPressed(Office.IRibbonControl control)
        {
            return mHost != null && mHost.GetPageBreakPressed();
        }

        public void OnTogglePageBreak(Office.IRibbonControl control, bool pressed)
        {
            if (mHost != null) { mHost.TogglePageBreak(); }
            RefreshFmtState();   // 视图变了，立刻把按下态刷过来（否则按钮状态停在旧值）
        }

        public void OnInsertRC(Office.IRibbonControl control)
        {
            if (mHost != null) { mHost.InsertRowsOrColumns(control.Tag); }
        }

        // 关于（2026-10-24）：版本号 + 项目地址。版本号取程序集版本（2.<编译次数>）。
        private const string ProjectUrl = "https://gitee.com/ri712/custom-toolbar2";

        public void OnAbout(Office.IRibbonControl control)
        {
            try
            {
                string ver = "";
                try
                {
                    var v = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version;
                    ver = v.Major + "." + v.Minor;      // 2.162
                }
                catch { }

                using (System.Windows.Forms.Form f = new System.Windows.Forms.Form())
                {
                    f.Text = "关于 自定义工具栏2";
                    f.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
                    f.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
                    f.MaximizeBox = false; f.MinimizeBox = false;
                    // ⚠️ 尺寸留足余量：宿主/系统字体或 DPI 缩放会让控件比预设更宽，
                    //    之前 380x170 出现过「说明被截断、项目地址被压成"项目地"」。
                    // 高度 208：内容到链接底边（168+20=188）再留 20 下边距。
                    // 没有「确定」按钮（2026-10-24 用户要求），用标题栏的 X 或 Esc 关闭。
                    f.ClientSize = new System.Drawing.Size(480, 208);
                    // 没有按钮就没有 AcceptButton/CancelButton：Esc 不会自动关闭，
                    // 这里自己接一下，否则只能点标题栏的 X。
                    f.KeyPreview = true;
                    f.KeyDown += (s1, e1) =>
                    {
                        if (e1.KeyCode == System.Windows.Forms.Keys.Escape ||
                            e1.KeyCode == System.Windows.Forms.Keys.Enter ||
                            e1.KeyCode == System.Windows.Forms.Keys.Space) { f.Close(); }
                    };

                    System.Windows.Forms.Label lblName = new System.Windows.Forms.Label();
                    lblName.Text = "自定义工具栏2";
                    lblName.Font = new System.Drawing.Font(lblName.Font.FontFamily, 12f, System.Drawing.FontStyle.Bold);
                    lblName.Left = 20; lblName.Top = 24; lblName.Width = 440; lblName.Height = 28;
                    lblName.AutoSize = false;
                    f.Controls.Add(lblName);

                    // 说明分成两行，避免在窄窗口或缩放下被截断
                    System.Windows.Forms.Label lblDesc = new System.Windows.Forms.Label();
                    lblDesc.Text = "为 Microsoft Office 与 WPS Office\r\n提供常用编辑工具";
                    lblDesc.Left = 20; lblDesc.Top = 58; lblDesc.Width = 440; lblDesc.Height = 48;
                    lblDesc.AutoSize = false;
                    lblDesc.ForeColor = System.Drawing.SystemColors.GrayText;
                    f.Controls.Add(lblDesc);

                    System.Windows.Forms.Label lblVer = new System.Windows.Forms.Label();
                    lblVer.Text = "版本：" + (string.IsNullOrEmpty(ver) ? "未知" : ver);
                    lblVer.Left = 20; lblVer.Top = 116; lblVer.Width = 440; lblVer.Height = 20;
                    lblVer.AutoSize = false;
                    f.Controls.Add(lblVer);

                    // 「项目地址：」用 AutoSize 让标签自己撑开 —— 之前写死宽度 88，
                    // 在宿主的系统字体下「：」被截掉（中文字符比估算的宽）。
                    System.Windows.Forms.Label lblUrlCap = new System.Windows.Forms.Label();
                    lblUrlCap.Text = "项目地址：";
                    lblUrlCap.Left = 20; lblUrlCap.Top = 144;
                    lblUrlCap.AutoSize = true;
                    f.Controls.Add(lblUrlCap);

                    // 链接**独立一行**，宽度直接给满 440（480 - 左右边距 20×2）。
                    // ⚠️ AutoSize=true 实测不可靠（2.172：LinkLabel 停留在默认 100px，
                    // 只显示出 "https://gi"）—— 这类"让控件自己撑"的方案在宿主里
                    // 已经失败两次（Label 的"："被截、LinkLabel 不撑开），
                    // 改回固定宽度：440px 放完整 URL 绰绰有余。
                    System.Windows.Forms.LinkLabel lnk = new System.Windows.Forms.LinkLabel();
                    lnk.Text = ProjectUrl;
                    lnk.Left = 20; lnk.Top = 168; lnk.Width = 440; lnk.Height = 20;
                    lnk.AutoSize = false;
                    // 不让链接抢初始焦点 —— 否则一打开窗口链接上就套一个焦点虚线框。
                    lnk.TabStop = false;
                    lnk.LinkClicked += (s2, e2) =>
                    {
                        try { System.Diagnostics.Process.Start(ProjectUrl); }
                        catch (Exception ex) { Log("OnAbout 打开链接失败: " + ex.Message); }
                    };
                    f.Controls.Add(lnk);
                    // 没有「确定」按钮（2026-10-24）：按钮里中文用 GDI 排版会偏上、
                    // 调 Padding 又无效，干脆去掉，改用标题栏 X / Esc 关闭。

                    Log("OnAbout: 版本=" + ver);
                    f.ShowDialog();
                }
            }
            catch (Exception ex) { Log("OnAbout failed: " + ex.Message); }
        }

        // 打印预览（2026-10-24）：WPS 文字不认 mso 的 PrintPreviewAndPrint，
        // 先让宿主自己用 COM 打开；宿主没实现（返回 false）才回退到 mso。
        public void OnPrintPreview(Office.IRibbonControl control)
        {
            try
            {
                if (mHost != null && mHost.ShowPrintPreview()) { return; }
                if (mHost != null && mHost.Bars != null)
                {
                    try { mHost.Bars.ExecuteMso("PrintPreviewAndPrint"); }
                    catch (Exception ex) { Log("OnPrintPreview mso 回退失败: " + ex.Message); }
                }
            }
            catch (Exception ex) { Log("OnPrintPreview failed: " + ex.Message); }
        }

        // 页面设置（Excel 无 idMso，走内置对话框；Word/PPT 直接由 idMso 打开，用不到这里）
        public void OnPageSetup(Office.IRibbonControl control)
        {
            if (mHost != null) { mHost.ShowPageSetup(); }
        }

        // ---------------------------------------------------------------- 符号栏
        private List<string> List
        {
            get
            {
                if (mList == null) { mList = SymbolStore.Load(); }
                return mList;
            }
        }

        private static int SlotIndex(string controlId)
        {
            if (string.IsNullOrEmpty(controlId)) { return 0; }
            int prefixLen = 0;
            if (controlId.StartsWith("symSlot", StringComparison.Ordinal)) { prefixLen = 7; }
            else if (controlId.StartsWith("symPad", StringComparison.Ordinal)) { prefixLen = 6; }
            if (prefixLen == 0 || controlId.Length <= prefixLen) { return 0; }
            int v;
            return int.TryParse(controlId.Substring(prefixLen), out v) ? v : 0;
        }

        public string GetSymLabel(Office.IRibbonControl control)
        {
            int i = SlotIndex(control.Id);
            if (i < 1 || i > List.Count) { return ""; }
            string s = List[i - 1];
            if (mEditMode && i == mPick) { s = "★" + s; }
            return s;
        }

        public bool GetSymVisible(Office.IRibbonControl control)
        {
            return SlotIndex(control.Id) <= List.Count;
        }

        // 符号栏每行 3 个：符号数不能被 3 整除时，用占位空按钮补满最后一行，
        // 让「增加/修改/恢复默认」控制按钮另起一行（用户要求，截图对齐）
        public bool GetSymPadVisible(Office.IRibbonControl control)
        {
            int pad = (3 - (List.Count % 3)) % 3;               // 需补的占位个数（0/1/2）
            int idx = SlotIndex(control.Id);                    // symPad1..3 → 1..3
            return idx >= 1 && idx <= pad;
        }

        public string GetSymAddLabel(Office.IRibbonControl control)
        {
            return mEditMode ? "完成" : "增加";
        }

        public string GetSymEditLabel(Office.IRibbonControl control)
        {
            return mEditMode ? "取消" : "修改";
        }

        public bool GetSymEditPressed(Office.IRibbonControl control)
        {
            return mEditMode;
        }

        // 「恢复默认」只在编辑模式下显示（2026-10-25）：
        // 一键写回出厂符号；留在编辑模式，可继续删/排，点「完成」保留、点「取消」
        // 仍会回滚到进编辑之前的状态（备份逻辑不受影响 —— SaveList 不清备份标志）。
        public bool GetSymResetVisible(Office.IRibbonControl control)
        {
            return mEditMode;
        }

        public void OnSymReset(Office.IRibbonControl control)
        {
            mPick = -1; mClickIdx = 0;
            SaveList(new List<string>(SymbolStore.Defaults));
        }

        public void OnPickSym(Office.IRibbonControl control)
        {
            int i = SlotIndex(control.Id);
            if (i < 1 || i > List.Count) { return; }

            if (!mEditMode)
            {
                if (mHost != null) { mHost.InsertSymbol(List[i - 1]); }
                return;
            }

            // 修改模式：单击 = 拿起 / 移动；双击 = 删除
            DateTime now = DateTime.UtcNow;
            double dt = (now - mClickTime).TotalSeconds;
            if (mClickIdx == i && dt >= 0 && dt < DblClickSec)
            {
                mClickIdx = 0; mPick = -1;
                DeleteAt(i);
                return;
            }
            mClickIdx = i;
            mClickTime = now;
            MoveTo(i);
        }

        public void OnSymAdd(Office.IRibbonControl control)
        {
            if (mEditMode)
            {
                if (List.Count < 1) { SymbolStore.Save(new List<string>(SymbolStore.Defaults)); mList = null; }
                mEditMode = false; mHasBackup = false; mPick = -1; mClickIdx = 0;
                RefreshBar();
                return;
            }

            // 用自绘中文对话框替换 VB InputBox（VB 的按钮文字跟系统区域走，英文系统会显示 OK/Cancel）
            System.IntPtr dlgOwner = (mHost == null) ? System.IntPtr.Zero : mHost.GetActiveHwnd();
            string s = ChineseInputDialog.Show(
                "请输入要增加的符号（可以一次输入多个字符）：", "增加符号", "", dlgOwner);
            s = s == null ? "" : s.Trim();
            if (s.Length == 0) { return; }

            if (List.Count >= SymbolStore.SlotCount)
            {
                MessageBox.Show("符号栏最多 " + SymbolStore.SlotCount + " 个，已经满了，请先删掉一些。",
                    "自定义工具栏2", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                return;
            }

            var res = new List<string>(List);
            res.Add(s);
            SaveList(res);
        }

        public void OnSymEdit(Office.IRibbonControl control, bool pressed)
        {
            if (mEditMode)
            {
                if (mHasBackup && mBackup != null) { SaveList(new List<string>(mBackup)); }
                else { RefreshBar(); }
                mEditMode = false; mHasBackup = false; mPick = -1; mClickIdx = 0;
                RefreshBar();
                return;
            }

            mEditMode = true;
            mBackup = new List<string>(List);
            mHasBackup = true;
            mPick = -1; mClickIdx = 0;
            RefreshBar();
        }

        private void DeleteAt(int i)
        {
            var arr = List;
            int n = arr.Count;
            if (i < 1 || i > n) { return; }
            if (n <= 1) { SaveList(new List<string>(SymbolStore.Defaults)); return; }

            var res = new List<string>(n - 1);
            for (int k = 1; k <= n; k++) { if (k != i) { res.Add(arr[k - 1]); } }
            SaveList(res);
        }

        // 把第 i 个"拿起/放下"：与 VBA 版同一算法
        private void MoveTo(int i)
        {
            var arr = List;
            int n = arr.Count;
            if (i < 1 || i > n) { return; }

            if (mPick < 1) { mPick = i; RefreshBar(); return; }
            if (mPick == i) { mPick = -1; RefreshBar(); return; }

            int src = mPick - 1;   // 0 起
            int tgt = i - 1;       // 0 起

            var tmp = new List<string>(n);
            for (int k = 0; k < n; k++) { if (k != src) { tmp.Add(arr[k]); } }

            int ins = (src < tgt) ? (tgt - 1) : tgt;

            var res = new List<string>(n);
            for (int a = 0; a < n; a++)
            {
                if (a < ins) { res.Add(tmp[a]); }
                else if (a == ins) { res.Add(arr[src]); }
                else { res.Add(tmp[a - 1]); }
            }

            mPick = -1;
            SaveList(res);
        }

        private void SaveList(List<string> arr)
        {
            SymbolStore.Save(arr);
            mList = new List<string>(arr);
            // ⚠️ 不能在这里清 mHasBackup（2026-10-25 用户反馈）：
            // 编辑模式里删除/移动都走这里，如果清了备份标志，
            // 之后点「取消」就走不到恢复分支，删掉的符号找不回来。
            // 备份只在「完成」（保留结果）或退出编辑分支里显式清。
            RefreshBar();
        }

        private void RefreshBar()
        {
            if (mRibbon == null) { return; }
            for (int i = 1; i <= SymbolStore.SlotCount; i++)
            {
                try { mRibbon.InvalidateControl("symSlot" + i.ToString("00")); } catch { }
            }
            try { mRibbon.InvalidateControl("symAdd"); } catch { }
            try { mRibbon.InvalidateControl("symEdit"); } catch { }
            try { mRibbon.InvalidateControl("symReset"); } catch { }
        }

        // ---------------------------------------------------------------- 诊断日志（排障用）
        // 🔇 日志默认关闭：在该目录新建空文件 debug-log.txt 即开启（下一个日志调用立即生效），删除即停。
        // 每次实时检查文件存在性（本地 stat 微秒级，无感知），无需时间缓存。
        private static string DebugFlagFile()
        {
            return Path.Combine(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "CustomToolbar2"), "debug-log.txt");
        }
        private static bool LogEnabled()
        {
            try { return File.Exists(DebugFlagFile()); } catch { return false; }
        }

        internal static void Log(string msg)
        {
            if (!LogEnabled()) { return; }
            try
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "CustomToolbar2");
                Directory.CreateDirectory(dir);
                File.AppendAllText(Path.Combine(dir, "com-addin.log"),
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + msg + Environment.NewLine);
            }
            catch { }
        }
    }
}
