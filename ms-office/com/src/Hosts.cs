// 宿主适配层：三宿主的差异（插符号 / 选区事件 / 表格专有命令）全部收在这里。
// 依赖 GAC 里的 Office PIA（office.dll / Interop.Excel / Interop.Word / Interop.PowerPoint）。

using System;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using Excel = Microsoft.Office.Interop.Excel;
using Word = Microsoft.Office.Interop.Word;
using Ppt = Microsoft.Office.Interop.PowerPoint;

namespace CustomToolbar2
{
    internal enum HostKind { None, Word, Excel, PowerPoint }

    internal abstract class HostAdapter
    {
        public HostKind Kind { get; protected set; }
        public abstract Office.CommandBars Bars { get; }
        public abstract void InsertSymbol(string s);
        public abstract void HookEvents(Action onSelectionChanged);

        // 字体 / 字号（自绘下拉用）。
        // 为什么自己读：宿主原生 <comboBox idMso="Font"> 的宽度不可控，
        // 而 WPS **无视 sizeString**（和它无视 showImage 是同一个毛病），
        // 结果下拉占了半行。改成自绘 <dropDown> 才能控制宽度。
        public virtual string GetFontName() { return ""; }
        public virtual void SetFontName(string name) { }
        public virtual double GetFontSize() { return 0; }
        public virtual void SetFontSize(double pt) { }

        // 大写金额：读选区里的数字 / 把大写追加到选区后面。
        // 位置约定（用户定的）：Word/PPT 紧跟选区后面；Excel 写到右边一格，
        // 避免把原本的数值变成文本。
        public virtual bool TryGetSelectedAmount(out decimal value) { value = 0m; return false; }
        public virtual void AppendCapitalAmount(string text) { }

        // 行距：读/设选区段落的行距（Word 实现；rule 0=单倍 1=1.5 2=双倍 3=最小值 4=固定值 5=多倍；value 为 pt，多倍时=倍数×12）
        public virtual bool GetLineSpacing(out int rule, out double value) { rule = 0; value = 0; return false; }
        public virtual void ApplyLineSpacing(int rule, double value) { }

        // 连续格式刷（Word）：选区标识 + 复制/粘贴格式。
        // 直接调用 Selection.CopyFormat / PasteFormat，等价于 Word 2024 的
        // Ctrl+Alt+C / Ctrl+Alt+V（命令 CopyFormat / PasteFormat），不依赖焦点和键盘布局。
        public virtual string GetSelectionKey() { return ""; }
        public virtual bool HasSelectedText() { return false; }
        public virtual bool SupportsPainter() { return false; }
        public virtual bool CopyFormatForPainter() { return false; }
        public virtual bool PasteFormatForPainter() { return false; }
        public virtual void EndPainter() { }
        // 全选：Excel 的 mso 命令 SelectAll 不存在，需要宿主自己用对象模型实现
        public virtual bool SelectAll() { return false; }

        // 把焦点移回文档编辑区（浮窗关闭后调用——点击工具栏关闭浮窗时焦点停在 ribbon）
        public virtual void FocusDocument() { }

        // 打开 Word 的「边框和底纹」对话框（用户要求）
        public virtual void ShowBordersShadingDialog() { }

        // 取宿主活动窗口句柄（对话框 Owner 绑定用）
        public virtual System.IntPtr GetActiveHwnd() { return System.IntPtr.Zero; }

        // 宿主程序路径 —— 用来区分 WPS 与 MS Office（两者 Application.Name 都叫 "Microsoft Excel"）
        public virtual string AppPath
        {
            get { return ""; }
        }
        public virtual string AppVersion
        {
            get { return ""; }
        }

        // 表格专有
        public virtual bool IsSheet { get { return false; } }
        public virtual bool GetPageBreakPressed() { return false; }
        public virtual void TogglePageBreak() { }
        public virtual void InsertRowsOrColumns(string tag) { }
        public virtual void ShowPageSetup() { }
        // 打印预览：WPS 文字不认 mso 的 PrintPreviewAndPrint，需要走 COM；
        // 返回 false 表示本宿主没实现，调用方回退到 mso。
        public virtual bool ShowPrintPreview() { return false; }

        // 当前文档是否有未保存的修改（决定「保存」按钮可用/置灰，2026-11-02）。
        // 三家对象模型都有 .Saved（true = 无未保存修改）；无活动文档时抛异常
        // → 各宿主 catch 后返回 false（按钮置灰是合理语义：没文档可存）。
        public virtual bool IsDirty()
        {
            return false;
        }

        // 手机扫码输入：把本地图片文件插入到当前光标/选区处（2026-11-09）。
        // 三宿主用各自的对象模型（可撤销）；插入后若宽度过大按上限等比缩小。
        // 返回 false 表示插入失败（宿主异常，已写日志）。
        public virtual bool InsertImage(string imagePath)
        {
            return false;
        }

        // 手机实时输入：在「会话文本流」的 pos 处删 del 个字符、插入 text（2026-11-09）。
        // 🔴 用对象模型直接编辑（不用模拟按键）—— 模拟退格/方向键在宿主忙时会被丢弃，
        //    导致漏删/删错位置。会话锚（起点）在首个 op 时建立，seq 过期时 Reset。
        // 返回 false 表示失败。
        public virtual bool PhoneTextOp(int pos, int del, string text, out string newValue)
        {
            newValue = null;
            return false;
        }

        // 手机会话重置（用户在电脑上移动了光标 → 旧锚作废，下次 op 重新锚定）
        public virtual void ResetPhoneSession()
        {
        }

        // 宿主是否处于「忙」状态（模态对话框 / 编辑中等），2026-11-02。
        // 🔴 背景：Excel 打开「设置单元格格式」等模态对话框时，150ms 轮询的
        //    任何 COM 调用（GetEnabledMso、Selection、Saved……）都会让 Excel
        //    卡死甚至崩溃退出 —— 对话框确定时触发的同步事件回调同样危险。
        // 忙 = true 时，轮询和事件回调必须**立即返回、不发任何 COM 调用**。
        // 目前只有 Excel 实现（Application.Ready 是 Excel 专有属性，官方用途
        // 正是让外接程序探测「宿主忙」）；Word/PPT 无此属性，保持旧行为。
        public virtual bool IsBusy()
        {
            return false;
        }

        protected static void Fail(string msg)
        {
            MessageBox.Show(msg, "自定义工具栏2", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
        }
    }

    // ================================================================= Excel
    internal sealed class ExcelHost : HostAdapter
    {
        private readonly Excel.Application app;

        public override void FocusDocument()
        {
            try { app.ActiveWindow.Activate(); Connect.Log("FocusDocument(excel) ok"); }
            catch (Exception ex) { Connect.Log("FocusDocument(excel) failed: " + ex.Message); }
        }
        internal Excel.Application App { get { return app; } }   // 手机换格检测用

        // ---- 连续格式刷（与 Word 同一套操作方式）----
        // 一次 Range.Copy() + 反复 PasteSpecial(xlPasteFormats)：完整复制字体/填充/
        // 边框/数字格式等，且可连续对多个目标粘贴（实测验证）。
        private Excel.Range _painterSrc;

        public override bool SupportsPainter() { return true; }
        public override string GetSelectionKey()
        {
            try
            {
                var r = Sel();
                if (r == null) { return ""; }
                string sheet = r.Worksheet == null ? "" : r.Worksheet.Name;
                return sheet + "!" + r.Address;
            }
            catch { return ""; }
        }
        public override bool HasSelectedText()
        {
            try { return Sel() != null; }
            catch { return false; }
        }
        public override bool CopyFormatForPainter()
        {
            try
            {
                var r = Sel();
                if (r == null) { return false; }
                _painterSrc = r;
                r.Copy();
                return true;
            }
            catch (Exception ex) { Connect.Log("ExcelHost.CopyFormatForPainter failed: " + ex.Message); return false; }
        }
        public override bool PasteFormatForPainter()
        {
            try
            {
                var target = Sel();
                if (target == null || _painterSrc == null) { return false; }
                target.PasteSpecial(Excel.XlPasteType.xlPasteFormats);
                return true;
            }
            catch (Exception ex) { Connect.Log("ExcelHost.PasteFormatForPainter failed: " + ex.Message); return false; }
        }
        public override void EndPainter()
        {
            try { _painterSrc = null; app.CutCopyMode = (Excel.XlCutCopyMode)0; } catch { }
        }

        // 全选：Excel/WPS 表格不认 mso 的 SelectAll（GetEnabledMso 返回 False、
        // ExecuteMso 报 E_FAIL），必须用对象模型。
        // 交互（用户要求）：点一下选中"可打印区域"（页面设置里设过打印区域就选它，
        // 没设过选已用区域），再点一下才选整张工作表；手动改过选区或换表后重新从第一下算起。
        private int _selectAllLevel;
        private string _selectAllResultAddr = "";
        private string _selectAllSheet = "";

        private static Excel.Range FindContentCell(Excel.Range scope, Excel.Range after,
            Excel.XlSearchOrder order, Excel.XlSearchDirection dir)
        {
            try
            {
                if (scope == null || after == null) { return null; }
                // ⚠️ Find 从 After 之后开始搜、绕一圈后回到 After 前停止（不含 After 本身）——
                //    正向找首单元格时 After 要给范围末格，反向找末单元格时 After 要给范围首格。
                return scope.Find("*", after,
                    Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart,
                    order, dir, false, false, false) as Excel.Range;
            }
            catch { return null; }
        }

        private static Excel.Range GetPrintableArea(Excel.Worksheet ws)
        {
            // 1) 页面设置里设过打印区域 → 精确按它
            try
            {
                string pa = ws.PageSetup.PrintArea;
                if (!string.IsNullOrEmpty(pa))
                {
                    string a = pa.Trim();
                    int bang = a.LastIndexOf('!');
                    if (bang >= 0) { a = a.Substring(bang + 1); }   // 去掉可能带的 "Sheet1!" 前缀
                    if (a.Length > 0) { return ws.get_Range(a, Type.Missing); }
                }
            }
            catch { }

            // 2) 没设打印区域：不能直接用 UsedRange —— 它常带"幽灵"空行/空列
            //    （曾经编辑过、设过格式又删掉的行），选区会比实际有内容的范围多几行。
            //    在 UsedRange 范围内用 Find 找真正有内容（公式/常量）的首末行列，只选这块矩形。
            Excel.Range used = null;
            try { used = ws.UsedRange; } catch { }
            if (used != null)
            {
                Excel.Range first = used.Cells[1, 1] as Excel.Range;
                Excel.Range lastCell = used.Cells[used.Rows.Count, used.Columns.Count] as Excel.Range;
                Excel.Range top = FindContentCell(used, lastCell, Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlNext);
                Excel.Range bottom = FindContentCell(used, first, Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlPrevious);
                Excel.Range left = FindContentCell(used, lastCell, Excel.XlSearchOrder.xlByColumns, Excel.XlSearchDirection.xlNext);
                Excel.Range right = FindContentCell(used, first, Excel.XlSearchOrder.xlByColumns, Excel.XlSearchDirection.xlPrevious);
                if (top != null && bottom != null && left != null && right != null)
                {
                    try
                    {
                        return ws.get_Range(ws.Cells[top.Row, left.Column], ws.Cells[bottom.Row, right.Column]);
                    }
                    catch { }
                }
                return used;
            }
            return null;
        }

        public override bool SelectAll()
        {
            try
            {
                Excel.Worksheet ws = app.ActiveSheet as Excel.Worksheet;
                if (ws == null) { return false; }

                string curAddr = "";
                try
                {
                    Excel.Range cur = app.Selection as Excel.Range;
                    if (cur != null) { curAddr = cur.Address; }
                }
                catch { }

                // 用户手动改了选区 / 换了工作表 → 重新开始（本次算第一下）
                if (_selectAllLevel > 0 && (_selectAllSheet != ws.Name || curAddr != _selectAllResultAddr))
                {
                    _selectAllLevel = 0;
                }
                _selectAllSheet = ws.Name;

                Excel.Range target;
                if (_selectAllLevel == 0)
                {
                    target = GetPrintableArea(ws);
                    if (target == null) { target = ws.Cells; }
                    _selectAllLevel = 1;
                }
                else
                {
                    target = ws.Cells;
                    _selectAllLevel = 2;
                }

                target.Select();
                try { _selectAllResultAddr = (app.Selection as Excel.Range).Address; } catch { _selectAllResultAddr = ""; }
                Connect.Log("ExcelHost.SelectAll: level=" + _selectAllLevel + " -> " + _selectAllResultAddr);
                return true;
            }
            catch (Exception ex) { Connect.Log("ExcelHost.SelectAll failed: " + ex.Message); return false; }
        }

        public ExcelHost(Excel.Application a) { app = a; Kind = HostKind.Excel; }
        public override bool IsSheet { get { return true; } }
        public override Office.CommandBars Bars { get { return app.CommandBars; } }
        public override string AppPath { get { try { return app.Path; } catch { return ""; } } }
        public override string AppVersion { get { try { return Convert.ToString(app.Version); } catch { return ""; } } }

        // ⚠️ Excel 的 Application.Selection 是 **object**（不像 Word 那样强类型），
        //    必须 as Excel.Range 才能访问 Font。
        private Excel.Range Sel()
        {
            try { return app.Selection as Excel.Range; } catch { return null; }
        }
        public override string GetFontName()
        {
            try { var sel = Sel(); return sel == null ? "" : Convert.ToString(sel.Font.Name); }
            catch { return ""; }
        }
        public override void SetFontName(string name)
        {
            try
            {
                var sel = Sel();
                if (sel == null) { Fail("请先选中单元格，再设置字体。"); return; }
                sel.Font.Name = name;
            }
            catch (Exception ex) { Fail("设置字体「" + name + "」失败：\n\n" + ex.Message); }
        }
        public override double GetFontSize()
        {
            try { var sel = Sel(); return sel == null ? 0 : Convert.ToDouble(sel.Font.Size); }
            catch { return 0; }
        }

        public override bool TryGetSelectedAmount(out decimal value)
        {
            value = 0m;
            try
            {
                var sel = Sel();
                if (sel == null) { return false; }
                // 最多支持两格：选中格数 >2 时不读数字（→ 调用方只显示提示、不做任何写入）
                if (sel.Count > 2) { return false; }
                // 双格：必须恰好一个有数字（另一个无数字=目标）；两格都有数字 → 无效
                Excel.Range source = sel;
                if (sel.Count == 2)
                {
                    int numberCount = 0;
                    foreach (Excel.Range area in sel.Areas)
                    {
                        foreach (Excel.Range cell in area.Cells)
                        {
                            object cv = cell.Value2;
                            decimal tmp;
                            if (cv != null && Rmb.TryParse(Convert.ToString(cv), out tmp))
                            {
                                numberCount++;
                                value = tmp;                        // 记住唯一的数字格
                            }
                        }
                    }
                    return numberCount == 1;                       // 两格都有数字 → false（只提示不写入）
                }
                object v = source.Value2;
                if (v == null) { return false; }
                return Rmb.TryParse(Convert.ToString(v), out value);
            }
            catch { return false; }
        }

        public override void AppendCapitalAmount(string text)
        {
            // 用模拟输入（不用 Value2 写值）——保证可撤销、不清撤销栈。
            // 单格：把"大写 + 原值"拼好一次性覆盖输入（原数字保留，无需 F2/Home）；
            // 双格：ActiveCell 为数字源，另一格为目标——Select 后延迟一拍等焦点切换再注入。
            Defer.Run(() =>
            {
                try
                {
                    var sel = Sel();
                    if (sel == null) { Fail("请先选中一个单元格。"); return; }
                    if (sel.Count >= 2)
                    {
                        // 目标 = 两格中没有数字的那个（不依赖选中顺序/ActiveCell）
                        Excel.Range target = null;
                        foreach (Excel.Range area in sel.Areas)
                        {
                            foreach (Excel.Range cell in area.Cells)
                            {
                                object cv = cell.Value2;
                                decimal dummy;
                                if (cv == null || !Rmb.TryParse(Convert.ToString(cv), out dummy)) { target = cell; break; }
                            }
                            if (target != null) { break; }
                        }
                        if (target == null) { target = (Excel.Range)sel.Cells[sel.Count]; }
                        target.Select();
                        // 再延迟一拍：Select 后焦点/活动格切换需要时间，立即注入会打到原格
                        Defer.Run(() =>
                        {
                            try
                            {
                                Typing.TryFocusGrid();                 // 确保键盘焦点在 Excel 网格
                                Typing.TypeUnicode(text);
                                Typing.PressVirtualKey(0x0D);
                                Connect.Log("AppendCapitalAmount(excel) 双格→第二格 ok: " + text + " addr=" + target.Address);
                            }
                            catch (Exception ex) { Connect.Log("AppendCapitalAmount(excel) 双格 type failed: " + ex.Message); }
                        }, 120);
                    }
                    else
                    {
                        // 单格：格式 = 大写（¥原数字），如「人民币壹佰贰拾叁元肆角伍分（¥123.45）」
                        object orig = sel.Value2;
                        string origText = (orig == null) ? "" : Convert.ToString(orig);
                        string result = text + "（¥" + origText + "）";
                        sel.Select();
                        Typing.TypeUnicode(result);
                        Typing.PressVirtualKey(0x0D);
                        Connect.Log("AppendCapitalAmount(excel) 单格 ok: " + result);
                    }
                }
                catch (Exception ex) { Connect.Log("AppendCapitalAmount(excel) failed: " + ex.Message); }
            }, 220);
        }
        public override void SetFontSize(double pt)
        {
            try
            {
                var sel = Sel();
                if (sel == null) { Fail("请先选中单元格，再设置字号。"); return; }
                sel.Font.Size = pt;
            }
            catch (Exception ex) { Fail("设置字号失败：\n\n" + ex.Message); }
        }
        public override bool IsDirty()
        {
            // Excel：ActiveWorkbook 无工作簿时抛异常 → false（置灰）
            try { return !app.ActiveWorkbook.Saved; } catch { return false; }
        }

        // 手机会话（Excel 文本）：手机输入框镜像 = 当前格完整内容；pos/del 相对格内容开头。
        // 会话锚在选区代数变化（换格）时由 ResetPhoneSession 清零。
        // 会话内图片接龙：上一张图的右边界（float.MinValue = 本会话还没有图）
        private float _lastPicRight = float.MinValue;
        private float _lastPicTop;
        // 轮询最后记住的选区坐标（图片插入时 Selection/ActiveCell 双失败的兜底）
        internal float _lastAnchorLeft;
        internal float _lastAnchorTop;

        internal void RememberAnchor(float left, float top)
        {
            _lastAnchorLeft = left;
            _lastAnchorTop = top;
        }

        public override void ResetPhoneSession()
        {
            _lastPicRight = float.MinValue;   // 会话重置：图片接龙清零
        }

        // 手机会话（Excel）：多格拦截判定 —— 选中区域含合并格（MergeCells）→ 当单格放行；
        // 纯多格（Count>1 且不含合并格）→ 拦截。判定失败放行，不误锁正常输入。
        private bool ExcelPhoneBlocked()
        {
            try
            {
                dynamic sel = app.Selection;
                int cnt = (int)sel.Count;
                bool hasMerged = (bool)sel.MergeCells;
                if (cnt <= 1 || hasMerged) { return false; }     // 单格或含合并格：放行
                return true;                                     // 纯多格：拦截
            }
            catch { return false; }   // 判定失败 → 放行（不误锁正常输入）
        }

        public override bool PhoneTextOp(int pos, int del, string text, out string newValue)
        {
            newValue = null;
            try
            {
                // 🔴 执行时再校验一次：真多格/多区选中 → 静默拒绝（合并格放行）
                if (ExcelPhoneBlocked()) { return true; }
                dynamic cell = app.ActiveCell;
                string cur = Convert.ToString(cell.Value) ?? "";
                // 本地先算出新内容（回传手机镜像用）
                int at = Math.Min(pos, cur.Length);
                string cur2 = cur;
                if (del > 0) { int d = Math.Min(del, cur2.Length - at); if (d > 0) { cur2 = cur2.Remove(at, d); } }
                if (!string.IsNullOrEmpty(text)) { cur2 = cur2.Insert(Math.Min(at, cur2.Length), text); }
                // 📱 撤销支持（2026-11-16）：末尾区域的打字/退格（绝大多数场景）改用
                // 「模拟用户编辑」：F2 进编辑 → Backspace 删 → 剪贴板粘贴 → 回车提交，
                // 原子注入一批。真实用户操作进撤销栈（Ctrl+Z 可撤销文字）。
                // 中间定位的复杂编辑（少见）仍用对象模型 cell.Value（不可撤销，降级）。
                bool tailEdit = (del > 0) ? (pos + del >= cur.Length) : (pos >= cur.Length);
                if (!tailEdit)
                {
                    cell.Value = cur2;                             // 降级：中间复杂编辑（不撤销）
                    if (!string.IsNullOrEmpty(text) && text.Contains("\n")) { try { cell.WrapText = true; } catch { } }
                    newValue = cur2;
                    return true;
                }
                // ① 剪贴板放新文字（Clear+重试，防连续会话冲突——图片同款教训）
                if (!string.IsNullOrEmpty(text))
                {
                    for (int r = 0; r < 3; r++)
                    {
                        try { System.Windows.Forms.Clipboard.Clear(); } catch { }
                        System.Threading.Thread.Sleep(50);
                        try { System.Windows.Forms.Clipboard.SetText(text.Replace("\r\n", "\n")); break; }
                        catch { System.Threading.Thread.Sleep(200); }
                    }
                }
                // ② 文本含换行 → 预开自动换行（设置不改内容、不清撤销栈）
                if (!string.IsNullOrEmpty(text) && text.Contains("\n")) { try { cell.WrapText = true; } catch { } }
                // ③ 非 UI 线程原子注入：F2 进编辑 → Backspace×del → Ctrl+V → 回车提交
                int dels = Math.Min(del, cur.Length - Math.Min(pos, cur.Length));
                int addr0 = cell.Row, col0 = cell.Column;
                string addr = ColName(col0) + addr0;
                string before = cur;
                PhoneInput.SuppressBump(1600);                     // 模拟/回位产生的选区事件（覆盖 1.6s）
                Defer.TypeOnPool(() =>
                {
                    Typing.PressVirtualKey(0x71);                  // F2: 进编辑态（光标在末尾）
                    for (int b = 0; b < dels; b++) { Typing.PressVirtualKey(0x08); }   // Backspace×del（末尾删）
                    if (!string.IsNullOrEmpty(text)) { Typing.PressCombo(0x11, 0x56); }   // Ctrl+V 粘贴
                    Typing.PressVirtualKey(0x0D);                  // 回车提交 = 用户编辑 → 可撤销
                    Typing.PressVirtualKey(0x26);                  // ↑ 回到原格——⚠️ 快速连续输入时，
                    //    下一个 op 的 F2 会在选区回位（1.2s 延迟）之前到达，若活动格已下移，
                    //    内容会写到下一格（表现为内容意外「换行」/分行到两个格子）。
                    //    序列内立即回位（原子），彻底消除这个竞态；AfterInsertCheck 的回位保留作保险。
                }, 150);
                // ④ 校验 + 选区回位（Enter 会把活动格下挪）
                Defer.Run(() =>
                {
                    try { app.Range[addr].Select(); } catch { }
                    string after = "";
                    try { after = Convert.ToString(app.Range[addr].Value2); } catch { }
                    Connect.Log("PhoneTextOp(excel typed) " + addr + " before=" + before.Length + " after=" + after.Length +
                        (after != before ? " (changed ok)" : " (NO CHANGE — 编辑态被占用?)"));
                }, 1200);
                newValue = cur2;     // 本地计算的新内容回传手机（保持镜像一致）
                return true;
            }
            catch (Exception ex) { Connect.Log("PhoneTextOp(excel) failed: " + ex.Message); ResetPhoneSession(); return false; }
        }
        public override bool InsertImage(string imagePath)
        {
            try
            {
                // 锚定（dynamic 晚绑定，WPS 对象不支持 PIA Range 接口转换）：
                //   会话内已有图片 → 接龙到上一张图的**右侧**（横向排开，与选区无关）
                //   会话首图 → 锚到当前选区左上角
                //   选区读取失败 → 用轮询记住的最后一次选区坐标
                float left = 0f, top = 0f;
                string src;
                if (_lastPicRight != float.MinValue)
                {
                    left = _lastPicRight + 6f;               // 6pt 间距
                    top = _lastPicTop;
                    src = "chain(" + left + "," + top + ")";
                }
                else
                {
                    try
                    {
                        dynamic sel = app.Selection;                 // 晚绑定（IDispatch）
                        left = (float)sel.Left;
                        top = (float)sel.Top;
                        src = "selection " + sel.Address;
                    }
                    catch (Exception ex)
                    {
                        left = _lastAnchorLeft;
                        top = _lastAnchorTop;
                        src = "last(" + left + "," + top + ") [" + ex.Message + "]";
                    }
                }
                // 📱 剪贴板粘贴方案：对 COM 的 Shapes.AddPicture，宿主的撤销栈不可靠
                //    （Ctrl+Z 撤不掉），改用「图片放剪贴板 + 模拟 Ctrl+V」（宿主原生命令，
                //    撤销 100% 可用），粘贴后把新图形移动到接龙位置。
                int before = 0;
                try { before = (app.ActiveSheet as Excel.Worksheet).Shapes.Count; } catch { }
                // 图片放剪贴板（等比缩放到宽 ≤400px，粘贴后即为最终尺寸）
                using (System.Drawing.Image img = System.Drawing.Image.FromFile(imagePath))
                {
                    float w = img.Width, h = img.Height;
                    if (w > 400f) { h = h * 400f / w; w = 400f; }
                    System.Drawing.Bitmap bmp = new System.Drawing.Bitmap(img, Math.Max(1, (int)w), Math.Max(1, (int)h));
                    // ⚠️ 连续多次 SetImage 时剪贴板会话可能冲突（实测第 5 次静默失败，
                    //    剪贴板残留上一张 → Ctrl+V 贴出重复图）——先清空再重试写入
                    for (int r = 0; r < 3; r++)
                    {
                        try { Clipboard.Clear(); } catch { }
                        System.Threading.Thread.Sleep(50);
                        try { Clipboard.SetImage(bmp); break; } catch { System.Threading.Thread.Sleep(200); }
                    }
                }
                // 关闭屏幕刷新：粘贴的图片先落在屏幕中间，移动到接龙位置的过程不闪现
                bool su = true;
                try { su = app.ScreenUpdating; app.ScreenUpdating = false; } catch { }
                try
                {
                    // 模拟 Ctrl+V（宿主已 ActiveWindow.Activate）
                    Typing.PressCombo(0x11 /*VK_CONTROL*/, 0x56 /*V*/);
                    System.Threading.Thread.Sleep(300);            // 等宿主完成粘贴
                    Excel.Shape sh = null;
                    try
                    {
                        Excel.Worksheet ws = app.ActiveSheet as Excel.Worksheet;
                        if (ws.Shapes.Count > before) { sh = ws.Shapes.Item(ws.Shapes.Count); }   // 最后一个 = 新粘贴的
                    }
                    catch { }
                    if (sh == null)
                    {
                        Connect.Log("InsertImage(excel) failed: paste produced no shape");
                        return false;
                    }
                    try { if (sh.Width > 400) { sh.Height = sh.Height * 400f / sh.Width; sh.Width = 400f; } } catch { }
                    sh.Left = left; sh.Top = top;                  // 移动到接龙位置（移动不进撤销栈，无碍撤销图片）
                    _lastPicRight = left + sh.Width;               // 记录本张右边界（下一张接龙）
                    _lastPicTop = top;
                    Connect.Log("InsertImage(excel) ok: src=" + src + " left=" + left + " top=" + top);
                }
                finally
                {
                    try { app.ScreenUpdating = su; } catch { }     // 恢复刷新（图片直接出现在接龙位置）
                }
                return true;
            }
            catch (Exception ex) { Connect.Log("InsertImage(excel) failed: " + ex.Message); return false; }
        }
        public override bool IsBusy()
        {
            // Application.Ready：官方用途就是让外接程序探测宿主是否忙
            //（对话框打开 / 编辑 / 剪切复制中 → false）。WPS 表格若不支持该属性
            // 会走 catch → false（保持旧行为，用户未在 WPS 表格侧报过崩溃）。
            try { return !app.Ready; } catch { return false; }
        }

        // 符号追加到当前单元格末尾。
        // ⚠️ 必须**模拟用户输入**（F2 进编辑 → 送字符 → 回车），不能用 Range.Value2 写：
        // 程序写入不可撤销，还会清空撤销栈（见 Typing 的注释与 MEMORY 约定 28）。
        // 而且要**延后**执行：回调执行时焦点还在功能区，那时敲键会打到功能区。
        public override void InsertSymbol(string s)
        {
            Defer.Run(() => InsertSymbolNow(s), 220);
        }

        private void InsertSymbolNow(string s)
        {
            try
            {
                Excel.Range cell = app.ActiveCell;
                if (cell == null)
                {
                    Fail("请先在表格里选中一个单元格。");
                    return;
                }

                int row = cell.Row, col = cell.Column;
                string addr = ColName(col) + row;
                string before = "";
                try { before = Convert.ToString(cell.Value2); } catch { }

                // 注入按键必须同时满足两个条件，否则会被宿主丢弃：
                //   ① 我们的回调已经返回（宿主回到空闲）；② 从**非 UI 线程**注入。
                // 所以丢到线程池上延迟注入，稍后再回到 UI 线程校验结果。
                Connect.Log("InsertSymbol: scheduling typed insert for " + addr);
                Defer.TypeOnPool(() =>
                {
                    Typing.PressVirtualKey(0x71);   // F2: 进编辑态（光标停在原内容末尾）
                    Typing.TypeUnicode(s);          // 敲出符号（Unicode 注入，与键盘布局无关）
                    Typing.PressVirtualKey(0x0D);   // 回车提交 = 真正的用户编辑 → 可撤销
                }, 150);

                Defer.Run(() => AfterInsertCheck(addr, before, s), 900);
            }
            catch (Exception ex)
            {
                Connect.Log("InsertSymbol(excel) failed: " + ex.Message);
                Fail("符号追加失败。");
            }
        }

        private void AfterInsertCheck(string addr, string before, string s)
        {
            try
            {
                // 回车会把活动单元格往下挪一格，把它挪回原处（改选区不影响撤销栈）
                try { app.Range[addr].Select(); } catch { }

                string after = "";
                try { after = Convert.ToString(app.Range[addr].Value2); } catch { }
                if (after == before)
                {
                    Connect.Log("InsertSymbol(excel) no change at " + addr + " (before=" + before + ")");
                    Fail("没能写进这个单元格。\r\n\r\n工作表被保护、或单元格正处于编辑态时都可能这样：\r\n请取消保护 / 按 Esc 退出编辑后重试。");
                    return;
                }
                Connect.Log("InsertSymbol(excel typed) ok: " + s + "  " + addr + "=" + after);
            }
            catch (Exception ex)
            {
                Connect.Log("AfterInsertCheck failed: " + ex.Message);
            }
        }

        public override void HookEvents(Action cb)
        {
            try { app.SheetSelectionChange += (sh, target) => cb(); } catch { }
            try { app.SheetActivate += (sh) => cb(); } catch { }
            try { app.WindowActivate += (wb, wn) => cb(); } catch { }
        }

        public override bool GetPageBreakPressed()
        {
            try { return app.ActiveWindow.View == Excel.XlWindowView.xlPageBreakPreview; }
            catch { return false; }
        }

        // Excel 没有"页面设置"的 idMso，用内置对话框（xlDialogPageSetup）。
        // 只弹对话框、不改内容，所以不影响撤销栈。
        // 打印预览（WPS 表格）：mso 的 FilePrintPreview 在这边不可靠，
        // 用 Excel VBA 的 ActiveSheet.PrintPreview 进入预览。
        public override bool ShowPrintPreview()
        {
            try
            {
                // ActiveSheet 在 PIA 里是 object（可能是 Worksheet 也可能是 Chart），必须强转
                Excel.Worksheet ws = app.ActiveSheet as Excel.Worksheet;
                if (ws == null)
                {
                    Connect.Log("ShowPrintPreview(excel): ActiveSheet 不是 Worksheet");
                    return false;
                }
                ws.PrintPreview();
                Connect.Log("ShowPrintPreview(excel) ok");
                return true;
            }
            catch (Exception ex)
            {
                Connect.Log("ShowPrintPreview(excel) failed: " + ex.Message);
                return false;
            }
        }

        public override void ShowPageSetup()
        {
            try
            {
                app.Dialogs[Excel.XlBuiltInDialog.xlDialogPageSetup].Show(Type.Missing);
                Connect.Log("ShowPageSetup(excel) ok");
            }
            catch (Exception ex)
            {
                Connect.Log("ShowPageSetup(excel) failed: " + ex.Message);
                Fail("打开「页面设置」失败。");
            }
        }

        public override void TogglePageBreak()
        {
            try
            {
                if (app.ActiveWindow.View == Excel.XlWindowView.xlPageBreakPreview)
                { app.ActiveWindow.View = Excel.XlWindowView.xlNormalView; }
                else
                { app.ActiveWindow.View = Excel.XlWindowView.xlPageBreakPreview; }
            }
            catch { Fail("切换分页预览失败。"); }
        }

        // 与 WPS 版/VBA 版同一套语义：直接插，插到下方/右侧就先把选区移到目标位置。
        //
        // ⚠️ 必须走**原生命令**（ExecuteMso SheetRowsInsert / SheetColumnsInsert），
        // 不能用对象模型的 EntireRow.Insert：Excel 对"程序化修改"会**清空撤销栈**
        // （用户实测：撤销不了，且之前的历史一起没了）。原生命令则完全参与撤销栈。
        // 原生命令插在**选区上方/左侧**，所以"下方/右侧"先把选区挪到目标行/列。
        public override void InsertRowsOrColumns(string tag)
        {
            try
            {
                Excel.Range sel = app.Selection as Excel.Range;
                if (sel == null) { Fail("请先在表格里选中一个单元格。"); return; }

                int nRows = 1, nCols = 1;
                try { nRows = sel.Rows.Count; } catch { }
                try { nCols = sel.Columns.Count; } catch { }
                if (nRows < 1) { nRows = 1; }
                if (nCols < 1) { nCols = 1; }

                string mso = null, addr = null;
                switch (tag)
                {
                    case "RowAbove":
                        mso = "SheetRowsInsert";
                        addr = "A" + sel.Row + ":A" + (sel.Row + nRows - 1);
                        break;
                    case "RowBelow":
                        mso = "SheetRowsInsert";
                        addr = "A" + (sel.Row + nRows) + ":A" + (sel.Row + 2 * nRows - 1);
                        break;
                    case "ColLeft":
                        mso = "SheetColumnsInsert";
                        addr = ColName(sel.Column) + "1:" + ColName(sel.Column + nCols - 1) + "1";
                        break;
                    case "ColRight":
                        mso = "SheetColumnsInsert";
                        addr = ColName(sel.Column + nCols) + "1:" + ColName(sel.Column + 2 * nCols - 1) + "1";
                        break;
                    default:
                        return;
                }

                // 原生命令作用于选区，所以先把选区放到目标行/列上
                app.Range[addr].Select();

                if (Convert.ToBoolean(app.CommandBars.GetEnabledMso(mso)))
                {
                    app.CommandBars.ExecuteMso(mso);
                    Connect.Log("InsertRC native " + mso + " tag=" + tag + " addr=" + addr);
                    return;
                }
                Connect.Log("InsertRC native " + mso + " DISABLED, falling back to object model");
                InsertRowsOrColumnsFallback(tag, nRows, nCols);
            }
            catch (Exception ex)
            {
                Connect.Log("InsertRC failed: " + ex.Message);
                Fail("插入失败。请先在表格里选中一个单元格（不要处在双击编辑状态），再试一次。");
            }
        }

        // 仅当原生命令不可用时才用（代价：撤销栈会被清空）
        private void InsertRowsOrColumnsFallback(string tag, int nRows, int nCols)
        {
            Excel.Range sel = app.Selection as Excel.Range;
            if (sel == null) { return; }
            switch (tag)
            {
                case "RowAbove":
                    sel.EntireRow.Insert(Excel.XlInsertShiftDirection.xlShiftDown, Type.Missing);
                    break;
                case "RowBelow":
                    {
                        int lastRow = sel.Row + nRows - 1;
                        string addr = "A" + (lastRow + 1) + ":A" + (lastRow + nRows);
                        app.Range[addr].EntireRow.Insert(Excel.XlInsertShiftDirection.xlShiftDown, Type.Missing);
                        break;
                    }
                case "ColLeft":
                    sel.EntireColumn.Insert(Excel.XlInsertShiftDirection.xlShiftToRight, Type.Missing);
                    break;
                case "ColRight":
                    {
                        int lastCol = sel.Column + nCols - 1;
                        string addr = ColName(lastCol + 1) + "1:" + ColName(lastCol + nCols) + "1";
                        app.Range[addr].EntireColumn.Insert(Excel.XlInsertShiftDirection.xlShiftToRight, Type.Missing);
                        break;
                    }
            }
        }

        private static string ColName(int col)
        {
            string s = "";
            while (col > 0)
            {
                int r = (col - 1) % 26;
                s = (char)('A' + r) + s;
                col = (col - 1) / 26;
            }
            return s;
        }

        // Application.SendKeys 的转义：这些字符是"控制键"语法，要放进大括号里
        private static string VbaSendKeys(string s)
        {
            var sb = new System.Text.StringBuilder();
            foreach (char c in s)
            {
                switch (c)
                {
                    case '+': case '^': case '%': case '~': case '(': case ')':
                        sb.Append('{').Append(c).Append('}');
                        break;
                    case '{': sb.Append("{{}"); break;
                    case '}': sb.Append("{}}"); break;
                    default: sb.Append(c); break;
                }
            }
            return sb.ToString();
        }
    }

    // ================================================================= Word
    internal sealed class WordHost : HostAdapter
    {
        private readonly Word.Application app;
        internal Word.Application App { get { return app; } }   // 手机选区探测用

        public WordHost(Word.Application a) { app = a; Kind = HostKind.Word; }
        public override Office.CommandBars Bars { get { return app.CommandBars; } }
        public override string AppPath { get { try { return app.Path; } catch { return ""; } } }
        public override string AppVersion { get { try { return Convert.ToString(app.Version); } catch { return ""; } } }

        public override string GetFontName()
        {
            try
            {
                string n = Convert.ToString(app.Selection.Font.Name);
                // 2026-10-30：文档用了本机没装的字体时，WPS 文字的 Font.Name 可能
                // 返回空串 —— 中文字体通常挂在 NameFarEast 槽，补一次兜底。
                // （MS Word 对缺失字体仍返回名字，走不到这里；多读一次无害。）
                if (string.IsNullOrEmpty(n))
                {
                    try { n = Convert.ToString(app.Selection.Font.NameFarEast); } catch { }
                }
                return n ?? "";
            }
            catch { return ""; }
        }
        public override void SetFontName(string name)
        {
            try { app.Selection.Font.Name = name; }
            catch (Exception ex) { Fail("设置字体「" + name + "」失败：\n\n" + ex.Message); }
        }
        public override double GetFontSize()
        {
            try { return Convert.ToDouble(app.Selection.Font.Size); } catch { return 0; }
        }
        public override void SetFontSize(double pt)
        {
            try { app.Selection.Font.Size = (float)pt; }
            catch (Exception ex) { Fail("设置字号失败：\n\n" + ex.Message); }
        }

        // 连续格式刷：选区坐标（用于判断用户是否换了新的目标区域）
        public override string GetSelectionKey()
        {
            try { var s = app.Selection; return s.Start.ToString() + ":" + s.End.ToString(); }
            catch { return ""; }
        }
        public override bool HasSelectedText()
        {
            try
            {
                var s = app.Selection;
                return s.Start != s.End && !string.IsNullOrEmpty(s.Text);
            }
            catch { return false; }
        }
        public override bool SupportsPainter() { return true; }
        public override bool CopyFormatForPainter()
        {
            try { app.Selection.CopyFormat(); return true; }
            catch (Exception ex) { Connect.Log("CopyFormatForPainter failed: " + ex.Message); return false; }
        }
        public override bool PasteFormatForPainter()
        {
            try { app.Selection.PasteFormat(); return true; }
            catch (Exception ex) { Connect.Log("PasteFormatForPainter failed: " + ex.Message); return false; }
        }
        public override bool IsDirty()
        {
            // Word：ActiveDocument 无文档/多文档态异常 → false（置灰）
            try { return !app.ActiveDocument.Saved; } catch { return false; }
        }

        // 手机会话：锚定会话起点在文档中的绝对字符位置（Range 坐标）
        private int _phoneAnchorStart = -1;

        public override void ResetPhoneSession()
        {
            _phoneAnchorStart = -1;
        }

        public override bool GetLineSpacing(out int rule, out double value)
        {
            rule = 0; value = 0;
            try
            {
                var pf = app.Selection.ParagraphFormat;
                rule = (int)pf.LineSpacingRule;
                value = Convert.ToDouble(pf.LineSpacing);
                return true;
            }
            catch { return false; }
        }

        public override void ApplyLineSpacing(int rule, double value)
        {
            try
            {
                var pf = app.Selection.ParagraphFormat;
                pf.LineSpacingRule = (Word.WdLineSpacing)rule;   // 0=单倍 1=1.5 2=双倍 3=最小 4=固定 5=多倍
                if (rule == 3 || rule == 4) { pf.LineSpacing = (float)value; }        // 最小值/固定值 = pt
                if (rule == 5) { pf.LineSpacing = (float)(value * 12.0); }              // 多倍 = 倍数×12（Word 内部）
                Connect.Log("ApplyLineSpacing(word): rule=" + rule + " value=" + value);
            }
            catch (Exception ex) { Connect.Log("ApplyLineSpacing(word) failed: " + ex.Message); }
        }

        public override void FocusDocument()
        {
            try { app.Activate(); Connect.Log("FocusDocument(word) ok"); }
            catch (Exception ex) { Connect.Log("FocusDocument(word) failed: " + ex.Message); }
        }

        public override void ShowBordersShadingDialog()
        {
            try
            {
                var dlg = app.Dialogs[Word.WdWordDialog.wdDialogFormatBordersAndShading];
                dlg.Show();
                Connect.Log("ShowBordersShadingDialog(word) ok");
            }
            catch (Exception ex) { Connect.Log("ShowBordersShadingDialog(word) failed: " + ex.Message); }
        }

        public override System.IntPtr GetActiveHwnd()
        {
            try { return (System.IntPtr)app.ActiveWindow.Hwnd; } catch { return System.IntPtr.Zero; }
        }

        public override bool PhoneTextOp(int pos, int del, string text, out string newValue)
        {
            newValue = null;
            try
            {
                // 📱 双模型：①有选中文本（非光标折叠 wdSelectionIP=1 且非空）→ 镜像编辑；
                // ②光标折叠/其它 → 光标锚点追加。与探测侧判定一致（只排除 IP，兼容 WPS 的
                // Type 数值差异——只要选区里有文本就按镜像处理）。
                dynamic sel = app.Selection;
                int type = (int)sel.Type;
                string cur = null;
                bool mirror = false;
                string t0 = (Convert.ToString(sel.Text) ?? "").TrimEnd('\r');
                if (type != 1 && t0.Length > 0) { cur = t0; mirror = true; }
                Word.Document doc = app.ActiveDocument;
                if (mirror)
                {
                    // ① 镜像编辑：整体替换选区内容，替换后重新选中新文本
                    int at = Math.Min(pos, cur.Length);
                    if (del > 0)
                    {
                        int d = Math.Min(del, cur.Length - at);
                        if (d > 0) { cur = cur.Remove(at, d); }
                    }
                    if (!string.IsNullOrEmpty(text)) { cur = cur.Insert(Math.Min(at, cur.Length), text); }
                    int start = sel.Start;
                    Word.Range r = doc.Range(start, start + cur.Length);
                    r.Text = cur;
                    newValue = cur;                          // 回传新内容（手机镜像对齐）
                    try { r.Select(); } catch { }            // 重选（触发的事件由 Connect 抑制）
                    return true;
                }
                // ② 锚点模型：无选中 → 光标处追加（手机输入框为空起点，pos 从 0 起）
                if (_phoneAnchorStart < 0)
                {
                    _phoneAnchorStart = app.Selection.Start;   // 会话起点 = 当前光标
                }
                int s = _phoneAnchorStart + pos;
                if (del > 0)
                {
                    int d = del;
                    if (s + d > doc.Content.End) { d = doc.Content.End - s; }
                    if (d > 0) { doc.Range(s, s + d).Delete(); }
                }
                if (!string.IsNullOrEmpty(text))
                {
                    Word.Range r2 = doc.Range(s, s);
                    r2.Text = text;                              // 折叠 Range 赋值 = 插入
                }
                return true;
            }
            catch (Exception ex) { Connect.Log("PhoneTextOp(word) failed: " + ex.Message); ResetPhoneSession(); return false; }
        }
        public override bool InsertImage(string imagePath)
        {
            try
            {
                // 光标处内联插入；可撤销（Ctrl+Z）
                object miss = System.Reflection.Missing.Value;
                object link = false, save = true;
                Word.InlineShape sh = app.Selection.InlineShapes.AddPicture(imagePath, ref link, ref save, ref miss);
                try { if (sh.Width > 400) { sh.Height = sh.Height * 400f / sh.Width; sh.Width = 400f; } } catch { }
                Connect.Log("InsertImage(word) ok: " + imagePath);
                return true;
            }
            catch (Exception ex) { Connect.Log("InsertImage(word) failed: " + ex.Message); return false; }
        }

        public override bool TryGetSelectedAmount(out decimal value)
        {
            value = 0m;
            try { return Rmb.TryParse(app.Selection.Text, out value); }
            catch { return false; }
        }

        public override void AppendCapitalAmount(string text)
        {
            Defer.Run(() =>
            {
                try
                {
                    var sel = app.Selection;
                    // 先折叠到选区末尾，再输入 —— 否则 TypeText 会把选中的数字替换掉
                    sel.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    sel.TypeText(" " + text);
                    Connect.Log("AppendCapitalAmount(word) ok: " + text);
                }
                catch (Exception ex) { Connect.Log("AppendCapitalAmount(word) failed: " + ex.Message); }
            }, 220);
        }

        // 打印预览（WPS 文字）：mso 的 PrintPreviewAndPrint 不认识，
        // 用 Word VBA 的 ActiveDocument.PrintPreview 进入预览。
        public override bool ShowPrintPreview()
        {
            try
            {
                app.ActiveDocument.PrintPreview();
                Connect.Log("ShowPrintPreview(word) ok");
                return true;
            }
            catch (Exception ex)
            {
                Connect.Log("ShowPrintPreview(word) failed: " + ex.Message);
                return false;
            }
        }

        public override void InsertSymbol(string s)
        {
            try { app.Selection.TypeText(s); Connect.Log("InsertSymbol(word) ok: " + s); return; }
            catch (Exception e1) { Connect.Log("word TypeText failed: " + e1.Message); }
            try { app.Selection.InsertAfter(s); Connect.Log("InsertSymbol(word/InsertAfter) ok: " + s); return; } catch { }
            try { app.Selection.Range.InsertAfter(s); Connect.Log("InsertSymbol(word/Range) ok: " + s); return; } catch { }
            Fail("插入符号失败。请确认光标在文档正文里（不要在页眉/页脚编辑框外），再点一次。");
        }

        public override void HookEvents(Action cb)
        {
            // ⚠️ 不能静默 catch：WPS 文字上这两个事件可能都挂不上，
            // 表现就是"光标动了但功能区状态不刷新"，而日志里一条线索都没有。
            try { app.WindowSelectionChange += (sel) => cb(); }
            catch (Exception ex) { Connect.Log("HookEvents(Word): WindowSelectionChange 挂载失败: " + ex.Message); }
            try { app.WindowActivate += (doc, wn) => cb(); }
            catch (Exception ex) { Connect.Log("HookEvents(Word): WindowActivate 挂载失败: " + ex.Message); }
            Connect.Log("HookEvents(Word): 已尝试挂载选区事件");
        }

        // 光标是否在表格单元格里（决定「单元格对齐方式」按钮可用 / 置灰）。
        // 用 Selection.Cells 探测：不在表格里宿主会直接抛 COM 异常，抓住就算"不在"。
        public bool InTableCell()
        {
            try { return app.Selection.Cells.Count > 0; }
            catch { return false; }
        }

        // 当前单元格在"九宫格对齐"里的位置，行主序 0..8（0-2 靠上、3-5 中部、6-8 靠下），
        // 对应功能区那 9 个 TableCellAlign* 命令。光标不在表格里、或选区跨了不同对齐的
        // 单元格（宿主返回 wdUndefined）时返回 -1 —— 画廊就一项都不高亮。
        // 竖向 wdCellAlignVertical Top=0 / Center=1 / Bottom=3；
        // 横向 wdAlignParagraph Center=1、Right=2、其余（左/两端）都算第 0 列
        //（"左"这一列原生命令实际落在两端对齐上，见安装说明坑 24）。
        // 把九宫格里第 idx 项（0..8，行主序）写到选区：
        // 竖向设 Cells.VerticalAlignment，横向设 ParagraphFormat.Alignment。
        // 2026-10-25：WPS 文字不认 mso 的 TableCellAlign* 命令（GetEnabledMso 直接抛
        // 「值不在预期的范围内」），所以这条路必须用对象模型走 —— Word / WPS 通用。
        // 横向左列与 Word 原生命令一致落在"两端对齐"(=3) 上，见安装说明坑 24。
        public bool SetCellAlign(int idx)
        {
            try
            {
                Word.Cells cells = app.Selection.Cells;
                if (cells == null || cells.Count == 0) { return false; }
                int row = idx / 3, col = idx % 3;
                int v = (row == 0) ? 0 : (row == 1 ? 1 : 3);   // wdCellAlignVertical Top/Center/Bottom
                int h = (col == 1) ? 1 : (col == 2 ? 2 : 3);   // Center / Right / Justify(左列)
                cells.VerticalAlignment = (Word.WdCellVerticalAlignment)v;
                app.Selection.ParagraphFormat.Alignment = (Word.WdParagraphAlignment)h;
                return true;
            }
            catch { return false; }
        }

        public int GetCellAlignIndex()
        {
            try
            {
                Word.Cells cells = app.Selection.Cells;
                int v = (int)cells.VerticalAlignment;
                int h = (int)app.Selection.ParagraphFormat.Alignment;

                int row;
                if (v == 0) { row = 0; }
                else if (v == 1) { row = 1; }
                else if (v == 3) { row = 2; }
                else { return -1; }

                int col;
                if (h == 1) { col = 1; }
                else if (h == 2) { col = 2; }
                else { col = 0; }

                return row * 3 + col;
            }
            catch { return -1; }
        }
    }

    // ================================================================= PowerPoint
    internal sealed class PptHost : HostAdapter
    {
        private readonly Ppt.Application app;

        public override void FocusDocument()
        {
            try { app.ActiveWindow.Activate(); Connect.Log("FocusDocument(ppt) ok"); }
            catch (Exception ex) { Connect.Log("FocusDocument(ppt) failed: " + ex.Message); }
        }
        internal Ppt.Application App { get { return app; } }   // 手机选区探测用

        // ---- 连续格式刷（与 Word 同一套操作方式）----
        // PPT 没有 Selection.CopyFormat/PasteFormat，也没有对应 idMso 命令；
        // 实测 Ctrl+Alt+C/V 注入在微软 PPT 里无效、在 WPS 演示里还会触发截图。
        // 改为对象模型：文本选区记录字体/段落属性，形状选区用原生 Shape.PickUp()/Apply()。
        private bool _painterHasText;
        private PptTextFmt _painterText;
        private bool _painterHasShape;

        private struct PptTextFmt
        {
            public bool Valid;
            public string Name, NameFarEast;
            public bool HasSize; public float Size;
            public bool HasBold; public int Bold;
            public bool HasItalic; public int Italic;
            public bool HasUnderline; public int Underline;
            public bool HasRgb; public int Rgb;
            public bool HasAlign; public int Alignment;
        }

        private static PptTextFmt ReadTextFmt(Ppt.TextRange tr)
        {
            var f = new PptTextFmt();
            if (tr == null) { return f; }
            f.Valid = true;
            try { f.Name = tr.Font.Name; } catch { }
            try { f.NameFarEast = tr.Font.NameFarEast; } catch { }
            try { f.Size = tr.Font.Size; f.HasSize = true; } catch { }
            try { f.Bold = Convert.ToInt32(tr.Font.Bold); f.HasBold = true; } catch { }
            try { f.Italic = Convert.ToInt32(tr.Font.Italic); f.HasItalic = true; } catch { }
            try { f.Underline = Convert.ToInt32(tr.Font.Underline); f.HasUnderline = true; } catch { }
            try { f.Rgb = tr.Font.Color.RGB; f.HasRgb = true; } catch { }
            try { f.Alignment = Convert.ToInt32(tr.ParagraphFormat.Alignment); f.HasAlign = true; } catch { }
            return f;
        }

        private static void ApplyTextFmt(Ppt.TextRange tr, PptTextFmt f)
        {
            if (tr == null || !f.Valid) { return; }
            try { if (!string.IsNullOrEmpty(f.Name)) { tr.Font.Name = f.Name; } } catch { }
            try { if (!string.IsNullOrEmpty(f.NameFarEast)) { tr.Font.NameFarEast = f.NameFarEast; } } catch { }
            try { if (f.HasSize) { tr.Font.Size = f.Size; } } catch { }
            try { if (f.HasBold) { tr.Font.Bold = (Office.MsoTriState)f.Bold; } } catch { }
            try { if (f.HasItalic) { tr.Font.Italic = (Office.MsoTriState)f.Italic; } } catch { }
            try { if (f.HasUnderline) { tr.Font.Underline = (Office.MsoTriState)f.Underline; } } catch { }
            try { if (f.HasRgb) { tr.Font.Color.RGB = f.Rgb; } } catch { }
            try { if (f.HasAlign) { tr.ParagraphFormat.Alignment = (Ppt.PpParagraphAlignment)f.Alignment; } } catch { }
        }

        public override bool SupportsPainter() { return true; }
        public override string GetSelectionKey()
        {
            try
            {
                var sel = app.ActiveWindow.Selection;
                if (sel == null) { return ""; }
                string shapeName = "";
                try { shapeName = sel.ShapeRange.Name; } catch { }
                try
                {
                    var tr = sel.TextRange;
                    return shapeName + ":T" + tr.Start + ":" + tr.Length;
                }
                catch { }
                try { return "S" + shapeName + ":" + sel.ShapeRange.Count; }
                catch { return ""; }
            }
            catch { return ""; }
        }
        public override bool HasSelectedText()
        {
            try
            {
                var sel = app.ActiveWindow.Selection;
                if (sel == null) { return false; }
                try
                {
                    var tr = sel.TextRange;
                    if (tr.Length > 0 && !string.IsNullOrEmpty(tr.Text)) { return true; }
                }
                catch { }
                try { return sel.ShapeRange != null && sel.ShapeRange.Count > 0; }
                catch { return false; }
            }
            catch { return false; }
        }
        public override bool CopyFormatForPainter()
        {
            try
            {
                var sel = app.ActiveWindow.Selection;
                if (sel == null) { return false; }
                _painterHasText = false;
                _painterHasShape = false;

                // 1) 文本选区：记录字体 / 段落属性
                try
                {
                    var tr = sel.TextRange;
                    if (tr != null && tr.Length > 0)
                    {
                        PptTextFmt f = ReadTextFmt(tr);
                        if (f.Valid) { _painterText = f; _painterHasText = true; }
                    }
                }
                catch { }

                // 2) 形状选区：原生 PickUp（等价"拾取形状格式"：填充/线条/阴影/文字）
                try
                {
                    var sr = sel.ShapeRange;
                    if (sr != null && sr.Count > 0)
                    {
                        sr[1].PickUp();
                        _painterHasShape = true;
                    }
                }
                catch { }

                Connect.Log("PptHost.CopyFormatForPainter: text=" + _painterHasText + " shape=" + _painterHasShape);
                return _painterHasText || _painterHasShape;
            }
            catch (Exception ex) { Connect.Log("PptHost.CopyFormatForPainter failed: " + ex.Message); return false; }
        }
        public override bool PasteFormatForPainter()
        {
            try
            {
                var sel = app.ActiveWindow.Selection;
                if (sel == null) { return false; }
                bool any = false;

                if (_painterHasText)
                {
                    try
                    {
                        var tr = sel.TextRange;
                        if (tr != null) { ApplyTextFmt(tr, _painterText); any = true; }
                    }
                    catch { }
                }
                if (_painterHasShape)
                {
                    try
                    {
                        var sr = sel.ShapeRange;
                        if (sr != null && sr.Count > 0) { sr.Apply(); any = true; }
                    }
                    catch { }
                }
                return any;
            }
            catch (Exception ex) { Connect.Log("PptHost.PasteFormatForPainter failed: " + ex.Message); return false; }
        }
        public override void EndPainter()
        {
            _painterHasText = false;
            _painterHasShape = false;
        }
        // 会话内图片层叠状态：每张在前一张基础上往右下偏移一点（用户指定的层叠模式）
        private float _pptLastLeft = float.MinValue;      // 上一张图位置（MinValue=无图）
        private float _pptLastTop;

        public PptHost(Ppt.Application a) { app = a; Kind = HostKind.PowerPoint; }
        public override Office.CommandBars Bars { get { return app.CommandBars; } }
        public override string AppPath { get { try { return app.Path; } catch { return ""; } } }
        public override string AppVersion { get { try { return Convert.ToString(app.Version); } catch { return ""; } } }

        // 演示里字体挂在 TextRange 上；只选中形状（没进文本）时取不到，抛异常由上层兜住。
        // 取"当前可作用的文本范围"。
        // ⚠️ 演示里点一下文本框选中的是**形状**（ppSelectionShapes），
        //    这时 Selection.TextRange 会抛异常 → 字体字号读成空，
        //    必须再点一下进入文本编辑（ppSelectionText）才有值。
        //    这就是"同一位置要点两次才刷新"的原因。
        //    选中形状时改为读它的文本框，点一次就能取到。
        private Ppt.TextRange SelTextRange()
        {
            try
            {
                var sel = app.ActiveWindow.Selection;
                if (sel == null) { return null; }

                // ⚠️ 不判 Type（WPS 演示的枚举值可能与 PowerPoint 有差异）——
                //    能取到 TextRange 就返回（折叠/文本选区都有效）；
                //    取不到再试形状路径（选中形状时读它的文本框）。
                try
                {
                    var tr = sel.TextRange;
                    if (tr != null) { return tr; }
                }
                catch { }

                try
                {
                    var shape = sel.ShapeRange[1];
                    if (shape.HasTextFrame == Office.MsoTriState.msoTrue)
                    {
                        return shape.TextFrame.TextRange;
                    }
                }
                catch { }

                return null;
            }
            catch { return null; }
        }
        public override string GetFontName()
        {
            try { var tr = SelTextRange(); return tr == null ? "" : Convert.ToString(tr.Font.Name); }
            catch { return ""; }
        }
        public override void SetFontName(string name)
        {
            try
            {
                var tr = SelTextRange();
                if (tr == null) { Fail("请先选中文本框里的文字，再设置字体。"); return; }
                tr.Font.Name = name;
            }
            catch (Exception ex) { Fail("设置字体「" + name + "」失败：\n\n" + ex.Message); }
        }
        public override double GetFontSize()
        {
            try { var tr = SelTextRange(); return tr == null ? 0 : Convert.ToDouble(tr.Font.Size); }
            catch { return 0; }
        }
        public override void SetFontSize(double pt)
        {
            try
            {
                var tr = SelTextRange();
                if (tr == null) { Fail("请先选中文本框里的文字，再设置字号。"); return; }
                tr.Font.Size = (float)pt;
            }
            catch (Exception ex) { Fail("设置字号失败：\n\n" + ex.Message); }
        }
        public override bool IsDirty()
        {
            // PPT：Saved 是 MsoTriState 枚举（不是 bool，Word/Excel 的才是）；
            // msoTrue=-1、msoFalse=0，按 int != 0 判断对非标准返回值也稳健
            try { return ((int)app.ActivePresentation.Saved) != 0; } catch { return false; }
        }

        // 手机会话：锚定当前文本框（Shape）+ 会话起点（文本框内偏移）
        private Ppt.Shape _phoneShape;
        private int _phoneStart;

        public override void ResetPhoneSession()
        {
            _phoneShape = null;
            _phoneStart = -1;
            _pptLastLeft = float.MinValue;   // 会话重置：图片层叠清零
        }

        public override bool PhoneTextOp(int pos, int del, string text, out string newValue)
        {
            newValue = null;
            try
            {
                // 📱 双模型：①TextRange 可访问且非空 → 镜像编辑（TextRange.Text 整体替换
                //    回写）；②其它 → 锚定 Shape 的字符偏移追加。⚠️ 不判 Type（WPS 演示的
                //    枚举值可能有差异），与探测侧判定一致。
                dynamic sel = app.ActiveWindow.Selection;
                string selText = null;
                try
                {
                    string t0 = (Convert.ToString(sel.TextRange.Text) ?? "").TrimEnd('\r');
                    if (t0.Length > 0) { selText = t0; }
                }
                catch { }
                if (selText != null)
                {
                    {
                        string cur = selText;
                        int at = Math.Min(pos, cur.Length);
                        if (del > 0)
                        {
                            int d = Math.Min(del, cur.Length - at);
                            if (d > 0) { cur = cur.Remove(at, d); }
                        }
                        if (!string.IsNullOrEmpty(text)) { cur = cur.Insert(Math.Min(at, cur.Length), text); }
                        sel.TextRange.Text = cur;                    // 整体替换选区文本
                        newValue = cur;                              // 回传新内容（手机镜像对齐）
                        return true;
                    }
                }
                // ⚠️ 锚点模型直接在「UI 光标处」操作，不用 pos 计算轴：
                //    对象模型插入后 UI 光标自动后移，pos 再累计会双重叠加导致跑偏。
                // 插入：折叠 TextRange.Text 赋值 = 插入到光标处；
                // 删除：删光标前的 del 个字符（需要 Shape 定位文本流）。
                if (!string.IsNullOrEmpty(text))
                {
                    var tr1 = SelTextRange();
                    if (tr1 == null) { return false; }
                    tr1.Text = text;                     // 插入到光标处（UI 光标随后移动）
                    return true;
                }
                if (del > 0)
                {
                    var tr2 = SelTextRange();
                    if (tr2 == null) { return false; }
                    Ppt.Shape shape = null;
                    try { shape = tr2.Parent as Ppt.Shape; } catch { }
                    if (shape == null)
                    {
                        try { shape = sel.ShapeRange[1] as Ppt.Shape; } catch { }
                    }
                    if (shape == null) { return true; }
                    var full = shape.TextFrame.TextRange;
                    int cursorPos = tr2.Start - full.Start;              // 光标在文本框内偏移
                    int d = Math.Min(del, cursorPos);
                    if (d > 0) { full.Characters(cursorPos - d + 1, d).Delete(); }   // 删光标前 d 字符
                    return true;
                }
                return true;
            }
            catch (Exception ex) { Connect.Log("PhoneTextOp(ppt) failed: " + ex.Message); ResetPhoneSession(); return false; }
        }
        public override bool InsertImage(string imagePath)
        {
            try
            {
                // 📱 会话内图片接龙：首图锚定光标所在文本框右侧（⚠️ PowerPoint 的
                //    AddPicture 不支持 -1 居中——-1 是字面坐标，图片会跑到幻灯片外）；
                //    后续横向排开，超宽回卷下一行。
                float left, top;
                float slideW = 720f, slideH = 540f;
                try { slideW = app.ActivePresentation.PageSetup.SlideWidth; slideH = app.ActivePresentation.PageSetup.SlideHeight; } catch { }
                bool chain = (_pptLastLeft != float.MinValue);
                // 图片尺寸（AddPicture 前读文件，高度钳制到幻灯片 90%——竖长图不外溢）
                float w = 300f, h = 225f;
                try
                {
                    using (System.Drawing.Image im = System.Drawing.Image.FromFile(imagePath))
                    {
                        w = im.Width * 0.75f;
                        h = im.Height * 0.75f;
                        if (w > 400f) { h = h * 400f / w; w = 400f; }
                        float maxH = slideH * 0.9f;
                        if (h > maxH) { w = w * maxH / h; h = maxH; }
                    }
                }
                catch { }
                if (!chain)
                {
                    // 首图：光标所在文本框右侧；无文本框/超宽 → 幻灯片居中
                    left = (slideW - w) / 2f; top = (slideH - h) / 2f;
                    try
                    {
                        var tr = SelTextRange();
                        var shape = tr == null ? null : tr.Parent as Ppt.Shape;
                        if (shape != null)
                        {
                            float lx = shape.Left + shape.Width + 6f;
                            float ty = shape.Top;
                            if (ty < 0) { ty = 0; }
                            if (ty > slideH - h) { ty = Math.Max(0, slideH - h); }
                            if (lx + w <= slideW) { left = lx; top = ty; }
                        }
                    }
                    catch { }
                }
                else
                {
                    // 层叠：每张往右下角偏移 15pt，钳制到幻灯片内（不外溢）
                    left = _pptLastLeft + 15f;
                    top = _pptLastTop + 15f;
                    if (left + w > slideW) { left = Math.Max(0, slideW - w); }
                    if (top + h > slideH) { top = Math.Max(0, slideH - h); }
                    if (left < 0) { left = 0; }
                    if (top < 0) { top = 0; }
                }
                object miss = System.Reflection.Missing.Value;
                Ppt.Shape sh = app.ActiveWindow.Selection.SlideRange.Shapes.AddPicture(
                    imagePath, Microsoft.Office.Core.MsoTriState.msoFalse,
                    Microsoft.Office.Core.MsoTriState.msoTrue, left, top, w, h);
                try { if (sh.Width > 400) { sh.Height = sh.Height * 400f / sh.Width; sh.Width = 400f; } } catch { }
                if (chain)
                {
                    _pptLastLeft = sh.Left;
                    _pptLastTop = sh.Top;
                }
                else
                {
                    _pptLastLeft = sh.Left;              // 首图实际位置 → 层叠起点
                    _pptLastTop = sh.Top;
                }
                Connect.Log("InsertImage(ppt) ok: chain=" + chain + " left=" + sh.Left + " top=" + sh.Top);
                return true;
            }
            catch (Exception ex) { Connect.Log("InsertImage(ppt) failed: " + ex.Message); return false; }
        }

        public override bool TryGetSelectedAmount(out decimal value)
        {
            value = 0m;
            try
            {
                var tr = SelTextRange();
                return tr != null && Rmb.TryParse(tr.Text, out value);
            }
            catch { return false; }
        }


        // WPS 演示只支持一部分 mso 命令：Bold / Italic / Underline 能用，
        // Align* / Superscript / Subscript / FontColorPicker **都不认**
        // （实测 GetEnabledMso 抛「值不在预期的范围内」、ExecuteMso 抛 E_FAIL）。
        // 这几个改走 COM；返回 true 表示已处理，调用方不再回退到 mso。
        public bool HandleToggle(string tag, bool pressed)
        {
            try
            {
                var tr = SelTextRange();
                if (tr == null) { return true; }   // 没选中文本框时也算已处理，避免回退报错
                switch (tag)
                {
                    case "AlignLeft":    tr.ParagraphFormat.Alignment = Ppt.PpParagraphAlignment.ppAlignLeft; return true;
                    case "AlignCenter":  tr.ParagraphFormat.Alignment = Ppt.PpParagraphAlignment.ppAlignCenter; return true;
                    case "AlignRight":   tr.ParagraphFormat.Alignment = Ppt.PpParagraphAlignment.ppAlignRight; return true;
                    case "AlignJustify": tr.ParagraphFormat.Alignment = Ppt.PpParagraphAlignment.ppAlignJustify; return true;
                    case "Superscript":  tr.Font.Superscript = pressed ? Office.MsoTriState.msoTrue : Office.MsoTriState.msoFalse; return true;
                    case "Subscript":    tr.Font.Subscript   = pressed ? Office.MsoTriState.msoTrue : Office.MsoTriState.msoFalse; return true;
                }
            }
            catch (Exception ex) { Connect.Log("PptHost.HandleToggle(" + tag + ") failed: " + ex.Message); return true; }
            return false;
        }

        // 返回 null = 这个 tag 不归我管（调用方回退到 mso 的 GetPressedMso）
        public bool? GetTogglePressed(string tag)
        {
            try
            {
                var tr = SelTextRange();
                if (tr == null) { return null; }
                switch (tag)
                {
                    case "AlignLeft":    return tr.ParagraphFormat.Alignment == Ppt.PpParagraphAlignment.ppAlignLeft;
                    case "AlignCenter":  return tr.ParagraphFormat.Alignment == Ppt.PpParagraphAlignment.ppAlignCenter;
                    case "AlignRight":   return tr.ParagraphFormat.Alignment == Ppt.PpParagraphAlignment.ppAlignRight;
                    case "AlignJustify": return tr.ParagraphFormat.Alignment == Ppt.PpParagraphAlignment.ppAlignJustify;
                    case "Superscript":  return tr.Font.Superscript == Office.MsoTriState.msoTrue;
                    case "Subscript":    return tr.Font.Subscript == Office.MsoTriState.msoTrue;
                }
            }
            catch { }
            return null;
        }

        // 字体颜色（色板用）
        public bool SetFontColorRgb(int rgb)
        {
            try
            {
                var tr = SelTextRange();
                if (tr == null) { Fail("请先选中文本框里的文字。"); return false; }
                tr.Font.Color.RGB = rgb;
                return true;
            }
            catch (Exception ex) { Connect.Log("PptHost.SetFontColorRgb failed: " + ex.Message); return false; }
        }

        public override void AppendCapitalAmount(string text)
        {
            Defer.Run(() =>
            {
                try
                {
                    var tr = SelTextRange();
                    if (tr == null) { Fail("请先选中文本框里的文字。"); return; }
                    tr.InsertAfter(" " + text);
                    Connect.Log("AppendCapitalAmount(ppt) ok: " + text);
                }
                catch (Exception ex) { Connect.Log("AppendCapitalAmount(ppt) failed: " + ex.Message); }
            }, 220);
        }

        // 符号插到光标处。
        // 文本框处于编辑态时**模拟键盘输入**（可撤销、插在光标处；延后到焦点回到文档再敲）；
        // 只选中形状（未进编辑态）时宿主不允许写入，给出提示——与旧版行为一致。
        public override void InsertSymbol(string s)
        {
            bool textEditing = false;
            try
            {
                Ppt.Selection sel = app.ActiveWindow.Selection;
                textEditing = (sel != null && sel.Type == Ppt.PpSelectionType.ppSelectionText);
            }
            catch (Exception e1) { Connect.Log("ppt selection check failed: " + e1.Message); }

            if (textEditing)
            {
                // 同样是"注入按键"：必须从**非 UI 线程**、在我们的回调返回之后注入，
                // 否则会被宿主丢弃（见 Typing.Defer 的说明）。
                Defer.TypeOnPool(() =>
                {
                    Typing.TypeUnicode(s);
                    Connect.Log("InsertSymbol(ppt typed) ok: " + s);
                }, 150);
                return;
            }

            // 兜底：程序写入（本路径不可撤销）
            try
            {
                app.ActiveWindow.Selection.TextRange.InsertAfter(s);
                Connect.Log("InsertSymbol(ppt/InsertAfter) ok: " + s);
                return;
            }
            catch { }

            Fail("插入符号失败。\r\n\r\n演示文稿需要先**双击进入文本框**、把光标放到要插入的位置，再点符号。");
        }

        public override void HookEvents(Action cb)
        {
            // 只挂 WindowSelectionChange：VBA 版实测 PPT 同时声明
            // WindowSelectionChange + WindowActivate 会让工程编译失败。
            // ⚠️ 不再静默 catch —— 演示这边一直靠 150ms 轮询刷新，
            //    真正原因可能就是这个事件压根没挂上/没触发，必须查清。
            try
            {
                app.WindowSelectionChange += (sel) =>
                {
                    Connect.Log("事件: Ppt WindowSelectionChange 触发");
                    cb();
                };
                Connect.Log("HookEvents(Ppt): WindowSelectionChange 挂载成功");
            }
            catch (Exception ex)
            {
                Connect.Log("HookEvents(Ppt): WindowSelectionChange 挂载失败: " + ex.Message);
            }
        }
    }
}
