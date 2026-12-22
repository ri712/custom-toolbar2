// 把文本"像用户敲键盘一样"送进宿主。
//
// 为什么需要它：往 Excel 单元格 / PPT 文本框里**写对象模型**（Range.Value2、
// TextRange.InsertAfter）属于"程序写入"——宿主的撤销栈只记用户操作，于是这类写入
// **不可撤销，而且会把之前的撤销历史一起清掉**（用户实测报告）。
// 改成模拟键盘输入后，它就是一个真正的用户编辑：可 Ctrl+Z、也不影响历史。
//
// 不用 System.Windows.Forms.SendKeys：它按**当前键盘布局**发键，`㎡`、`φ`、`，`
// 这类字符在多数布局下敲不出来。这里用 SendInput + KEYEVENTF_UNICODE，直接送 Unicode 码位，
// 与输入法/布局无关。

using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace CustomToolbar2
{
    internal static class Typing
    {
        internal const uint INPUT_KEYBOARD = 1;
        internal const uint KEYEVENTF_KEYUP = 0x0002;
        internal const uint KEYEVENTF_UNICODE = 0x0004;

        [StructLayout(LayoutKind.Sequential)]
        internal struct KEYBDINPUT
        {
            public ushort wVk;
            public ushort wScan;
            public uint dwFlags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        internal struct MOUSEINPUT
        {
            public int dx;
            public int dy;
            public uint mouseData;
            public uint dwFlags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        internal struct HARDWAREINPUT
        {
            public uint uMsg;
            public ushort wParamL;
            public ushort wParamH;
        }

        [StructLayout(LayoutKind.Explicit)]
        internal struct InputUnion
        {
            [FieldOffset(0)] public MOUSEINPUT mi;
            [FieldOffset(0)] public KEYBDINPUT ki;
            [FieldOffset(0)] public HARDWAREINPUT hi;
        }

        [StructLayout(LayoutKind.Sequential)]
        internal struct INPUT
        {
            public uint type;
            public InputUnion u;
        }

        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint SendInput(uint nInputs, INPUT[] pInputs, int cbSize);

        private static void Send(INPUT[] inputs)
        {
            if (inputs == null || inputs.Length == 0) { return; }
            uint sent = SendInput((uint)inputs.Length, inputs, Marshal.SizeOf(typeof(INPUT)));
            if (sent != inputs.Length)
            {
                Connect.Log("SendInput: injected " + sent + "/" + inputs.Length + " err=" + Marshal.GetLastWin32Error());
            }
            System.Threading.Thread.Sleep(15);
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern IntPtr GetFocus();

        [DllImport("user32.dll")]
        private static extern IntPtr SetFocus(IntPtr hWnd);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr child, string cls, string title);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern int GetClassName(IntPtr hWnd, System.Text.StringBuilder s, int max);

        public static string ClassOf(IntPtr h)
        {
            if (h == IntPtr.Zero) { return "(null)"; }
            var sb = new System.Text.StringBuilder(256);
            GetClassName(h, sb, 256);
            return sb.ToString();
        }

        public static string FocusInfo()
        {
            IntPtr fg = GetForegroundWindow();
            IntPtr me = System.Diagnostics.Process.GetCurrentProcess().MainWindowHandle;
            return "fg=0x" + fg.ToInt64().ToString("X") + " host=0x" + me.ToInt64().ToString("X") +
                   " same=" + (fg == me) + " focusedClass=" + ClassOf(GetFocus());
        }

        /// <summary>
        /// 把键盘焦点移到工作表网格上（功能区点击后焦点会留在功能区，导致模拟按键落空）。
        /// 我们在宿主 UI 线程上，所以 SetFocus 对宿主自己的窗口有效。
        /// </summary>
        public static bool TryFocusGrid()
        {
            IntPtr before = GetFocus();
            IntPtr main = System.Diagnostics.Process.GetCurrentProcess().MainWindowHandle;
            IntPtr desk = FindWindowEx(main, IntPtr.Zero, "XLDESK", null);
            IntPtr grid = desk != IntPtr.Zero ? FindWindowEx(desk, IntPtr.Zero, "EXCEL7", null) : IntPtr.Zero;
            if (grid == IntPtr.Zero) { grid = FindWindowEx(main, IntPtr.Zero, "EXCEL7", null); }
            if (grid == IntPtr.Zero) { return false; }
            SetFocus(grid);
            System.Threading.Thread.Sleep(80);
            IntPtr after = GetFocus();
            return after != before;
        }

        /// <summary>按一个虚拟键（如 F2 = 0x71、Enter = 0x0D）。</summary>
        public static void PressVirtualKey(ushort vk)
        {
            var inputs = new INPUT[2];
            inputs[0].type = INPUT_KEYBOARD;
            inputs[0].u.ki.wVk = vk;
            inputs[1].type = INPUT_KEYBOARD;
            inputs[1].u.ki.wVk = vk;
            inputs[1].u.ki.dwFlags = KEYEVENTF_KEYUP;
            Send(inputs);
        }

        /// <summary>按组合键（如 Ctrl+V = 0x11 + 0x56）：修饰键按下→键按下→键抬起→修饰键抬起，一次 SendInput 原子注入。</summary>
        public static void PressCombo(ushort modVk, ushort keyVk)
        {
            var inputs = new INPUT[4];
            inputs[0].type = INPUT_KEYBOARD;
            inputs[0].u.ki.wVk = modVk;                    // 修饰键按下
            inputs[1].type = INPUT_KEYBOARD;
            inputs[1].u.ki.wVk = keyVk;                    // 键按下
            inputs[2].type = INPUT_KEYBOARD;
            inputs[2].u.ki.wVk = keyVk;
            inputs[2].u.ki.dwFlags = KEYEVENTF_KEYUP;      // 键抬起
            inputs[3].type = INPUT_KEYBOARD;
            inputs[3].u.ki.wVk = modVk;
            inputs[3].u.ki.dwFlags = KEYEVENTF_KEYUP;      // 修饰键抬起
            Send(inputs);
        }

        /// <summary>按双修饰键组合（如 Ctrl+Shift+C = 0x11+0x10+0x43），整批一次 SendInput 原子注入。</summary>
        public static void PressCombo2(ushort mod1, ushort mod2, ushort keyVk)
        {
            var inputs = new INPUT[6];
            inputs[0].type = INPUT_KEYBOARD; inputs[0].u.ki.wVk = mod1;   // Ctrl down
            inputs[1].type = INPUT_KEYBOARD; inputs[1].u.ki.wVk = mod2;   // Shift down
            inputs[2].type = INPUT_KEYBOARD; inputs[2].u.ki.wVk = keyVk;  // key down
            inputs[3].type = INPUT_KEYBOARD; inputs[3].u.ki.wVk = keyVk; inputs[3].u.ki.dwFlags = KEYEVENTF_KEYUP;
            inputs[4].type = INPUT_KEYBOARD; inputs[4].u.ki.wVk = mod2; inputs[4].u.ki.dwFlags = KEYEVENTF_KEYUP;
            inputs[5].type = INPUT_KEYBOARD; inputs[5].u.ki.wVk = mod1; inputs[5].u.ki.dwFlags = KEYEVENTF_KEYUP;
            Send(inputs);
        }


        /// <summary>按 Unicode 码位"敲"出整段文本（代理对也支持）。整批一次 SendInput。</summary>
        public static void TypeUnicode(string text)
        {
            if (string.IsNullOrEmpty(text)) { return; }
            List<INPUT> list = new List<INPUT>();
            AppendUnicodeText(list, text);
            SendList(list);
        }

        // ---- 批量注入 API（2026-11-09，手机实时输入用）：----
        // 把整批按键/文本构造成一个 INPUT 列表后**一次** SendInput 原子注入。
        // 逐键调用 SendInput（中间夹着宿主处理）会被宿主丢弃 —— 快速删除漏删的根因。
        internal static void AppendVirtualKey(List<INPUT> list, ushort vk)
        {
            INPUT down = new INPUT();
            down.type = INPUT_KEYBOARD;
            down.u.ki.wVk = vk;
            list.Add(down);
            INPUT up = new INPUT();
            up.type = INPUT_KEYBOARD;
            up.u.ki.wVk = vk;
            up.u.ki.dwFlags = KEYEVENTF_KEYUP;
            list.Add(up);
        }

        internal static void AppendUnicodeText(List<INPUT> list, string text)
        {
            if (string.IsNullOrEmpty(text)) { return; }
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == '\r') { AppendVirtualKey(list, 0x0D); continue; }
                if (ch == '\n') { continue; }
                if (ch == '\t') { AppendVirtualKey(list, 0x09); continue; }

                ushort scan;
                if (char.IsHighSurrogate(ch) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                {
                    int cp = char.ConvertToUtf32(ch, text[i + 1]);
                    scan = (ushort)cp;
                    i++;
                }
                else
                {
                    scan = ch;
                }

                INPUT down = new INPUT();
                down.type = INPUT_KEYBOARD;
                down.u.ki.wScan = scan;
                down.u.ki.dwFlags = KEYEVENTF_UNICODE;
                list.Add(down);
                INPUT up = new INPUT();
                up.type = INPUT_KEYBOARD;
                up.u.ki.wScan = scan;
                up.u.ki.dwFlags = KEYEVENTF_UNICODE | KEYEVENTF_KEYUP;
                list.Add(up);
            }
        }

        internal static void SendList(List<INPUT> list)
        {
            if (list == null || list.Count == 0) { return; }
            // 分块发送：一次性注入大量事件（长按退格可达上百个 INPUT）时，
            // 低级键盘钩子链（输入法/安全软件）可能因处理超时丢弃事件 —— 漏删。
            // 每块 ~12 键，块间 Sleep 20ms 让钩子和宿主消化。
            int chunk = 24;                                    // 12 个按键（down+up）
            for (int i = 0; i < list.Count; i += chunk)
            {
                int n = Math.Min(chunk, list.Count - i);
                INPUT[] arr = new INPUT[n];
                list.CopyTo(i, arr, 0, n);
                Send(arr);
                if (i + n < list.Count) { System.Threading.Thread.Sleep(20); }
            }
        }
    }

    /// <summary>
    /// 在**线程池线程**上延后执行一段（只做输入注入、绝不碰 COM）的代码。
    /// 为什么不能用 UI 线程的 Timer：宿主在自己的命令处理期间会丢弃合成按键，
    /// 必须等我们的回调返回、宿主空闲下来、并且从一个非 UI 线程注入，按键才生效。
    /// </summary>
    internal static class Defer
    {
        public static void Run(Action action, int ms)
        {
            var timer = new System.Windows.Forms.Timer();
            timer.Interval = ms < 50 ? 50 : ms;
            timer.Tick += (s, e) =>
            {
                timer.Stop();
                try { action(); }
                catch (Exception ex) { Connect.Log("deferred action failed: " + ex.Message); }
                finally { try { timer.Dispose(); } catch { } }
            };
            timer.Start();
        }

        /// <summary>在线程池线程上延后注入输入（不要在里面访问宿主对象模型）。</summary>
        public static void TypeOnPool(Action action, int delayMs)
        {
            System.Threading.ThreadPool.QueueUserWorkItem(_ =>
            {
                try
                {
                    System.Threading.Thread.Sleep(delayMs < 50 ? 50 : delayMs);
                    action();
                }
                catch (Exception ex) { Connect.Log("pool input failed: " + ex.Message); }
            });
        }
    }
}
