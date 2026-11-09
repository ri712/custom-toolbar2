// =====================================================================
// 「手机扫码输入」：局域网 HTTP 服务 + 二维码弹窗
// 依赖 QRCoder.dll（MIT，net40 预编译，随部署包「依赖」分发）
// 流程：点击按钮 → 启动 TcpListener（手写极简 HTTP，无 ACL 权限问题）→
//       弹窗显示局域网 URL 与二维码 → 手机扫码 → textarea 输入 → POST /send
//       → Connect 轮询取走 PendingText → 模拟键盘输入插入光标处
// 语法：C# 5（Framework64 csc 编译器，避免 pattern matching / 插值字符串等）
// =====================================================================
using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Drawing;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using QRCoder;

namespace CustomToolbar2
{
    internal static class PhoneInput
    {
        private static TcpListener _listener;
        private static Thread _thread;
        private static volatile bool _running;
        private static int _port;
        private static string _token;
        private static string _accent;
        private static PhoneInputForm _form;

        // 待执行操作：HTTP 线程入队 → Connect 主线程 150ms 轮询取走执行
        internal sealed class PhoneOp
        {
            public string Text;          // null = 退格操作
            public int Backspaces;
            public int Seq;              // 手机端发起时的选区代数（过期则丢弃）
        }

        private static readonly object _opLock = new object();
        private static readonly Queue<PhoneOp> _ops = new Queue<PhoneOp>();

        // 选区代数：宿主选区/光标变化事件（用户键盘/鼠标移动）时递增；
        // 手机端轮询 /state 发现 seq 变化即清空输入框；过期的 op 直接丢弃。
        private static int _selectionSeq;
        private static int _suppressBumpUntilTick;

        internal static int SelectionSeq
        {
            get { return System.Threading.Interlocked.CompareExchange(ref _selectionSeq, 0, 0); }
        }

        internal static void BumpSelectionSeq()
        {
            // 模拟输入本身也会触发选区事件 —— 抑制窗内（刚执行完手机插入）不递增
            if (Environment.TickCount - _suppressBumpUntilTick < 0) { return; }
            System.Threading.Interlocked.Increment(ref _selectionSeq);
        }

        internal static void SuppressBump(int ms)
        {
            _suppressBumpUntilTick = Environment.TickCount + ms;
        }

        private static void EnqueueOp(PhoneOp op, int phoneSeq)
        {
            // 手机 seq 与 PC 当前不一致 = 用户已在电脑上移动过光标 → 丢弃
            if (phoneSeq != SelectionSeq) { return; }
            op.Seq = SelectionSeq;
            lock (_opLock) { _ops.Enqueue(op); }
        }

        // 主线程：取走全部待执行操作
        internal static List<PhoneOp> TakeOps()
        {
            lock (_opLock)
            {
                if (_ops.Count == 0) { return null; }
                List<PhoneOp> list = new List<PhoneOp>(_ops);
                _ops.Clear();
                return list;
            }
        }

        public static string GetLocalIPv4()
        {
            try
            {
                using (Socket s = new Socket(AddressFamily.InterNetwork, SocketType.Dgram, 0))
                {
                    s.Connect("8.8.8.8", 65530);           // 不出网，只为路由选源地址
                    IPEndPoint ep = s.LocalEndPoint as IPEndPoint;
                    if (ep != null) { return ep.Address.ToString(); }
                }
            }
            catch { }
            try
            {
                foreach (System.Net.NetworkInformation.NetworkInterface ni in
                    System.Net.NetworkInformation.NetworkInterface.GetAllNetworkInterfaces())
                {
                    if (ni.OperationalStatus != System.Net.NetworkInformation.OperationalStatus.Up) { continue; }
                    if (ni.NetworkInterfaceType == System.Net.NetworkInformation.NetworkInterfaceType.Loopback) { continue; }
                    foreach (System.Net.NetworkInformation.UnicastIPAddressInformation ua in ni.GetIPProperties().UnicastAddresses)
                    {
                        if (ua.Address.AddressFamily == AddressFamily.InterNetwork && !IPAddress.IsLoopback(ua.Address))
                        {
                            return ua.Address.ToString();
                        }
                    }
                }
            }
            catch { }
            return "127.0.0.1";
        }

        // 启动服务并显示弹窗；返回 null=成功，否则为失败原因文本
        public static string Start(string accent)
        {
            try
            {
                if (_running) { ActivateForm(); return null; }
                _accent = accent;
                _token = Guid.NewGuid().ToString("N").Substring(0, 8);
                _port = 0;
                for (int p = 23456; p < 23476; p++)
                {
                    try
                    {
                        _listener = new TcpListener(IPAddress.Any, p);
                        _listener.Start();
                        _port = p;
                        break;
                    }
                    catch { }
                }
                if (_port == 0) { return "23456~23475 端口全部被占用，无法启动服务"; }
                string ip = GetLocalIPv4();
                string url = "http://" + ip + ":" + _port + "/?t=" + _token;

                Bitmap qr;
                using (QRCodeGenerator gen = new QRCodeGenerator())
                {
                    using (QRCodeData data = gen.CreateQrCode(url, QRCodeGenerator.ECCLevel.M))
                    {
                        qr = RenderQr(data.ModuleMatrix, 6);
                    }
                }

                _running = true;
                _thread = new Thread(AcceptLoop);
                _thread.IsBackground = true;
                _thread.Start();
                BindForm(new PhoneInputForm(ip, _port, _token, _accent, qr));
                _form.Show();
                return null;
            }
            catch (Exception ex) { return ex.Message; }
        }

        // QRCoder 的 ModuleMatrix（List<BitArray>，不含安静区）→ 白底黑块 Bitmap
        private static Bitmap RenderQr(List<System.Collections.BitArray> matrix, int scale)
        {
            int n = matrix.Count;
            int quiet = 4;
            Bitmap bmp = new Bitmap((n + quiet * 2) * scale, (n + quiet * 2) * scale);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.White);
                using (Brush b = new SolidBrush(Color.Black))
                {
                    for (int y = 0; y < n; y++)
                    {
                        for (int x = 0; x < n; x++)
                        {
                            if (matrix[y][x])
                            {
                                g.FillRectangle(b, (x + quiet) * scale, (y + quiet) * scale, scale, scale);
                            }
                        }
                    }
                }
            }
            return bmp;
        }

        // 插入前把宿主主窗口拉到前台（SendInput 打向前台窗口的焦点位置）
        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        internal static void BringHostToFront()
        {
            try
            {
                IntPtr h = System.Diagnostics.Process.GetCurrentProcess().MainWindowHandle;
                if (h != IntPtr.Zero) { SetForegroundWindow(h); }
            }
            catch { }
        }

        public static void Stop()
        {
            _running = false;
            try { _listener.Stop(); } catch { }
        }

        internal static string GetUrl(string ip)
        {
            return "http://" + ip + ":" + _port + "/?t=" + _token;
        }
        internal static string GetAccent() { return _accent; }

        private static void AcceptLoop()
        {
            while (_running)
            {
                TcpClient client = null;
                try { client = _listener.AcceptTcpClient(); }
                catch { break; }
                ThreadPool.QueueUserWorkItem(new WaitCallback(HandleClient), client);
            }
        }

        private static void HandleClient(object o)
        {
            TcpClient client = (TcpClient)o;
            try
            {
                client.ReceiveTimeout = 10000;
                using (NetworkStream ns = client.GetStream())
                {
                    string req = ReadAll(ns);
                    string method = "", path = "";
                    int sp = req.IndexOf(' ');
                    if (sp > 0)
                    {
                        method = req.Substring(0, sp);
                        path = req.Substring(sp + 1);
                        int e = path.IndexOf(' ');
                        if (e > 0) { path = path.Substring(0, e); }
                    }
                    if (path.IndexOf("t=" + _token) < 0)
                    {
                        WriteResponse(ns, 403, "Forbidden", "text/plain; charset=utf-8", "invalid link");
                        return;
                    }
                    if (method == "POST")
                    {
                        // /type?t=token：body 形如 t=<urlencoded文本>&s=<seq>（实时输入）
                        //              或 d=<退格数>&s=<seq>（手机退格键）
                        int cl = 0;
                        string[] lines = req.Split('\n');
                        foreach (string l in lines)
                        {
                            if (l.ToLower().StartsWith("content-length:"))
                            {
                                int.TryParse(l.Substring(15).Trim(), out cl);
                            }
                        }
                        string body = "";
                        if (cl > 0 && cl < 200000)
                        {
                            int headEnd = req.IndexOf("\r\n\r\n");
                            int already = req.Length - (headEnd + 4);
                            byte[] buf = new byte[cl];
                            int got = already > 0 ? Math.Min(already, cl) : 0;
                            if (headEnd >= 0 && already > 0)
                            {
                                string tail = req.Substring(headEnd + 4);
                                byte[] tb = Encoding.UTF8.GetBytes(tail);
                                Array.Copy(tb, buf, Math.Min(tb.Length, cl));
                            }
                            while (got < cl)
                            {
                                int r = ns.Read(buf, got, cl - got);
                                if (r <= 0) { break; }
                                got += r;
                            }
                            body = Encoding.UTF8.GetString(buf, 0, got);
                        }
                        int phoneSeq = 0;
                        int.TryParse(ExtractFormValue(body, "s"), out phoneSeq);
                        int dels = 0;
                        int.TryParse(ExtractFormValue(body, "d"), out dels);
                        if (dels > 0)
                        {
                            EnqueueOp(new PhoneOp { Backspaces = dels }, phoneSeq);
                        }
                        else
                        {
                            string text = UrlDecode(ExtractFormValue(body, "t"));
                            if (text.Length > 0)
                            {
                                EnqueueOp(new PhoneOp { Text = text }, phoneSeq);
                            }
                        }
                        // XHR 请求不导航，响应体无意义
                        WriteResponse(ns, 200, "OK", "text/plain; charset=utf-8", "ok");
                    }
                    else if (path.IndexOf("/state") == 0)
                    {
                        // 手机轮询选区代数：seq 变了 → 手机清空输入框
                        WriteResponse(ns, 200, "OK", "text/plain; charset=utf-8", "seq=" + SelectionSeq);
                    }
                    else
                    {
                        HideFormThreadSafe();                   // 手机扫码打开页面后隐藏电脑端二维码窗口
                        WriteResponse(ns, 200, "OK", "text/html; charset=utf-8", BuildPage());
                    }
                }
            }
            catch { }
            finally
            {
                try { client.Close(); } catch { }
            }
        }

        // 极简 HTTP 读取：读到头结束 + Content-Length body
        private static string ReadAll(NetworkStream ns)
        {
            byte[] buf = new byte[65536];
            int total = 0;
            while (total < buf.Length)
            {
                int r = ns.Read(buf, total, buf.Length - total);
                if (r <= 0) { break; }
                total += r;
                string soFar = Encoding.UTF8.GetString(buf, 0, total);
                int hEnd = soFar.IndexOf("\r\n\r\n");
                if (hEnd > 0)
                {
                    int cl = 0;
                    string[] ls = soFar.Substring(0, hEnd).Split('\n');
                    foreach (string l in ls)
                    {
                        if (l.ToLower().StartsWith("content-length:")) { int.TryParse(l.Substring(15).Trim(), out cl); }
                    }
                    if (total >= hEnd + 4 + cl) { break; }
                }
            }
            return Encoding.UTF8.GetString(buf, 0, total);
        }

        private static string ExtractFormValue(string body, string key)
        {
            if (body == null) { return ""; }
            string k = key + "=";
            int p = body.IndexOf(k);
            if (p < 0) { return ""; }
            p += k.Length;
            int e = body.IndexOf('&', p);
            if (e < 0) { e = body.Length; }
            return body.Substring(p, e - p);
        }

        private static string UrlDecode(string s)
        {
            if (string.IsNullOrEmpty(s)) { return ""; }
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '+') { sb.Append(' '); continue; }
                if (c == '%' && i + 2 < s.Length)
                {
                    int hi = HexVal(s[i + 1]);
                    int lo = HexVal(s[i + 2]);
                    if (hi >= 0 && lo >= 0)
                    {
                        sb.Append((char)((hi << 4) | lo));
                        i += 2;
                        continue;
                    }
                }
                sb.Append(c);
            }
            // UTF-8 多字节还原：字符实际是字节流（0-255），重解为 UTF-8 文本
            try
            {
                byte[] raw = new byte[sb.Length];
                for (int i = 0; i < sb.Length; i++) { raw[i] = (byte)sb[i]; }
                return Encoding.UTF8.GetString(raw);
            }
            catch { return sb.ToString(); }
        }

        private static int HexVal(char c)
        {
            if (c >= '0' && c <= '9') { return c - '0'; }
            if (c >= 'a' && c <= 'f') { return 10 + c - 'a'; }
            if (c >= 'A' && c <= 'F') { return 10 + c - 'A'; }
            return -1;
        }

        private static string BuildPage()
        {
            // 实时输入 JS：input/composition 事件 → 计算增量（新增文本/退格数）→ 串行队列
            // POST /type；每 400ms 轮询 /state，PC 端选区代数变化 → 清空输入框（会话结束）
            return "<!DOCTYPE html><html><head><meta charset=\"utf-8\">" +
                "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">" +
                "<style>body{font-family:sans-serif;margin:14px;background:#f6f6f6}" +
                "textarea{width:100%;height:170px;font-size:16px;box-sizing:border-box}" +
                "h3{margin:10px 0;color:#333}small{color:#888}</style></head><body>" +
                "<h3>输入文字（实时插入光标处）</h3>" +
                "<textarea id=\"ta\" placeholder=\"在这里打字，电脑端同步出现…\"></textarea>" +
                "<small>电脑上移动光标后，这里会自动清空并切换到新位置</small>" +
                "<script>" +
                "var token=\"" + _token + "\";var seq=" + SelectionSeq + ";var last=\"\";" +
                "var composing=false;var queue=[];var sending=false;" +
                "var ta=document.getElementById(\"ta\");" +
                "function pump(){if(sending||queue.length===0)return;sending=true;" +
                "var b=queue.shift();var x=new XMLHttpRequest();" +
                "x.open(\"POST\",\"/type?t=\"+token,true);" +
                "x.onload=x.onerror=function(){sending=false;pump();};x.send(b);}" +
                "function enqueue(b){queue.push(b);pump();}" +
                "function handleInput(){var cur=ta.value;var common=0;var mx=Math.min(last.length,cur.length);" +
                "while(common<mx&&last.charCodeAt(common)===cur.charCodeAt(common))common++;" +
                "var dels=last.length-common;var added=cur.substring(common);last=cur;" +
                "if(dels>0)enqueue(\"d=\"+dels+\"&s=\"+seq);" +
                "if(added)enqueue(\"t=\"+encodeURIComponent(added)+\"&s=\"+seq);}" +
                "ta.addEventListener(\"compositionstart\",function(){composing=true;});" +
                "ta.addEventListener(\"compositionend\",function(){composing=false;handleInput();});" +
                "ta.addEventListener(\"input\",function(){if(!composing)handleInput();});" +
                "setInterval(function(){var x=new XMLHttpRequest();" +
                "x.open(\"GET\",\"/state?t=\"+token,true);" +
                "x.onload=function(){var m=x.responseText.split(\"=\");" +
                "if(m[0]===\"seq\"){var s=parseInt(m[1],10);" +
                "if(s!==seq){seq=s;ta.value=\"\";last=\"\";queue=[];}}};x.send();},400);" +
                "</script></body></html>";
        }

        private static void WriteResponse(NetworkStream ns, int code, string reason, string ctype, string body)
        {
            byte[] data = Encoding.UTF8.GetBytes(body);
            string head = "HTTP/1.1 " + code + " " + reason + "\r\n" +
                "Content-Type: " + ctype + "\r\n" +
                "Content-Length: " + data.Length + "\r\n" +
                "Connection: close\r\n\r\n";
            byte[] hb = Encoding.UTF8.GetBytes(head);
            ns.Write(hb, 0, hb.Length);
            ns.Write(data, 0, data.Length);
        }

        internal static void ActivateForm()
        {
            PhoneInputForm f = _form;
            if (f != null && !f.IsDisposed)
            {
                try
                {
                    if (!f.Visible) { f.Show(); } else { f.Activate(); }
                }
                catch { }
            }
        }

        // 手机扫码打开网页后隐藏二维码窗口（HTTP 线程 → BeginInvoke 到主线程）
        internal static void HideFormThreadSafe()
        {
            PhoneInputForm f = _form;
            if (f != null && !f.IsDisposed && f.Visible)
            {
                try
                {
                    f.BeginInvoke((MethodInvoker)delegate() { f.Hide(); });
                }
                catch { }
            }
        }
        internal static void BindForm(PhoneInputForm f) { _form = f; }
    }

    // 二维码弹窗（非模态）
    internal sealed class PhoneInputForm : Form
    {
        private readonly Label _urlLabel;

        public PhoneInputForm(string ip, int port, string token, string accent, Bitmap qr)
        {
            Text = "手机扫码输入";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(360, 430);

            Label tip = new Label();
            tip.Text = "用手机扫码，或手动输入网址";
            tip.SetBounds(16, 12, 328, 20);
            Controls.Add(tip);

            PictureBox pb = new PictureBox();
            pb.Image = qr;
            pb.SizeMode = PictureBoxSizeMode.Zoom;
            pb.SetBounds(60, 36, 240, 240);
            Controls.Add(pb);

            _urlLabel = new Label();
            _urlLabel.Text = "http://" + ip + ":" + port + "/?t=" + token;
            _urlLabel.Font = new Font(FontFamily.GenericMonospace, 9f);
            _urlLabel.SetBounds(16, 286, 328, 40);
            Controls.Add(_urlLabel);

            Button closeBtn = new Button();
            closeBtn.Text = "关闭并停止服务";
            closeBtn.SetBounds(16, 350, 328, 36);
            closeBtn.Click += new EventHandler(delegate(object s, EventArgs e) { Close(); });
            Controls.Add(closeBtn);

            FormClosing += new FormClosingEventHandler(delegate(object s, FormClosingEventArgs e)
            {
                PhoneInput.Stop();
            });
        }
    }
}
