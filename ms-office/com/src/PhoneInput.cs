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
        // Excel 当前选中（单格）的内容：null = 多格/未探测（手机清空）；"" = 单格为空
        internal static volatile string CellText;
        // Excel 多格/无法定位时锁定：手机输入框禁用 + PC 丢弃文字操作
        internal static volatile bool CellLocked;

        internal sealed class PhoneOp
        {
            public int Del;           // 退格数（删除会话流中 Pos..Pos+Del 的字符）
            public string Insert;     // 插入文本（null/空 = 无插入）
            public int Pos;           // 会话文本流中的变更位置
            public bool MoveOnly;     // 仅移动虚拟光标（手机端点击定位）
            public string ImagePath;  // 非空 = 插入本地图片文件
            public int Seq;           // 手机端发起时的选区代数（过期则丢弃）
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

        // 抑制窗口是否生效（probe 用：模拟编辑的 Enter 下移/回位期间，addr 瞬时变化不触发换格重置）
        internal static bool IsSuppressActive
        {
            get { return Environment.TickCount - _suppressBumpUntilTick < 0; }
        }

        private static void EnqueueOp(PhoneOp op, int phoneSeq)
        {
            // 注意：这里**不做** seq 过期丢弃 —— 快速连续删除时，模拟退格引发的宿主
            // 选区事件会陆续递增 seq，若按 seq 丢弃会导致队列中后续 op 被误杀（漏删）。
            // 「电脑上移动光标后清空」由手机端轮询 /state 的 seq 机制独立保证。
            op.Seq = phoneSeq;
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

        private static Point _anchor = new Point(-1, -1);   // 点击工具栏按钮时的鼠标位置

        // 启动服务并显示弹窗；返回 null=成功，否则为失败原因文本
        public static string Start(string accent)
        {
            try
            {
                if (_running)
                {
                    // 服务常驻，但每次点按钮换 token → 地址随机变更（用户要求）
                    _token = Guid.NewGuid().ToString("N").Substring(0, 8);
                    string ip2 = GetLocalIPv4();
                    string url2 = "http://" + ip2 + ":" + _port + "/?t=" + _token;
                    Bitmap qr2;
                    using (QRCodeGenerator gen = new QRCodeGenerator())
                    using (QRCodeData data = gen.CreateQrCode(url2, QRCodeGenerator.ECCLevel.M))
                    {
                        qr2 = RenderQr(data.ModuleMatrix, 6);
                    }
                    PhoneInputForm f2 = _form;
                    if (f2 != null && !f2.IsDisposed)
                    {
                        f2.RefreshQr(url2, qr2);
                    }
                    else
                    {
                        // 窗口已被销毁过（如点了「关闭并停止服务」）→ 重建窗口再显示，
                        // 否则 ActivateForm 找不到可用窗口，二维码弹不出来。
                        BindForm(new PhoneInputForm(ip2, _port, _token, accent, qr2, _anchor));
                    }
                    ActivateForm();
                    Connect.Log("phone token rotated: " + _token + " (service reused)");
                    return null;
                }
                _accent = accent;
                _token = Guid.NewGuid().ToString("N").Substring(0, 8);   // 随机 token（每次启动变化）
                string ip = GetLocalIPv4();
                // 随机链接模式（2026-11-15 恢复）：每次启动重新探测 IP、token 重新随机，
                // 链接不持久化——旧手机书签失效属预期，重新扫码即可。
                try
                {
                    string oldCfg = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData)
                        + "\\CustomToolbar2\\phone-link.txt";
                    if (File.Exists(oldCfg)) { File.Delete(oldCfg); }   // 清理 v2.235 时代的固定链接文件
                }
                catch { }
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
                Connect.Log("PhoneInput service started: port=" + _port + " token=" + _token + " ip=" + ip);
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
                BindForm(new PhoneInputForm(ip, _port, _token, _accent, qr, _anchor));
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
            _form = null;   // 窗口随之销毁：下次 Start 走完整重建（新端口/新线程/新窗口）
        }

        internal static void SetAnchor(Point p) { _anchor = p; }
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
                client.ReceiveTimeout = 30000;
                using (NetworkStream ns = client.GetStream())
                {
                    string req = ReadAll(ns);
                    string method = "", path = "", body = "";
                    int sp = req.IndexOf(' ');
                    if (sp > 0)
                    {
                        method = req.Substring(0, sp);
                        string rest = req.Substring(sp + 1);
                        int e = rest.IndexOf(' ');
                        if (e > 0) { path = rest.Substring(0, e); }
                        // body = 头之后的剩余部分
                        int hEnd = req.IndexOf("\r\n\r\n");
                        if (hEnd > 0 && hEnd + 4 <= req.Length) { body = req.Substring(hEnd + 4); }
                    }
                    if (path.IndexOf("t=" + _token) < 0)
                    {
                        Connect.Log("phone request rejected (wrong or expired token): " + path);
                        WriteResponse(ns, 403, "Forbidden", "text/plain; charset=utf-8", "invalid link");
                        return;
                    }
                    int phoneSeq = 0;
                    int.TryParse(ExtractFormValue(path, "s"), out phoneSeq);   // 手机端把 seq 放在 query

                    if (method == "POST" && path.IndexOf("/image") == 0)
                    {
                        // body = 纯 base64 图片数据
                        string b64 = body.Trim();
                        byte[] img = null;
                        try { img = Convert.FromBase64String(b64); }
                        catch { }
                        if (img != null && img.Length > 100)
                        {
                            string tmp = Path.Combine(Path.GetTempPath(),
                                "phoneimg_" + Environment.TickCount + ".jpg");
                            File.WriteAllBytes(tmp, img);
                            EnqueueOp(new PhoneOp { ImagePath = tmp }, phoneSeq);
                            Connect.Log("phone /image queued: " + img.Length + " bytes seq=" + phoneSeq);
                            WriteResponse(ns, 200, "OK", "text/plain; charset=utf-8", "ok");
                        }
                        else
                        {
                            WriteResponse(ns, 400, "Bad Request", "text/plain; charset=utf-8", "bad image");
                        }
                    }
                    else if (method == "POST")
                    {
                        // /type?t=token&s=seq：body 形如 d=<退格数>&p=<位置>&t=<urlencoded文本>
                        //（实时输入的增量：在会话文本流的 p 处删 d 个字符再插入 t）
                        int dels = 0;
                        int.TryParse(ExtractFormValue(body, "d"), out dels);
                        int pos = 0;
                        int.TryParse(ExtractFormValue(body, "p"), out pos);
                        string text = UrlDecode(ExtractFormValue(body, "t"));
                        if (dels > 0 || (text != null && text.Length > 0))
                        {
                            EnqueueOp(new PhoneOp { Del = dels, Insert = text, Pos = pos }, phoneSeq);
                            Connect.Log("phone /type queued: del=" + dels + " pos=" + pos +
                                " text.len=" + (text == null ? 0 : text.Length) + " seq=" + phoneSeq);
                        }
                        // XHR 请求不导航，响应体无意义
                        WriteResponse(ns, 200, "OK", "text/plain; charset=utf-8", "ok");
                    }
                    else if (method == "GET" && path.IndexOf("/cursor") == 0)
                    {
                        // 手机端在输入框内点击/拖动光标（无文本变化）→ 同步虚拟光标位置
                        int pos = 0;
                        int.TryParse(ExtractFormValue(path, "p"), out pos);
                        EnqueueOp(new PhoneOp { MoveOnly = true, Pos = pos }, phoneSeq);
                        WriteResponse(ns, 200, "OK", "text/plain; charset=utf-8", "ok");
                    }
                    else if (path.IndexOf("/state") == 0)
                    {
                        // 手机轮询：seq 变了 → 手机清空并载入选中格内容（若单格非空）
                        string resp = "seq=" + SelectionSeq;
                        string ct = CellText;
                        if (ct != null) { resp += "&text=" + Uri.EscapeDataString(ct); }
                        if (CellLocked) { resp += "&locked=1"; }
                        WriteResponse(ns, 200, "OK", "text/plain; charset=utf-8", resp);
                    }
                    else
                    {
                        HideFormThreadSafe();                   // 手机扫码打开页面后隐藏电脑端二维码窗口
                        Connect.Log("phone page opened: " + path);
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

        // 极简 HTTP 读取：读头 + 按 Content-Length 动态扩容读 body（支持图片上传的大 body）
        private static string ReadAll(NetworkStream ns)
        {
            byte[] buf = new byte[65536];
            int total = 0;
            int headerEnd = -1;
            int contentLen = -1;
            while (true)
            {
                if (headerEnd >= 0 && contentLen >= 0 && total >= headerEnd + 4 + contentLen) { break; }
                if (total >= buf.Length) { Array.Resize(ref buf, buf.Length * 2); }
                int r = ns.Read(buf, total, buf.Length - total);
                if (r <= 0) { break; }
                total += r;
                if (headerEnd < 0)
                {
                    int probe = Math.Min(total, 32768);
                    string soFar = Encoding.ASCII.GetString(buf, 0, probe);
                    int he = soFar.IndexOf("\r\n\r\n");
                    if (he > 0)
                    {
                        headerEnd = he;
                        string[] ls = soFar.Substring(0, he).Split('\n');
                        foreach (string l in ls)
                        {
                            if (l.ToLower().StartsWith("content-length:")) { int.TryParse(l.Substring(15).Trim(), out contentLen); }
                        }
                        if (contentLen < 0 || contentLen > 8388608) { contentLen = 0; }   // 上限 8MB
                        int need = headerEnd + 4 + contentLen;
                        if (buf.Length < need + 64) { Array.Resize(ref buf, need + 64); }
                    }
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
            // 首次打开即显示当前选中的格内容（CellText 由探测实时维护）：
            // textarea 初始值用 HTML 转义，last 镜像用 JS 转义 —— 两者一致避免首次轮询竞态
            string ct = CellText ?? "";
            string htmlEsc = ct.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");
            string jsEsc = ct.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", "\\r").Replace("\n", "\\n");
            // 实时输入 JS：input/composition 事件 → 增量（变更位置 p + 退格数 d + 新文本 t）
            // → 串行队列 POST /type；光标移动（selectionchange）→ POST /cursor；
            // 每 400ms 轮询 /state，PC 端选区代数变化 → 清空输入框（会话结束）。
            // 回车被拦截（网页上不出现换行）；粘贴带换行时自动剥除。
            return "<!DOCTYPE html><html><head><meta charset=\"utf-8\">" +
                "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">" +
                "<style>body{font-family:sans-serif;margin:14px;background:#f6f6f6}" +
                "textarea{width:100%;height:130px;font-size:16px;box-sizing:border-box;" +
                "border:2px solid #" + _accent + ";border-radius:8px;padding:8px;outline:none}" +
                "h3{margin:10px 0;color:#333}small{color:#888}" +
                ".btn{display:inline-block;padding:10px 16px;margin:8px 4px 0 0;font-size:15px;" +
                "color:#fff;background:#" + _accent + ";border:none;border-radius:8px;text-align:center}" +
                "input[type=file]{display:none}</style></head><body>" +
                "<h3>输入文字（实时插入光标处）</h3>" +
                "<textarea id=\"ta\" placeholder=\"在这里打字，电脑端同步出现…\">" + htmlEsc + "</textarea><br>" +
                "<label class=\"btn\" for=\"pic\">插入图片（可多选）</label>" +
                "<input type=\"file\" id=\"pic\" accept=\"image/*\" multiple>" +
                "<div style=\"color:#999;font-size:12px;margin-top:4px;\">一次最多选 4 张（超出可能重复，请分次上传）</div>" +
                "<div id=\"stat\" style=\"margin-top:8px;color:#888;font-size:13px\">电脑上移动光标后，这里会自动清空并切换到新位置</div>" +
                "<script>" +
                "var token=\"" + _token + "\";var seq=" + SelectionSeq + ";var last=\"" + jsEsc + "\";" +
                "var composing=false;var queue=[];var sending=false;" +
                "var ta=document.getElementById(\"ta\");var stat=document.getElementById(\"stat\");" +
                "function pump(){if(sending||queue.length===0)return;sending=true;" +
                "var op=queue.shift();var x=new XMLHttpRequest();" +
                "x.open(\"POST\",\"/\"+op.path+\"?t=\"+token+\"&s=\"+seq,true);" +
                "x.onload=x.onerror=function(){sending=false;"+ "if(x.status===403){queue=[];stat.textContent=\"\u26a0\ufe0f \u94fe\u63a5\u5df2\u8fc7\u671f\uff0c\u8bf7\u5728\u7535\u8111\u4e0a\u91cd\u65b0\u70b9\u51fb\u300c\u624b\u673a\u626b\u7801\u8f93\u5165\u300d\u5e76\u91cd\u65b0\u626b\u7801\";return;}"+ "if(op.done)op.done();pump();};x.send(op.body);}" +
                "function enqueue(path,body,done){queue.push({path:path,body:body,done:done});pump();}" +
                "function handleInput(){" +
                "var cur=ta.value;" +
                "var common=0;var mx=Math.min(last.length,cur.length);" +
                "while(common<mx&&last.charCodeAt(common)===cur.charCodeAt(common))common++;" +
                "var dels=last.length-common;var added=cur.substring(common);last=cur;" +
                "if(dels>0||added)enqueue(\"type\",\"d=\"+dels+\"&p=\"+common+\"&t=\"+encodeURIComponent(added));}" +
                "ta.addEventListener(\"compositionstart\",function(){composing=true;});" +
                "ta.addEventListener(\"compositionend\",function(){composing=false;handleInput();});" +
                "ta.addEventListener(\"input\",function(){if(!composing)handleInput();});" +
                "var selT=null;" +
                "document.addEventListener(\"selectionchange\",function(){" +
                "if(document.activeElement!==ta||composing)return;" +
                "if(selT)clearTimeout(selT);" +
                "selT=setTimeout(function(){enqueue(\"cursor\",\"p=\"+ta.selectionStart);},250);});" +
                "setInterval(function(){var x=new XMLHttpRequest();" +
                "x.open(\"GET\",\"/state?t=\"+token,true);" +
                "x.onerror=function(){stat.textContent=\"\u26a0\ufe0f \u8fde\u63a5\u4e0d\u4e0a\u7535\u8111\uff0c\u8bf7\u5728\u7535\u8111\u4e0a\u91cd\u65b0\u70b9\u51fb\u300c\u624b\u673a\u626b\u7801\u8f93\u5165\u300d\";};" +
                "x.onload=function(){var ps=x.responseText.split(\"&\");" +
                "var s=parseInt(ps[0].split(\"=\")[1],10);var txt=null;var locked=false;" +
                "for(var pi=1;pi<ps.length;pi++){var kv=ps[pi].split(\"=\");" +
                "if(kv[0]===\"text\")txt=decodeURIComponent(kv[1]);" +
                "if(kv[0]===\"locked\")locked=true;}" +
                "if(s!==seq){seq=s;queue=[];ta.value=(txt===null?\"\":txt);last=ta.value;stat.textContent=(locked?\"已选中多个单元格\":(txt?\"已载入选中单元格内容，可直接编辑\":\"已切换到选中的单元格\"));}" +
                "if(locked){ta.value=\"\";last=\"\";}" +
                "ta.disabled=locked;ta.placeholder=locked?\"已选中多个单元格，请在表格里选中单个格子\":\"在这里打字，电脑端同步出现…\";document.getElementById(\"pic\").disabled=locked;" +
                "};" +
                "x.send();" +
                "},150);" +
                "document.getElementById(\"pic\").addEventListener(\"change\",function(){" +
                "var raw=this.files;var files=[];for(var fi=0;fi<raw.length;fi++)files.push(raw[fi]);"+ "this.value=\"\";if(files.length===0)return;" +
                "if(files.length>4){stat.textContent=\"⚠️ 一次最多 4 张，多选可能重复，建议分次上传\";}" +
                "var total=files.length;var done=0;" +
                "stat.textContent=\"图片处理中(0/\"+total+\")…\";" +
                "function processOne(f){" +
                "var img=new Image();" +
                "img.onload=function(){var max=1200;var w=img.width,h=img.height;" +
                "var sc=Math.min(1,max/Math.max(w,h));" +
                "var c=document.createElement(\"canvas\");" +
                "c.width=Math.round(w*sc);c.height=Math.round(h*sc);" +
                "c.getContext(\"2d\").drawImage(img,0,0,c.width,c.height);" +
                "var b64=c.toDataURL(\"image/jpeg\",0.85).split(\",\")[1];" +
                "stat.textContent=\"上传中(\"+done+\"/\"+total+\")…\";" +
                "enqueue(\"image\",b64,function(){done++;" +
                "stat.textContent=\"\u2713 已插入 \"+done+\"/\"+total;" +
                "if(done===total){setTimeout(function(){stat.textContent=\"电脑上移动光标后，这里会自动清空并切换到新位置\";},2500);}});};"
                + "img.onerror=function(){stat.textContent=\"图片读取失败\";};" +
                "img.src=URL.createObjectURL(f);}" +
                "for(var i=0;i<total;i++)processOne(files[i]);});" +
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

        internal static Action FocusDocAfterClose;                 // 失焦关闭后把焦点还给文档（Connect 注入）
    }

    // 二维码弹窗（非模态、无边框、可拖动空白处移动）
    internal sealed class PhoneInputForm : Form
    {
        private readonly Label _urlLabel;
        private string _url;                                       // 换 token 时刷新
        private PictureBox _qrBox;                                 // 换 token 时刷新二维码
        private bool _dragging;
        private Point _dragStart;

        public PhoneInputForm(string ip, int port, string token, string accent, Bitmap qr, Point anchor)
        {
            Text = "手机扫码输入";
            // 点击窗口以外的区域后：窗口消失 + 焦点回文档（用户要求，与行距浮窗一致）
            Deactivate += (s, e) =>
            {
                // Hide 而非 Close：销毁的话第二次点按钮 ActivateForm 找不到窗口；
                // 且 Close 曾连带停服务（已移除）——Hide 保证服务继续跑、文字能同步
                Hide();
                try { CustomToolbar2.Connect.Log("PhoneInputForm deactivated -> hide+focus"); } catch { }
                if (PhoneInput.FocusDocAfterClose != null) { PhoneInput.FocusDocAfterClose(); }
            };
            FormBorderStyle = FormBorderStyle.None;          // 无标题栏（用户要求）
            StartPosition = FormStartPosition.Manual;
            ClientSize = new Size(360, 400);
            _url = "http://" + ip + ":" + port + "/?t=" + token;

            // 出现在工具栏按钮下方（锚点 = 点击按钮瞬间的鼠标位置），并裁剪到屏幕工作区内
            Rectangle wa = Screen.PrimaryScreen.WorkingArea;
            int x = anchor.X - 40;
            int y = anchor.Y + 34;
            if (x + ClientSize.Width > wa.Right) { x = wa.Right - ClientSize.Width; }
            if (y + ClientSize.Height > wa.Bottom) { y = wa.Bottom - ClientSize.Height; }
            if (x < wa.Left) { x = wa.Left; }
            if (y < wa.Top) { y = wa.Top; }
            Location = new Point(x, y);

            Label tip = new Label();
            tip.Text = "用手机扫码，或手动输入网址";
            tip.SetBounds(16, 10, 328, 34);                  // 高度留两行，避免文字显示不全
            Controls.Add(tip);

            PictureBox pb = new PictureBox();
            pb.Image = qr;
            pb.SizeMode = PictureBoxSizeMode.Zoom;
            pb.SetBounds(60, 48, 240, 240);
            _qrBox = pb;
            Controls.Add(pb);

            _urlLabel = new Label();
            _urlLabel.Text = _url;
            _urlLabel.Font = new Font(FontFamily.GenericMonospace, 9f);
            _urlLabel.SetBounds(16, 292, 328, 44);           // 高度留余量，避免显示不全
            _urlLabel.Cursor = Cursors.Hand;
            _urlLabel.Click += new EventHandler(delegate(object s, EventArgs e)
            {
                try
                {
                    Clipboard.SetText(_url);
                    _urlLabel.Text = "✓ 已复制到剪贴板";
                    var t = new System.Windows.Forms.Timer();
                    t.Interval = 1500;
                    t.Tick += new EventHandler(delegate(object s2, EventArgs e2)
                    {
                        t.Stop();
                        t.Dispose();
                        _urlLabel.Text = _url;
                    });
                    t.Start();
                }
                catch { }
            });
            Controls.Add(_urlLabel);

            Button closeBtn = new Button();
            closeBtn.Text = "关闭并停止服务";
            closeBtn.SetBounds(16, 348, 328, 36);
            closeBtn.Click += new EventHandler(delegate(object s, EventArgs e)
            {
                // 按钮写着「关闭并停止服务」，必须真停服务：否则 _running 仍为 true，
                // 下次 Start 进"复用服务"分支，而旧窗口已销毁 → 二维码窗口再也弹不出来。
                try { PhoneInput.Stop(); } catch { }
                Close();
            });
            Controls.Add(closeBtn);

            // 无边框窗口的拖动：按住窗体空白处即可移动
            MouseDown += new MouseEventHandler(delegate(object s, MouseEventArgs e)
            {
                _dragging = true;
                _dragStart = e.Location;
            });
            MouseMove += new MouseEventHandler(delegate(object s, MouseEventArgs e)
            {
                if (_dragging)
                {
                    Location = new Point(Location.X + e.X - _dragStart.X, Location.Y + e.Y - _dragStart.Y);
                }
            });
            MouseUp += new MouseEventHandler(delegate(object s, MouseEventArgs e) { _dragging = false; });

            // ⚠️ 失焦关闭窗口时**不能停服务**（v2.435 引入回归）：
            //    用户扫开网页后窗口失焦自动关闭 → 若这里 Stop()，网页就再也提交不了文字
            //    （症状：能扫码、能开网页，就是同步不进表格）。服务由下次 Start() 重启。

            // FormClosing 不再 PhoneInput.Stop();
        }

        // 换 token 时刷新：二维码图片 + 地址文字（静态 PhoneInput 通过窗口实例调用）
        internal void RefreshQr(string url, Bitmap qr)
        {
            try
            {
                _url = url;
                if (_urlLabel != null) { _urlLabel.Text = url; }
                if (_qrBox != null)
                {
                    System.Drawing.Image old = _qrBox.Image;
                    _qrBox.Image = qr;
                    if (old != null) { old.Dispose(); }
                }
            }
            catch { }
        }

    }
}


// ------------------------------------------------ 浮动提示窗（按钮下方，点其它地方消失）
internal class HintForm : System.Windows.Forms.Form
{
    private System.Threading.Timer _outsideClickTimer;
    private System.Drawing.Rectangle _hintBounds;                  // 缓存窗口矩形（后台线程不能读 WinForms 属性）

    // 关键：浮窗永不抢焦点——焦点从始至终留在文档（用户点文档时自然在文档，不需要任何"抢回"）
    protected override bool ShowWithoutActivation { get { return true; } }

    protected override System.Windows.Forms.CreateParams CreateParams
    {
        get
        {
            var cp = base.CreateParams;
            cp.ExStyle |= 0x08000000;                              // WS_EX_NOACTIVATE：鼠标点浮窗也不激活
            return cp;
        }
    }

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern short GetAsyncKeyState(int vKey);

    public HintForm(string text)
    {
        FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
        StartPosition = System.Windows.Forms.FormStartPosition.Manual;
        TopMost = false;                                           // 不要总在最前（用户要求）
        ShowInTaskbar = false;
        AutoSize = true;
        AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink;
        BackColor = System.Drawing.Color.FromArgb(255, 251, 235);   // 浅黄提示底
        var lbl = new System.Windows.Forms.Label
        {
            Text = text,
            AutoSize = true,
            Font = new System.Drawing.Font("Microsoft YaHei UI", 9f),
            Padding = new System.Windows.Forms.Padding(12, 8, 12, 8),
        };
        Controls.Add(lbl);
        System.Drawing.Point p = System.Windows.Forms.Cursor.Position;
        Location = new System.Drawing.Point(p.X + 8, p.Y + 22);     // 按钮点击瞬间的鼠标位置下方

        // 浮窗不抢焦点 → Deactivate 不触发；用【线程池】定时器检测浮窗外点击：
        // WinForms Timer 依赖 UI 消息泵，Excel 进入公式栏编辑时消息泵忙→Tick 不触发（用户实测提示不消失）
        _hintBounds = new System.Drawing.Rectangle(Location, Size);
        Shown += (s, e) => { _hintBounds = Bounds; };              // AutoSize 定尺寸后刷新缓存
        _outsideClickTimer = new System.Threading.Timer((state) =>
        {
            try
            {
                bool leftDown = (GetAsyncKeyState(0x01) & 0x8000) != 0;
                if (leftDown && !_hintBounds.Contains(System.Windows.Forms.Cursor.Position))
                {
                    _outsideClickTimer.Change(System.Threading.Timeout.Infinite, System.Threading.Timeout.Infinite);
                    try { BeginInvoke((MethodInvoker)(() => Close())); } catch { }   // 切回 UI 线程关窗
                }
            }
            catch { }
        }, null, 30, 30);
        FormClosed += (s, e) =>
        {
            if (_outsideClickTimer != null) { _outsideClickTimer.Dispose(); _outsideClickTimer = null; }
        };
        Deactivate += (s, e) => Close();                           // 备用：万一被激活，失焦也关
    }
}

// 提示浮条的「焦点回文档」回调（Connect 注入，HintForm 无宿主引用）
internal static class HintFocusBridge
{
    internal static Action FocusDoc;
    internal static void FocusDocAfterHint() { if (FocusDoc != null) { FocusDoc(); } }
}


// ------------------------------------------------ 行距浮窗（按钮下方，下拉+设置值立即生效）
internal class LineSpacingForm : System.Windows.Forms.Form
{
    private static LineSpacingForm _inst;
    internal static bool IsVisible { get { return _inst != null && !_inst.IsDisposed; } }
    private System.Windows.Forms.RadioButton[] _rbs;
    private System.Windows.Forms.NumericUpDown _nudFixed;    // 固定值的磅数
    private System.Windows.Forms.Label _lblFixed;
    private System.Windows.Forms.NumericUpDown _nudMulti;    // 多倍行距的倍数
    private System.Windows.Forms.Label _lblMulti;
    private Func<Tuple<int, double>> _getCur;
    private Action<int, double> _apply;
    private bool _loading;

    // 显示顺序：固定值在多倍行距前（数值跟在固定值行内），API rule 不变（4=固定 5=多倍）
    private static readonly string[] RuleNames = { "单倍行距", "1.5 倍行距", "2 倍行距", "最小值", "固定值", "多倍行距" };

    public static void Toggle(Func<Tuple<int, double>> getCur, Action<int, double> apply, Action onClosed = null)
    {
        if (_inst != null && !_inst.IsDisposed) { _inst.Close(); _inst = null; if (onClosed != null) { onClosed(); } return; }
        _inst = new LineSpacingForm(getCur, apply);
        System.Drawing.Point p = System.Windows.Forms.Cursor.Position;
        if (onClosed != null) { _inst.FormClosed += (s, e) => onClosed(); }
        _inst.Location = new System.Drawing.Point(p.X + 8, p.Y + 22);   // 初始位置（Manual 定位必须设，否则浮窗落在 (0,0)）
        _inst.Shown += (s, e) =>
        {                                                            // AutoSize 尺寸确定后再做屏幕防溢出
            try
            {
                var area = System.Windows.Forms.Screen.FromPoint(_inst.Location).WorkingArea;
                int x = Math.Min(_inst.Location.X, area.Right - _inst.Width - 4);
                int y = Math.Min(_inst.Location.Y, area.Bottom - _inst.Height - 4);
                if (x < area.Left) { x = area.Left + 4; }
                if (y < area.Top) { y = area.Top + 4; }
                _inst.Location = new System.Drawing.Point(x, y);
                CustomToolbar2.Connect.Log("LineSpacingForm shown size=" + _inst.Width + "x" + _inst.Height +
                    " at " + _inst.Location.X + "," + _inst.Location.Y);
            }
            catch { }
        };
        _inst.Show();
        _inst.Activate();
    }

    protected override System.Windows.Forms.CreateParams CreateParams
    {
        get
        {
            var cp = base.CreateParams;
            cp.ClassStyle |= 0x00020000;                     // CS_DROPSHADOW：无边框窗体的投影阴影
            return cp;
        }
    }

    public LineSpacingForm(Func<Tuple<int, double>> getCur, Action<int, double> apply)
    {
        _getCur = getCur; _apply = apply;
        FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
        StartPosition = System.Windows.Forms.FormStartPosition.Manual;
        TopMost = true;
        ShowInTaskbar = false;
        BackColor = System.Drawing.Color.White;
        ClientSize = new System.Drawing.Size(280, 240);             // 固定尺寸（AutoSize+Dock=Fill 组合会塌缩成 32x12，日志实测）
        FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
        Padding = new System.Windows.Forms.Padding(16, 6, 16, 6);   // 右移回调：56 太狠，回 16
        Font = new System.Drawing.Font("Microsoft YaHei UI", 10f);
        Deactivate += (s, e) => Close();
        FormClosed += (s, e) => _inst = null;

        // 所有选项垂直平铺，前面加单选框（用户要求）
        var flow = new System.Windows.Forms.FlowLayoutPanel
        {
            FlowDirection = System.Windows.Forms.FlowDirection.TopDown,
            Dock = System.Windows.Forms.DockStyle.Fill,             // Dock 才会应用 Form.Padding（之前 padding 从未生效的原因）
            WrapContents = false,
            Margin = new System.Windows.Forms.Padding(0),
        };
        _rbs = new System.Windows.Forms.RadioButton[RuleNames.Length];
        for (int i = 0; i < RuleNames.Length; i++)
        {
            var rb = new System.Windows.Forms.RadioButton
            {
                Text = RuleNames[i], AutoSize = true,
                Margin = new System.Windows.Forms.Padding(12, 1, 0, 1),
            };
            int idx = i;
            rb.CheckedChanged += (s, e) => { if (!_loading && rb.Checked) { SetRule(idx); } };
            _rbs[i] = rb;
            if (i != 4) { flow.Controls.Add(rb); }           // 4=固定值，另置于数值行内
            if (i == 4)                                       // 分割线：最小值下面、固定值上面（基础/自定义分组）
            {
                var sep = new System.Windows.Forms.Label
                {
                    AutoSize = false, Size = new System.Drawing.Size(140, 1),
                    BackColor = System.Drawing.Color.FromArgb(190, 190, 190),
                    Margin = new System.Windows.Forms.Padding(8, 4, 8, 4),
                };
                flow.Controls.Add(sep);
            }
        }
        // 固定值行：radio[4] + 数值(磅)，未选中则隐藏（用户要求）
        var valRow = new System.Windows.Forms.FlowLayoutPanel
        {
            FlowDirection = System.Windows.Forms.FlowDirection.LeftToRight,
            AutoSize = false, Size = new System.Drawing.Size(260, 30),   // 行高 30：NUD 26 完整显示
            WrapContents = false,
            Margin = new System.Windows.Forms.Padding(12, 1, 0, 1),
        };
        _rbs[4].Margin = new System.Windows.Forms.Padding(0, 1, 0, 1);   // 面板内已有 margin 12，radio 自身归零避免双重缩进
        _rbs[4].AutoSize = false;                                        // 固定同宽，让两行数值框对齐（用户要求）
        _rbs[4].Size = new System.Drawing.Size(125, 26);   // 110 连「多倍行距」四字都裁（「距」），125 完整
        valRow.Controls.Add(_rbs[4]);
        _nudFixed = new System.Windows.Forms.NumericUpDown { Width = 70, Height = 26, Minimum = 0.1M, Maximum = 500M, DecimalPlaces = 0, Increment = 1M, Margin = new System.Windows.Forms.Padding(14, 0, 2, 0) };   // 高 24≤radio 26，行高不随选中变化
        _nudFixed.ValueChanged += (s, e) => { if (!_loading && _rbs[4].Checked) { ApplyNow(); } };
        valRow.Controls.Add(_nudFixed);
        _lblFixed = new System.Windows.Forms.Label { Text = "磅", AutoSize = true, Margin = new System.Windows.Forms.Padding(0, 6, 0, 0) };
        valRow.Controls.Add(_lblFixed);
        flow.Controls.Add(valRow);

        // 多倍行距行：radio[5] + 数值(倍)，不选中则隐藏（用户要求）
        var multiRow = new System.Windows.Forms.FlowLayoutPanel
        {
            FlowDirection = System.Windows.Forms.FlowDirection.LeftToRight,
            AutoSize = false, Size = new System.Drawing.Size(260, 30),   // 行高 30
            WrapContents = false,
            Margin = new System.Windows.Forms.Padding(12, 1, 0, 1),
        };
        _rbs[5].Margin = new System.Windows.Forms.Padding(0, 1, 0, 1);
        _rbs[5].AutoSize = false;
        _rbs[5].Size = new System.Drawing.Size(125, 26);
        multiRow.Controls.Add(_rbs[5]);
        _nudMulti = new System.Windows.Forms.NumericUpDown { Width = 70, Height = 26, Minimum = 0.1M, Maximum = 500M, DecimalPlaces = 2, Increment = 0.5M, Margin = new System.Windows.Forms.Padding(14, 0, 2, 0) };
        _nudMulti.ValueChanged += (s, e) => { if (!_loading && _rbs[5].Checked) { ApplyNow(); } };
        multiRow.Controls.Add(_nudMulti);
        _lblMulti = new System.Windows.Forms.Label { Text = "倍", AutoSize = true, Margin = new System.Windows.Forms.Padding(0, 6, 0, 0) };
        multiRow.Controls.Add(_lblMulti);
        flow.Controls.Add(multiRow);
        Controls.Add(flow);

        // 初始化为当前段落状态
        _loading = true;
        try
        {
            var cur = getCur();
            int rule = cur.Item1; double val = cur.Item2;
            SetRuleUI(rule);
            if (rule == 4) { try { _nudFixed.Value = (decimal)Math.Max(0.1, Math.Min(500, Math.Round(val, 0))); } catch { } }
            if (rule == 5) { try { _nudMulti.Value = (decimal)Math.Max(0.1, Math.Min(500, Math.Round(val / 12.0, 2))); } catch { } }
        }
        catch { SetRuleUI(0); }
        _loading = false;
    }

    private void SetRuleUI(int rule)
    {
        _loading = true;
        try
        {
            for (int i = 0; i < _rbs.Length; i++) { _rbs[i].Checked = (i == rule); }
            UpdateValueUI(rule);
        }
        finally { _loading = false; }
    }

    private void UpdateValueUI(int rule)
    {
        // 只显示选中行的数值控件（用户要求：不选中则隐藏）
        bool fixedSel = (rule == 4);
        bool multiSel = (rule == 5);
        _nudFixed.Visible = fixedSel;
        _lblFixed.Visible = fixedSel;
        _nudMulti.Visible = multiSel;
        _lblMulti.Visible = multiSel;
        if (fixedSel && _nudFixed.Value == 0.1M) { try { _nudFixed.Value = 25M; } catch { } }   // 固定值默认 25 磅（用户要求）
        if (multiSel && _nudMulti.Value == 0.1M) { try { _nudMulti.Value = 1.5M; } catch { } }
    }

    private void SetRule(int rule)
    {
        SetRuleUI(rule);
        ApplyNow();
    }

    private void ApplyNow()
    {
        int rule = -1;
        for (int i = 0; i < _rbs.Length; i++) { if (_rbs[i].Checked) { rule = i; break; } }
        if (rule < 0) { return; }
        if (rule < 3) { _apply(rule, 12.0); return; }
        if (rule == 4) { _apply(4, (double)_nudFixed.Value); }
        else { _apply(5, (double)_nudMulti.Value); }
    }
}


// ------------------------------------------------ 「隐藏按钮…」对话框：复选框列表，勾选=隐藏，即时生效
internal class HiddenButtonsForm : System.Windows.Forms.Form
{
    private class Entry
    {
        public string GroupId;                                  // null = 普通按钮项
        public string Display;
        public string Id;
        public System.Windows.Forms.CheckBox Box;               // 对应的勾选控件
        public string Col;                                      // 组归属描述（调试用）
    }

    private List<Entry> _entries = new List<Entry>();
    private Action<string, bool> _onToggle;
    private HashSet<string> _commonIds;
    private bool _syncing;                                      // 程序设置勾选时防递归

    public HiddenButtonsForm(System.Collections.Generic.List<KeyValuePair<string, string>> items,
                             HashSet<string> hidden, Action<string, bool> onToggle,
                             Func<string, bool> isGroupAllHidden, Func<string, bool> isGroupNoneHidden)
    {
        // 强制视觉样式：Word 进程启用了（蓝底白勾），PPT 进程没启用（白底黑勾）——
        // 显式设置 FlatStyle=Standard + UseVisualStyleBackColor，让两宿主外观一致
        try { System.Windows.Forms.Application.EnableVisualStyles(); } catch { }
        Text = "隐藏按钮";
        FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
        MaximizeBox = false; MinimizeBox = false;
        TopMost = false;
        StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
        Font = new System.Drawing.Font("Microsoft YaHei UI", 9.5f);

        _commonIds = new HashSet<string> { "cmdFileNew", "cmdFileOpen", "cmdFileSave", "cmdPrintPreviewAndPrint", "cmdPageSetupDialog", "cmdCut", "cmdCopy", "cmdPaste", "cmdFormatPainter", "cmdUndo", "cmdRedo", "cmdSelectAll", "tblDraw", "tblEraser", "galCellAlign", "cmdCapital", "cmdPhoneInput",   // tbl 三项在工具栏「全选」后「大写金额」前，属常用组（v2.440 顺序错因）
                                           "cmdFilePrintPreview", "cmdPageSetup", "cmdViewPageBreak", "cmdInsRowBelow", "cmdInsColRight",
                                           "mnuInsertRC",
                                           "cmdCustomSlideSize" };   // Excel 常用组成员（只要菜单本身，用户拍板不列子项）+ PPT 幻灯片大小

        // 用原生 CheckBox（彻底摆脱 CheckedListBox 的选中高亮/焦点问题），4 列 Panel
        var table = new System.Windows.Forms.TableLayoutPanel
        {
            Dock = System.Windows.Forms.DockStyle.Fill,
            RowCount = 1,
            Margin = new System.Windows.Forms.Padding(0),
        };
        table.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100F));

        var groups = new[] {
            new { Title = "常用（全部）", Id = "grpCommon", Members = new List<KeyValuePair<string, string>>() },
            new { Title = "格式（全部）", Id = "grpFmt", Members = new List<KeyValuePair<string, string>>() },
            new { Title = "颜色（全部）", Id = "grpColor", Members = new List<KeyValuePair<string, string>>() },   // 原生取色器组：只作整体隐藏单位
            new { Title = "符号栏（全部）", Id = "grpSym", Members = new List<KeyValuePair<string, string>>() },    // 符号栏：只作整体隐藏单位
        };
        foreach (var kv in items)
        {
            if (_commonIds.Contains(kv.Key)) { groups[0].Members.Add(kv); } else { groups[1].Members.Add(kv); }
        }
        int perCol = 10;
        int totalPanels = 0;
        var panelEntries = new List<List<Entry>>();             // 每个 Panel 的条目
        var columnGroups = new List<string>();                  // 每列所属组（组边界才画分割线）
        var noMemberChunk = new List<Entry>();                  // 无成员组（颜色/符号栏）合并到同一列（用户要求）

        Action flushNoMember = () =>
        {
            if (noMemberChunk.Count == 0) { return; }
            panelEntries.Add(new List<Entry>(noMemberChunk));
            columnGroups.Add(noMemberChunk[0].GroupId);         // 该列组归属取第一个组
            totalPanels++;
            noMemberChunk.Clear();
        };

        foreach (var grp in groups)
        {
            var chunk = new List<Entry>();
            chunk.Add(new Entry { GroupId = grp.Id, Display = grp.Title });
            foreach (var kv in grp.Members) { chunk.Add(new Entry { Display = "    " + kv.Value, Id = kv.Key }); }
            if (grp.Members.Count == 0)                          // 颜色/符号栏只有组标题 → 攒到同一列
            {
                noMemberChunk.AddRange(chunk);
                continue;
            }
            flushNoMember();                                     // 按组顺序：有成员组之前先冲掉攒的无成员组
            for (int i = 0; i < chunk.Count; i += perCol)
            {
                var colEntries = new List<Entry>();
                for (int k = i; k < i + perCol && k < chunk.Count; k++) { colEntries.Add(chunk[k]); }
                panelEntries.Add(colEntries);
                columnGroups.Add(grp.Id);
                totalPanels++;
            }
        }
        flushNoMember();                                         // 收尾：末尾的无成员组

        table.ColumnCount = totalPanels;
        for (int c = 0; c < totalPanels; c++) { table.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100F / totalPanels)); }

        for (int c = 0; c < totalPanels; c++)
        {
            var panel = new System.Windows.Forms.FlowLayoutPanel
            {
                Dock = System.Windows.Forms.DockStyle.Fill,
                FlowDirection = System.Windows.Forms.FlowDirection.TopDown,
                WrapContents = false,
                Margin = new System.Windows.Forms.Padding(0),
                AutoScroll = true,
            };
            // 分割线只画在【组边界】（本列与下一列不同组）——同组内的列之间不画（用户要求）
            if (c < totalPanels - 1 && columnGroups[c] != columnGroups[c + 1])
            {
                int col = c;
                panel.Paint += (s, e) =>
                {
                    int x = e.ClipRectangle.Right - 2;
                    var ctl = (System.Windows.Forms.Control)s;
                    int h = ctl.ClientSize.Height;
                    // 两端渐隐：分段画线，颜色从背景色淡入深灰再淡出到背景色（正弦渐隐）
                    System.Drawing.Color bg = ctl.BackColor.IsEmpty ? System.Drawing.SystemColors.Control : ctl.BackColor;
                    System.Drawing.Color dark = System.Drawing.Color.FromArgb(200, 200, 200);   // 中间再淡一点（160→200）
                    int segments = 60;
                    for (int i = 0; i < segments; i++)
                    {
                        double t0 = (double)i / segments;
                        double t1 = (double)(i + 1) / segments;
                        // 正弦包络：两端 0（背景色）→ 中间 1（深灰）
                        double fade = System.Math.Sin(System.Math.PI * (t0 + t1) / 2.0);
                        int r = (int)(bg.R + (dark.R - bg.R) * fade);
                        int g = (int)(bg.G + (dark.G - bg.G) * fade);
                        int b = (int)(bg.B + (dark.B - bg.B) * fade);
                        using (var pen = new System.Drawing.Pen(System.Drawing.Color.FromArgb(r, g, b), 3f))
                        {
                            e.Graphics.DrawLine(pen, x, (int)(t0 * h), x, (int)(t1 * h) + 1);
                        }
                    }
                };
            }
            foreach (var en in panelEntries[c])
            {
                bool check = (en.GroupId != null) ? isGroupAllHidden(en.GroupId) : hidden.Contains(en.Id);
                var cb = new System.Windows.Forms.CheckBox
                {
                    Text = en.Display, AutoSize = true,
                    Margin = new System.Windows.Forms.Padding(2, 2, 2, 2),
                    FlatStyle = System.Windows.Forms.FlatStyle.Standard,        // 视觉样式蓝勾（PPT 默认经典白勾）
                    UseVisualStyleBackColor = true,
                    Checked = (en.GroupId == null) ? check : false,   // 组标题初始 false，末尾按成员实际勾选统一重算
                    ThreeState = false,   // 组标题点击时纯两态；半选态只在单项勾选派生时由 RefreshGroupStateByGroup 打开
                };
                if (en.GroupId == "grpColor" || en.GroupId == "grpSym") { cb.Checked = check; }   // 颜色组/符号栏哨兵：按注册表定初始态
                en.Box = cb;
                var captured = en;
                cb.CheckedChanged += (s, e) => OnCheckChanged(captured);
                panel.Controls.Add(cb);
                _entries.Add(en);
            }
            table.Controls.Add(panel, c, 0);
        }

        _onToggle = onToggle;
        Controls.Add(table);
        ClientSize = new System.Drawing.Size(212 * totalPanels + 20, 400);   // 每列 212：按列数动态算宽（加第 5 组后仍不裁标题/按钮名）
        // 首次打开：组标题状态从「实际显示的成员勾选」推导——不用全局字典（含三宿主所有 id，会误判半选）
        _syncing = true;
        try
        {
            RefreshGroupStateByGroup("grpCommon");
            RefreshGroupStateByGroup("grpFmt");
        }
        finally { _syncing = false; }
    }

    private void OnCheckChanged(Entry en)
    {
        if (_syncing) { return; }
        _syncing = true;
        try
        {
            if (en.GroupId != null)
            {
                // 组标题：切换 = 隐藏/恢复整组（Indeterminate 时点击按「全隐藏」处理）
                bool target = (en.Box.CheckState == System.Windows.Forms.CheckState.Indeterminate) ? true : en.Box.Checked;
                foreach (var m in _entries)
                {
                    if (m.GroupId == null && IsMemberOf(m.Id, en.GroupId))
                    {
                        m.Box.Checked = target;                 // CheckedChanged 会被 _syncing 拦住
                        _onToggle(m.Id, target);
                    }
                }
                // 无成员的组（颜色组：原生取色器无成员级回调）也要写哨兵 id，否则整组隐藏不生效
                _onToggle("__" + en.GroupId, target);
                // 用户要求：点击组标题只有勾/不勾两态；第三态（半选）只能由勾选单项按钮派生
                en.Box.ThreeState = false;
                en.Box.CheckState = target ? System.Windows.Forms.CheckState.Checked : System.Windows.Forms.CheckState.Unchecked;
            }
            else
            {
                _onToggle(en.Id, en.Box.Checked);
                RefreshGroupState(en);
            }
        }
        finally { _syncing = false; }
    }

    private bool IsMemberOf(string id, string groupId)
    {
        if (groupId == "grpCommon") { return _commonIds.Contains(id); }
        if (groupId == "grpColor" || groupId == "grpSym") { return false; }   // 颜色组/符号栏无成员项，哨兵 id 单独控制整组
        return !_commonIds.Contains(id);
    }

    // 单项勾选后刷新所属组标题的三态（全勾/部分/全不勾）
    private void RefreshGroupState(Entry item)
    {
        RefreshGroupStateByGroup(_commonIds.Contains(item.Id) ? "grpCommon" : "grpFmt");
    }

    // 从当前对话框实际显示的成员勾选状态，重算组标题三态
    private void RefreshGroupStateByGroup(string gid)
    {
        if (gid == "grpColor" || gid == "grpSym") { return; }   // 颜色组/符号栏是纯开关，不参与三态
        Entry title = null; int count = 0, total = 0;
        foreach (var e0 in _entries)
        {
            if (e0.GroupId == gid) { title = e0; }
            else if (e0.GroupId == null && IsMemberOf(e0.Id, gid))
            {
                total++;
                if (e0.Box != null && e0.Box.Checked) { count++; }
            }
        }
        if (title == null || title.Box == null || total == 0) { return; }
        var state = (count == 0) ? System.Windows.Forms.CheckState.Unchecked
                  : (count == total) ? System.Windows.Forms.CheckState.Checked
                  : System.Windows.Forms.CheckState.Indeterminate;
        if (title.Box.CheckState != state || (state != System.Windows.Forms.CheckState.Indeterminate) != !title.Box.ThreeState)
        {
            // 半选态需要 ThreeState=true 才能显示；勾/不勾两态则关掉三态
            title.Box.ThreeState = (state == System.Windows.Forms.CheckState.Indeterminate);
            title.Box.CheckState = state;                      // CheckedChanged 由 _syncing 拦截
        }
    }
}

internal static partial class PhoneInputExtensions
{
}

// 入口：创建并显示对话框（隐藏集合来自 Connect 的静态副本，用回调回写）
internal static class HiddenButtonsDialogHost
{
    private static HiddenButtonsForm _inst;
    private class Win32Window : System.Windows.Forms.IWin32Window
    {
        private readonly System.IntPtr _h;
        public Win32Window(System.IntPtr h) { _h = h; }
        public System.IntPtr Handle { get { return _h; } }
    }
    public static void Show(System.Collections.Generic.List<KeyValuePair<string, string>> items,
                            System.Collections.Generic.HashSet<string> hidden, Action<string, bool> onToggle,
                            Func<string, bool> isGroupAllHidden, Func<string, bool> isGroupNoneHidden,
                            System.IntPtr ownerHwnd)
    {
        if (_inst != null && !_inst.IsDisposed) { _inst.Close(); _inst = null; }
        _inst = new HiddenButtonsForm(items, hidden, onToggle, isGroupAllHidden, isGroupNoneHidden);
        // 显式 Owner 绑定 Word 主窗：Z 序跟随宿主，不再独立浮在所有窗口前
        if (ownerHwnd != System.IntPtr.Zero) { _inst.Show(new Win32Window(ownerHwnd)); }
        else { _inst.Show(); }
    }
}


// ------------------------------------------------ 中文输入对话框（替换 VB InputBox——按钮文字跟系统区域走，英文系统显示 OK/Cancel）
internal static class ChineseInputDialog
{
    // 返回 null = 用户取消；返回字符串 = 输入内容（可为空）
    public static string Show(string prompt, string title, string defaultValue, System.IntPtr ownerHwnd)
    {
        string result = null;
        using (var form = new System.Windows.Forms.Form())
        {
            form.Text = title;
            form.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
            form.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            form.MaximizeBox = false; form.MinimizeBox = false;
            form.ClientSize = new System.Drawing.Size(448, 116);   // 提示文字较长，360 会截断「字符）」
            form.Font = new System.Drawing.Font("Microsoft YaHei UI", 9.5f);

            var lbl = new System.Windows.Forms.Label
            {
                Text = prompt, AutoSize = true,
                Location = new System.Drawing.Point(16, 16),
            };
            var tb = new System.Windows.Forms.TextBox
            {
                Text = defaultValue ?? "",
                Location = new System.Drawing.Point(16, 42),
                Size = new System.Drawing.Size(416, 24),
            };
            var ok = new System.Windows.Forms.Button
            {
                Text = "确定", DialogResult = System.Windows.Forms.DialogResult.OK,
                Location = new System.Drawing.Point(284, 80), Size = new System.Drawing.Size(68, 26),
            };
            var cancel = new System.Windows.Forms.Button
            {
                Text = "取消", DialogResult = System.Windows.Forms.DialogResult.Cancel,
                Location = new System.Drawing.Point(360, 80), Size = new System.Drawing.Size(68, 26),
            };
            form.AcceptButton = ok; form.CancelButton = cancel;
            form.Controls.AddRange(new System.Windows.Forms.Control[] { lbl, tb, ok, cancel });
            form.Shown += (s, e) => { tb.Focus(); tb.SelectAll(); };

            System.Windows.Forms.DialogResult dr;
            var owner = new System.Windows.Forms.IWin32Window[] { null };
            // 用轻量 IWin32Window 包装宿主句柄（Owner 绑定，Z 序跟随宿主）
            if (ownerHwnd != System.IntPtr.Zero)
            {
                owner[0] = new Win32WindowLite(ownerHwnd);
                dr = form.ShowDialog(owner[0]);
            }
            else { dr = form.ShowDialog(); }
            if (dr == System.Windows.Forms.DialogResult.OK) { result = tb.Text; }
        }
        return result;
    }

    private sealed class Win32WindowLite : System.Windows.Forms.IWin32Window
    {
        private readonly System.IntPtr _h;
        public Win32WindowLite(System.IntPtr h) { _h = h; }
        public System.IntPtr Handle { get { return _h; } }
    }
}
