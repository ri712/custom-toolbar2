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
                if (_running) { ActivateForm(); return null; }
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
    }

    // 二维码弹窗（非模态、无边框、可拖动空白处移动）
    internal sealed class PhoneInputForm : Form
    {
        private readonly Label _urlLabel;
        private readonly string _url;
        private bool _dragging;
        private Point _dragStart;

        public PhoneInputForm(string ip, int port, string token, string accent, Bitmap qr, Point anchor)
        {
            Text = "手机扫码输入";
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
            closeBtn.Click += new EventHandler(delegate(object s, EventArgs e) { Close(); });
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

            FormClosing += new FormClosingEventHandler(delegate(object s, FormClosingEventArgs e)
            {
                PhoneInput.Stop();
            });
        }
    }
}


// ------------------------------------------------ 浮动提示窗（按钮下方，点其它地方消失）
internal class HintForm : System.Windows.Forms.Form
{
    public HintForm(string text)
    {
        FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
        StartPosition = System.Windows.Forms.FormStartPosition.Manual;
        TopMost = true;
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
        Deactivate += (s, e) => Close();                             // 点其它地方（失焦）→ 关闭
    }
}



// ------------------------------------------------ 行距浮窗（自定义控件版：面板式下拉 + 数值框，高度 22 紧凑）
internal class LineSpacingForm : System.Windows.Forms.Form
{
    private static LineSpacingForm _inst;
    internal static bool IsVisible { get { return _inst != null && !_inst.IsDisposed; } }
    private System.Windows.Forms.Label _ruleText;       // 当前项显示（面板式下拉）
    private System.Windows.Forms.TextBox _value;        // 数值（TextBox 高度可自由控制）
    private System.Windows.Forms.Label _lblUnit;
    private Func<Tuple<int, double>> _getCur;
    private Action<int, double> _apply;
    private int _rule;
    private bool _loading;
    private bool _suppressDeactivate;                // 列表浮出期间不触发浮窗失焦关闭

    private static readonly string[] RuleNames = { "单倍行距", "1.5 倍行距", "2 倍行距", "最小值", "固定值", "多倍行距" };

    public static void Toggle(Func<Tuple<int, double>> getCur, Action<int, double> apply, Action onClosed = null)
    {
        if (_inst != null && !_inst.IsDisposed) { _inst.Close(); _inst = null; if (onClosed != null) { onClosed(); } return; }
        _inst = new LineSpacingForm(getCur, apply);
        System.Drawing.Point p = System.Windows.Forms.Cursor.Position;
        _inst.Location = new System.Drawing.Point(p.X + 8, p.Y + 22);
        if (onClosed != null) { _inst.FormClosed += (s, e) => onClosed(); }
        _inst.Show();
        _inst.Activate();
    }

    public LineSpacingForm(Func<Tuple<int, double>> getCur, Action<int, double> apply)
    {
        _getCur = getCur; _apply = apply;
        FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
        StartPosition = System.Windows.Forms.FormStartPosition.Manual;
        TopMost = true;
        ShowInTaskbar = false;
        BackColor = System.Drawing.Color.White;
        AutoSize = true;
        AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink;
        Padding = new System.Windows.Forms.Padding(6, 3, 6, 3);
        Font = new System.Drawing.Font("Microsoft YaHei UI", 11f);
        Deactivate += (s, e) => { if (!_suppressDeactivate) { Close(); } };   // 列表浮出期间抑制（焦点移到列表不算失焦）
        FormClosed += (s, e) => _inst = null;

        var flow = new System.Windows.Forms.FlowLayoutPanel { FlowDirection = System.Windows.Forms.FlowDirection.LeftToRight, AutoSize = true, WrapContents = false };
        flow.Controls.Add(new System.Windows.Forms.Label { Text = "行距:", AutoSize = true, Margin = new System.Windows.Forms.Padding(3, 5, 3, 0) });
        // 自定义下拉面板（高 22，点击浮出选项列表）
        _ruleText = new System.Windows.Forms.Label
        {
            Text = "", AutoSize = false, Size = new System.Drawing.Size(100, 22),
            BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle,
            BackColor = System.Drawing.Color.White,
            TextAlign = System.Drawing.ContentAlignment.MiddleLeft,
            Margin = new System.Windows.Forms.Padding(3, 0, 0, 0),
            Cursor = System.Windows.Forms.Cursors.Hand,
        };
        _ruleText.Click += (s, e) => ShowList();
        flow.Controls.Add(_ruleText);
        var btn = new System.Windows.Forms.Button { Text = "▼", Size = new System.Drawing.Size(26, 22), Margin = new System.Windows.Forms.Padding(0, 0, 0, 0) };
        btn.Click += (s, e) => ShowList();
        flow.Controls.Add(btn);
        flow.Controls.Add(new System.Windows.Forms.Label { Text = "设置值:", AutoSize = true, Margin = new System.Windows.Forms.Padding(8, 5, 3, 0) });
        // 数值框（单行 TextBox 高 22，KeyPress 过滤数字）
        _value = new System.Windows.Forms.TextBox { Width = 80, Height = 22, BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle, Margin = new System.Windows.Forms.Padding(3, 0, 3, 0) };
        _value.KeyPress += (s, e) =>
        {
            bool ok = (e.KeyChar >= '0' && e.KeyChar <= '9') || e.KeyChar == '.' || e.KeyChar == 8;
            if (!ok) { e.Handled = true; }
        };
        // 键盘上下键：数值增减（用户要求）
        _value.KeyDown += (s, e) =>
        {
            if (e.KeyCode == System.Windows.Forms.Keys.Up) { Adjust(1); e.Handled = true; e.SuppressKeyPress = true; }
            else if (e.KeyCode == System.Windows.Forms.Keys.Down) { Adjust(-1); e.Handled = true; e.SuppressKeyPress = true; }
        };
        _value.TextChanged += (s, e) => { if (!_loading) { ApplyNow(); } };
        flow.Controls.Add(_value);
        // 数值框右侧的上下小按钮（spinner 样式，用户要求）
        // spinner 横排（用户要求：^ 的反方向符号加到按钮的后面）——▲ 在前，▼ 紧随其后
        // spinner 纵向排列（用户要求）：▲ 上、▼ 下，叠放贴在数值框右侧
        var spin = new System.Windows.Forms.Panel { Size = new System.Drawing.Size(30, 22), Margin = new System.Windows.Forms.Padding(0, 0, 3, 0) };
        var upBtn = new System.Windows.Forms.Button { Size = new System.Drawing.Size(30, 11), Location = new System.Drawing.Point(0, 0), Margin = new System.Windows.Forms.Padding(0), FlatStyle = System.Windows.Forms.FlatStyle.Flat, Image = MakeArrow(true), ImageAlign = System.Drawing.ContentAlignment.MiddleCenter };
        var downBtn = new System.Windows.Forms.Button { Size = new System.Drawing.Size(30, 11), Location = new System.Drawing.Point(0, 11), Margin = new System.Windows.Forms.Padding(0), FlatStyle = System.Windows.Forms.FlatStyle.Flat, Image = MakeArrow(false), ImageAlign = System.Drawing.ContentAlignment.MiddleCenter };
        upBtn.Click += (s, e) => Adjust(1);
        downBtn.Click += (s, e) => Adjust(-1);
        spin.Controls.Add(upBtn);
        spin.Controls.Add(downBtn);
        flow.Controls.Add(spin);
        _lblUnit = new System.Windows.Forms.Label { Text = "", AutoSize = true, Margin = new System.Windows.Forms.Padding(3, 5, 6, 0) };
        flow.Controls.Add(_lblUnit);
        Controls.Add(flow);

        // 初始化为当前段落状态
        _loading = true;
        try
        {
            var cur = getCur();
            int rule = cur.Item1; double val = cur.Item2;
            SetRule(rule);
            UpdateValueEnabled();
            double shown = (rule == 5) ? Math.Round(val / 12.0, 2) : Math.Round(val, 1);
            if (rule >= 3) { _value.Text = shown.ToString(System.Globalization.CultureInfo.InvariantCulture); }
        }
        catch { SetRule(0); }
        _loading = false;
    }

    private void SetRule(int rule)
    {
        _rule = Math.Max(0, Math.Min(5, rule));
        _ruleText.Text = RuleNames[_rule];
        UpdateValueEnabled();
    }

    private void UpdateValueEnabled()
    {
        bool needVal = (_rule >= 3);
        _value.Enabled = needVal;
        _lblUnit.Text = (_rule == 5) ? "倍" : (_rule >= 3 ? "磅" : "");
        if (_rule >= 3 && _value.Text.Length == 0)
        {
            _value.Text = (_rule == 5) ? "1.5" : (_rule == 4 ? "28" : "12");
        }
    }

    // 数值增减（▲▼按钮与键盘上下键共用）：增量 = 磅 1 / 倍 0.5，钳制 0.1~500，写回文本触发应用
    private void Adjust(int sign)
    {
        double inc = (_rule == 5) ? 0.5 : 1.0;
        double cur;
        if (!double.TryParse(_value.Text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out cur)) { cur = (_rule == 5) ? 1.5 : 28; }
        double v = Math.Max(0.1, Math.Min(500, cur + sign * inc));
        string fmt = (_rule == 5) ? "0.##" : "0";
        string txt = v.ToString(fmt, System.Globalization.CultureInfo.InvariantCulture);
        if (txt != _value.Text) { _value.Text = txt; }     // 相同时不写，避免触发一次多余的应用
    }

    // 手绘三角箭头位图（字体方案在 11px 高按钮里会被裁成横条，改用像素级绘制）
    private static System.Drawing.Bitmap MakeArrow(bool up)
    {
        var bmp = new System.Drawing.Bitmap(16, 8);        // 放大：更醒目
        using (var g = System.Drawing.Graphics.FromImage(bmp))
        {
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            using (var br = new System.Drawing.SolidBrush(System.Drawing.Color.FromArgb(50, 50, 50)))
            {
                System.Drawing.PointF[] pts = up
                    ? new[] { new System.Drawing.PointF(1f, 7f), new System.Drawing.PointF(15f, 7f), new System.Drawing.PointF(8f, 1f) }
                    : new[] { new System.Drawing.PointF(1f, 1f), new System.Drawing.PointF(15f, 1f), new System.Drawing.PointF(8f, 7f) };
                g.FillPolygon(br, pts);
            }
        }
        return bmp;
    }

    private void ApplyNow()
    {
        double v;
        if (!double.TryParse(_value.Text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out v)) { return; }
        _apply(_rule, v);
    }

    // 选项列表浮窗（贴在下拉面板下方，点选后关闭）
    // 实例版：贴在下拉面板下方（点选后同步浮窗显示并关闭列表）
    private void ShowList()
    {
        _suppressDeactivate = true;                      // 列表获得焦点时浮窗"失焦"是被动的，不关闭
        System.Drawing.Point pt = _ruleText.PointToScreen(new System.Drawing.Point(0, _ruleText.Height));
        ShowList(pt, (rule) => (rule == 5) ? 1.5 : 12.0, (rule, val) =>
        {
            SetRule(rule);
            if (rule >= 3) { _value.Text = ((rule == 5) ? Math.Round(val / 12.0, 2) : Math.Round(val, 1)).ToString(System.Globalization.CultureInfo.InvariantCulture); }
            ApplyNow();
        }, () => _suppressDeactivate = false);
    }

    // 静态版：▼ 独立按钮回调用——列表出现在鼠标处，选哪项立即应用（保留当前行距值）
    internal static void ShowList(System.Drawing.Point at, Func<int, double> getVal, Action<int, double> apply, Action onClosed = null)
    {
        var list = new System.Windows.Forms.Form
        {
            FormBorderStyle = System.Windows.Forms.FormBorderStyle.None,
            StartPosition = System.Windows.Forms.FormStartPosition.Manual,
            TopMost = true,
            ShowInTaskbar = false,
            BackColor = System.Drawing.Color.White,
        };
        int y = 0;
        for (int i = 0; i < RuleNames.Length; i++)
        {
            var item = new System.Windows.Forms.Label
            {
                Text = RuleNames[i], AutoSize = false, Size = new System.Drawing.Size(130, 24),
                BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle,
                BackColor = System.Drawing.Color.White,
                TextAlign = System.Drawing.ContentAlignment.MiddleLeft,
                Location = new System.Drawing.Point(0, y),
                Cursor = System.Windows.Forms.Cursors.Hand,
                Margin = new System.Windows.Forms.Padding(0),
            };
            int idx = i;
            item.Click += (s, e) => { apply(idx, getVal(idx)); list.Close(); };
            item.MouseEnter += (s, e) => item.BackColor = System.Drawing.Color.FromArgb(225, 238, 252);
            item.MouseLeave += (s, e) => item.BackColor = System.Drawing.Color.White;
            list.Controls.Add(item);
            y += 24;
        }
        list.ClientSize = new System.Drawing.Size(130, y);
        list.Location = new System.Drawing.Point(at.X + 8, at.Y + 22);
        list.Deactivate += (s, e) => list.Close();
        list.Show();
    }
}
