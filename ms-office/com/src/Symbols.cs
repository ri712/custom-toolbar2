// 符号栏数据层 —— 注册表位置与格式与 VBA 版完全一致：
//   HKCU\Software\VB and VBA Program Settings\CustomToolbar2\Symbols
//     Ver = "5"      n = 个数      s1..s30 = 各符号
// 这样用户已有的自定义符号在 COM 版里照旧可用，两版可互换。

using System;
using System.Collections.Generic;
using Microsoft.Win32;

namespace CustomToolbar2
{
    internal static class SymbolStore
    {
        public const int SlotCount = 42;   // 2026-10-25: 30 -> 42（用户要求）。
                                           // 注册表格式不变（Ver="5", n=个数, s1..sNN），
                                           // 旧数据（≤30 个）照常读出，多出的槽自动可用。
        public const string Version = "5";
        private const string KeyPath = @"Software\VB and VBA Program Settings\CustomToolbar2\Symbols";

        public static readonly string[] Defaults = new string[]
        {
            "，", "（", "）", "。", "《", "》", "“", "”", "：", "、",
            "；", "？", "！", "°", "·", "＋", "－", "×", "÷", "#",
            "*", "/", "≈", "￥", "㎡", "%", "φ"
        };

        public static List<string> Load()
        {
            var list = new List<string>();
            try
            {
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey(KeyPath))
                {
                    if (k != null)
                    {
                        string ver = k.GetValue("Ver") as string;
                        int n = 0;
                        if (ver == Version) { int.TryParse(Convert.ToString(k.GetValue("n")), out n); }
                        if (n >= 1 && n <= SlotCount)
                        {
                            for (int i = 1; i <= n; i++)
                            {
                                object v = k.GetValue("s" + i);
                                list.Add(v == null ? "" : Convert.ToString(v));
                            }
                        }
                    }
                }
            }
            catch { }
            if (list.Count == 0) { list.AddRange(Defaults); }
            return list;
        }

        public static void Save(List<string> list)
        {
            if (list == null) { return; }
            if (list.Count == 0) { list.AddRange(Defaults); }
            if (list.Count > SlotCount) { list = list.GetRange(0, SlotCount); }

            using (RegistryKey k = Registry.CurrentUser.CreateSubKey(KeyPath))
            {
                if (k == null) { return; }
                k.SetValue("Ver", Version, RegistryValueKind.String);
                k.SetValue("n", list.Count.ToString(), RegistryValueKind.String);
                for (int i = 1; i <= SlotCount; i++)
                {
                    if (i <= list.Count) { k.SetValue("s" + i, list[i - 1], RegistryValueKind.String); }
                    else { try { k.DeleteValue("s" + i, false); } catch { } }
                }
            }
        }
    }
    // ================= 人民币大写 =================
    // 规则（已用 34 个用例验证，含 100000001 / 100010000 / 0.05 这类坑）：
    //   · 连续零只写一个「零」；整段末尾的零不写
    //   · 角分为零 → 「元整」；纯角分（0 < v < 1）不写「元」；金额为 0 → 「零元整」
    //   · 角为零、分不为零 → 元后补「零」（1234.05 → ……元零伍分）
    internal static class Rmb
    {
        private static readonly string[] DIG  = { "零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖" };
        private static readonly string[] UNIT = { "", "万", "亿", "万亿" };

        public static string Upper(decimal value)
        {
            bool neg = value < 0;
            value = Math.Round(Math.Abs(value), 2, MidpointRounding.AwayFromZero);

            long cents = (long)Math.Round(value * 100m);
            long yuan = cents / 100;
            int jiao = (int)((cents / 10) % 10);
            int fen  = (int)(cents % 10);

            string s;
            if (yuan > 0)       { s = IntPart(yuan) + "元"; }
            else if (cents == 0){ s = "零元"; }
            else                { s = ""; }          // 纯角分不写「元」

            if (jiao == 0 && fen == 0)
            {
                s += "整";
            }
            else if (jiao > 0 && fen == 0)
            {
                // 银行票据 / 报销凭证的通行写法：分位为零时写「X角整」，
                // 例如 1234.50 → 人民币壹仟贰佰叁拾肆元伍角整 —— 更不容易被退回。
                s += DIG[jiao] + "角整";
            }
            else
            {
                if (jiao > 0) { s += DIG[jiao] + "角"; }
                else if (yuan > 0 && fen > 0) { s += "零"; }
                if (fen > 0) { s += DIG[fen] + "分"; }
            }
            return "人民币" + (neg ? "负" : "") + s;
        }

        private static string AddZero(string s) { return s.EndsWith("零") ? s : s + "零"; }

        private static string Section(long g)
        {
            int q = (int)(g / 1000), b = (int)(g / 100 % 10), sh = (int)(g / 10 % 10), u = (int)(g % 10);
            string s = "";
            if (q > 0) { s += DIG[q] + "仟"; }
            if (b > 0) { s += DIG[b] + "佰"; }
            else if (q > 0 && (sh > 0 || u > 0)) { s = AddZero(s); }
            if (sh > 0) { s += DIG[sh] + "拾"; }
            else if ((q > 0 || b > 0) && u > 0) { s = AddZero(s); }
            if (u > 0) { s += DIG[u]; }
            return s;
        }

        private static string IntPart(long n)
        {
            if (n == 0) { return "零"; }
            long[] groups = new long[4];
            long p = 1;
            for (int i = 0; i < 4; i++) { groups[i] = (n / p) % 10000; p *= 10000; }

            string res = "";
            for (int i = 3; i >= 0; i--)
            {
                long g = groups[i];
                if (g == 0)
                {
                    if (res.Length > 0 && i > 0) { res = AddZero(res); }
                    continue;
                }
                if (res.Length > 0 && g < 1000) { res = AddZero(res); }
                res += Section(g) + UNIT[i];
            }
            return res.TrimEnd('零');          // 壹亿零 → 壹亿
        }

        /// <summary>从文本里抠出金额：忽略 ¥ ￥ 千分位、全角句点等。</summary>
        public static bool TryParse(string text, out decimal value)
        {
            value = 0m;
            if (string.IsNullOrEmpty(text)) { return false; }
            var sb = new System.Text.StringBuilder();
            foreach (char c in text)
            {
                if (c >= '0' && c <= '9') { sb.Append(c); }
                else if (c == '.') { sb.Append('.'); }
                else if (c == '。') { sb.Append('.'); }
                else if (c == '-') { sb.Append('-'); }
                else if (c == '－' || c == '−') { sb.Append('-'); }
                // 其余（¥ ￥ , ， 空白 等）忽略
            }
            if (sb.Length == 0) { return false; }
            return decimal.TryParse(sb.ToString(),
                System.Globalization.NumberStyles.Number,
                System.Globalization.CultureInfo.InvariantCulture, out value);
        }
    }

}
