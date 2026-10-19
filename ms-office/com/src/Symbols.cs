// 符号栏数据层 —— 注册表位置与格式与 VBA 版完全一致：
//   HKCU\Software\VB and VBA Program Settings\ClassicToolbar\Symbols
//     Ver = "5"      n = 个数      s1..s30 = 各符号
// 这样用户已有的自定义符号在 COM 版里照旧可用，两版可互换。

using System;
using System.Collections.Generic;
using Microsoft.Win32;

namespace ClassicToolbar
{
    internal static class SymbolStore
    {
        public const int SlotCount = 30;
        public const string Version = "5";
        private const string KeyPath = @"Software\VB and VBA Program Settings\ClassicToolbar\Symbols";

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
}
