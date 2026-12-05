// 让托盘图标常驻（不被 Win11 折叠进 ^ 溢出区）。
// Win11 把每个图标的状态记在 HKCU\Control Panel\NotifyIconSettings\<id>：按
// ExecutablePath 精确找到自己那条，只把 IsPromoted 置 1，绝不碰别人的。
// 这条记录在图标第一次出现时才创建，找不到就安静返回。

using System;
using Microsoft.Win32;

namespace VbeComplete
{
    internal static class TrayPin
    {
        private const string Root = @"Control Panel\NotifyIconSettings";

        /// <summary>尽力把自己的托盘图标设为"始终显示"。失败不影响任何功能。</summary>
        public static void EnsureVisible()
        {
            string exe = AutoStart.ExePath();
            if (string.IsNullOrEmpty(exe)) return;

            try
            {
                using (var root = Registry.CurrentUser.OpenSubKey(Root, true))
                {
                    if (root == null) return;          // 老系统 / 精简版没有这个键
                    foreach (string id in root.GetSubKeyNames())
                    {
                        try
                        {
                            using (var k = root.OpenSubKey(id, true))
                            {
                                if (k == null) continue;
                                string p = k.GetValue("ExecutablePath") as string;
                                if (string.IsNullOrEmpty(p)) continue;
                                if (!string.Equals(p, exe, StringComparison.OrdinalIgnoreCase)) continue;

                                object raw = k.GetValue("IsPromoted");
                                int cur = raw is int i ? i : (raw is long l ? (int)l : 0);
                                if (cur != 1) k.SetValue("IsPromoted", 1, RegistryValueKind.DWord);
                            }
                        }
                        catch { }
                    }
                }
            }
            catch { }
        }
    }
}
