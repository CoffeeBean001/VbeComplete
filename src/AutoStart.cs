// 开机自启：在 HKCU\...\Run 下登记一个值（免 UAC、可逆）。
// 注册表是"结果"、autostart.txt 是"意图"：每次启动按意图修一遍注册表，
// 换目录、被清理软件动过都能自愈。
// 删除前一律过 IsOurCommand —— 历史值名（`VbeComplete`）要清，但绝不误删别家的同名值。

using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Win32;

namespace VbeComplete
{
    internal static class AutoStart
    {
        private const string RunKey = @"Software\Microsoft\Windows\CurrentVersion\Run";

        /// <summary>当前使用的值名。</summary>
        private const string ValueName = "VbeComplete-CS";

        /// <summary>另外两个可能存在的值名 —— 清理 / 识别时一并算作"我们自己"，
        /// 免得换过名字的旧登记项被漏掉、在注册表里留两条。</summary>
        private static readonly string[] LegacyNames = { "VbeComplete" };

        private const string StateFile = "autostart.txt";

        private static string StatePath => Path.Combine(Settings.Home, StateFile);

        /// <summary>主名 + 历史别名，按"先主后旧"排列。</summary>
        private static string[] AllNames()
        {
            var list = new List<string>(1 + LegacyNames.Length);
            list.Add(ValueName);
            list.AddRange(LegacyNames);
            return list.ToArray();
        }

        /// <summary>要登记的完整命令行（带引号，防路径里有空格）。</summary>
        public static string CommandLine
        {
            get
            {
                string exe = ExePath();
                if (string.IsNullOrEmpty(exe)) return null;
                return "\"" + exe + "\"";
            }
        }

        /// <summary>
        /// 当前进程的真实 exe 路径。单文件发布时 `ProcessPath` 就是 `dist\VbeComplete.exe`；
        /// 极端情况下取不到，退回 `Application.ExecutablePath`（apphost 路径）。
        /// </summary>
        public static string ExePath()
        {
            try
            {
                string p = Environment.ProcessPath;
                if (!string.IsNullOrEmpty(p) &&
                    p.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                {
                    // `dotnet run` / `dotnet xxx.dll` 启动时 ProcessPath 是 dotnet.exe。
                    // 把那个登记进 Run 键，开机只会跑一个什么参数都没有的 dotnet
                    // （窗口一闪就没了）。这种情况退回 apphost 路径。
                    string stem = Path.GetFileNameWithoutExtension(p);
                    if (!string.Equals(stem, "dotnet", StringComparison.OrdinalIgnoreCase))
                        return p;
                }
            }
            catch { }
            try { return System.Windows.Forms.Application.ExecutablePath; } catch { }
            return null;
        }

        /// <summary>从注册表里的命令行取出 exe 路径（能处理 `"C:\a b\x.exe" -arg`）。</summary>
        private static string ExeIn(string cmdline)
        {
            if (string.IsNullOrWhiteSpace(cmdline)) return "";
            string s = cmdline.Trim();
            if (s[0] == '"')
            {
                int q = s.IndexOf('"', 1);
                if (q > 0) return s.Substring(1, q - 1).Trim();
            }
            // 没引号：退到第一个 ".exe" 为止（路径里可能有空格，不能简单按空格切）
            int e = s.IndexOf(".exe", StringComparison.OrdinalIgnoreCase);
            if (e > 0) return s.Substring(0, e + 4).Trim();
            return s;
        }

        /// <summary>
        /// 这条注册表值是不是"我们这份 exe"的。判据分两级：
        ///   1) 同目录、同名 → 一定是；
        ///   2) 不同目录但那个文件已经不在了 → 是当年登记后挪走/删掉的失效项，也算。
        /// 只看文件名不够：别家可能也有个 VbeComplete.exe，那种文件还在的不许动。
        /// </summary>
        internal static bool IsOurCommand(string value)
        {
            string exe = ExeIn(value);
            if (string.IsNullOrEmpty(exe)) return false;
            string me = ExePath();
            if (string.IsNullOrEmpty(me)) return false;
            if (!string.Equals(Path.GetFileName(exe), Path.GetFileName(me),
                               StringComparison.OrdinalIgnoreCase))
                return false;
            if (SameDir(exe, me)) return true;
            try { return !File.Exists(exe); } catch { return false; }
        }

        /// <summary>Run 键里所有"属于我们"的项：(值名, 命令行)。</summary>
        private static List<KeyValuePair<string, string>> Ours()
        {
            var list = new List<KeyValuePair<string, string>>();
            try
            {
                using (var k = Registry.CurrentUser.OpenSubKey(RunKey, false))
                {
                    if (k == null) return list;
                    foreach (var name in AllNames())
                    {
                        string v = k.GetValue(name) as string;
                        if (string.IsNullOrWhiteSpace(v)) continue;
                        if (!IsOurCommand(v)) continue;
                        list.Add(new KeyValuePair<string, string>(name, v));
                    }
                }
            }
            catch { }
            return list;
        }

        /// <summary>注册表里现在有没有"我们这一份"（主名优先，附带把值读出来）。</summary>
        public static bool IsRegistered(out string value)
        {
            value = null;
            var ours = Ours();
            if (ours.Count == 0) return false;
            foreach (var kv in ours)
            {
                if (kv.Key == ValueName) { value = kv.Value; return true; }
            }
            value = ours[0].Value;
            return true;
        }

        /// <summary>用户意图：读 marker，没有就按配置（默认开）。</summary>
        public static bool Desired
        {
            get
            {
                try
                {
                    if (File.Exists(StatePath))
                    {
                        string s = File.ReadAllText(StatePath).Trim();
                        if (s == "0") return false;
                        if (s == "1") return true;
                    }
                }
                catch { }
                return Settings.Flag("AUTO_START", true);
            }
        }

        /// <summary>用户从托盘菜单切换：先记住意图，再立刻落到注册表。</summary>
        public static bool SetEnabled(bool on)
        {
            try
            {
                File.WriteAllText(StatePath, on ? "1" : "0");
            }
            catch { }
            return Apply(on);
        }

        /// <summary>
        /// 启动时调用：按意图把注册表修正到"该有的样子"。
        /// 已一致就一个字节都不写（省得每次开机都碰注册表）。
        /// </summary>
        public static void Sync()
        {
            var ours = Ours();

            if (!Desired)
            {
                // 没勾：值还在就删掉（别的工具写回来的、早期版本留下的旧值名，一并清掉）
                if (ours.Count > 0) Apply(false);
                return;
            }

            string cmd = CommandLine;
            if (cmd == null) return;

            // 已经是"恰好一条、主名、内容对得上"就不用动
            if (ours.Count == 1 &&
                ours[0].Key == ValueName &&
                string.Equals(ours[0].Value, cmd, StringComparison.OrdinalIgnoreCase))
                return;

            // "路径不一样就直接改写"是危险的：任何一次从 bin\Release、临时解压目录运行，
            // 都会把用户装好的正式版登记顶掉（表现为开机后跑的是调试产物、甚至跑不起来）。
            // 规则：主名那条指向的文件还在、且和当前 exe 不在同一个目录 ⇒ 不覆盖。
            // 只有"旧值已经失效"或"同一个目录里换了文件名"才自动修。
            string mainVal = null;
            foreach (var kv in ours)
            {
                if (kv.Key == ValueName) { mainVal = kv.Value; break; }
            }
            if (mainVal != null)
            {
                string oldExe = ExeIn(mainVal);
                bool oldAlive = !string.IsNullOrEmpty(oldExe) && File.Exists(oldExe);
                if (oldAlive && !SameDir(oldExe, ExeIn(cmd))) return;
            }

            Apply(true);
        }

        private static bool SameDir(string a, string b)
        {
            try
            {
                string da = Path.GetDirectoryName(Path.GetFullPath(a));
                string db = Path.GetDirectoryName(Path.GetFullPath(b));
                return string.Equals(da, db, StringComparison.OrdinalIgnoreCase);
            }
            catch { return false; }
        }

        /// <summary>写 / 删注册表。on=true 时顺手把历史值名归一（只留主名一条）。</summary>
        private static bool Apply(bool on)
        {
            string cmd = CommandLine;
            try
            {
                using (var k = Registry.CurrentUser.CreateSubKey(RunKey, true))
                {
                    if (k == null) return false;
                    if (on)
                    {
                        if (cmd == null) return false;
                        k.SetValue(ValueName, cmd, RegistryValueKind.String);
                        // 归一：指向我们这份 exe 的旧值名删掉，免得开机被拉起两次
                        foreach (var n in LegacyNames)
                        {
                            string v = k.GetValue(n) as string;
                            if (string.IsNullOrWhiteSpace(v)) continue;
                            if (IsOurCommand(v)) k.DeleteValue(n, false);
                        }
                        return true;
                    }

                    // 关闭：所有"我们的"值名一起删；同名但指向别处有效程序的键不动
                    foreach (var n in AllNames())
                    {
                        string v = k.GetValue(n) as string;
                        if (v == null) continue;
                        if (IsOurCommand(v)) k.DeleteValue(n, false);
                    }
                    return true;
                }
            }
            catch
            {
                return false;
            }
        }
    }
}
