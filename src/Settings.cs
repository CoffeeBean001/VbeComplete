// 配置中心：settings.ini 的唯一读写入口。
//
// 优先级（第一个"能认出来的"赢）：环境变量 > settings.ini > 代码默认值。
// 认不出的值（`AUTO_SPACE = maybe`）继续往下找，绝不因为写错一个词就让功能失效。

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace VbeComplete
{
    internal static class Settings
    {
        public const string PREFIX = "VBECOMPLETE_";

        private static readonly Dictionary<string, string> _ini =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private static string _home;
        private static string _lastError = "";

        /// <summary>项目根目录（含 settings.ini / wordbank 的那个目录）。</summary>
        public static string Home
        {
            get
            {
                if (_home != null) return _home;
                string env = Environment.GetEnvironmentVariable(PREFIX + "HOME");
                if (!string.IsNullOrEmpty(env) && Directory.Exists(env)) { _home = env; return _home; }
                // 从 exe 所在目录向上最多找 8 层，落在含 settings.example.ini 的目录上
                var dir = new DirectoryInfo(AppContext.BaseDirectory);
                for (int i = 0; i < 8 && dir != null; i++, dir = dir.Parent)
                {
                    if (File.Exists(Path.Combine(dir.FullName, "settings.example.ini")))
                    {
                        _home = dir.FullName;
                        return _home;
                    }
                }
                _home = AppContext.BaseDirectory;
                return _home;
            }
        }

        /// <summary>settings.ini 的实际路径（环境变量 VBECOMPLETE_SETTINGS 优先）。</summary>
        public static string IniPath()
        {
            string path = Environment.GetEnvironmentVariable(PREFIX + "SETTINGS");
            return string.IsNullOrEmpty(path) ? Path.Combine(Home, "settings.ini") : path;
        }

        public static void Load()
        {
            Invalidate();             // ★ini 变了 ⇒ 缓存里的旧值全部作废
            string path = IniPath();
            _ini.Clear();
            if (!File.Exists(path)) return;
            try
            {
                string section = "";
                foreach (var raw in File.ReadAllLines(path, Encoding.UTF8))
                {
                    string line = raw.Trim();
                    if (line.Length == 0 || line[0] == ';' || line[0] == '#') continue;
                    if (line[0] == '[' && line[line.Length - 1] == ']')
                    {
                        section = line.Substring(1, line.Length - 2).Trim();
                        continue;
                    }
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;
                    if (!string.Equals(section, "settings", StringComparison.OrdinalIgnoreCase) &&
                        section.Length != 0)
                        continue;
                    string k = line.Substring(0, eq).Trim();
                    string v = line.Substring(eq + 1).Trim();
                    // 行尾注释：`AUTO_SPACE = 1   ; 注释`
                    int sc = v.IndexOf(';');
                    if (sc >= 0 && (sc == 0 || v[sc - 1] == ' ' || v[sc - 1] == '\t'))
                        v = v.Substring(0, sc).Trim();
                    if (k.Length > 0) _ini[k] = v;
                }
            }
            catch (Exception e) { _lastError = e.Message; }
        }

        public static string LastError() => _lastError;

        /// <summary>
        /// **只看 settings.ini** 里那一项的值（不吃环境变量、不吃默认值）。
        /// 设置界面用它判断"这一项用户改过没有" —— 环境变量是临时覆盖用的，
        /// 不能让它把界面上的勾选状态带跑。
        /// </summary>
        public static string IniValue(string key)
        {
            string v;
            return _ini.TryGetValue(key, out v) ? v : null;
        }

        /// <summary>
        /// 一次要写进 settings.ini 的一项。<see cref="Value"/> 为 null = 恢复默认（把那行注释掉）。
        /// </summary>
        internal struct IniEdit
        {
            public readonly string Key;
            public readonly string Value;
            public readonly string CommentValue;

            public IniEdit(string key, string value, string commentValue)
            {
                Key = key;
                Value = value;
                CommentValue = commentValue;
            }
        }

        /// <summary>
        /// 把一项写进 settings.ini 的 `[settings]` 段，并立刻重新 Load（本进程马上生效）。
        /// `value == null` = 恢复默认：把那一行**注释掉**而不是删掉（行上面就是它的说明书）。
        /// 找不到那一行就把新行插在段尾（手写的 ini 可能压根没这一项）。
        /// </summary>
        public static bool Set(string key, string value) =>
            ApplyBatch(new[] { new IniEdit(key, value, null) });

        /// <summary>
        /// 恢复默认：把那一行重新注释掉，并把值写回 <paramref name="defaultValue"/>。
        /// ★不能只写 `; KEY =`（模板里的值本身就是说明书）；也不能沿用行上原有的值 ——
        ///   活行上是用户改的值（比如 0），注释保留它会让"注释掉 = 用默认值"变成"看起来还关着"。
        /// </summary>
        public static bool Reset(string key, string defaultValue) =>
            ApplyBatch(new[] { new IniEdit(key, null, defaultValue) });

        /// <summary>
        /// 批量写（设置界面「保存」一次改十几项）：**只读一次、只写一次、只 Load 一次**。
        /// 逐项 Set 是 20 项 = 20 次"读全文 + 重写全文 + 重新解析"，家目录在 OneDrive /
        /// 网络盘上时点一次保存要卡一下，中途某项失败还会留下"一半新一半旧"的 ini。
        /// 全在内存里改完再原子替换，要么全成、要么原样不动。
        /// </summary>
        public static bool ApplyBatch(IList<IniEdit> edits)
        {
            if (edits == null || edits.Count == 0) return true;
            string path = IniPath();
            try
            {
                var lines = File.Exists(path)
                    ? new List<string>(File.ReadAllLines(path, Encoding.UTF8))
                    : new List<string> { "[settings]" };

                bool any = false;
                foreach (var e in edits)
                    if (ApplyOne(lines, e.Key, e.Value, e.CommentValue)) any = true;

                // 全部都是"没动过"（比如设置界面把所有项都改回了打开时的值）：
                // 不写文件，只把缓存对齐一下。
                if (!any) { Load(); return true; }

                WriteLinesAtomic(path, lines);
                Load();                    // 立即生效（本进程内所有 Settings.X 都是现读的）
                return true;
            }
            catch (Exception e)
            {
                _lastError = "写 settings.ini 失败：" + e.Message;
                return false;
            }
        }

        /// <summary>
        /// 原子替换：先写 `settings.ini.tmp`，再 `File.Replace` 换上去。
        /// ★为什么必须原子：写到一半断电 / 被 OneDrive 同步锁住，会留下**半张 ini** ——
        ///   下次启动整个 [settings] 段都读不出来，用户看到的是"我改的设置全丢了"。
        /// </summary>
        private static void WriteLinesAtomic(string path, List<string> lines)
        {
            string full = System.IO.Path.GetFullPath(path);
            string dir = System.IO.Path.GetDirectoryName(full);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);

            string tmp = full + ".tmp";
            File.WriteAllLines(tmp, lines.ToArray(), new UTF8Encoding(false));
            try
            {
                if (File.Exists(full)) File.Replace(tmp, full, null);
                else File.Move(tmp, full);
            }
            catch
            {
                // 网络盘 / 被占用的 ini：Replace 可能不被支持。退回直接覆盖 ——
                // 宁可少一次原子性，也不能让"保存"直接失败。
                File.WriteAllLines(full, lines.ToArray(), new UTF8Encoding(false));
                try { File.Delete(tmp); } catch { }
            }
        }

        /// <summary>在内存里的行数组上应用一项改动；返回 true = 真的改了内容。</summary>
        private static bool ApplyOne(List<string> lines, string key, string value, string commentValue)
        {
            if (string.IsNullOrWhiteSpace(key)) return false;
            key = key.Trim();

            string section = "";
            int hit = -1, lastInSection = -1, secLine = -1;
            for (int i = 0; i < lines.Count; i++)
            {
                string t = lines[i].Trim();
                if (t.Length == 0) continue;
                if (t[0] == '[')
                {
                    section = t.Trim('[', ']').Trim();
                    if (string.Equals(section, "settings", StringComparison.OrdinalIgnoreCase))
                        secLine = i;
                    continue;
                }
                // 只认 `[settings]` 段（以及还没有任何段头的老式 ini）
                if (section.Length != 0 &&
                    !string.Equals(section, "settings", StringComparison.OrdinalIgnoreCase))
                    continue;
                lastInSection = i;

                // 行首的注释符剥掉再认键名：模板里每一项都是 `; KEY = 默认值`
                string body = t;
                int c = 0;
                while (c < body.Length && (body[c] == ';' || body[c] == '#')) c++;
                body = body.Substring(c).TrimStart();
                int eq = body.IndexOf('=');
                if (eq <= 0) continue;
                if (string.Equals(body.Substring(0, eq).Trim(), key,
                        StringComparison.OrdinalIgnoreCase))
                {
                    hit = i;
                    break;
                }
            }

            string newLine;
            if (value == null)
            {
                // 注释掉的那一行：优先用调用方给的模板默认值；没给就从原行里把值抄下来
                // （原行本来就是注释时它一般就是模板值）。
                string keep = commentValue;
                if (keep == null && hit >= 0)
                {
                    string old = lines[hit].Trim().TrimStart(';', '#').Trim();
                    int e2 = old.IndexOf('=');
                    if (e2 > 0) keep = old.Substring(e2 + 1).Trim();
                }
                newLine = "; " + key + " =" + (string.IsNullOrEmpty(keep) ? "" : " " + keep);
            }
            else newLine = key + " = " + value;

            if (hit >= 0)
            {
                if (string.Equals(lines[hit], newLine, StringComparison.Ordinal)) return false;
                lines[hit] = newLine;
            }
            else if (lastInSection >= 0) lines.Insert(lastInSection + 1, newLine);
            else if (secLine >= 0) lines.Insert(secLine + 1, newLine);
            else { lines.Add("[settings]"); lines.Add(newLine); }
            return true;
        }

        /// <summary>取原始字符串；都没有就返回 null。</summary>
        public static string Raw(string key)
        {
            if (key == null) return null;
            lock (_rawLock)
            {
                // 配置快照缓存。Raw() 一次要打两次 Environment.GetEnvironmentVariable
                //   （实测未命中 ~1.1µs/次），而热路径上问得很勤：Engine 建池子时
                //   **每个候选**都要问一次 NO_FORM_CTL，钩子每吞一次 Shift 组合键也要
                //   问一次 NO_AUTOPAIR —— 200 个候选就是 400 次环境变量 API ≈ 0.44ms/键，纯白扔。
                //   现在缓存住；改 ini（Load）或改环境变量（SetEnv）时立刻作废，
                //   另有 1 秒 TTL 兜底（万一有谁绕过 SetEnv 改了环境变量，最多陈旧 1 秒）。
                long now = Environment.TickCount64;
                if (now - _rawCacheTick >= RawCacheTicks)
                {
                    _rawCache.Clear();
                    _rawCacheTick = now;
                }
                string hit;
                if (_rawCache.TryGetValue(key, out hit)) return hit;
                string v = ReadRaw(key);
                _rawCache[key] = v;
                return v;
            }
        }

        /// <summary>真的去读一遍（环境变量 > settings.ini），不碰缓存。</summary>
        private static string ReadRaw(string key)
        {
            // 顺序必须与文件头声明的一致：环境变量 > settings.ini > 默认值。
            // 反过来写 ini 先，env 就永远盖不住 ini —— 想临时换库根本换不动。
            string v = Environment.GetEnvironmentVariable(PREFIX + key);
            if (!string.IsNullOrEmpty(v)) return v;
            // 也认不带前缀的环境变量（老用户的 set AUTO_SPACE=1）
            v = Environment.GetEnvironmentVariable(key);
            if (!string.IsNullOrEmpty(v)) return v;
            if (_ini.TryGetValue(key, out v) && v.Length > 0) return v;
            return null;
        }

        /// <summary>配置缓存作废（改了 ini 或改了环境变量之后必须调）。</summary>
        public static void Invalidate()
        {
            lock (_rawLock)
            {
                _rawCache.Clear();
                _rawCacheTick = Environment.TickCount64;
            }
        }

        /// <summary>
        /// 设置进程环境变量（并让配置缓存作废）。
        /// ★**所有改环境变量的地方都必须走这里** —— 直接调 Environment.SetEnvironmentVariable
        ///   的话，缓存里留的还是旧值（换库路径会读到旧库）。
        /// </summary>
        public static void SetEnv(string name, string value)
        {
            Environment.SetEnvironmentVariable(name, value);
            Invalidate();
        }

        private static readonly Dictionary<string, string> _rawCache =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private static readonly object _rawLock = new object();
        private static long _rawCacheTick;
        private const long RawCacheTicks = 1000;      // 1 秒兜底 TTL

        private static bool? _boolOf(string s)
        {
            if (s == null) return null;
            switch (s.Trim().ToLowerInvariant())
            {
                case "1": case "true": case "yes": case "on": return true;
                case "0": case "false": case "no": case "off": return false;
                default: return null;   // 认不出 -> 继续往下找
            }
        }

        public static bool Flag(string key, bool def)
        {
            var b = _boolOf(Raw(key));
            return b ?? def;
        }

        public static int Int(string key, int def, int min = int.MinValue, int max = int.MaxValue)
        {
            string s = Raw(key);
            int v;
            if (s != null && int.TryParse(s.Trim(), NumberStyles.Integer,
                    CultureInfo.InvariantCulture, out v))
                return Math.Max(min, Math.Min(max, v));
            return def;
        }

        public static double Double(string key, double def)
        {
            string s = Raw(key);
            double v;
            if (s != null && double.TryParse(s.Trim(), NumberStyles.Float,
                    CultureInfo.InvariantCulture, out v))
                return v;
            return def;
        }
    }
}
