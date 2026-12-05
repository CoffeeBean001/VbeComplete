// 内建名字：语言关键字 / 内建函数 / 内建类型。
// 起事实来源是两个 SQLite 词库，本类只是内存镜像；保留内置种子是为了词库被删 /
//   打不开时补全不变哑巴。
// ★枚举常量一律不收（用户口径："VBA 里枚举太多了，不要作为提示词"）。
// ★VBA_KEYWORDS 是关键字总开关：关掉 = 关键字一条都不提示，函数与类型照旧。

using System;
using System.Collections.Generic;

namespace VbeComplete
{
    internal static class VbaBuiltins
    {
        /// <summary>关键字总开关。★现读而非快照：设置界面里关掉要立刻生效。</summary>
        public static bool EnableKeywords => Settings.Flag("VBA_KEYWORDS", true);

        /// <summary>内建函数 / 内建类型总开关，语义同 <see cref="EnableKeywords"/>。</summary>
        public static bool EnableBuiltins => Settings.Flag("VBA_BUILTINS", true);

        // 三张表的并集。"这个词算不算内建"是热路径（解析一个模块要问几万次、
        //   每批候选还要问一遍），一次哈希查表胜过三次。
        private static readonly HashSet<string> _all = Mk();
        private static readonly HashSet<string> _kw = Mk();
        private static readonly HashSet<string> _kwSpace = Mk();
        private static readonly HashSet<string> _funcs = Mk();
        private static readonly HashSet<string> _types = Mk();
        private static readonly HashSet<string> _parens = Mk();

        private static HashSet<string> Mk() => new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// 首次触碰本类时灌入内置种子。★这一步不能省：Parser / Scope / Rules 在
        /// 词库没打开时会直接问"这是不是关键字"，那时只有内置种子可用。
        /// </summary>
        static VbaBuiltins()
        {
            ApplySeed();
        }

        private static void ApplySeed()
        {
            _kw.Clear(); _kwSpace.Clear(); _funcs.Clear(); _types.Clear(); _parens.Clear();
            _all.Clear();
            foreach (var n in BuiltinTables.Keywords)
            {
                _kw.Add(n);
                if (KeywordSeeds.WantsSpace(n)) _kwSpace.Add(n);
            }
            foreach (var n in BuiltinTables.Functions)
            {
                _funcs.Add(n);
                _parens.Add(n);
            }
            foreach (var n in BuiltinTables.TypeNames) _types.Add(n);

            foreach (var n in _kw) _all.Add(n);
            foreach (var n in _funcs) _all.Add(n);
            foreach (var n in _types) _all.Add(n);
        }

        /// <summary>
        /// 用词库内容替换内存镜像。由 <see cref="WordLibrary.Load"/> 在启动时调一次。
        /// </summary>
        public static void Apply(IEnumerable<KeyValuePair<string, bool>> keywords,
            IEnumerable<KeyValuePair<string, string>> functions, HashSet<string> wantParens)
        {
            _kw.Clear(); _kwSpace.Clear(); _funcs.Clear(); _types.Clear(); _parens.Clear();
            _all.Clear();

            if (keywords != null)
                foreach (var kv in keywords)
                {
                    if (string.IsNullOrEmpty(kv.Key)) continue;
                    _kw.Add(kv.Key);
                    if (kv.Value) _kwSpace.Add(kv.Key);
                }

            if (functions != null)
                foreach (var kv in functions)
                {
                    string w = kv.Key;
                    if (string.IsNullOrEmpty(w)) continue;
                    if (string.Equals(kv.Value, "type", StringComparison.OrdinalIgnoreCase)) _types.Add(w);
                    else _funcs.Add(w);
                }

            if (wantParens != null) foreach (var w in wantParens) if (!string.IsNullOrEmpty(w)) _parens.Add(w);

            foreach (var n in _kw) _all.Add(n);
            foreach (var n in _funcs) _all.Add(n);
            foreach (var n in _types) _all.Add(n);
        }

        public static bool IsBuiltinFunction(string name) =>
            !string.IsNullOrEmpty(name) && _funcs.Contains(name);

        public static bool IsBuiltinType(string name) =>
            !string.IsNullOrEmpty(name) && _types.Contains(name);

        public static bool IsKeyword(string name) =>
            !string.IsNullOrEmpty(name) && _kw.Contains(name);

        /// <summary>这个词算不算"内建词汇"（排序时用来把用户自己的名字排前面）。</summary>
        public static bool IsBuiltin(string name) =>
            !string.IsNullOrEmpty(name) && _all.Contains(name);

        /// <summary>补全后要不要跟一个空格（以词库的 wants_space 为准）。</summary>
        public static bool KeywordWantsSpace(string name) =>
            !string.IsNullOrEmpty(name) && _kwSpace.Contains(name);

        /// <summary>
        /// 是不是"该补一对括号"的可调用名字。
        /// 两道判据问的是不同问题，不能合成一条：
        ///   ① 词库 wants_parens —— 挡住类型名与不可调用语句；
        ///   ② 类型排除 —— 挡住 `String` / `Date` 这类"既是类型又是函数"的双身份名字
        ///      （在 `Dim x As String` 的位置补括号就是语法错误）。
        /// </summary>
        public static bool IsCallableBuiltin(string name) =>
            !string.IsNullOrEmpty(name) && _parens.Contains(name) && !_types.Contains(name);

        /// <summary>图标档位：kw / func / type；不是内建返回 null。</summary>
        public static string KindOf(string name)
        {
            if (string.IsNullOrEmpty(name)) return null;
            if (_funcs.Contains(name)) return "func";
            if (_types.Contains(name)) return "type";
            if (_kw.Contains(name)) return "kw";
            return null;
        }

        /// <summary>给引擎用的内建名总表（函数 / 类型 / 关键字各由自己的开关决定收不收）。</summary>
        public static IEnumerable<string> Pool()
        {
            if (EnableBuiltins)
            {
                foreach (var n in _funcs) yield return n;
                foreach (var n in _types) yield return n;
            }
            if (EnableKeywords)
                foreach (var n in _kw) yield return n;
        }

        public static int KeywordCount => _kw.Count;
        public static int FunctionCount => _funcs.Count + _types.Count;

        /// <summary>跳过词库时用：把内存镜像恢复成内置种子。</summary>
        public static void ResetToSeed() => ApplySeed();
    }
}
