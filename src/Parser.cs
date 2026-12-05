// VBA 源码解析：从模块全文里收"工程自己定义的名字"。
// ★完全不碰 COM，只吃字符串 —— 能被单独测试，也是"候选池里到底有什么"的唯一事实来源。
// 收：过程名、变量/常量、类型/枚举名、窗体/控件名、参数名，以及一切标识符形状的词。
// 不收：注释里和字符串里的词。

using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace VbeComplete
{
    internal sealed class ProcInfo
    {
        public string Name;
        public string Kind;        // sub / function / property
        public int StartLine;      // 1-based，等于 VBE 的行号
        public int EndLine;
        public string ScopeKey;    // 同名过程时带 #序号

        public override string ToString() => $"{Kind} {Name} [{StartLine}-{EndLine}]";
    }

    internal static class Parser
    {
        // 标识符：Unicode 字母/下划线开头，后面可以跟字母数字下划线，可选类型后缀。
        // ★必须用 \p{L} 而不是 [A-Za-z]：VBA 允许中文变量名/过程名
        //   （`Sub 汇总()` / `学生 = Split(...)`），旧正则把它们整段跳过，
        //   于是"中文名永远不提示"。
        private const string IDENT = @"[\p{L}_][\p{L}\p{N}_]*[\%\&\#\@\$]?";

        private static readonly Regex ReIdent = new Regex(IDENT, RegexOptions.Compiled);
        /// <summary>行首的那个标识符（`x(1 To 3) As Long` 取 x）。★预编译：这段在
        /// 每个声明符 / 参数 / Enum 成员上都要跑，运行时拼 `"^(" + IDENT + ")"`
        /// 是每次新建一个 Regex 对象（还要重新编译），纯属白烧。</summary>
        private static readonly Regex ReIdentLead =
            new Regex("^(" + IDENT + ")", RegexOptions.Compiled);
        private static readonly Regex ReOptionalMods =
            new Regex(@"^\s*(?:Optional|ByVal|ByRef|ParamArray)\b",
                RegexOptions.IgnoreCase | RegexOptions.Compiled);
        /// <summary>Enum / Type 块里的一行 `[空白] 名字`。</summary>
        private static readonly Regex ReBlockMember =
            new Regex(@"^[ \t]*(" + IDENT + ")", RegexOptions.Compiled);
        private static readonly Regex ReEndEnumOrType =
            new Regex(@"^[ \t]*End[ \t]+(?:Enum|Type)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ReSub = new Regex(
            @"^[ \t]*(?:(?:Public|Private|Friend|Global)[ \t]+)?(?:Static[ \t]+)?Sub[ \t]+(" + IDENT + @")",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ReFunc = new Regex(
            @"^[ \t]*(?:(?:Public|Private|Friend|Global)[ \t]+)?(?:Static[ \t]+)?Function[ \t]+(" + IDENT + @")",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ReProp = new Regex(
            @"^[ \t]*(?:(?:Public|Private|Friend|Global)[ \t]+)?(?:Static[ \t]+)?Property[ \t]+(?:Get|Let|Set)[ \t]+(" + IDENT + @")",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ReEndProc = new Regex(
            @"^[ \t]*End[ \t]+(?:Sub|Function|Property)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// 单行过程：过程头之后**同一行里**还有 `: End Sub`（/Function/Property）。
        /// VBE 允许 `Sub A(): x = 1: End Sub`，而 <see cref="ReEndProc"/> 锚在行首，
        /// 认不出行尾那个 `End`。
        /// </summary>
        private static readonly Regex ReInlineEnd = new Regex(
            @":[ \t]*End[ \t]+(?:Sub|Function|Property)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ReDeclHead = new Regex(
            @"^[ \t]*(?:(?:Public|Private|Friend|Global|Static)[ \t]+)*(?:Dim|Const|ReDim|WithEvents)[ \t]+",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ReEnumHead = new Regex(
            @"^[ \t]*(?:(?:Public|Private)[ \t]+)?Enum[ \t]+(" + IDENT + ")",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ReTypeHead = new Regex(
            @"^[ \t]*(?:(?:Public|Private)[ \t]+)?Type[ \t]+(" + IDENT + ")",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ReOptionExplicit = new Regex(
            @"^[ \t]*Option[ \t]+Explicit\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>按物理行切分（VBE 的行号就是物理行号，不能把续行合并掉）。</summary>
        public static string[] SplitLines(string text)
        {
            if (text == null) return Array.Empty<string>();
            // 单遍切行：CRLF / LF / CR 都算分隔符。原来先做两次全文替换再 Split ——
            //   一个 77KB 的模块为此白拷两遍整串（154KB 垃圾 / 次解析）。
            // 末尾的换行会切出一个空元素，VBE 的 CountOfLines 也算这一行，保留。
            var list = new List<string>();
            int n = text.Length;
            int start = 0;
            for (int i = 0; i < n; i++)
            {
                char c = text[i];
                if (c != '\n' && c != '\r') continue;
                list.Add(text.Substring(start, i - start));
                if (c == '\r' && i + 1 < n && text[i + 1] == '\n') i++;
                start = i + 1;
            }
            list.Add(text.Substring(start, n - start));
            return list.ToArray();
        }

        /// <summary>去掉注释与字符串内容，只留"代码形状"的部分。</summary>
        public static string CodeOnly(string line)
        {
            if (string.IsNullOrEmpty(line)) return "";
            // 绝大多数行既没有字符串、也没有注释 —— 那 CodeOnly 就是原文，直接返回，
            //   省掉每行一个 StringBuilder + 一个等长字符串（3000 行模块 = 3000 次分配）。
            if (line.IndexOf('"') < 0 && line.IndexOf('\'') < 0 &&
                line.IndexOf("Rem", StringComparison.OrdinalIgnoreCase) < 0)
                return line;
            var sb = new StringBuilder(line.Length);
            bool inStr = false;
            bool stmtStart = true;              // 行首算语句起点
            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];
                if (inStr)
                {
                    if (c == '"')
                    {
                        if (i + 1 < line.Length && line[i + 1] == '"') { i++; continue; }
                        inStr = false;
                    }
                    sb.Append(' ');
                    continue;
                }
                if (c == '"') { inStr = true; sb.Append(' '); continue; }
                if (c == '\'') break;                      // 行内注释

                // `Rem` 出现在**语句起点**（行首，或者冒号之后）就是注释，不能只认行首 ——
                //   否则 `x = 1: Rem 临时占位` 里的 `临时占位` 会被当成代码，
                //   进而作为"未声明变量"进候选池。
                //   长度保持守恒（余下全填空格）：调用方虽然不依赖，但少一条隐患。
                if (stmtStart && IsRemAt(line, i))
                {
                    sb.Append(' ', line.Length - i);
                    break;
                }

                if (c == ':') { stmtStart = true; sb.Append(c); continue; }
                if (c != ' ' && c != '\t') stmtStart = false;
                sb.Append(c);
            }
            return sb.ToString();
        }

        /// <summary>line[i] 起是不是一个独立的 `Rem` 关键字（后面不是字母数字）。</summary>
        private static bool IsRemAt(string line, int i)
        {
            if (i + 2 >= line.Length) return false;
            if ((line[i] != 'R' && line[i] != 'r') ||
                (line[i + 1] != 'E' && line[i + 1] != 'e') ||
                (line[i + 2] != 'M' && line[i + 2] != 'm')) return false;
            int after = i + 3;
            return after >= line.Length || !char.IsLetterOrDigit(line[after]);
        }

        /// <summary>
        /// 一批行各自的 CodeOnly 结果（长度守恒，空行给空串）。
        /// 不做这一步的话，`Scope.Analyze` 那一路会把同一份文本切 4 遍、每个函数各算
        ///   一遍 CodeOnly —— 2000 行的模块，同一行要被扫 4 次。切一次、算一次，各家共用。
        /// </summary>
        public static string[] CodeOnlyAll(string[] lines)
        {
            if (lines == null) return Array.Empty<string>();
            var outp = new string[lines.Length];
            for (int i = 0; i < lines.Length; i++) outp[i] = CodeOnly(lines[i]);
            return outp;
        }

        /// <summary>模块里所有过程（含同名去重用的 ScopeKey）。</summary>
        public static List<ProcInfo> ExtractProcedures(string text)
        {
            var lines = SplitLines(text);
            return ExtractProcedures(lines, CodeOnlyAll(lines));
        }

        /// <summary>
        /// 模块里所有过程（吃已经切好的行 + CodeOnly 结果，别再切一遍）。
        /// </summary>
        public static List<ProcInfo> ExtractProcedures(string[] lines, string[] codeOnly)
        {
            var list = new List<ProcInfo>();
            if (lines == null) return list;
            var open = new List<ProcInfo>();
            var used = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < lines.Length; i++)
            {
                string code = (codeOnly != null && i < codeOnly.Length)
                    ? codeOnly[i] : CodeOnly(lines[i]);
                if (code.Length == 0) continue;

                Match m = ReSub.Match(code);
                string kind = "sub";
                if (!m.Success) { m = ReFunc.Match(code); kind = "function"; }
                if (!m.Success) { m = ReProp.Match(code); kind = "property"; }

                if (m.Success)
                {
                    string name = m.Groups[1].Value.TrimEnd('%', '&', '!', '#', '@', '$');
                    int n;
                    used.TryGetValue(name, out n);
                    used[name] = ++n;

                    // 新过程头出现时，上一个**还没等到 `End Sub`** 的过程要在这里
                    //   强制收尾。否则它的 EndLine 一直停在"模块最后一行"，后面整段代码
                    //   都算在它名下（模块级声明被当成过程局部、别的过程的变量跨过程泄漏、
                    //   `Ctrl+↓` 也跳错位置）。
                    if (open.Count > 0)
                    {
                        foreach (var prev in open)
                            if (prev.EndLine > i) prev.EndLine = Math.Max(prev.StartLine, i);
                        open.Clear();
                    }

                    var p = new ProcInfo
                    {
                        Name = name,
                        Kind = kind,
                        StartLine = i + 1,
                        EndLine = lines.Length,
                        ScopeKey = n > 1 ? name + "#" + n : name,
                    };
                    list.Add(p);

                    // 单行过程 `Sub A(): x = 1: End Sub` —— 行尾的 End 不是
                    //   行首，`ReEndProc`（锚在 `^`）认不出来，于是这个过程一路吃到
                    //   模块末尾。这里按"同一行里还有 `: End Sub`"判掉，别进 open。
                    if (ReInlineEnd.IsMatch(code))
                    {
                        p.EndLine = i + 1;
                        continue;
                    }

                    open.Add(p);
                    continue;
                }

                if (ReEndProc.IsMatch(code) && open.Count > 0)
                {
                    open[open.Count - 1].EndLine = i + 1;
                    open.RemoveAt(open.Count - 1);
                }
            }
            return list;
        }

        /// <summary>第 line 行（1-based）落在哪个过程里；不在任何过程里返回 null。</summary>
        public static ProcInfo ProcOfLine(List<ProcInfo> procs, int line)
        {
            if (procs == null) return null;
            foreach (var p in procs)
                if (line >= p.StartLine && line <= p.EndLine) return p;
            return null;
        }

        /// <summary>收"声明出来的名字"：Dim/Const/Static/参数/Enum 成员/Type 成员。</summary>
        public static HashSet<string> ExtractDeclared(string text)
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var lines = SplitLines(text);
            bool inEnumOrType = false;

            foreach (var raw in lines)
            {
                string code = CodeOnly(raw);
                if (code.Length == 0) continue;

                if (ReEnumHead.IsMatch(code) || ReTypeHead.IsMatch(code))
                {
                    var h = ReEnumHead.Match(code);
                    if (!h.Success) h = ReTypeHead.Match(code);
                    if (h.Success) set.Add(h.Groups[1].Value);
                    inEnumOrType = true;
                    continue;
                }
                if (ReEndEnumOrType.IsMatch(code))
                {
                    inEnumOrType = false;
                    continue;
                }
                if (inEnumOrType)
                {
                    // Enum 成员：`Name = 1`；Type 成员：`Name As Long`
                    var mm = ReBlockMember.Match(code);
                    if (mm.Success) set.Add(Clean(mm.Groups[1].Value));
                    continue;
                }

                if (ReDeclHead.IsMatch(code))
                {
                    foreach (var n in NamesInDecl(code)) set.Add(n);
                    continue;
                }

                // 过程头里的参数：Sub Foo(a As Long, Optional ByVal b = 1)
                var pm = ReSub.Match(code);
                if (!pm.Success) pm = ReFunc.Match(code);
                if (!pm.Success) pm = ReProp.Match(code);
                if (pm.Success)
                {
                    int lp = code.IndexOf('(');
                    int rp = code.LastIndexOf(')');
                    if (lp >= 0 && rp > lp)
                        foreach (var n in NamesInParamList(code.Substring(lp + 1, rp - lp - 1)))
                            set.Add(n);
                }
            }
            return set;
        }

        private static IEnumerable<string> NamesInDecl(string code)
        {
            var m = ReDeclHead.Match(code);
            if (!m.Success) yield break;
            string rest = code.Substring(m.Index + m.Length);
            // 去掉 `As Type` 之后的部分不影响：我们按逗号切成声明符，每个取首个标识符
            foreach (var part in SplitTopLevel(rest))
            {
                string p = part.Trim();
                if (p.Length == 0) continue;
                // `x(1 To 10) As Long` -> x
                var mm = ReIdentLead.Match(p);
                if (!mm.Success) continue;
                string name = Clean(mm.Groups[1].Value);
                if (name.Length == 0) continue;
                if (VbaBuiltins.IsKeyword(name)) continue;
                yield return name;
            }
        }

        private static IEnumerable<string> NamesInParamList(string inner)
        {
            foreach (var part in SplitTopLevel(inner))
            {
                string p = part.Trim();
                if (p.Length == 0) continue;
                // 去掉 Optional / ByVal / ByRef / ParamArray / 修饰
                p = ReOptionalMods.Replace(p, "").Trim();
                p = ReOptionalMods.Replace(p, "").Trim();
                p = p.TrimStart('(', ')');
                var mm = ReIdentLead.Match(p);
                if (!mm.Success) continue;
                string name = Clean(mm.Groups[1].Value);
                if (name.Length == 0 || VbaBuiltins.IsKeyword(name)) continue;
                yield return name;
            }
        }

        /// <summary>按顶层逗号切分（不切括号里面的逗号）。</summary>
        public static List<string> SplitTopLevel(string s)
        {
            var outp = new List<string>();
            if (s == null) return outp;
            int depth = 0;
            var cur = new StringBuilder();
            foreach (char c in s)
            {
                if (c == '(') depth++;
                else if (c == ')') depth = Math.Max(0, depth - 1);
                if (c == ',' && depth == 0) { outp.Add(cur.ToString()); cur.Clear(); continue; }
                cur.Append(c);
            }
            outp.Add(cur.ToString());
            return outp;
        }

        private static string Clean(string name)
        {
            if (string.IsNullOrEmpty(name)) return "";
            return name.TrimEnd('%', '&', '!', '#', '@', '$').Trim();
        }

        /// <summary>
        /// 模块里出现过的所有标识符形状的词（不含注释/字符串里的）。
        /// 这是候选池的主体 —— 变量、过程、控件名、用户自定义类型都在里面。
        /// </summary>
        public static HashSet<string> ExtractIdentifiers(string text, ICollection<string> alsoAdd = null)
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (text == null) return set;
            foreach (var raw in SplitLines(text))
            {
                string code = CodeOnly(raw);
                if (code.Length == 0) continue;
                foreach (Match m in ReIdent.Matches(code))
                {
                    string w = Clean(m.Value);
                    if (w.Length == 0) continue;
                    if (VbaBuiltins.IsKeyword(w)) continue;     // 关键字单独一组
                    set.Add(w);
                }
            }
            if (alsoAdd != null)
                foreach (var n in alsoAdd) if (!string.IsNullOrEmpty(n)) set.Add(n);
            return set;
        }

        /// <summary>模块里声明的类型名（Enum X / Type X）。用于图标档位。</summary>
        public static HashSet<string> ExtractTypeNames(string text)
        {
            var lines = SplitLines(text);
            return ExtractTypeNames(lines, CodeOnlyAll(lines));
        }

        /// <summary>模块里声明的类型名（吃已经切好的行 + CodeOnly 结果）。</summary>
        public static HashSet<string> ExtractTypeNames(string[] lines, string[] codeOnly)
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (lines == null) return set;
            for (int i = 0; i < lines.Length; i++)
            {
                string code = (codeOnly != null && i < codeOnly.Length)
                    ? codeOnly[i] : CodeOnly(lines[i]);
                if (code.Length == 0) continue;
                var m = ReEnumHead.Match(code);
                if (!m.Success) m = ReTypeHead.Match(code);
                if (m.Success) set.Add(m.Groups[1].Value);
            }
            return set;
        }

        public static bool OptionExplicit(string text)
        {
            return OptionExplicit(SplitLines(text));
        }

        /// <summary>模块里有没有 `Option Explicit`（吃已经切好的行）。</summary>
        public static bool OptionExplicit(string[] lines)
        {
            if (lines == null) return false;
            foreach (var raw in lines)
                if (ReOptionExplicit.IsMatch(raw)) return true;
            return false;
        }

        /// <summary>过程头的种类（sub/function/property），键为小写名。</summary>
        public static Dictionary<string, string> ProcKinds(List<ProcInfo> procs)
        {
            var d = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (procs == null) return d;
            foreach (var p in procs) d[p.Name] = p.Kind;
            return d;
        }
    }
}
