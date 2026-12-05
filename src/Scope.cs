// 作用域分析：从模块文本算出"每个名字属于谁、在别处看不看得见"（不碰 COM / UI）。
// 档位（越大越近，排序优先）：4 = 本过程局部/参数，3 = 本模块模块级（含 Private），
// 2 = 别的模块 Public（以及本模块"用过但没声明"的名字），0 = 不可见（不进池）。

using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace VbeComplete
{
    internal sealed class Decl
    {
        public string Name;
        public string Proc;        // 过程的 ScopeKey；null = 模块级
        public bool IsPrivate;     // 只对模块级有意义
        public string KindHint;    // "sub" / "function" / "property" / "type" / "enum" / null
        public string TypeName;    // `As Cls` 里的 Cls（拿不到就是 null）
        public override string ToString() => $"{Name}@{Proc ?? "<module>"}{(IsPrivate ? "(p)" : "")}";
    }

    internal sealed class ModuleScope
    {
        public string Module;
        public List<ProcInfo> Procs = new List<ProcInfo>();
        public Dictionary<string, string> ProcKinds =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public HashSet<string> TypeNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        public List<Decl> Decls = new List<Decl>();
        /// <summary>
        /// `Type` / `Enum` 块的**行范围**（1-based，含头行，不含 `End` 行）。
        /// <para>块里的成员名（`Name As Long` / `clRed = 1`）是**造新名字**，和
        /// `Dim x` 是同一类位置：把既有变量补进去就成了同名声明（VBA 报"当前范围内
        /// 二义性名称"）。行范围只在这里记一次，补全时按行号判就行。</para>
        /// </summary>
        public readonly List<(int From, int To)> MemberBlocks = new List<(int From, int To)>();

        /// <summary>这一行是不是落在某个 `Type` / `Enum` 块的体内。</summary>
        public bool InMemberBlock(int line1)
        {
            foreach (var b in MemberBlocks)
                if (line1 >= b.From && line1 <= b.To) return true;
            return false;
        }

        /// <summary>引用过、但没在本模块声明过的名字（隐式变量 / 宿主对象 / 控件）。
        /// 档位给 2：能用，但不如真声明过的名字靠前。
        /// ★模块里有 `Option Explicit` 时这一组会大幅收窄：出现过 `名字.` 或
        /// `Set 名字 =` 的（窗体控件 / Application / 隐式对象）仍然保留，
        /// 凭"代码里没写 Dim"就剔除会把 UserForm 上的按钮名全删掉。</summary>
        public List<string> FreeIdents = new List<string>();

        /// <summary>
        /// 隐式变量出现过的过程集合（ScopeKey；空串 = 模块级）。
        /// ★未声明变量的作用域就是它出现过的那些过程 —— A 里 `num = 1`、B 里也写 `num`
        ///   是两个变量，跨过程提示就是教用户写错。所以值是**集合**，不是单个过程。
        /// </summary>
        public readonly Dictionary<string, HashSet<string>> FreeIdentProc =
            new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);

        /// <summary>模块头有没有 `Option Explicit`（= 强制声明变量）。</summary>
        public bool OptionExplicit;

        /// <summary>
        /// VBE 组件类型：1=标准模块、2=类模块、3=窗体、100=文档模块、0=未知（合成测试/还没读出）。
        /// ★只影响一件事：这个模块的声明能不能进裸名池。类/窗体/文档模块里的 `Public s1`
        ///   是对象成员（只能 `c.s1`），并进池子就是真·变量泄露。当前编辑的模块不受限。
        /// </summary>
        public int ComponentType;

        /// <summary>
        /// 窗体（ComponentType=3）设计器里的控件名：`TextBox1` / `CommandButton1` / `Label1`…
        /// <para>★控件名只活在**设计器数据**里：窗体代码模块通常一个字都没有（除非那个控件
        /// 挂过事件过程 —— 那才会以 `Label1_Click` 的形式出现在代码里）。所以它只能由
        /// <see cref="VbeBackend.ProjectScopes"/> 走 `comp.Designer.Controls` 灌进来，
        /// 光解析文本永远拿不到。</para>
        /// <para>★语义是**本窗体的模块级名字**：在窗体自己的代码里裸名可用（`TextBox1.Text`），
        /// 在别的模块里必须写 `UserForm1.TextBox1`。所以裸名池只放【正在编辑的那个窗体】的
        /// （见 Engine.EnsurePool），别的窗体的控件收进去永远看不见，白占池子。</para>
        /// </summary>
        public List<string> Controls = new List<string>();

        /// <summary>行数。ProjectScopes 的逐模块缓存靠它判"这个模块变没变"。</summary>
        public int LineCount;

        /// <summary>
        /// 变量名 -> 类型名（`Dim c As Cls` / `Set c = New Cls`）。
        /// key 是 "过程键|变量名"，模块级的键前缀为空。**只用来给 `c.` 找成员** ——
        /// 拿不到类型就什么都不做，绝不猜。
        /// </summary>
        public readonly Dictionary<string, string> VarTypes =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        public string TypeOf(string name, string proc)
        {
            if (string.IsNullOrEmpty(name)) return null;
            string v;
            if (!string.IsNullOrEmpty(proc) && VarTypes.TryGetValue(proc + "|" + name, out v)) return v;
            if (VarTypes.TryGetValue("|" + name, out v)) return v;
            return null;
        }

        /// <summary>把本模块的声明按"当前过程"折算成 {小写名: (显示名, 档位)}。</summary>
        public Dictionary<string, KeyValuePair<string, int>> Visible(string currentProc)
        {
            var map = new Dictionary<string, KeyValuePair<string, int>>(StringComparer.OrdinalIgnoreCase);
            string cur = string.IsNullOrEmpty(currentProc) ? null : currentProc;

            foreach (var d in Decls)
            {
                if (d.Proc != null && !string.Equals(d.Proc, cur, StringComparison.OrdinalIgnoreCase))
                    continue;                       // 别的过程的局部：看不见
                int rank = d.Proc != null ? 4 : 3;
                Put(map, d.Name, rank);
            }
            foreach (var n in FreeIdents)
            {
                // 隐式变量只在"出现过它的过程"里可见（过程外的那些全模块可见）。
                // 按**集合**判 —— 同名变量可能在多个过程里各有一份。
                HashSet<string> procs;
                if (FreeIdentProc.TryGetValue(n, out procs) && procs.Count > 0)
                {
                    bool shows = procs.Contains("") ||
                                 (!string.IsNullOrEmpty(cur) && procs.Contains(cur));
                    if (!shows) continue;
                }
                Put(map, n, 2);
            }
            // 窗体控件：模块级名字，本模块任何过程里都能裸名用（档位同模块级声明）
            foreach (var n in Controls) Put(map, n, 3);
            return map;
        }

        /// <summary>只取"别的模块看得见"的那部分（本模块级、且不是 Private）。</summary>
        public Dictionary<string, KeyValuePair<string, int>> Exported()
        {
            var map = new Dictionary<string, KeyValuePair<string, int>>(StringComparer.OrdinalIgnoreCase);
            foreach (var d in Decls)
            {
                if (d.Proc != null) continue;       // 局部一律不导出
                if (d.IsPrivate) continue;          // Private 在别的模块看不见
                Put(map, d.Name, 2);
            }
            // 控件在 VBA 里是窗体的 Public 成员（`UserForm1.TextBox1.Text = "x"` 合法）
            foreach (var n in Controls) Put(map, n, 2);
            return map;
        }

        /// <summary>
        /// 本模块自己的全部模块级成员（含 Private），给 `Me.` 用。
        /// ★不能用 Exported() —— 那是"别的模块看得见什么"，正好把 Private 滤掉。
        /// 不收过程局部和 `type:` 伪键。
        /// </summary>
        public Dictionary<string, KeyValuePair<string, int>> Members()
        {
            var map = new Dictionary<string, KeyValuePair<string, int>>(StringComparer.OrdinalIgnoreCase);
            foreach (var d in Decls)
            {
                if (d.Proc != null) continue;
                Put(map, d.Name, 2);
            }
            // `Me.TextBox1` 也在这里 —— 用户最常敲的就是它
            foreach (var n in Controls) Put(map, n, 2);
            return map;
        }

        private static void Put(Dictionary<string, KeyValuePair<string, int>> map, string name, int rank)
        {
            if (string.IsNullOrEmpty(name)) return;
            KeyValuePair<string, int> old;
            if (map.TryGetValue(name, out old) && old.Value >= rank) return;
            map[name] = new KeyValuePair<string, int>(name, rank);
        }
    }

    internal static class Scope
    {
        /// <summary>
        /// 有 `Option Explicit` 时要不要剔除未声明的隐式名字。
        /// 默认 1（按用户口径：强制声明的地方，没定义过的名字不该出现在候选里）；
        /// 设 0 可以照收，留给"窗体控件名也想提示"的极端场景。
        /// </summary>
        private static readonly bool HonorExplicit = Settings.Flag("IMPLICIT_HONOR_EXPLICIT", true);

        // 标识符必须认 Unicode 字母 —— VBA 里 `学生 = Split(...)` / `总分()` 完全合法，
        //   只认 [A-Za-z_] 的话中文变量名永远进不了候选池。\p{L} 覆盖汉字/假名/谚文等，
        //   \p{N} 覆盖全角与阿拉伯数字。
        private const string Id = @"[\p{L}_][\p{L}\p{N}_]*[\%\&\#\@\$]?";

        private static readonly Regex ReProcHead = new Regex(
            @"^[ \t]*(?:(Public|Private|Friend|Global)[ \t]+)?(?:Static[ \t]+)?" +
            @"(Sub|Function|Property[ \t]+(?:Get|Let|Set)|Declare[ \t]+(?:PtrSafe[ \t]+)?(?:Sub|Function))" +
            @"[ \t]+(" + Id + ")",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ReEndProc = new Regex(
            @"^[ \t]*End[ \t]+(?:Sub|Function|Property)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>`Event Foo(ByVal n As Long)` 的声明头（只取事件名）。</summary>
        private static readonly Regex ReEventHead = new Regex(
            @"^[ \t]*(?:(Public|Private|Friend)[ \t]+)?Event[ \t]+(" + Id + ")",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// 过程内的声明。`Static` 可以单独当头（`Static st1 As Long` 是合法的
        /// 过程级静态变量），旧正则把它当成"可选修饰符"，于是这种写法整行匹配不上 ——
        /// 带 Option Explicit 时这个名字直接不进池（用户报的"这一类"里的第二种）。
        /// </summary>
        private static readonly Regex ReLocalDecl = new Regex(
            @"^[ \t]*(?:(?:Static[ \t]+)?(?:Dim|Const|ReDim|WithEvents)[ \t]+|Static[ \t]+)(.*)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // 过程外不带 Dim 的声明：`Private x As Long` / `Public g As Long`
        // 别在首名后面加 `(?=As|\(|$)` 前瞻 —— 它会让 `Public a, b As Long`
        //   整行匹配不上、多个名字一起丢（用户报的"公有变量不提示"）。修饰符之后整段
        //   交给 DeclTypes 按逗号切。⚠️ 负面前瞻保留：`Public Sub` / `Private Type` /
        //   `Friend Const` 都不是变量声明。
        private static readonly Regex ReModuleBare = new Regex(
            @"^[ \t]*(Public|Private|Global|Friend)[ \t]+(?!(?:Sub|Function|Property|Declare|Type|Enum|Const|Dim|WithEvents|Event)\b)" +
            @"(.+)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // 过程外的 Dim / Const / WithEvents（修饰符可有可无）
        // `Dim WithEvents w As Worksheet` 必须先把 WithEvents 剥掉再交给 DeclTypes，
        //   否则第一个词是关键字 WithEvents ⇒ 一个名字都收不到，`w` 丢了。
        private static readonly Regex ReModuleDim = new Regex(
            @"^[ \t]*(?:(Public|Private|Global|Friend)[ \t]+)?" +
            @"(?:Dim[ \t]+(?:WithEvents[ \t]+)?|Const[ \t]+|WithEvents[ \t]+)(.*)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ReTypeHead = new Regex(
            @"^[ \t]*(?:(Public|Private)[ \t]+)?(Type|Enum)[ \t]+(" + Id + ")",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ReEndType = new Regex(
            @"^[ \t]*End[ \t]+(?:Type|Enum)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>Enum / Type 成员名的行首词。预编译，别在每段上现场拼模式串。</summary>
        private static readonly Regex ReMemberName = new Regex(
            @"^[ \t]*(" + Id + ")", RegexOptions.Compiled);

        /// <summary>Option / Attribute / #If 这类整行跳过的东西。</summary>
        private static readonly Regex ReSkipLine = new Regex(
            @"^[ \t]*(?:Option|Attribute|#)", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// 行首第一个"词"的小写形式（跳过前置空白）。性能闸门用：
        /// 下面每个正则都锚在行首、且开头必然是个关键字，所以"行首词不在候选集里"
        /// 就**必然不匹配** —— 先在便宜的字符串上判一次，就能省掉大部分正则调用。
        /// 实测 1748 行的模块：25ms → 3ms（主循环原本每行要过 6 个正则）。
        /// </summary>
        private static string FirstWordLower(string code)
        {
            int i = 0, n = code.Length;
            while (i < n && (code[i] == ' ' || code[i] == '\t')) i++;
            int s = i;
            while (i < n && (char.IsLetterOrDigit(code[i]) || code[i] == '_')) i++;
            return i == s ? null : code.Substring(s, i - s).ToLowerInvariant();
        }

        /// <summary>
        /// 逐个吐出标识符（与 <see cref="Id"/> 同一条判据）：Unicode 字母/下划线开头，
        /// 后续字母/数字/下划线，末尾可跟一个 `% &amp; # @ $`。
        /// <para>★为什么不用正则逐行扫：一个模块几万个标识符，每命中一次都要
        /// 一个 Match 对象（还有 MatchCollection），几 MB 垃圾换来的只是
        /// "下标 + 长度"。手扫一遍、结构体游标，零分配。</para>
        /// </summary>
        private struct IdentScanner
        {
            private readonly string _s;
            private int _i;
            public int Index;
            public int Length;

            public IdentScanner(string s)
            {
                _s = s ?? "";
                _i = 0;
                Index = 0;
                Length = 0;
            }

            public bool MoveNext()
            {
                string s = _s;
                int n = s.Length;
                int i = _i;
                while (i < n)
                {
                    char c = s[i];
                    if (char.IsLetter(c) || c == '_')
                    {
                        int st = i++;
                        while (i < n)
                        {
                            char d = s[i];
                            if (char.IsLetter(d) || char.IsNumber(d) || d == '_') i++;
                            else break;
                        }
                        if (i < n && IsIdTail(s[i])) i++;
                        Index = st;
                        Length = i - st;
                        _i = i;
                        return true;
                    }
                    i++;
                }
                _i = i;
                return false;
            }

            private static bool IsIdTail(char c) =>
                c == '%' || c == '&' || c == '#' || c == '@' || c == '$';
        }
        /// <summary>行首标识符 / `As [New] Type` / 参数修饰词。★预编译：
        /// 现场 `"^(" + Id + ")"` 拼 Regex 时，解析一个模块就能新建几十个对象，
        /// 每个都要重新编译模式。</summary>
        private static readonly Regex ReIdLead =
            new Regex("^(" + Id + ")", RegexOptions.Compiled);
        private static readonly Regex ReAsType =
            new Regex(@"\bAs[ \t]+(?:New[ \t]+)?(" + Id + ")",
                RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex ReOptionalMods =
            new Regex(@"^\s*(?:Optional|ByVal|ByRef|ParamArray)\b",
                RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // ---- 与 PY 的 _RE_IMP_ASSIGN / _RE_IMP_FOR / _RE_IMP_FOR_EACH 等价 ----
        // 只认**写入**（赋值目标、循环变量）。还必须是**裸名**写入 ——
        //   `Cells(p, "a") = x` 是给宿主对象的单元格赋值，不是"这个名字被当变量用了"。
        //   带上 `(?:\([^()]*\))?` 就会把 Cells 记进 written，绕过下面宿主对象那道闸
        //   （用户打 `c` 第一条是 Cells）。真正的例外只有 `range = 1` 这种裸名赋值。
        private static readonly Regex ReImpAssign = new Regex(
            @"^[ \t]*(?:Let[ \t]+|Set[ \t]+)?(" + Id + @")\s*=(?!=)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex ReImpForEach = new Regex(
            @"^[ \t]*For[ \t]+Each[ \t]+(" + Id + @")\s+In\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex ReImpFor = new Regex(
            @"^[ \t]*For[ \t]+(" + Id + @")\s*=",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// Office / VBA 宿主的**全局对象与集合**名。它们不是用户变量，裸用也不该进
        /// 候选池（`Range("A1")`、`ActiveSheet.UsedRange` 用户天天写，收进池子就是噪音）。
        /// 名单里的宿主部分与 `_IMPLICIT_STOPWORDS` 一致。
        /// </summary>
        private static readonly HashSet<string> HostObjectNames = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase)
        {
            "application", "worksheetfunction", "activeworkbook", "activesheet", "activecell",
            "selection", "range", "cells", "worksheets", "workbooks", "sheets", "charts",
            "chartobjects", "thisworkbook", "rows", "columns", "activewindow", "err", "debug",
            "names", "windows", "shapes", "pages", "menubar", "dialogs", "commandbars",
        };

        private static bool IsHostObjectName(string name) =>
            !string.IsNullOrEmpty(name) && HostObjectNames.Contains(name);

        /// <summary>
        /// 宿主类型库的枚举常量：`vbYes` / `xlUp` / `msoTrue` / `wdAlignParagraphLeft`。
        /// 判据即 `^(?:vb|xl|mso|db|wd|pp|ol|ac|wpp)[A-Z]`：
        /// 前缀全小写、紧跟一个大写字母。用户口径"枚举不要作为提示词"—— 这就是那道闸。
        /// </summary>
        private static readonly string[] HostEnumPrefixes =
            { "vb", "xl", "mso", "db", "wd", "pp", "ol", "ac", "wpp" };

        private static bool IsHostEnumConst(string name)
        {
            if (string.IsNullOrEmpty(name)) return false;
            foreach (var p in HostEnumPrefixes)
                if (name.Length > p.Length &&
                    name.StartsWith(p, StringComparison.Ordinal) &&
                    char.IsUpper(name[p.Length]))
                    return true;
            return false;
        }

        // `Set c = New Cls` —— 没写 `Dim c As Cls` 时，这条是唯一的类型线索
        private static readonly Regex ReSetNew = new Regex(
            @"^[ \t]*Set[ \t]+(" + Id + @")[ \t]*=[ \t]*New[ \t]+(" + Id + ")",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// 解析一个模块。text 为 null 时返回一个空壳（绝不返回 null）。
        /// <para>blank* 是"正在输入的那个词"（1-based）：解析前把那一行里的它挖成空格，
        /// 池子里就不会出现这个词自己。★按行挖，不复制整段文本 —— 反正下面本来就要
        /// 切行，比"先拼一份挖空的全文再切一遍"省两次整模块拷贝。</para>
        /// </summary>
        public static ModuleScope Analyze(string module, string text,
            int blankLine = 0, int blankStart = 0, string blankToken = null)
        {
            var ms = new ModuleScope { Module = module ?? "" };
            var lines = Parser.SplitLines(text);
            if (!string.IsNullOrEmpty(blankToken) && blankLine >= 1 && blankLine <= lines.Length)
                lines[blankLine - 1] = Rules.BlankTokenInLine(lines[blankLine - 1], blankStart, blankToken);
            ms.LineCount = lines.Length;

            // 切一次、CodeOnly 算一次，各家共用。各自重新切一遍的话（SplitLines +
            //   ExtractProcedures + ExtractTypeNames + CodeOnly + OptionExplicit），
            //   同一份文本要切 4 遍、同一行要算 4 次 CodeOnly —— 2000 行的模块白扫 3 遍。
            var codeOnly = Parser.CodeOnlyAll(lines);

            ms.Procs = Parser.ExtractProcedures(lines, codeOnly);
            ms.ProcKinds = Parser.ProcKinds(ms.Procs);
            ms.TypeNames = Parser.ExtractTypeNames(lines, codeOnly);

            // 行号 -> 所属过程（1-based）。过程头那一行算它自己。
            int n = lines.Length;
            var owner = new string[n + 2];
            foreach (var p in ms.Procs)
                for (int i = Math.Max(1, p.StartLine); i <= Math.Min(n, p.EndLine); i++)
                    if (owner[i] == null) owner[i] = p.ScopeKey;

            // 哪些名字是"某个过程的局部"—— 全量标识符收集时要排除它们，
            // 否则 B 里引用了 A 的局部名，就会把 A 的局部又带回来。
            var localNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            bool inTypeBlock = false;
            int typeBlockStart = 0;
            string typeOwner = null;
            bool typePrivate = false;
            bool typeIsEnum = false;

            // ★结构判据必须看**逻辑语句**，不能只看物理行：形参表跨续行符 `_` 时，
            //   `ReProcHead` 只吃一行 ⇒ 第一行的 `(` 配不到第二行的 `)`，**整条形参表一个
            //   都收不下来**（连第一行的参数也丢）。有 Option Explicit 时没有任何兜底，
            //   那些名字永远不进池子。
            SplitLogical(lines, codeOnly, out string[] physical, out string[] logical, out bool[] isContLine);

            for (int ln = 1; ln <= n; ln++)
            {
                if (isContLine[ln]) continue;        // 续行：内容已经并进上一行的逻辑语句
                string code = logical[ln];
                if (code.Trim().Length == 0)
                {
                    // 空行/整行注释：不结束 Type 块（VBE 允许里面有空行）
                    continue;
                }
                // 行首词闸门（见 FirstWordLower）：下面每个正则都锚在行首、开头必是关键字，
                // "行首词不在候选集里"就必然不匹配 —— 先在便宜的字符串上判一次。
                string fw = FirstWordLower(code);

                // ---- Type / Enum 块 ----
                if (fw == "type" || fw == "enum" || fw == "public" || fw == "private")
                {
                    var tm = ReTypeHead.Match(code);
                    if (tm.Success)
                    {
                        // 上一个块没写 `End Type` 就开了新块：按新块开头截断，别把范围算穿
                        if (inTypeBlock) ms.MemberBlocks.Add((typeBlockStart, ln - 1));
                        inTypeBlock = true;
                        typeBlockStart = ln;
                        typeOwner = tm.Groups[3].Value;
                        typeIsEnum = tm.Groups[2].Value.Equals("Enum", StringComparison.OrdinalIgnoreCase);
                        typePrivate = tm.Groups[1].Success &&
                                      tm.Groups[1].Value.Equals("Private", StringComparison.OrdinalIgnoreCase);
                        ms.Decls.Add(new Decl
                        {
                            Name = typeOwner,
                            Proc = null,
                            IsPrivate = typePrivate,
                            KindHint = typeIsEnum ? "enum" : "type",
                        });
                        continue;
                    }
                }
                if (inTypeBlock)
                {
                    if (ReEndType.IsMatch(code))
                    {
                        // 范围到 `End` 行的**上一行**为止：`End Ty|` 那一行是关键字位置
                        //   （要给 Type / Enum），不能被当成成员名区。
                        ms.MemberBlocks.Add((typeBlockStart, ln - 1));
                        inTypeBlock = false;
                        typeOwner = null;
                        continue;
                    }
                    // 成员：`Name As Long` / `Name = 1`。一行可以用 `:` 写多个 ——
                    //   Enum 里极常见（`A_ = 1: B_: C_`），只认行首会把 `B_`/`C_` 漏成自由标识符。
                    foreach (string seg in code.Split(':'))
                    {
                        var mm = ReMemberName.Match(seg);
                        if (!mm.Success) continue;
                        string mem = Clean(mm.Groups[1].Value);
                        if (mem.Length == 0 || VbaBuiltins.IsKeyword(mem)) continue;
                        // Enum 成员模块级可见（`clRed` 不用写 `Color2.clRed`）；Type 成员只能
                        // 通过变量访问（`p.X`），挂 "type:Owner" 伪过程键把它从普通候选里排除。
                        ms.Decls.Add(new Decl
                        {
                            Name = mem,
                            Proc = typeIsEnum ? null : "type:" + typeOwner,
                            IsPrivate = typePrivate,
                        });
                    }
                    continue;
                }

                string procKey = owner[ln];

                // ---- Event 声明：`RaiseEvent Changed|` 的候选只有这一个来源 ----
                //   事件名是模块成员，不声明进 Decls 的话那一格一条候选都给不出。
                if (fw == "event" || fw == "public" || fw == "private" || fw == "friend")
                {
                    var em = ReEventHead.Match(code);
                    if (em.Success)
                    {
                        string ev = Clean(em.Groups[2].Value);
                        if (ev.Length > 0 && !VbaBuiltins.IsKeyword(ev))
                            ms.Decls.Add(new Decl
                            {
                                Name = ev,
                                Proc = null,
                                IsPrivate = em.Groups[1].Success &&
                                            em.Groups[1].Value.Equals("Private", StringComparison.OrdinalIgnoreCase),
                            });
                        continue;
                    }
                }

                // ---- 过程头：参数是局部 ----
                if (fw == "sub" || fw == "function" || fw == "property" || fw == "declare" ||
                    fw == "public" || fw == "private" || fw == "friend" || fw == "global" ||
                    fw == "static")
                {
                var pm = ReProcHead.Match(code);
                if (pm.Success)
                {
                    string pname = Clean(pm.Groups[3].Value);
                    bool isPriv = pm.Groups[1].Success &&
                                  pm.Groups[1].Value.Equals("Private", StringComparison.OrdinalIgnoreCase);
                    string kind = "sub";
                    string head = pm.Groups[2].Value.ToUpperInvariant();
                    if (head.StartsWith("FUNCTION") || head.Contains("FUNCTION")) kind = "function";
                    else if (head.StartsWith("PROPERTY")) kind = "property";
                    else if (head.StartsWith("DECLARE")) kind = head.Contains("FUNCTION") ? "function" : "sub";

                    if (pname.Length > 0)
                        ms.Decls.Add(new Decl
                        {
                            Name = pname, Proc = null, IsPrivate = isPriv, KindHint = kind,
                        });

                    int lp = code.IndexOf('(');
                    int rp = code.LastIndexOf(')');
                    if (lp >= 0 && rp > lp)
                        foreach (var a in ParamTypes(code.Substring(lp + 1, rp - lp - 1)))
                        {
                            ms.Decls.Add(new Decl
                            {
                                Name = a.Key, Proc = procKey ?? pname, TypeName = a.Value,
                            });
                            if (a.Value != null)
                                ms.VarTypes[(procKey ?? pname) + "|" + a.Key] = a.Value;
                            localNames.Add(a.Key);
                        }
                    continue;
                }
                }

                if (fw == "end" && ReEndProc.IsMatch(code)) continue;
                int k0 = 0;
                while (k0 < code.Length && (code[k0] == ' ' || code[k0] == '\t')) k0++;
                bool hashLine = k0 < code.Length && code[k0] == '#';
                if ((hashLine || fw == "option" || fw == "attribute") && ReSkipLine.IsMatch(code))
                    continue;

                // `Set c = New Cls`：给成员提示留一条类型线索
                if (fw == "set")
                {
                var sn = ReSetNew.Match(code);
                if (sn.Success)
                {
                    string vn = Clean(sn.Groups[1].Value);
                    string tn = Clean(sn.Groups[2].Value);
                    if (vn.Length > 0 && tn.Length > 0)
                        ms.VarTypes[(procKey ?? "") + "|" + vn] = tn;
                    continue;
                }
                }

                // ---- 过程内声明 ----
                // ⚠️ 已知缺口（故意没动）：冒号隔开的第二条声明
                //   `Dim a As Long: Dim b As Long` 只认得第一段，`b` 会丢。这种写法在
                //   真代码里几乎见不到，而"按冒号切段再逐段匹配"要给整条循环加一层
                //   嵌套（Type/Enum 块、过程头都在同一层），风险大于收益。
                if (procKey != null)
                {
                    if (fw == "dim" || fw == "const" || fw == "redim" ||
                        fw == "withevents" || fw == "static")
                    {
                        var lm = ReLocalDecl.Match(code);
                        if (lm.Success)
                            foreach (var v in DeclTypes(lm.Groups[1].Value))
                            {
                                ms.Decls.Add(new Decl { Name = v.Key, Proc = procKey, TypeName = v.Value });
                                if (v.Value != null) ms.VarTypes[procKey + "|" + v.Key] = v.Value;
                                localNames.Add(v.Key);
                            }
                    }
                    continue;
                }

                // ---- 过程外（模块级）----
                if (fw == "public" || fw == "private" || fw == "global" ||
                    fw == "friend" || fw == "dim" || fw == "const" || fw == "withevents")
                {
                var dm = ReModuleDim.Match(code);
                if (dm.Success)
                {
                    string mod = dm.Groups[1].Success ? dm.Groups[1].Value : "";
                    bool isPriv = mod.Equals("Private", StringComparison.OrdinalIgnoreCase);
                    foreach (var v in DeclTypes(dm.Groups[2].Value))
                    {
                        ms.Decls.Add(new Decl { Name = v.Key, Proc = null, IsPrivate = isPriv, TypeName = v.Value });
                        if (v.Value != null) ms.VarTypes["|" + v.Key] = v.Value;
                    }
                    continue;
                }

                var bm = ReModuleBare.Match(code);
                if (bm.Success)
                {
                    bool isPriv = bm.Groups[1].Value.Equals("Private", StringComparison.OrdinalIgnoreCase);
                    // 多名声明 `Public a, b As Long` 在这里一起切开（VBA 口径：
                    // 没写 As 的那个是 Variant，DeclTypes 已经这么处理了）。
                    foreach (var v in DeclTypes(bm.Groups[2].Value))
                    {
                        ms.Decls.Add(new Decl { Name = v.Key, Proc = null, IsPrivate = isPriv, TypeName = v.Value });
                        if (v.Value != null) ms.VarTypes["|" + v.Key] = v.Value;
                    }
                    continue;
                }
                }
            }

            ms.OptionExplicit = Parser.OptionExplicit(lines);

            // ---- 全量标识符：只留"没被任何过程声明为局部"的 ----
            // 声明要**按作用域**排，不能按名字一刀切。真实案例：`查询()` 里
            //   `Set conditions = getConditions()`，而 `isMeet(conditions, …)` 的形参也叫
            //   conditions —— 一份全局 `declared` 集合会让两边都不认（打 condi 提示不出）。
            //   分成 declared_global / declared_by_proc 两份。
            var declaredGlobal = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var declaredByProc = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            foreach (var d in ms.Decls)
            {
                if (d.Proc == null) { declaredGlobal.Add(d.Name); continue; }
                HashSet<string> set;
                if (!declaredByProc.TryGetValue(d.Name, out set))
                    declaredByProc[d.Name] = set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                set.Add(d.Proc);
            }

            // ---- 先分清"这个名字在模块里是怎么用的" ----
            // 后面紧跟 `(` 的是**函数/过程调用**，不是"自动声明的变量"。当变量收进去会拿
            // 工程名档位压过词库里的真函数（打 `ra` 第一条成了 Range，Rate/Randomize 全被顶走）。
            // 只在"从没被当值用过"时才生效：`arr(1) = 5` 的 arr 若别处还有 `arr = Array()` 仍按变量收。
            var callOnly = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var usedAsValue = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int ri = 0; ri < lines.Length; ri++)
            {
                // CodeOnly 只在 SplitLogical 里算一次（physical[ri+1] 就是它），
                //   这一段与下面两段共用 —— 各自再算一遍就是同一个模块被扫 4 遍。
                string c0 = physical[ri + 1];
                if (c0.Length == 0) continue;
                var scan0 = new IdentScanner(c0);
                while (scan0.MoveNext())
                {
                    string w0 = Clean(c0, scan0.Index, scan0.Length);
                    if (w0.Length == 0) continue;
                    // 这一遍只为"没声明过的名字"分两类（像调用 / 像值），供下面那道
                    //   callOnly 闸用。词库名字与已声明的名字根本走不到那道闸
                    //   （下面按集合直接 continue），这里先剔掉，省下的正是最费的位置判据。
                    if (VbaBuiltins.IsBuiltin(w0)) continue;
                    if (declaredGlobal.Contains(w0)) continue;
                    if ((ri + 1) < owner.Length && owner[ri + 1] != null)
                    {
                        HashSet<string> procs0;
                        if (declaredByProc.TryGetValue(w0, out procs0) && procs0.Contains(owner[ri + 1]))
                            continue;
                    }
                    // `As Range` / `Dim x As Range` 里的 Range 是**类型名**：
                    // 它既不是函数调用、也不是值 —— 归类成"值"会让 `Range("d2")`
                    // 那条判据失效（`!usedAsValue` 永远不成立）。
                    if (IsAfterAs(c0, scan0.Index, scan0.Length)) continue;
                    // `Implements IFoo`：接口名不是变量
                    if (PrevWordIs(c0, scan0.Index, "Implements")) continue;
                    // `GoTo done` / `On Error GoTo fail`：那是**行标签**，不是变量
                    if (PrevWordIs(c0, scan0.Index, "GoTo") || PrevWordIs(c0, scan0.Index, "GoSub") ||
                        PrevWordIs(c0, scan0.Index, "Resume"))
                        continue;
                    // `错误处理:` 这种**标签定义**整行也只有它自己，同样不是变量
                    if (IsLabelDefinition(c0, scan0.Index, scan0.Length)) continue;

                    if (FollowedByParen(c0, scan0.Index, scan0.Length))
                    {
                        // `arr(1) = 5` 与 `ReDim arr(10)` 里的 arr 是**数组变量**，
                        //   不是函数调用。只看"后面有没有括号"会把它们误判成调用，
                        //   于是"只写下标、从不写 arr = ..."的数组变量一个都提示不出来
                        //   （`Cells(1,1)` 那种宿主函数则相反，本来就该排除）。
                        if (IsArrayLikeUse(c0, scan0.Index, scan0.Length)) usedAsValue.Add(w0);
                        else callOnly.Add(w0);
                    }
                    else usedAsValue.Add(w0);
                }
            }

            // ---- 先扫"被写入"的名字（赋值目标 / For / For Each）----
            // PY 的隐式变量分两路：写入（赋值目标 / For / For Each）精确，只读用法走宽扫描；
            // 宽扫描靠三张名单压噪音（宿主对象名、枚举前缀 vb*/xl*/mso*、前导词黑名单）。
            // 这里补上同样三道闸，并留一条例外：本模块给这个名字赋过值（`range = 1`）就照收。
            var written = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int wi = 0; wi < lines.Length; wi++)
            {
                string cw = physical[wi + 1];      // 复用 SplitLogical 那一遍的结果
                if (cw.Length == 0) continue;
                // 三个正则都要求"有等号"或"是 For 开头"（`For Each x In`）——
                //   先用两个字符判据挡掉绝大多数行，正则就不用进引擎了。
                if (cw.IndexOf('=') < 0 && FirstWordLower(cw) != "for") continue;
                Match mw = ReImpForEach.Match(cw);
                if (!mw.Success) mw = ReImpFor.Match(cw);
                if (!mw.Success) mw = ReImpAssign.Match(cw);
                if (!mw.Success) continue;
                string nw = Clean(mw.Groups[1].Value);
                if (nw.Length > 0) written.Add(nw);
            }

            bool inFreeTypeBlock = false;              // Type 块里的成员不能当裸名（只能 p.X 访问）
            for (int ln = 0; ln < lines.Length; ln++)
            {
                string code = physical[ln + 1];    // 同上，不再重算 CodeOnly
                if (code.Length == 0) continue;
                // `Attribute VB_Name = "模块1"` 只出现在导出/导入的源码里：
                // 里面的名字不是变量（VBE 的 CodeModule 里看不到这些行）。
                if (code.TrimStart().StartsWith("Attribute ", StringComparison.OrdinalIgnoreCase))
                    continue;
                // `Option Base 1` / `Option Compare Text`：都是模块设置，里面的词不是变量
                // （`Option Explicit` 由 Parser.OptionExplicit 单独判，跳过这里没有影响）。
                if (code.TrimStart().StartsWith("Option ", StringComparison.OrdinalIgnoreCase))
                    continue;

                // `Type Person` 块里的 `Name As String` 是**成员**，不是变量。
                //   这一遍必须看块结构，否则每个用户自定义类型都会往裸名池里塞进一堆
                //   成员名（打 `na` 冒出 `Name`），与"变量泄露"同类。
                //   Enum 块**不**跳过：枚举成员在模块里本来就是裸名（`clRed` 直接用）。
                if (inFreeTypeBlock)
                {
                    if (ReEndType.IsMatch(code)) inFreeTypeBlock = false;
                    continue;
                }
                var tmHead = ReTypeHead.Match(code);
                if (tmHead.Success &&
                    tmHead.Groups[2].Value.Equals("Type", StringComparison.OrdinalIgnoreCase))
                {
                    inFreeTypeBlock = true;
                    continue;                       // Type 名字本身由 Decls 收
                }
                // 三态闸的顺序：**结果与顺序无关**（都是 continue），所以先把最便宜的
                //   两类挡掉 —— 词库名字（池子里本来就有）与已声明的名字（走 Decls）。
                //   一个模块里绝大多数标识符在这里就结束了，后面那串位置判据基本不用跑。
                string curProc0 = (ln + 1) < owner.Length ? owner[ln + 1] : null;
                var scan = new IdentScanner(code);
                while (scan.MoveNext())
                {
                    string w = Clean(code, scan.Index, scan.Length);
                    if (w.Length == 0) continue;
                    if (VbaBuiltins.IsBuiltin(w)) continue;
                    if (declaredGlobal.Contains(w)) continue;
                    if (curProc0 != null)
                    {
                        HashSet<string> procs0;
                        if (declaredByProc.TryGetValue(w, out procs0) && procs0.Contains(curProc0))
                            continue;
                    }
                    // `Option Explicit` 的模块只收"像宿主对象"的名字（别的一律会被
                    //   下面那道 HonorExplicit 闸剔掉）。提前判，省掉五六次位置判据。
                    if (HonorExplicit && ms.OptionExplicit && !LooksLikeHostObject(code, scan.Index, scan.Length)) continue;

                    // 前面紧挨着点号 = 成员访问（`wsR.Cells` 的 Cells、`.Value`、
                    //   `Debug.Print` 的 Print）。收进来就成了全工程可用的裸名 —— 用户在任意
                    //   模块打 `cell` 都会冒出 `Cells`。
                    //   ★方向别搞反：LooksLikeHostObject 看"后面跟点号"（对象名要留），
                    //   这里看"前面是点号"（成员名要丢）。
                    if (IsMemberAccess(code, scan.Index, scan.Length)) continue;

                    // 下面这几类**按位置**判断（不能只看名字）：
                    //   同一个 `Range` 既可能是 `As Range` 的类型、也可能是调用的函数，
                    //   所以判据必须落在"这一次出现"上，而不是名字集合上。
                    if (IsAfterAs(code, scan.Index, scan.Length)) continue;                        // As Xxx
                    if (PrevWordIs(code, scan.Index, "Implements")) continue;         // Implements IFoo
                    if (PrevWordIs(code, scan.Index, "GoTo") ||
                        PrevWordIs(code, scan.Index, "GoSub") ||
                        PrevWordIs(code, scan.Index, "Resume")) continue;             // GoTo 标签
                    if (IsLabelDefinition(code, scan.Index, scan.Length)) continue;                // `错误处理:`
                    if (IsNamedArg(code, scan.Index, scan.Length)) continue;                       // `f(Name:=1)`

                    if (VbaBuiltins.IsKeyword(w)) continue;
                    // 词库里有的名字（函数 / 类型 / 关键字）不需要再从"全量
                    //   标识符"这条路进来 —— 它们本来就以 builtin 档在池子里。
                    //   收进来的唯一效果是**多一条 var 副本**：用户打 `le` 会同时看到
                    //   `Left`（函数）和 `Left`（变量），去重后保留的是档位更前的那条。
                    //   顺带把 `On Error GoTo …` 里的 `Error` 这类也挡掉。
                    if (VbaBuiltins.IsBuiltin(w)) continue;
                    // `Set x = New Cls`：Cls 是**类名**（组件名），不是变量
                    if (PrevWordIs(code, scan.Index, "New")) continue;
                    // `&HFF` / `1E10`：名字其实是数字字面量的一部分
                    if (IsAfterNumber(code, scan.Index, scan.Length)) continue;
                    // 宿主全局对象（Range / Cells / ActiveSheet…）与宿主枚举
                    //   常量（vbYes / xlUp / msoTrue…）不是用户变量。除非本模块里
                    //   给这个名字赋过值（`range = 1`），否则不收 —— 这正是
                    //   `_IMPLICIT_STOPWORDS` + `_RE_BUILTIN_CONST` 两道闸的作用。
                    if (!written.Contains(w) && (IsHostObjectName(w) || IsHostEnumConst(w)))
                        continue;
                    // 按作用域判"声明过没有" —— 模块级排全模块，过程级（Dim/形参）
                    //   只排那个过程。理由见上面"全量标识符"那段（isMeet 的形参 conditions）。
                    string curProc = (ln + 1) < owner.Length ? owner[ln + 1] : null;   // owner 是 1-based
                    bool declaredHere = declaredGlobal.Contains(w);
                    if (!declaredHere && curProc != null)
                    {
                        HashSet<string> procs;
                        if (declaredByProc.TryGetValue(w, out procs) && procs.Contains(curProc))
                            declaredHere = true;
                    }
                    if (declaredHere) continue;
                    // 单字母的 ASCII 名字**照收**。"`i` `n` 这种在候选里没意义"这个噪音
                    //   早就在 Engine 那条
                    //   "单字母只认前缀/精确"（fh.Kind < 3 直接 continue）里挡掉了：
                    //   两个字符以上的输入根本匹配不上一个字符的名字，单字符输入又只剩
                    //   前缀/精确命中 —— 收进来最多在用户真打了那个字母时多一条，
                    //   而且精确命中排第一。不收的代价却是用户自己的循环变量 / 累加变量
                    //   一个都提示不出来（`m`/`i`/`s` 这类隐式变量只能走这条路；
                    //   `Dim m As Long` 走 Decls 反倒一直能提示）。
                    //   ★仍然挡掉"非字母的单字符"（`_` 之类）—— 那不是名字，是占位符。
                    //   ★汉字单字本来就不在此列：`和` / `总` 是正经名字。
                    if (w.Length < 2 && w[0] < 0x80 && !char.IsLetter(w[0]))
                        continue;

                    bool host = LooksLikeHostObject(code, scan.Index, scan.Length);

                    // 只被当函数调用过、从没当值用过的名字，不是"自动声明的
                    //   变量"（`Range("d2")` / `InputBox("x")`）。收进池子只会让宿主
                    //   函数混进变量档位。真正声明过的过程不受影响 —— 它们走 Decls。
                    if (!host && callOnly.Contains(w) && !usedAsValue.Contains(w)) continue;

                    // ★强制声明变量的模块：没写 Dim 的名字在 VBE 里直接编译不过，
                    //   把它当候选等于教用户写错代码。唯一例外是"像宿主对象"的
                    //   那些（控件名 / Application / 隐式对象）—— 它们本来就不用声明。
                    if (HonorExplicit && ms.OptionExplicit && !host) continue;

                    // 记住"这个名字在**哪些过程**里出现过"，不能只记第一个 ——
                    //   同名隐式变量在不同过程里是**各自的变量**，只留第一次出现的那条，
                    //   后面的过程就看不见它了（用户报的 getTitle2 里的 dic）。
                    //   FreeIdents 本身仍然只放一份（UI/池子按名字去重）。
                    string fproc = (ln + 1) < owner.Length ? (owner[ln + 1] ?? "") : "";
                    HashSet<string> fset;
                    bool firstForName = !ms.FreeIdentProc.TryGetValue(w, out fset);
                    if (firstForName)
                    {
                        fset = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        ms.FreeIdentProc[w] = fset;
                    }
                    if (!fset.Add(fproc)) continue;      // 这一对 (名字, 过程) 已经记过
                    if (firstForName) ms.FreeIdents.Add(w);
                }
            }
            return ms;
        }

        /// <summary>
        /// 这个标识符是不是"点号后面的成员名"（`wsR.Cells` 里的 `Cells`）？
        /// 只看紧邻的前一个非空白字符：是 `.` 就算成员，否则不算。
        /// 不追类型、不认大小写 —— 判据纯语法，绝不猜。
        /// </summary>
        private static bool IsMemberAccess(string code, int index, int length)
        {
            int p = index - 1;
            while (p >= 0 && (code[p] == ' ' || code[p] == '\t')) p--;
            return p >= 0 && code[p] == '.';
        }

        /// <summary>
        /// 这个标识符是不是紧跟在 `As` 后面（= 类型名，不是值也不是调用）。
        /// 只看前一个词是不是 `As`，不做别的推断。
        /// </summary>
        private static bool IsAfterAs(string code, int index, int length) => PrevWordIs(code, index, "As");

        /// <summary>标识符前面那个词是不是 <paramref name="word"/>（跳过空白）。</summary>
        /// 不用 `code.Substring(...)` 再比较 —— 一个标识符要问 5 次
        /// （As / Implements / GoTo / GoSub / Resume / New），2000 行模块就是几万次小串分配。
        /// 原地逐字符比，零分配。
        private static bool PrevWordIs(string code, int index, string word)
        {
            int p = index - 1;
            while (p >= 0 && (code[p] == ' ' || code[p] == '\t')) p--;
            int e = p;
            while (p >= 0 && (char.IsLetterOrDigit(code[p]) || code[p] == '_')) p--;
            if (e - p != word.Length) return false;
            for (int i = 0; i < word.Length; i++)
                if (char.ToUpperInvariant(code[p + 1 + i]) != char.ToUpperInvariant(word[i]))
                    return false;
            return true;
        }

        /// <summary>
        /// 后面跟括号的这个名字，其实是**数组变量**而不是函数调用吗（只看语法）：
        ///   * 前面是 `ReDim` / `Preserve` / `Let`；* 语句起点且括号配平后紧跟 `=`。
        /// `If arr(1) = 5 Then` 不算（前面有 If，不是语句起点）。
        /// </summary>
        private static bool IsArrayLikeUse(string code, int index, int length)
        {
            if (PrevWordIs(code, index, "ReDim")) return true;
            if (PrevWordIs(code, index, "Preserve")) return true;      // ReDim Preserve arr(10)
            if (PrevWordIs(code, index, "Let")) return true;           // Let arr(1) = 5
            if (!IsAtStatementStart(code, index, length)) return false;

            int after = index + length;
            while (after < code.Length && (code[after] == ' ' || code[after] == '\t')) after++;
            if (after >= code.Length || code[after] != '(') return false;

            int depth = 0;
            for (int i = after; i < code.Length; i++)
            {
                if (code[i] == '(') depth++;
                else if (code[i] == ')')
                {
                    if (--depth != 0) continue;
                    int j = i + 1;
                    while (j < code.Length && (code[j] == ' ' || code[j] == '\t')) j++;
                    return j < code.Length && code[j] == '=';
                }
            }
            return false;
        }

        /// <summary>
        /// `名字:` 后面再没有别的内容 —— 这是 VBA 的**行标签定义**（`错误处理:`），
        /// 不是变量。`Select Case` 的 `Case 1:` 之类不受影响（1 不是标识符）。
        /// </summary>
        private static bool IsLabelDefinition(string code, int index, int length)
        {
            int after = index + length;
            while (after < code.Length && (code[after] == ' ' || code[after] == '\t')) after++;
            if (after >= code.Length || code[after] != ':') return false;
            // 冒号后面必须什么都没有（不 `Substring(after+1).Trim()`：每次都会分配一个串）
            for (int i = after + 1; i < code.Length; i++)
                if (code[i] != ' ' && code[i] != '\t') return false;
            return true;
        }

        /// <summary>
        /// 后面紧跟 `:=` —— 命名参数（`MsgBox Prompt:=x`），不是变量。
        /// 与行标签 `名字:` 的区别就是多了一个等号（
        /// `_usage_candidates` 里"后面跟 `(` 或 `:` 都跳过"那条）。
        /// </summary>
        private static bool IsNamedArg(string code, int index, int length)
        {
            int after = index + length;
            while (after < code.Length && (code[after] == ' ' || code[after] == '\t')) after++;
            return after + 1 < code.Length && code[after] == ':' && code[after + 1] == '=';
        }

        /// <summary>
        /// 这个名字是不是数字字面量的一部分：`&HFF` 的 `HFF`、`1E10` 的 `E10`。
        /// 只看前一个字符（`&` 或数字），不做进制的额外推断。
        /// </summary>
        private static bool IsAfterNumber(string code, int index, int length)
        {
            int p = index - 1;
            if (p < 0) return false;
            char c = code[p];
            return char.IsDigit(c) || c == '&';
        }

        /// <summary>这个标识符前面（到行首或冒号为止）只有空白吗 —— 即它在语句起点。</summary>
        private static bool IsAtStatementStart(string code, int index, int length)
        {
            for (int i = index - 1; i >= 0; i--)
            {
                char c = code[i];
                if (c == ' ' || c == '\t') continue;
                return c == ':';
            }
            return true;
        }

        /// <summary>
        /// 这个标识符后面是不是紧跟 `(`（= 被当成函数/过程调用）。只跳空白，不做类型推断。
        /// 与 LooksLikeHostObject 的分工：那边看"后面跟点号"（对象），这边看"后面跟括号"（调用）。
        /// </summary>
        private static bool FollowedByParen(string code, int index, int length)
        {
            int after = index + length;
            while (after < code.Length && (code[after] == ' ' || code[after] == '\t')) after++;
            return after < code.Length && code[after] == '(';
        }

        /// <summary>
        /// 像不像"宿主给的对象"？只认一条语法证据：**后面紧跟点号**（`CommandButton1.Caption`）。
        /// ★不认"前面是 Set" —— `Set x = ...` 的 x 是被赋值的变量，没 Dim 就是编译错误。
        /// 不做类型推断，拿不准按普通自由标识符处理。
        /// </summary>
        private static bool LooksLikeHostObject(string code, int index, int length)
        {
            int after = index + length;
            while (after < code.Length && (code[after] == ' ' || code[after] == '\t')) after++;
            return after < code.Length && code[after] == '.';
        }

        /// <summary>`a, b(1 To 3) As Long` -> [(a, Long), (b, Long)]</summary>
        private static IEnumerable<KeyValuePair<string, string>> DeclTypes(string rest)
        {
            foreach (var part in Parser.SplitTopLevel(rest))
            {
                string p = part.Trim();
                if (p.Length == 0) continue;
                // `x As New Cls` 里的 As 之后不参与；只取首个标识符
                var mm = ReIdLead.Match(p);
                if (!mm.Success) continue;
                string name = Clean(mm.Groups[1].Value);
                if (name.Length == 0 || VbaBuiltins.IsKeyword(name)) continue;

                string type = null;
                var tm = ReAsType.Match(p);
                if (tm.Success)
                {
                    string t = Clean(tm.Groups[1].Value);
                    if (t.Length > 0) type = t;
                }
                yield return new KeyValuePair<string, string>(name, type);
            }
        }

        private static IEnumerable<KeyValuePair<string, string>> ParamTypes(string inner)
        {
            foreach (var part in Parser.SplitTopLevel(inner))
            {
                string p = ReOptionalMods.Replace(part, "").Trim();
                p = ReOptionalMods.Replace(p, "").Trim();
                p = p.TrimStart('(');
                var mm = ReIdLead.Match(p);
                if (!mm.Success) continue;
                string name = Clean(mm.Groups[1].Value);
                if (name.Length == 0 || VbaBuiltins.IsKeyword(name)) continue;

                string type = null;
                var tm = ReAsType.Match(p);
                if (tm.Success)
                {
                    string t = Clean(tm.Groups[1].Value);
                    if (t.Length > 0) type = t;
                }
                yield return new KeyValuePair<string, string>(name, type);
            }
        }

        private static string Clean(string name)
        {
            if (string.IsNullOrEmpty(name)) return "";
            return name.TrimEnd('%', '&', '!', '#', '@', '$').Trim();
        }

        /// <summary>同上，但直接从行文本上切：省掉 Match.Value 那一步。</summary>
        private static string Clean(string code, int index, int length)
        {
            int end = index + length;
            while (end > index)
            {
                char c = code[end - 1];
                if (c == '%' || c == '&' || c == '!' || c == '#' || c == '@' || c == '$') end--;
                else break;
            }
            return end > index ? code.Substring(index, end - index) : "";
        }

        /// <summary>
        /// 把物理行拆成"逻辑语句"（行尾续行符 `_` 把一条语句摊到多行）。三个数组 1-based：
        ///   physical[i] —— 第 i 行自己的代码（注释/字符串已挖空）；
        ///   logical[i]  —— 从第 i 行开始的整条语句（续行已接上，`_` 换成空格）；
        ///   isCont[i]   —— 第 i 行只是上一行的续行，结构判据必须跳过它
        ///                  （否则 `ByVal dic1 As Object` 这种半截行会被误认成模块级声明）。
        /// ★所有"按行首关键字判类型"的地方都得走 logical，不能吃 physical。
        /// </summary>
        private static void SplitLogical(string[] lines, string[] codeOnly, out string[] physical,
            out string[] logical, out bool[] isCont)
        {
            int n = lines.Length;
            physical = new string[n + 1];
            logical = new string[n + 1];
            isCont = new bool[n + 1];
            // CodeOnly 的结果由调用方算好传进来（同一行只算一次）。
            for (int i = 1; i <= n; i++)
                physical[i] = (codeOnly != null && i - 1 < codeOnly.Length)
                    ? codeOnly[i - 1] : Parser.CodeOnly(lines[i - 1]);

            // 续行符在**上一行**行尾，所以 isCont 是"看前一行"得出
            for (int i = 2; i <= n; i++)
                isCont[i] = Editing.IsContinuation(physical[i - 1].Trim());

            var sb = new StringBuilder(160);
            for (int i = 1; i <= n; i++)
            {
                if (isCont[i] || !Editing.IsContinuation(physical[i].Trim()))
                {
                    logical[i] = physical[i];
                    continue;
                }
                sb.Clear();
                for (int j = i; j <= n && j > 0; j++)
                {
                    string c = physical[j];
                    bool more = Editing.IsContinuation(c.Trim());
                    // 去掉行尾那个续行符，剩下的照抄（前后各补一个空格当分隔）
                    sb.Append(more ? c.TrimEnd().Substring(0, c.TrimEnd().Length - 1) : c);
                    sb.Append(' ');
                    if (!more) break;
                }
                logical[i] = sb.ToString();
            }
        }

    }
}
