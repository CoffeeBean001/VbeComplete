// 纯判据：不碰 COM、不碰 UI、不碰全局状态 —— 全部可以单独测。
//
// ★为什么这些要独立成一个文件：它们是"补全准不准"的全部决定者。
//   混进 COM 或窗口代码里的话，就只能靠真机试，一条 bug 要试十次。

using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace VbeComplete
{
    internal static class Rules
    {
        public static bool IsIdentChar(char c) => char.IsLetterOrDigit(c) || c == '_';

        /// <summary>
        /// 取光标左边那个词。caretCol 是 1-based 字符列（VBE 的 GetSelection 给的）。
        /// 返回 (词, 词的起始列 1-based)；取不到返回 ("", caretCol)。
        /// </summary>
        public static string WordBefore(string line, int caretCol, out int wordStartCol)
        {
            wordStartCol = caretCol;
            if (string.IsNullOrEmpty(line)) return "";
            int end = Math.Min(caretCol - 1, line.Length);   // 0-based 排他
            if (end <= 0) return "";
            int i = end - 1;
            if (!IsIdentChar(line[i])) return "";
            int j = i;
            while (j >= 0 && IsIdentChar(line[j])) j--;
            wordStartCol = j + 2;                            // 1-based
            return line.Substring(j + 1, i - j);
        }

        /// <summary>
        /// 取光标左边那个词，**按显示列**给（VBE 的 GetSelection 给的是显示列）——
        /// 换算是 CaretMapper 那一处的事，调用方不必自己先转成字符列。
        /// 轮询那边每跳都要问一次"光标前的词变了没有"，所以这一版不许分配字符串以外的东西。
        /// </summary>
        public static string WordBeforeDisp(string line, int dispCol)
        {
            line = line ?? "";
            int col = CaretMapper.For(line).CharColFromDisp(dispCol);
            return WordBefore(line, col, out _);
        }

        /// <summary>把 [wordStartCol, endCol) 换成 completion（列都是 1-based）。</summary>
        public static string ReplaceWord(string line, int wordStartCol, int endCol, string completion)
        {
            line = line ?? "";
            // ★先把 start 夹进行宽，再算 end —— 反过来的话 start 越界时 end 会停在
            //   start 上（也越界），下面 Substring(end) 直接抛 ArgumentOutOfRange。
            //   "实际行比快照行短"真的会发生：撤销 / 别处并发改动 / VBE 自己重排。
            int start = Math.Max(0, Math.Min(wordStartCol - 1, line.Length));
            int end = Math.Max(start, Math.Min(line.Length, endCol - 1));
            return line.Substring(0, start) + completion + line.Substring(end);
        }

        /// <summary>
        /// VBE 重排整行之后，找回补全词真正的结束下标（0-based 排他）。
        /// 只认整词出现，多处取起点最接近 near0 的。★不能只 LastIndexOf ——
        /// `Split = Split(x)` 会取到最后一个，光标跑到别的词后面。
        /// </summary>
        public static int FindCompletionEnd(string actual, string completion, int near0, int fallback0)
        {
            int clamped = Math.Max(0, Math.Min(actual == null ? 0 : actual.Length, fallback0));
            if (string.IsNullOrEmpty(actual) || string.IsNullOrEmpty(completion)) return clamped;
            int L = completion.Length;
            int best = -1;
            int i = 0;
            while (i <= actual.Length - L)
            {
                int hit = actual.IndexOf(completion, i, StringComparison.OrdinalIgnoreCase);
                if (hit < 0) break;
                bool okL = hit == 0 || !IsIdentChar(actual[hit - 1]);
                bool okR = hit + L >= actual.Length || !IsIdentChar(actual[hit + L]);
                if (okL && okR && (best < 0 || Math.Abs(hit - near0) < Math.Abs(best - near0))) best = hit;
                i = hit + L;
            }
            if (best >= 0) return best + L;
            return clamped;
        }

        /// <summary>
        /// VBE 编辑器里一个 Tab 等于几个显示列（出厂 4，可用 settings.ini 的 TAB_WIDTH 改）。
        /// 三个换算函数传 tabw &lt;= 0 表示"用这个全局值" —— 用户把 VBE 制表符宽度改成 8
        ///   之后，取词和光标落点才继续对得上。
        /// </summary>
        public static int TabWidth = Settings.Int("TAB_WIDTH", 4, 1, 16);

        /// <summary>
        /// 字符下标 -> VBE 认的"显示列"（1-based）。
        /// VBE 的 SetSelection 列是按 Tab 展开后的格数算的：不做换算，光标
        /// 在有 Tab 或缺省缩进（VBE 用 Tab）的行上会落进词的中间。
        /// 真正的实现搬到了 <see cref="CaretMapper"/>（换算只有那一处），
        ///   这里留一个薄封装给还在用 Rules.xxx 的调用点。
        /// </summary>
        public static int DispCol(string text, int charIndex, int tabw = -1) =>
            new CaretMapper(text, tabw).DispCol(charIndex);

        public static bool IsWide(char c) =>
            (c >= 0x1100 && c <= 0x115F) || (c >= 0x2E80 && c <= 0xA4CF) ||
            (c >= 0xAC00 && c <= 0xD7A3) || (c >= 0xF900 && c <= 0xFAFF) ||
            (c >= 0xFE30 && c <= 0xFE6F) || (c >= 0xFF00 && c <= 0xFF60) ||
            (c >= 0xFFE0 && c <= 0xFFE6);

        /// <summary>
        /// 反向换算：VBE 给的显示列（1-based）→ 1-based 字符列。
        /// ★GetSelection 返回的是**显示列**（Tab 展开、全角占 2），当字符列用会取错词甚至
        /// 取到空词，症状是"这一行根本不弹候选"。吃 CaretCol 的判据都得先过这一道。
        /// </summary>
        public static int CharColFromDisp(string text, int dispCol, int tabw = -1) =>
            new CaretMapper(text, tabw).CharColFromDisp(dispCol);

        // ------------------------------------------------------------------
        // 位置判据：这个位置该不该弹
        // ------------------------------------------------------------------

        /// <summary>
        /// 声明语句的"头"：带 Dim 的常规声明，以及不带 Dim 的裸声明（`Public gCount`）。
        /// ★裸声明必须认 —— 不认就会在 `Public g|` 处弹它自己（"定义全局变量时提示它自己"）。
        /// </summary>
        private static readonly Regex ReDeclHead = new Regex(
            @"^[ \t]*(?:" +
            @"(?:(?:Public|Private|Friend|Global|Static)[ \t]+)*" +
            @"(?:Dim|#?Const|ReDim|WithEvents|Sub|Function|Property|Declare|Event|Enum|Type)\b" +
            @"|(?:Public|Private|Friend|Global|Static)[ \t]+" +
            @"(?!(?:Sub|Function|Property|Declare|Event|Enum|Type|Const|Dim|ReDim|WithEvents)\b)" +
            @")",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// `ReDim` 语句的头。★它不是"造新名字"：`ReDim Preserve result(0 To n)` 里的
        /// `result` 是**已经声明过**的数组、`n` 是既有变量，两处都该照常提示。
        /// </summary>
        private static readonly Regex ReReDim = new Regex(
            @"^[ \t]*(?:(?:Public|Private|Friend|Global|Static)[ \t]+)?ReDim\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// 括号里是**新参数名**的声明头（`Sub f(a` / `Declare ... Function X Lib "" (ByVal a`）。
        /// 其余声明（Dim / Static / 裸声明）的括号里是数组上界表达式，不是造名字。
        /// </summary>
        private static readonly Regex ReParamHead = new Regex(
            @"^[ \t]*(?:(?:Public|Private|Friend|Global|Static)[ \t]+)*" +
            @"(?:Sub|Function|Property|Declare|Event)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// 光标是不是停在"造新名字 / 写类型"的位置 —— 这类位置一律不弹
        /// （`As` 后不弹，裸声明的名字位不弹；`Const PI = 3.14` 右边是表达式，照常提示）。
        /// ★只拦"正在起一个**新**名字"：`ReDim [Preserve] arr|`（命名既有数组）与
        ///   `Dim arr(0 To n|`（上界表达式）都不拦 —— 那里正是最需要提示的地方。
        /// </summary>
        public static bool InDeclarationPosition(string line, int caretCol)
        {
            if (string.IsNullOrEmpty(line)) return false;
            int end = Math.Max(0, Math.Min(caretCol - 1, line.Length));

            // 光标停在词中间时（`sub|KeysArr = ...`），截到光标只剩 `sub`，
            //   而 `Sub\b` 在字符串**末尾**是成立的 —— 整行就被当成过程声明，
            //   从此在这个位置永远不弹候选（用户模块里 `subKeysArr` / `subItemsArr`
            //   这类名字一大把）。先把 seg 补到词的末尾，让关键字必须整词命中。
            int segEnd = end;
            while (segEnd < line.Length && IsIdentChar(line[segEnd])) segEnd++;

            // ★只看**光标所在的语句段**：VBA 允许 `Dim x As Long: x = Ms|`，
            //   整行以 Dim 开头不代表光标这段是声明 —— 用整行判会把冒号后面
            //   那条普通赋值也当成"造新名字"，从此在那里永远不弹候选。
            int segStart = StatementStart(line, end);
            string seg = line.Substring(segStart, segEnd - segStart);
            if (!ReDeclHead.IsMatch(seg)) return false;

            // `Const PI = 3.14` 的值位置不是名字位置，也不是类型位置。但 `Const PI = 3.14, TAU|`
            //   逗号后面又在造新名字 —— 只看"有没有 = "会把整条语句一起放行，
            //   `TAU` 那一格于是又漏出全部既有名字。按最后一个逗号分段判。
            if (Regex.IsMatch(seg, @"\bConst\b.*=", RegexOptions.IgnoreCase) &&
                !NewDeclaratorAfterComma(seg)) return false;

            // `ReDim` 整条都不是"造新名字"—— 名字是既有数组（`ReDim Preserve arr`），
            //   括号里是上界表达式（`ReDim arr(0 To n)`），后面还可能跟 `, brr(0 To m)`。
            //   整条按 Dim 处理的话，这三处一个候选都不出。
            if (ReReDim.IsMatch(seg)) return false;

            // 正在打的那个词如果是"这个位置允许出现的关键字"的前缀（`Private Fu|` 的
            // `Fu` → Function、`ReDim Pre|` 的 `Pre` → Preserve），就不是造名字。
            int ws = segEnd;
            while (ws > segStart && IsIdentChar(line[ws - 1])) ws--;
            string typed = line.Substring(ws, segEnd - ws);
            string[] follow = DeclKeywordFollow(line, ws + 1);
            if (follow != null && typed.Length > 0 && PrefixOfAny(typed, follow)) return false;

            // 形参表里"一个参数的开头"不是死区 —— 那里要的是 ByVal / ByRef /
            //   Optional / ParamArray（用户报：形参列表里这两条一条都不提示）。
            //   ★但只在"正在打的词是这几个修饰词的前缀"时放行：`Sub f(a|`（参数名）与
            //     `Sub f(B|` 是同一个语法位置，靠词本身分不开 —— 而"正在起新名字不弹"
            //     对参数名依然是对的。
            string[] paramKw = ParamStartFollow(line, ws + 1);
            if (paramKw != null && typed.Length > 0 && PrefixOfAny(typed, paramKw)) return false;

            // `Dim arr(0 To n|` —— 括号里是表达式，不是新名字（同一类过度抑制）。
            //   但过程/API 声明的括号里是**新参数名**，那里照旧拦。
            if (!ReParamHead.IsMatch(seg) && InParens(line, segStart, end)) return false;

            return true;
        }

        /// <summary>形参表里"新参数的开头"允许出现的关键字（也允许直接写参数名）。</summary>
        private static readonly string[] AfterParamStart =
            { "ByVal", "ByRef", "Optional", "ParamArray" };

        /// <summary>
        /// 光标是不是停在过程头形参表里"一个参数的开头"：`Sub Foo(|`、`Sub Foo(a As Long, |`、
        /// `Declare PtrSafe Function X Lib "k" (|`。那里该提示 ByVal / ByRef / Optional / ParamArray。
        /// 用户报"形参列表里不提示 byval 和 byref"：这类行整条被 InDeclarationPosition
        ///   判成"正在起新名字"（参数名确实是新名字）⇒ 一个候选都不出。
        /// ★只认**语句头**是 Sub/Function/Property/Declare/Event 的第一层括号：`Foo(a, b)` 的
        ///   括号里是实参，那里给 ByVal 就是错的。
        /// <paramref name="wordStartCol"/> 是正在输入的那个词的起始列（1-based）——按词起点判，
        ///   否则 `Sub Foo(By|` 的 `By` 会让"括号到光标之间只剩空白"不成立。
        /// </summary>
        public static bool AtParamStart(string line, int wordStartCol)
        {
            if (string.IsNullOrEmpty(line)) return false;
            int end = Math.Max(0, Math.Min(wordStartCol - 1, line.Length));
            int segStart = StatementStart(line, end);
            string seg = line.Substring(segStart, end - segStart);
            if (!ReParamHead.IsMatch(seg)) return false;

            int depth = 0, lastBreak = -1;
            bool inStr = false;
            for (int i = segStart; i < end; i++)
            {
                char c = line[i];
                if (c == '"')
                {
                    if (inStr && i + 1 < end && line[i + 1] == '"') { i++; continue; }
                    inStr = !inStr;
                    continue;
                }
                if (inStr) continue;
                if (c == '\'') return false;              // 注释之后没有参数表了
                if (c == '(') { if (++depth == 1) lastBreak = i + 1; continue; }
                if (c == ')') { depth--; continue; }
                if (c == ',' && depth == 1) lastBreak = i + 1;
            }
            // 必须正好在第一层括号里，且"上一个 `(` / `,` 到词起点"之间只有空白
            if (depth != 1 || lastBreak < 0) return false;
            for (int i = lastBreak; i < end; i++)
                if (!char.IsWhiteSpace(line[i])) return false;
            return true;
        }

        /// <summary>形参表里"新参数开头"该给的关键字；不是这个位置返回 null。</summary>
        public static string[] ParamStartFollow(string line, int wordStartCol) =>
            AtParamStart(line, wordStartCol) ? AfterParamStart : null;

        /// <summary>光标之前有没有**没闭合**的圆括号（引号里、注释里的括号不算）。</summary>
        private static bool InParens(string line, int from, int end)
        {
            int depth = 0;
            bool inStr = false;
            for (int i = Math.Max(0, from); i < end && i < line.Length; i++)
            {
                char c = line[i];
                if (c == '"')
                {
                    if (inStr && i + 1 < end && line[i + 1] == '"') { i++; continue; }
                    inStr = !inStr;
                    continue;
                }
                if (inStr) continue;
                if (c == '\'') break;                 // 注释之后没有语句了
                if (c == '(') depth++;
                else if (c == ')') depth--;
            }
            return depth > 0;
        }

        /// <summary>`Private ` / `Public ` 后面允许出现的关键字（其余就是裸变量名）。</summary>
        private static readonly string[] AfterAccess =
            { "Sub", "Function", "Property", "Declare", "Event", "Enum", "Type", "Const", "WithEvents" };

        private static readonly string[] AfterReDim = { "Preserve" };
        /// <summary>该位置**一个关键字都不该出现**（`ReDim Preserve arr|` 那里只能写名字）。</summary>
        private static readonly string[] NoKeywords = Array.Empty<string>();
        private static readonly string[] AfterProperty = { "Get", "Let", "Set" };
        private static readonly string[] AfterDeclare = { "PtrSafe", "Sub", "Function" };

        // 同一类位置还有一大批（用户："其他关键字有没有类似的，也一并改掉"）。
        //   这些词后面**只可能**跟下面这几个关键字，别的一律是噪音。
        private static readonly string[] AfterEnd =
            { "Sub", "Function", "Property", "If", "With", "Select", "Type", "Enum" };
        private static readonly string[] AfterExit = { "Sub", "Function", "Property", "For", "Do" };
        private static readonly string[] AfterOption = { "Explicit", "Base", "Compare" };
        private static readonly string[] AfterWhileUntil = { "While", "Until" };
        private static readonly string[] AfterResume = { "Next" };
        private static readonly string[] AfterSelect = { "Case" };
        private static readonly string[] AfterFor = { "Each" };
        private static readonly string[] AfterOnError = { "GoTo", "Resume", "Next" };
        /// <summary>`Declare PtrSafe` 后面只可能是这两个（`Sub` / `Function`）。</summary>
        private static readonly string[] AfterPtrSafe = { "Sub", "Function" };
        /// <summary>语句头孤零零一个 `Preserve` —— 它只可能是 `ReDim Preserve` 的残缺态。</summary>
        private static readonly string[] AfterPreserveHead = { "ReDim" };
        /// <summary>`With` 后面唯一还能出现的关键字（`With New Collection`）。</summary>
        private static readonly string[] AfterWith = { "New" };
        /// <summary>`On s|` 只可能是 `On Error`（`On i GoSub` 的老式计算跳转照留名字）。</summary>
        private static readonly string[] AfterOn = { "Error" };
        /// <summary>`On Error Go|` 只可能是 `GoTo`。</summary>
        private static readonly string[] AfterGo = { "GoTo" };

        /// <summary>光标前那个词后面这个位置**允许出现什么**（四态，见 DeclSlotOf）。</summary>
        public enum DeclSlot
        {
            /// <summary>不是"关键字 + 空一格"的位置 —— 什么都不用收窄。</summary>
            None = 0,
            /// <summary>封闭的关键字集，**而且名字也不该出现**：`End Su|` 只可能是 Sub/Function，
            /// `Preserve re|` 只可能是 ReDim，`GoTo |` 后面是标签（标签根本不在候选池里）；
            /// `Private s|` 是在造一个新名字，既有变量名摆出来只会诱导同名声明。</summary>
            KeywordsOnly,
            /// <summary>关键字集（可以是空集 = 一个关键字都不许），但名字**照留**：
            /// `ReDim arr|` 是既有数组名，`Next i|` 是循环用过的变量。</summary>
            KeywordsAndNames,
            /// <summary>只有模块名合法（`Implements IFoo`）。名字里凡是在本模块声明过的
            /// —— 变量 / 过程 / 类型 / 枚举 —— 按 Tab 补进去都是一行红的代码。</summary>
            ComponentNamesOnly,
        }

        /// <summary>
        /// 光标前那个词是"后面还该跟一个关键字"的声明关键字时，返回该位置可用的关键字；
        /// 不是这种位置返回 null（照旧按声明位置处理 —— 宁可少弹不要乱弹）。
        /// ★光看前一个词不够，还要求它是**这条语句的头**（或头的合法第二节），否则同一个词
        ///   出现在别处会被误套：行首孤零零的 `Preserve` 会把 `ReDim` 自己滤掉。
        /// </summary>
        public static string[] DeclKeywordFollow(string line, int wordStartCol) =>
            DeclSlotOf(line, wordStartCol, out string[] kw) == DeclSlot.None ? null : kw;

        /// <summary>
        /// 光标前那个词后面允许出现什么：None（不限）/ KeywordsOnly / KeywordsAndNames /
        /// ComponentNamesOnly。keywords 与返回值配套（None → null，其余给白名单，
        /// 空数组 = 一个关键字都不许）。
        /// </summary>
        /// <remarks>
        /// ★按 VBA 语法逐个核过，别凭手感改。分三类：
        ///   ① **造新名字**的位置，名字一律不给：Private / Public / Static 这些修饰符、
        ///      Dim / Const / #Const / Event / Type / Enum / WithEvents 之后、Implements 之后
        ///      （只给模块名）。摆出既有名字只会诱导同名声明。
        ///   ② **纯语法**位置，只给关键字：End / Exit / Option / Do / Loop / Resume / Select /
        ///      Property / Declare / PtrSafe / On Error / On Error Go / GoTo / GoSub / Attribute。
        ///      GoTo / GoSub 后面是标签，标签不在池子里 ⇒ 一条都给不出（窗口自动收掉）。
        ///   ③ **后面只能跟名字**的位置，关键字全剔、名字照留：ReDim、Next、Erase、
        ///      RaiseEvent、With（多一个 New）、Set、Let、Call、For Each。
        ///   表达式位置（If / Case / While / Until / Then / Else / 等号右边）整个不设限。
        /// </remarks>
        public static DeclSlot DeclSlotOf(string line, int wordStartCol, out string[] keywords)
        {
            keywords = null;
            if (string.IsNullOrEmpty(line)) return DeclSlot.None;
            int start = Math.Max(0, Math.Min(wordStartCol - 1, line.Length));
            string before = line.Substring(0, start);
            string trimmed = before.TrimEnd();
            // 和上一个词粘着（`Private.Fu`、没有空格）就不是"关键字 + 空格"那种位置
            if (trimmed.Length == before.Length) return DeclSlot.None;
            int i = trimmed.Length;
            while (i > 0 && IsIdentChar(trimmed[i - 1])) i--;
            string prev = trimmed.Substring(i);
            if (prev.Length == 0) return DeclSlot.None;

            // 锚点在这条语句里的位置：空串 = 它就是语句头，`ReDim`/`Declare`/`On` = 第二节
            string head = HeadWord(line, i);
            bool atHead = head.Length == 0;

            switch (prev.ToLowerInvariant())
            {
                // 这几个后面要么接关键字（`Private Sub`），要么起一个**新**名字
                // （`Private gCount`）。新名字是"造词"，不是"用词" —— 把既有的变量 /
                // 过程 / 组件名摆出来只会诱导用户写出同名声明（`Private student2` 再声明
                // 一次），所以名字一律不给，只给关键字。见 KeywordsOnly 的说明。
                case "private": case "public": case "friend": case "global": case "static":
                    if (!atHead) return DeclSlot.None;
                    keywords = AfterAccess;
                    return DeclSlot.KeywordsOnly;
                // `ReDim arr|` / `ReDim arr(0 To n)|`：名字是既有数组
                case "redim":
                    if (!atHead) return DeclSlot.None;
                    keywords = AfterReDim;
                    return DeclSlot.KeywordsAndNames;
                case "preserve":
                    // `ReDim Preserve arr|`：后面只能跟名字（空白名单 = 关键字全剔）
                    if (SameWord(head, "redim"))
                    {
                        keywords = NoKeywords;
                        return DeclSlot.KeywordsAndNames;
                    }
                    // 语句头孤零零一个 `Preserve` —— 唯一出路是补 `ReDim`，
                    //   名字也不合法（`Preserve result` 不是语句）。
                    if (atHead)
                    {
                        keywords = AfterPreserveHead;
                        return DeclSlot.KeywordsOnly;
                    }
                    return DeclSlot.None;
                // `Declare PtrSafe Fu|` 是第三个关键字位置，和 `Private Fu|` 同形
                case "ptrsafe":
                    if (!SameWord(head, "declare")) return DeclSlot.None;
                    keywords = AfterPtrSafe;
                    return DeclSlot.KeywordsOnly;
                // `For i = 1 To 10` 的 `i` 是循环变量 —— 名字照留
                case "for":
                    if (!atHead) return DeclSlot.None;
                    keywords = AfterFor;
                    return DeclSlot.KeywordsAndNames;
                // `Case` 后面是表达式（`Case vbYes`、`Case Chr(65)`、`Case 1, 2`），
                // 只有 Else / Is 是关键字 —— 按封闭集合过滤会把 vbYes 这类常量全滤掉。
                case "case": return DeclSlot.None;
                // ---- 后面只能跟名字：关键字一律是噪音，名字照留 ----
                //   `Next i|` / `Erase arrData|` / `RaiseEvent Changed|` / `Set obj|` /
                //   `Call helper|` / `Let x|`。这些位置按 Tab 补进去一个关键字都是废行。
                case "next": case "erase": case "raiseevent": case "let":
                case "set": case "call":
                    if (!atHead) return DeclSlot.None;
                    keywords = NoKeywords;
                    return DeclSlot.KeywordsAndNames;
                // `With New Collection` 是 `With` 后面唯一的关键字
                case "with":
                    if (!atHead) return DeclSlot.None;
                    keywords = AfterWith;
                    return DeclSlot.KeywordsAndNames;
                // `For Each o|`：`Each` 只跟在 `For` 后面，后面只能跟循环变量
                case "each":
                    if (!SameWord(head, "for")) return DeclSlot.None;
                    keywords = NoKeywords;
                    return DeclSlot.KeywordsAndNames;
                // `GoTo` / `GoSub` 后面是**标签**。标签不在候选池里（它不进 Decls），
                //   所以这一格一条候选都给不出 —— 窗口自动收掉，比塞三十个变量名强。
                case "goto": case "gosub":
                    keywords = NoKeywords;
                    return DeclSlot.KeywordsOnly;
                // `On Error Go|` 只可能是 GoTo（`On Error GoTo 0` 里的 0 也不是名字）
                case "go":
                    if (!SameWord(head, "On Error")) return DeclSlot.None;
                    keywords = AfterGo;
                    return DeclSlot.KeywordsOnly;
                // `On s|` 只可能是 Error；`On i GoSub` 那种计算跳转后面还要变量，名字照留
                case "on":
                    if (!atHead) return DeclSlot.None;
                    keywords = AfterOn;
                    return DeclSlot.KeywordsAndNames;
                // `Implements IFoo` 后面只可能是类模块名 —— 变量 / 类型 / 过程补进去都编译不过
                case "implements":
                    if (!atHead) return DeclSlot.None;
                    keywords = NoKeywords;
                    return DeclSlot.ComponentNamesOnly;
                // `Attribute VB_Name = "..."`：属性名不在池子里，干脆一条都不给
                case "attribute":
                    if (!atHead) return DeclSlot.None;
                    keywords = NoKeywords;
                    return DeclSlot.KeywordsOnly;
                // 以下都是"后面只可能是关键字"的纯语法位置，名字一律不合法
                case "property":
                    if (!atHead) return DeclSlot.None;
                    keywords = AfterProperty; return DeclSlot.KeywordsOnly;
                case "declare":
                    if (!atHead) return DeclSlot.None;
                    keywords = AfterDeclare; return DeclSlot.KeywordsOnly;
                case "end":
                    if (!atHead) return DeclSlot.None;
                    keywords = AfterEnd; return DeclSlot.KeywordsOnly;
                case "exit":
                    if (!atHead) return DeclSlot.None;
                    keywords = AfterExit; return DeclSlot.KeywordsOnly;
                case "option":
                    if (!atHead) return DeclSlot.None;
                    keywords = AfterOption; return DeclSlot.KeywordsOnly;
                case "do": case "loop":
                    if (!atHead) return DeclSlot.None;
                    keywords = AfterWhileUntil; return DeclSlot.KeywordsOnly;
                case "resume":
                    // `On Error Resume Next` 的 Resume 不是语句头
                    if (!atHead && !SameWord(head, "On Error")) return DeclSlot.None;
                    keywords = AfterResume; return DeclSlot.KeywordsOnly;
                case "select":
                    if (!atHead) return DeclSlot.None;
                    keywords = AfterSelect; return DeclSlot.KeywordsOnly;
                // 两个词才算数：`On Error Go|`。只看 prev（"Error"）会把 `Err.Raise` 之类
                // 后面也误判成这个位置。
                case "error":
                    if (!SameWord(head, "on")) return DeclSlot.None;
                    keywords = AfterOnError; return DeclSlot.KeywordsOnly;
                default: return DeclSlot.None;
            }
        }

        /// <summary>
        /// 语句段开头到 <paramref name="anchorStart"/> 之间还剩什么词（剥掉 Public/Private/
        /// Friend/Global/Static 这类修饰符）。空串 = 锚点就是这条语句的头。
        /// </summary>
        private static string HeadWord(string line, int anchorStart)
        {
            int segStart = StatementStart(line, anchorStart);
            if (segStart >= anchorStart) return "";
            string head = "";
            foreach (var w in line.Substring(segStart, anchorStart - segStart)
                         .Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries))
            {
                if (IsModifier(w)) continue;
                head = head.Length == 0 ? w : head + " " + w;
            }
            return head;
        }

        private static bool IsModifier(string w) =>
            SameWord(w, "public") || SameWord(w, "private") || SameWord(w, "friend") ||
            SameWord(w, "global") || SameWord(w, "static");

        private static bool SameWord(string a, string b) =>
            string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

        /// <summary>word 是不是 list 里某个关键字的前缀（大小写不敏感）。</summary>
        public static bool PrefixOfAny(string word, string[] list)
        {
            if (string.IsNullOrEmpty(word) || list == null) return false;
            foreach (var k in list)
                if (k.Length > word.Length && k.StartsWith(word, StringComparison.OrdinalIgnoreCase))
                    return true;
            return false;
        }

        /// <summary>名字是不是 list 里的（大小写不敏感），给候选过滤用。</summary>
        public static bool InList(string[] list, string name)
        {
            if (list == null || string.IsNullOrEmpty(name)) return false;
            foreach (var k in list)
                if (string.Equals(k, name, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        // ------------------------------------------------------------------
        // 关键字的上下文限制：`Property` 只在类/窗体/文档模块有意义，`Private` / `Public`
        // 只能在模块级写，`ReDim` / `RaiseEvent` 只能在过程体里写。
        // ★判据只看两个事实：模块种类（ComponentType）+ 光标是否在过程体内。两者拿不准时
        //   一律放行 —— 宁可多提示，也不要因一次 COM 抖动吞掉用户真正要用的关键字。
        // ------------------------------------------------------------------

        /// <summary>当前模块的种类 —— 关键字能不能用，一半取决于它。</summary>
        public enum ModuleKind
        {
            /// <summary>类型读不出来（COM 抖动 / 未知组件）：不过滤。</summary>
            Unknown = 0,
            /// <summary>标准模块（ComponentType=1）：`Property` / `Event` / `Implements` / `Me` 不合法。</summary>
            Standard,
            /// <summary>对象模块（类 2 / 窗体 3 / 文档 100）：上述关键字才合法。</summary>
            Object,
        }

        /// <summary>VBE 的 `Component.Type` → 我们只关心的三种。</summary>
        public static ModuleKind KindOfComponent(int componentType)
        {
            if (componentType == 1) return ModuleKind.Standard;
            if (componentType <= 0) return ModuleKind.Unknown;
            return ModuleKind.Object;
        }

        /// <summary>
        /// 只能在**模块级**写的关键字（写进过程体一定是语法错误）。
        /// ★刻意**不**收 Sub / Function / Property / Type / Enum：它们也是 `End Sub` /
        ///   `Exit Function` 的第二节，在过程体里合法；那几个位置归 DeclSlotOf 管。
        /// </summary>
        private static readonly HashSet<string> ModuleLevelOnly =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "Declare", "PtrSafe", "Alias", "Lib", "Implements", "Event", "Attribute",
                "Option", "Explicit", "Friend", "Public", "Private", "Global", "WithEvents",
            };

        /// <summary>只能在**过程体**里写的关键字（模块级写这两条不合法）。</summary>
        private static readonly HashSet<string> ProcLevelOnly =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "ReDim", "RaiseEvent" };

        /// <summary>只能在**对象模块**（类 / 窗体 / 文档模块）里写的关键字。</summary>
        private static readonly HashSet<string> ObjectModuleOnly =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "Property", "Event", "Implements", "Friend", "WithEvents", "RaiseEvent", "Me",
            };

        /// <summary>
        /// 这个关键字能不能出现在当前位置。<paramref name="inProc"/> = 光标在某个过程体内。
        /// 不是关键字的（函数 / 类型 / 用户名字）一律放行 —— 它们没有这种限制。
        /// </summary>
        public static bool KeywordAllowed(string name, ModuleKind kind, bool inProc)
        {
            if (string.IsNullOrEmpty(name)) return true;
            if (!VbaBuiltins.IsKeyword(name)) return true;
            if (inProc && ModuleLevelOnly.Contains(name)) return false;
            if (!inProc && ProcLevelOnly.Contains(name)) return false;
            if (kind == ModuleKind.Standard && ObjectModuleOnly.Contains(name)) return false;
            return true;
        }

        /// <summary>模块级修饰符（访问级别 + Static）。</summary>
        private static readonly string[] Modifiers =
            { "Public", "Private", "Friend", "Global", "Static" };

        /// <summary>过程 / 类型声明头的第一个词。</summary>
        private static bool IsProcHeadWord(string w) =>
            SameWord(w, "Sub") || SameWord(w, "Function") || SameWord(w, "Property") ||
            SameWord(w, "Declare") || SameWord(w, "Event") || SameWord(w, "Enum") ||
            SameWord(w, "Type");

        /// <summary>
        /// 这一行是不是"过程 / 类型声明头"：允许前面有完整的、或**正在打的半截**
        /// 模块级修饰符（`pri Function …` / `pub Sub …` / `Private Declare …`）。
        /// 过程头行属于**模块级**语法位置，Private / Public / Static / Declare
        ///   在这里合法；但 Parser.ProcOfLine 把 StartLine 也算进过程体（形参 / 局部
        ///   变量的作用域需要），直接拿它当 inProc 会把这些关键字全剔掉。
        ///   Scope.Analyze 解析前会把正在打的半截词挖成空格（BlankTokenInLine），于是
        ///   `pri Function …` 又变成完整的 `     Function …` 过程头 —— 用户报的
        ///   "在写好的函数前面插入 private，打 pri / pub 都不提示"就是这样被挡住的：
        ///   候选里只剩不受场合限制的 Print / Partition。
        /// ★只认行首那几个词，最后必须落到过程头关键字：`x = Function`、注释、
        ///   `End Function`、过程体里的普通语句都不算。
        /// </summary>
        public static bool IsProcHeaderLine(string line)
        {
            if (string.IsNullOrEmpty(line)) return false;
            int i = 0;
            while (i < line.Length && (line[i] == ' ' || line[i] == '\t')) i++;
            for (int guard = 0; guard < 6 && i < line.Length; guard++)
            {
                int s = i;
                while (i < line.Length && IsIdentChar(line[i])) i++;
                if (i == s) return false;                 // 不是词（`=`、`'`、`.`…）
                string w = line.Substring(s, i - s);
                if (IsProcHeadWord(w)) return true;
                // 完整修饰符，或它的半截前缀（`pri` / `pub` / `sta`…）
                if (!IsModifier(w) && !PrefixOfAny(w, Modifiers)) return false;
                if (i >= line.Length || (line[i] != ' ' && line[i] != '\t')) return false;
                while (i < line.Length && (line[i] == ' ' || line[i] == '\t')) i++;
            }
            return false;
        }

        // ------------------------------------------------------------------
        // 宿主重排空白之后的"光标搬家"
        // ------------------------------------------------------------------

        /// <summary>
        /// 两行去掉**全部空白**之后是否相同 —— 相同 = 只差空白，不是打字。
        /// 大小写也算"一样"。VBE 有"智能大小写"，保存/回车时会把 `dim x` 改成
        ///   `Dim x`、把 `n` 改成声明里的 `N`。那同样是宿主行为，不该当成"用户在打字"
        ///   （按 Ordinal 比时一遇大小写差异就整条失效 ⇒ 假候选窗又弹出来）。
        /// </summary>
        public static bool SameCodeIgnoringSpace(string a, string b)
        {
            a = a ?? "";
            b = b ?? "";
            int i = 0, j = 0;
            while (true)
            {
                while (i < a.Length && char.IsWhiteSpace(a[i])) i++;
                while (j < b.Length && char.IsWhiteSpace(b[j])) j++;
                if (i >= a.Length || j >= b.Length)
                    return i >= a.Length && j >= b.Length;
                if (char.ToUpperInvariant(a[i]) != char.ToUpperInvariant(b[j])) return false;
                i++; j++;
            }
        }

        /// <summary>空白字符个数（只用来判"重排是加了空格还是删了空格"）。</summary>
        public static int SpaceCount(string s)
        {
            int n = 0;
            if (s != null) foreach (char c in s) if (char.IsWhiteSpace(c)) n++;
            return n;
        }

        /// <summary>
        /// 宿主重排空白后，反算"保存前光标在旧行的哪个显示列"。
        /// 不能拿 prev.CaretCol 当锚 —— 敲完最后一个字符立刻 Ctrl+S 时，
        ///   Snapshot 非原子（先读文本、后读光标），上一次轮询
        ///   可能停在"新文本 + 旧光标列"，比真值落后一格（中文全角落后两格）。
        ///   用那个列去数非空白字符，光标会被搬到倒数第二/三个字符后面 —— 用户
        ///   看到的就是"保存后光标跑到 n 后面、还弹一屏假候选"，而且时好时坏。
        ///   VBE 重排时**只保留原选区列号**，所以 snapDisp 才是保存前的真值；
        ///   仅当它落在旧行范围内才采用（VBE 真把光标挪到别处时别误用）。
        /// </summary>
        public static int RespaceOldDisp(string oldText, int prevDisp, int snapDisp)
        {
            oldText = oldText ?? "";
            int endDisp = DispCol(oldText, oldText.Length);
            if (snapDisp >= 1 && snapDisp <= endDisp) return snapDisp;
            return prevDisp;
        }

        /// <summary>
        /// 把光标从"旧文本第 <paramref name="oldCharCol"/> 个字符之前"搬到新文本的等价位置，
        /// 返回 1-based 字符列。锚是**非空白字符的序号**（重排只动空白，这个序号是稳的）。
        /// ★真机：敲完 `n=n+1` 按 Ctrl+S，VBE 会把行格式化成 `    n = n + 1`，但光标只按原
        ///   列号保留 —— 于是跑到第二个 `n` 后面，接着打字插错地方还会弹假窗。
        /// 返回 0 = 别搬（光标前面一个非空白字符都没有，搬过去只会推到行首）。
        /// </summary>
        public static int RemapCaretOverSpaces(string oldText, int oldCharCol, string newText)
        {
            oldText = oldText ?? "";
            newText = newText ?? "";
            int cut = Math.Max(0, Math.Min(oldCharCol - 1, oldText.Length));
            int k = 0;
            for (int i = 0; i < cut; i++) if (!char.IsWhiteSpace(oldText[i])) k++;
            if (k == 0) return 0;
            int seen = 0;
            for (int i = 0; i < newText.Length; i++)
            {
                if (char.IsWhiteSpace(newText[i])) continue;
                if (++seen == k) return i + 2;   // 落在第 k 个非空白字符**后面**
            }
            return newText.Length + 1;           // 新文本更短：落到行尾
        }

        /// <summary>
        /// `seg` 里最后一个**括号外**的逗号之后是不是又起了一段"名字"（没有等号）。
        /// 用来分开 `Const PI = 3.14, TAU|`（在造新名字）与 `Const PI = 3.1|`（在写值）。
        /// </summary>
        private static bool NewDeclaratorAfterComma(string seg)
        {
            int depth = 0, lastComma = -1, lastEq = -1;
            bool inStr = false;
            for (int i = 0; i < seg.Length; i++)
            {
                char c = seg[i];
                if (c == '"')
                {
                    if (inStr && i + 1 < seg.Length && seg[i + 1] == '"') { i++; continue; }
                    inStr = !inStr;
                    continue;
                }
                if (inStr) continue;
                if (c == '(') depth++;
                else if (c == ')') depth--;
                else if (depth > 0) continue;
                else if (c == ',') lastComma = i;
                else if (c == '=') lastEq = i;
            }
            return lastComma > lastEq;
        }

        /// <summary>
        /// 光标所在语句段里有没有**括号外的等号**。用来分开"这一格是造新名字"与
        /// "这一格是写表达式"：`clRed|` 没有等号（成员名），`clRed = vbRed|` 有（常量表达式）。
        /// ★按语句段判而不是整行：`A_ = 1: B_|` 是同一行里的两个成员，整行的等号不算。
        /// </summary>
        public static bool HasTopLevelEquals(string line, int endCol)
        {
            if (string.IsNullOrEmpty(line)) return false;
            int end = Math.Max(0, Math.Min(endCol, line.Length));
            int start = StatementStart(line, end);
            int depth = 0;
            bool inStr = false;
            for (int i = start; i < end; i++)
            {
                char c = line[i];
                if (c == '"')
                {
                    if (inStr && i + 1 < end && line[i + 1] == '"') { i++; continue; }
                    inStr = !inStr;
                    continue;
                }
                if (inStr) continue;
                if (c == '(') depth++;
                else if (c == ')') depth--;
                else if (depth == 0 && c == '=') return true;
            }
            return false;
        }

        /// <summary>
        /// 光标所在**语句段**的起点（0-based）。`:` 分隔多条语句，只认引号外 / 注释外的冒号。
        /// ★`Then` / `Else` 也是边界（单行 If）：`If n > 0 Then ReDim Preserve res` 的声明
        ///   起点在 Then 之后。不切这一刀，"声明位置不弹候选"在紧凑写法下整条失效。
        /// </summary>
        public static int StatementStart(string line, int endCol)
        {
            if (string.IsNullOrEmpty(line)) return 0;
            int end = Math.Max(0, Math.Min(endCol, line.Length));
            int start = 0;
            bool inStr = false;
            for (int i = 0; i < end; i++)
            {
                char c = line[i];
                if (c == '"')
                {
                    // VBA 的字符串转义是双写引号（`""`），跳过去别误判成"关闭"
                    if (inStr && i + 1 < end && line[i + 1] == '"') { i++; continue; }
                    inStr = !inStr;
                    continue;
                }
                if (inStr) continue;
                if (c == '\'') break;        // 注释从这里开始，后面没有语句了
                if (c == ':') { start = i + 1; continue; }
                // `ElseIf` 不算（IsWordAt 会看到右边还连着 `If`，整词对不上）
                if (IsWordAt(line, i, end, "Then")) { start = i + 4; i += 3; continue; }
                if (IsWordAt(line, i, end, "Else")) { start = i + 4; i += 3; continue; }
            }
            return start;
        }

        /// <summary>line 的 i 处是不是完整的一个词 kw（左右都不再连标识符字符）。</summary>
        private static bool IsWordAt(string line, int i, int end, string kw)
        {
            if (i < 0 || i + kw.Length > end) return false;
            if (string.Compare(line, i, kw, 0, kw.Length, StringComparison.OrdinalIgnoreCase) != 0)
                return false;
            if (i > 0 && IsIdentChar(line[i - 1])) return false;
            int after = i + kw.Length;
            return after >= end || !IsIdentChar(line[after]);
        }

        /// <summary>
        /// 光标前那个词是不是紧跟在 `As` / `New` 后面（那里只可能是类型名，不弹）。
        /// ★不能并进 InDeclarationPosition：那条只认 Dim/Const/ReDim/WithEvents 开头的整行，
        ///   而 `Set c = New |`、`Sub Foo(a As |)` 的行首不是声明关键字。
        /// wordStartCol 是词的起始列；词还没开始时 WordBefore 会回 caret 本身。
        /// </summary>
        public static bool AfterTypeKeyword(string line, int wordStartCol)
        {
            if (string.IsNullOrEmpty(line)) return false;
            int start = Math.Max(0, Math.Min(wordStartCol - 1, line.Length));
            string before = line.Substring(0, start).TrimEnd();
            if (before.Length == 0) return false;
            // 关键字左边不能再连着标识符字符：`Renew` / `xNew` 不算关键字
            return Regex.IsMatch(before, @"(?<![\p{L}\p{N}_])(?:As|New)$",
                RegexOptions.IgnoreCase);
        }

        /// <summary>
        /// 把这一行里"正在输入的那个词"挖成空格，免得半截名字被当成声明、在池子里提示
        /// 它自己（`Dim glo|`）。
        /// <para>★位置对得上（忽略大小写）才挖，对不上就原样返回：全文/行文本有缓存、
        ///   可能比光标慢一拍，宁可这次不挖，也不能拿错位的位置把别人挖掉
        ///   （挖坏 Dim 会让整个模块解析失败）。</para>
        /// </summary>
        public static string BlankTokenInLine(string line, int startCol1, string token)
        {
            if (string.IsNullOrEmpty(line) || string.IsNullOrEmpty(token)) return line ?? "";
            int s = startCol1 - 1;
            int n = token.Length;
            if (s < 0 || n <= 0 || s + n > line.Length) return line;
            if (string.Compare(line, s, token, 0, n, StringComparison.OrdinalIgnoreCase) != 0) return line;
            return line.Substring(0, s) + new string(' ', n) + line.Substring(s + n);
        }

        /// <summary>
        /// 一行的内容指纹：FNV-1a，跳过空白、把行号混进种子。
        /// <para>行号参与是为了"整模块指纹 = 各行指纹异或"能区分换行/挪行 ——
        /// 两行同样的内容互换位置，不带行号的话异或不变，池子就不会重建。</para>
        /// <para>跳过空白与 <see cref="Engine"/> 的 PoolHash 一致：VBE 保存时重排缩进
        /// 不会让池子白重建一次。</para>
        /// </summary>
        public static ulong HashLine(string line, int lineNo)
        {
            const ulong offset = 14695981039346656037UL;
            const ulong prime = 1099511628211UL;
            ulong h = (offset ^ (ulong)(lineNo + 1)) * prime;
            if (line == null) return h;
            for (int i = 0; i < line.Length; i++)
            {
                char ch = line[i];
                if (char.IsWhiteSpace(ch)) continue;
                h = (h ^ ch) * prime;
            }
            return h;
        }

        // 点号左边允许出现的"能取成员的东西"的末尾字符：`Range("A1")` / `arr(0)` /
        // `x(1)` 收尾是 `)`；`a.b` 收尾是标识符字符。
        private const string MemberOwnerTail = "_)]}";

        // With 块的成员访问：点顶在行首（`    .Size`），或紧跟语句 / 运算符边界
        // （`a = 1: .Size`、`Set f = .Font`、`x = .Left + .Width`）。
        // 这些位置 VBE 同样会弹成员列表。
        private const string WithOwnerBoundary = ":,=(&+-*/\\^><";

        /// <summary>
        /// 光标停在**成员访问位置**时返回那个点号的 0-based 下标，否则 -1。
        /// ★这是"要不要让给 VBE"的唯一判据：我们的裸名池在上面弹会把 VBE 的成员列表压住。
        /// 认 `student.|` / `Range("A1").|` / With 块的 `    .Size`；
        /// 不认 `1.5` / `"abc".c` / 注释与字符串里的点。
        /// </summary>
        public static int MemberDotCol(string line, int caretCol)
        {
            if (string.IsNullOrEmpty(line) || caretCol < 1) return -1;
            int i = Math.Min(caretCol - 1, line.Length);

            // 1) 跳过光标左边已经打的成员名。★光标紧贴点号时（`student.|`），
            //    那个点号本身不能被当成"正在输入的名字"吃掉。
            int k;
            if (i > 0 && line[i - 1] == '.') k = i - 1;
            else
            {
                int j = i - 1;
                while (j >= 0 && IsIdentChar(line[j])) j--;
                // 2) 成员名左边应当是点号（`X .` 这种带空格的写法也认）
                k = j;
                while (k >= 0 && (line[k] == ' ' || line[k] == '\t')) k--;
                if (k < 0 || line[k] != '.') return -1;
            }

            // 3) 点号左边得是能取成员的东西
            int m = k - 1;
            while (m >= 0 && (line[m] == ' ' || line[m] == '\t')) m--;
            if (m < 0 || WithOwnerBoundary.IndexOf(line[m]) >= 0)
            {
                // With 块 / 点顶行首。注释、字符串里 VBE 不弹，那种点号不算。
                return InCommentOrString(line, k + 1) ? -1 : k;
            }
            if (!(IsIdentChar(line[m]) || MemberOwnerTail.IndexOf(line[m]) >= 0)) return -1;

            // 3b) 点号紧贴一个**收尾引号**：`x = "abc".c` 里的点不是成员访问
            //     （`"abc"` 是完整的串字面量）。只看紧邻那一格，不能看"跳过空白
            //     之后的 m"——`Range("A1").` 的 `)` 在串里，那样写会全误杀。
            if (k - 1 >= 0 && line[k - 1] == '"' && InCommentOrString(line, k)) return -1;

            // 4) `1.5` 这种小数点：点号左边整段是纯数字，不是成员访问
            int s = m;
            while (s >= 0 && IsIdentChar(line[s])) s--;
            string ownerSeg = line.Substring(s + 1, m - s);
            bool allDigits = ownerSeg.Length > 0;
            foreach (char ch in ownerSeg)
                if (!char.IsDigit(ch)) { allDigits = false; break; }
            if (allDigits) return -1;

            // 5) 注释 / 字符串里 VBE 不弹，我们照旧提示
            if (InCommentOrString(line, k + 1)) return -1;
            return k;
        }

        /// <summary>光标是不是停在成员访问位置（`student.|` / `Range("A1").na|`）。</summary>
        public static bool InMemberPosition(string line, int caretCol)
            => MemberDotCol(line, caretCol) >= 0;

        /// <summary>
        /// 这个键打出来的字符会不会**终结**光标前那个标识符（`arr=` / `MsgBox(` / `f 1,`）。
        /// 成立 ⇒ 候选窗该收：词已经写完了，还挂着一屏对 `arr` 的候选没有任何意义
        /// （VBE 自己的列表也是这一下收的）。只收窗、不吞键，字符照常落进文档。
        /// 用户报的就是这条：`arr=` 之后候选窗不走。根因不在"该不该收"的判据，
        ///   而在**快照非原子**（VBE 先落文本、后挪光标）——那一轮读到"新文本 + 旧光标"，
        ///   取词照旧取到 `arr`；下一轮文本不再变、走不到 Trigger，窗口就永远挂着。
        ///   所以这里是"第二条路"：钩子拿到键就知道词终结了，不必等 COM 读回文本。
        /// ★只有 VK、没有实际字符，所以只挑**两种 shift 状态都是终结符**的键：
        ///   `;:` `=+` `,<` `/?` `` `~ `` `[{|` `]{` `'"`，以及 Shift+数字（`!#$%&*()`）。
        ///   **故意排除**：`-`/`_`（Shift 是下划线，还在词里）、`.`（点号有单独的
        ///   成员判据 Rules.MemberDotCol，抢过来会让 MEMBER_POPUP=1 少弹一屏）。
        /// </summary>
        public static bool EndsWordKey(int vk, bool shift)
        {
            switch (vk)
            {
                case 0xBA:   // ; :
                case 0xBB:   // = +
                case 0xBC:   // , <
                case 0xBF:   // / ?
                case 0xC0:   // ` ~
                case 0xDB:   // [ {
                case 0xDD:   // ] }
                case 0xDE:   // ' "
                    return true;
            }
            // Shift+数字 = ! @ # $ % ^ & * ( ) —— 全是终结符（类型后缀 / 拼接 / 括号）
            return shift && vk >= 0x30 && vk <= 0x39;
        }

        /// <summary>
        /// 光标是不是在 `对象.|` 或 `对象.前|` 这种位置。成立时 root = 点号前的标识符。
        /// 只认"点号前是简单标识符"（`Me` / `c` / `m_arr`）—— `Range("A1").` 要真求值，不在这一层猜。
        /// </summary>
        public static bool MemberRoot(string line, int caretCol, out string root, out int dotCol)
        {
            root = null; dotCol = -1;
            if (string.IsNullOrEmpty(line)) return false;
            int end = Math.Max(0, Math.Min(caretCol - 1, line.Length));
            int i = end - 1;
            while (i >= 0 && IsIdentChar(line[i])) i--;      // 跳过点号后面已经打的词
            if (i < 0 || line[i] != '.') return false;
            dotCol = i + 1;                                   // 1-based
            int j = i - 1;
            while (j >= 0 && char.IsWhiteSpace(line[j])) j--;
            int ke = j;
            while (j >= 0 && IsIdentChar(line[j])) j--;
            if (ke < 0 || ke - j <= 0) return false;          // 点号前没有标识符
            root = line.Substring(j + 1, ke - j);
            return root.Length > 0;
        }

        /// <summary>
        /// 光标是不是在注释里（`'...` 或语句开头的 `Rem`）。
        /// ★与 InCommentOrString 只差"字符串算不算"：自动配对必须用这一版 —— 打 `s = "abc`
        ///   再按 `"` 时光标正在未闭合字符串里，那一下正是收尾的引号。
        /// </summary>
        public static bool InCommentOnly(string line, int caretCol) =>
            ScanDead(line, caretCol, strCounts: false, remCounts: true);

        /// <summary>光标是不是在注释里（`'` 之后）或字符串里（含未闭合字符串）。</summary>
        public static bool InCommentOrString(string line, int caretCol) =>
            ScanDead(line, caretCol, strCounts: true, remCounts: false);

        /// <summary>
        /// 光标是不是落在注释（`'` 或 `Rem`）或字符串里 —— 候选弹窗用这一条。
        /// 只判 `'` 与字符串而放过 `Rem`，`Rem 说明 |` 里照样弹全工程候选、按 Tab
        ///   还能把注释改写掉。两个判据各自漏的正好互补，取并集。
        /// </summary>
        public static bool InDeadZone(string line, int caretCol) =>
            ScanDead(line, caretCol, strCounts: true, remCounts: true);

        /// <summary>
        /// 上面三个判据的公共扫描（两份几乎逐行重复的循环就是改一处漏一处）。
        /// strCounts = 未闭合字符串算不算死区；remCounts = 语句开头的 `Rem` 算不算注释。
        /// </summary>
        private static bool ScanDead(string line, int caretCol, bool strCounts, bool remCounts)
        {
            if (string.IsNullOrEmpty(line)) return false;
            int end = Math.Max(0, Math.Min(caretCol - 1, line.Length));
            bool inStr = false;
            bool stmtStart = true;          // 还没写出本语句的第一个实义字符
            for (int i = 0; i < end; i++)
            {
                char c = line[i];
                if (inStr)
                {
                    if (c == '"')
                    {
                        if (i + 1 < end && line[i + 1] == '"') { i++; continue; }  // `""` 是转义
                        inStr = false;
                    }
                    continue;
                }
                if (c == '"') { inStr = true; stmtStart = false; continue; }
                if (c == '\'') return true;                       // 注释到行尾，后面不可能再有代码
                if (c == ':') { stmtStart = true; continue; }      // 语句分隔符
                if (c == ' ' || c == '\t') continue;               // 空白不改 stmtStart
                if (!remCounts || !stmtStart) { stmtStart = false; continue; }
                // `Rem` 只有作为语句的第一个词才是注释（`Remember` 不是）
                if (i + 3 <= line.Length &&
                    string.Compare(line, i, "Rem", 0, 3, StringComparison.OrdinalIgnoreCase) == 0 &&
                    (i + 3 == line.Length || line[i + 3] == ' ' || line[i + 3] == '\t'))
                    return true;
                stmtStart = false;
            }
            return strCounts && inStr;
        }

        /// <summary>
        /// 这个词的位置允不允许补一对括号。
        /// 只管"位置"，不管"是什么名字"（那是引擎的活）。
        /// </summary>
        public static bool IsCallSite(string line, int wordStartCol)
        {
            if (line == null) return false;
            int start = Math.Max(0, Math.Min(wordStartCol - 1, line.Length));
            string before = line.Substring(0, start).TrimEnd();
            // ★行首（前面只有缩进）同样是调用点：`MsgBox "hi"` / `Split(s)` 都是
            //   合法的语句开头。若无条件返回 false，"在一行的开头打函数名、按 Tab"
            //   就永远补不出括号。
            if (before.Length == 0) return true;
            if (before.EndsWith(".", StringComparison.Ordinal)) return false;
            if (Regex.IsMatch(before, @"\b(?:Sub|Function|Property|Declare|Enum|Type|Event|As|New|On|GoTo|GoSub|Resume|Call)\s*$",
                    RegexOptions.IgnoreCase))
                return false;
            return true;
        }

        // ------------------------------------------------------------------
        // 匹配
        // ★模糊匹配的实现只有一份，在 Fuzzy.cs。两套一起用会出现
        //   "排序按一套算法、高亮按另一套"的自相矛盾。
        // ------------------------------------------------------------------

        /// <summary>
        /// "打全了没有"：精确命中【并且】没有更长的候选，才算打全。
        /// 打全就该收起列表 —— 否则按 Tab 会把已经打完的名字再补一遍。
        /// </summary>
        public static bool PrefixIsResolved(string word, IList<string> matches)
            => PrefixIsResolved(word, matches, static (string s) => s);

        /// <summary>
        /// 同上，但候选是任意结构（引擎那边是 <c>Candidate</c>）：省掉每次触发
        /// 把 240 条名字抄进一个临时 List 的分配与拷贝。
        /// </summary>
        public static bool PrefixIsResolved<T>(string word, IList<T> matches, Func<T, string> nameOf)
        {
            if (string.IsNullOrEmpty(word) || matches == null || matches.Count == 0) return false;
            bool exact = false;
            for (int i = 0; i < matches.Count; i++)
            {
                string m = nameOf(matches[i]);
                if (string.Equals(m, word, StringComparison.OrdinalIgnoreCase)) { exact = true; continue; }
                if (m.Length > word.Length &&
                    m.StartsWith(word, StringComparison.OrdinalIgnoreCase))
                    return false;    // 还有更长的候选，没打全
            }
            return exact;
        }

        /// <summary>
        /// 一次文本变化是不是"在光标处插进了一个字符"（用来判断用户真敲了字）。
        /// 命中时 inserted 是插入的那个字符；删除/替换返回 false。
        /// </summary>
        public static bool LineEditInserted(string oldLine, string newLine, out char inserted)
        {
            inserted = '\0';
            oldLine = oldLine ?? "";
            newLine = newLine ?? "";
            if (newLine.Length != oldLine.Length + 1) return false;
            int i = 0;
            while (i < oldLine.Length && oldLine[i] == newLine[i]) i++;
            // 剩下的部分必须逐字相同（中间插了一个字符）
            if (i + 1 > newLine.Length) return false;
            if (!string.Equals(oldLine.Substring(i), newLine.Substring(i + 1), StringComparison.Ordinal))
                return false;
            inserted = newLine[i];
            return true;
        }

        /// <summary>把行尾的空白去掉（比较"有没有实质变化"时用）。</summary>
        public static string Rstrip(string s) => (s ?? "").TrimEnd(' ', '\t', '\r', '\n');

        /// <summary>
        /// 自动弹窗的总判据，四个条件同时成立：快照真变了、不是切了代码窗、最近按过键、
        /// **行号没变**。
        /// ★第 4 条拦的是"鼠标点一下变量名就弹"：点另一行的变量时行号会变，真打字绝不会变
        /// （方向键 / Ctrl+Home 只移动光标，也一定会变），所以行号一变只收不弹。
        /// </summary>
        public static bool AutoTriggerWanted(bool changed, bool modSwitched,
            bool keyTriggered, bool lineJumped)
            => changed && !modSwitched && keyTriggered && !lineJumped;
    }
}
