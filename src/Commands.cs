// 行操作命令：Ctrl+D / Ctrl+K / Ctrl+/ / Ctrl+Enter / Ctrl+↑↓。
// ★会改用户代码，所以两条必须成立：同一语义只有一份实现（钩子与各个命令入口走同一批函数，
//   否则"验证通过"证明不了按键那条路是好的）；返回值说清"到底做成了没有"—— 钩子靠它
//   决定要不要把键还回去（拿不到结果的写法会让键被吞、屏幕不动）。

using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace VbeComplete
{
    internal static class Commands
    {
        /// <summary>Ctrl+Shift+Enter：在当前行上方插一行，缩进跟着当前行走。</summary>
        public static bool InsertLineAbove(VbeBackend be)
        {
            var snap = be.Snapshot();
            if (snap == null) return false;
            string indent = LeadingWs(snap.Text ?? "");
            if (!be.InsertLines(snap.Line, indent)) return false;
            be.SetCaret(snap.Line, indent.Length + 1);
            return true;
        }

        /// <summary>Ctrl+D：复制当前行到下一行，光标跟到副本上。</summary>
        public static bool DuplicateLine(VbeBackend be)
        {
            var snap = be.Snapshot();
            if (snap == null) return false;
            string line = Rules.Rstrip(snap.Text ?? "");
            if (!be.InsertLines(snap.Line + 1, line)) return false;
            be.SetCaret(snap.Line + 1, CharColOf(snap, line));
            return true;
        }

        /// <summary>
        /// Ctrl+K：删掉当前整行，光标落到【上一行】的行尾。
        /// 删第 1 行 -> 新首行首列；模块只剩一行 -> 清空该行，照样算成功。
        /// </summary>
        public static bool DeleteLine(VbeBackend be)
        {
            var snap = be.Snapshot();
            if (snap == null) return false;
            int count = be.LineCount();
            if (count <= 0) return false;

            if (count == 1) return be.ReplaceLineRaw(1, "");

            if (!be.DeleteLines(snap.Line, 1)) return false;

            if (snap.Line <= 1) be.SetCaret(1, 1);
            else be.CaretToLineEnd(snap.Line - 1);
            return true;
        }

        /// <summary>Ctrl+/：整行注释开关。有选区就逐行处理。</summary>
        public static bool ToggleComment(VbeBackend be)
        {
            // ★**不能用 Snapshot()**：它对多行选区一律返回 null，而 Ctrl+/ 的典型用法
            //   恰恰是"选中一段批量注释" ⇒ 每次按都判成"拿不到快照"，键被吞、文档不动。
            //   这里自己取选区、自己读行，写完把选区原样摆回去。
            int sl, sc, el, ec;
            if (!be.TryGetSelection(out sl, out sc, out el, out ec)) return false;
            if (sl < 1 || el < sl) return false;

            // 选区跨行且停在**行首**（EndCol <= 1）：最后那一行其实没被真正选中，
            // 那是"连着换行符一起拖下来"的结果。IDEA 也排除它。
            int from = sl, to = el;
            if (to > from && ec <= 1) to--;

            // 模块末尾那个"虚拟空行"（行号 = CountOfLines + 1）。夹一下，别越界去读。
            int count = be.LineCount();
            if (count > 0 && to > count) to = count;
            if (to < from) return false;

            // 整段**一次**读回来：逐行 `be.LineAt(i)` 选 30 行就是 30 次 COM，
            //   30 次跨进程往返，光是"读"就够用户感觉到卡。VBE 的 `Lines(from, n)`
            //   一次就能把整段给你（CRLF 拼好），拆开用就行。
            int n = to - from + 1;
            string block = be.LinesBlock(from, n);
            if (block == null) return false;
            var lines = SplitBlock(block, n);
            if (lines.Count == 0) return false;

            // 全是注释 -> 取消；否则整段加注释。空行不参与"算不算注释"的判断。
            bool allCommented = true, anyContent = false;
            foreach (var l in lines)
            {
                string tr = l.TrimStart();
                if (tr.Length == 0) continue;
                anyContent = true;
                if (!tr.StartsWith("'", StringComparison.Ordinal)) { allCommented = false; break; }
            }
            if (!anyContent) return false;             // 全空白：根本没得注释，把键还回去

            // 先请 VBE 自己动手 —— `FindControl(1, 192|2552).Execute()` 等价于
            //   用户点"设置注释块 / 解除注释块"按钮。真机实测 3.5ms（手写逐行 3 行要
            //   15ms，30 行差得更远），而且：选区原样保留（不用再 SetSelection 摆回去）、
            //   改动进 VBE 自己的 Undo 栈（按一次 Ctrl+Z 整块回来）、空行处理与原生一致。
            //   只有拿不到控件时（个别 VBE 版本 / 控件失效）才走下面的手写兜底。
            if (be.RunVbeCommand(allCommented
                    ? VbeBackend.CmdUncommentBlock
                    : VbeBackend.CmdCommentBlock))
            {
                // 这是 VBE 自己改的文档，我们这层的三份缓存（快照 / 模块全文 /
                //   作用域）一概不知道。原生命令会**保留选区**，行列都没变 ⇒ 下一次
                //   轮询的快照缓存照旧命中，Engine 拿"还少一个撇号"的旧行去算补全，
                //   按 Tab 就会吃掉/重复首字符。通知一次，全部作废重读。
                be.OnWeWrote();
                return true;
            }

            // 整段改写抽成纯函数（CommentBlockLines），这样"已注释的行
            //   不会被加第二个撇号"这条能被离线验证 —— 真机上这段只在"原生按钮不可用"
            //   时才走，出了错没人看得见。
            var newLines = CommentBlockLines(lines, allCommented);

            bool wrote = false;
            for (int i = 0; i < newLines.Count; i++)
            {
                // 中途失败也继续写完：写一半停下会让文档卡在"部分注释"，比写完更糟。
                if (be.ReplaceLineRaw(from + i, newLines[i])) wrote = true;
            }
            if (!wrote) return false;                   // 一行都没改成 -> 让调用方把键还回去

            // 摆光标 / 摆选区：行数没变，行范围仍然有效。
            // ★有选区就要**重新选中同样几行** —— 连按两次才能就地取消（IDEA 手感）。
            bool hadSel = sl != el || sc != ec;
            if (hadSel)
            {
                // 末尾列必须**算准**：SetSelection 给一个超过行长的列不是钳住，
                //   而是**直接抛 COM 异常**（见 MoveCaretLine 的真机记录）——
                //   于是多行选区走手写兜底会 Fail()，清空全部缓存、丢掉选区，
                //   而本函数还返回 true（键被吞、界面不动）。这里按改完后的最后一行
                //   算真正的行尾显示列（CJK / Tab 也准）。
                string newLast = newLines[newLines.Count - 1];
                int endCol = CaretMapper.For(newLast).EndDispCol();
                be.SetSelectionRange(from, 1, to, endCol);
            }
            else
            {
                // 注释在行首插了一个 `'`、解除删掉了一个 —— 光标**前面**的
                //   字符数变了。直接拿"改前"的显示列 `sc` 换算，会每按一次
                //   注释光标左移一格、每按一次解除右移一格（来回切换不守恒）。
                //   先按旧行算出旧字符列，再按增删补偏移，最后换回显示列。
                // 这一行**本来就有注释**时我们没动它（没加撇号）⇒ 光标不偏移。
                string oldLine = lines[0];
                int oldCharCol = CaretMapper.For(oldLine).CharColFromDisp(Math.Max(1, sc));
                int newCharCol = Editing.AfterCommentCharCol(oldLine, oldCharCol, allCommented);
                string here = be.LineAt(from) ?? "";
                be.SetCaret(from, CaretMapper.For(here).CaretColForCharCol(newCharCol));
            }
            return true;
        }

        /// <summary>
        /// `Ctrl+↑` / `Ctrl+↓`：过程内跳转。↑ = 本过程最后一个 `Dim` 语句的行尾（跨续行落到语句
        /// 结束行）；↓ = 收尾行上方最后一条代码的行尾。
        /// 光标不在过程里 / 过程还没收尾一律返 false，调用方把键原样还给系统 —— 判定不成立绝不吞键。
        /// </summary>
        public static bool CtrlProcJump(VbeBackend be, int dir)
        {
            var snap = be.Snapshot();
            if (snap == null) return false;
            string text = be.ModuleText();
            if (text == null) return false;

            var lines = Parser.SplitLines(text);
            // 行与 CodeOnly 只算一次，两边共用（同一份文本只切一遍）
            var procs = Parser.ExtractProcedures(lines, Parser.CodeOnlyAll(lines));
            var proc = Parser.ProcOfLine(procs, snap.Line);
            if (proc == null) return false;              // 过程外：不接管

            int start = proc.StartLine, end = proc.EndLine;
            if (start < 1 || end > lines.Length || end <= start) return false;

            // 落点全在 Editing 的纯函数里（能离线验证），这里只管落光标。
            int target = dir < 0
                ? Editing.LastDimEndLine(lines, start, end)      // 最后一个 Dim 的语句结束行
                : Editing.ProcLastCodeLine(lines, start, end);   // 收尾行上方最后一条代码
            return target > 0 && be.CaretToLineEnd(target);
        }

        /// <summary>
        /// 整段注释 / 解注释的**纯逻辑**：给定选区的每一行，算出改完之后的每一行。
        /// <para>★**真机实测过**（Excel 16.0，VBE 原生"注释块/解除注释块"按钮）：
        ///   原生是**给每一行无条件加一个撇号** ——
        ///   已经注释过的行会变成 `'' foo`，**空行也会变成 `'`**；
        ///   而"解除注释块"只去掉每行行首的**第一个**撇号（`'' foo` → `' foo`）。
        ///   本函数与原生逐字一致 —— 这不是"看起来合理"，是照着真机抄的。</para>
        /// <para>★为什么"已注释的行也加第二个撇号"是对的：只有这样，
        ///   混合选区连按两次 Ctrl+/ 才能**完全还原**（注释 → `'' foo`，
        ///   解除 → `' foo`）。要是"跳过已注释的行"，第二次解除就会把用户
        ///   原本的注释**一起抹掉** —— 那是丢代码。</para>
        /// <para>★两条路径（原生按钮 / 这段手写兜底）的产出必须完全一样，
        ///   否则用户会看到"有时原生、有时手写"的差别。</para>
        /// </summary>
        internal static List<string> CommentBlockLines(IList<string> lines, bool allCommented)
        {
            var outp = new List<string>(lines == null ? 0 : lines.Count);
            if (lines == null) return outp;
            foreach (var l in lines)
            {
                if (allCommented)
                {
                    // 去掉**第一个**撇号（这一行被判成"整行注释"，第一个撇号必然是行首那个）
                    int idx = l.IndexOf('\'');
                    outp.Add(idx >= 0 ? l.Remove(idx, 1) : l);
                }
                else
                {
                    // 撇号加在**行首**（缩进之前），和 VBE 原生"注释块"按钮
                    //   一个字都不差。加在缩进之后（`    'n = 1`）语义一样，但原生路径
                    //   可用与不可用来回切换时，用户会看到"有时 ' 在行首、有时在缩进后"。
                    outp.Add("'" + l);
                }
            }
            return outp;
        }

        /// <summary>把"显示列"的光标位置折成同一行靠左的合理字符列。</summary>
        private static int CharColOf(Snapshot s, string line)
        {
            // ★快照里的 CaretCol 是 VBE 的【显示列】（全角占 2 格、Tab 展开），
            //   不能当字符下标用 —— 含中文/Tab 的行上副本光标会偏到右边去。
            return CaretMapper.For(line).CharColFromDisp(s.CaretCol);
        }

        internal static string LeadingWs(string s)
        {
            int i = 0;
            while (i < s.Length && (s[i] == ' ' || s[i] == '\t')) i++;
            return s.Substring(0, i);
        }

        /// <summary>
        /// 把 `CodeModule.Lines(from, n)` 读回来的一整段拆成 n 行（行尾空白已去掉）。
        /// ★末尾是空行时 split 会少一个元素，必须**按 n 补齐** —— 注释块里"最后几行是空行"
        ///   极常见（选到 Sub 结尾那种），少数一行就会把撇号加到错的偏移上。
        /// </summary>
        private static List<string> SplitBlock(string block, int n)
        {
            var parts = (block ?? "").Split(new[] { "\r\n" }, StringSplitOptions.None);
            var list = new List<string>(n);
            for (int i = 0; i < n; i++)
                list.Add(i < parts.Length ? Rules.Rstrip(parts[i]) : "");
            return list;
        }
    }
}
