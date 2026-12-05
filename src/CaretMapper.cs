// 字符列 ↔ 显示列 的换算，收成一个值类型。
//
// ★为什么要收拢：VBE 的列是**显示列**（Tab 展开成格子、全角占 2 格），
//   而我们内部一律按**字符下标**说话。这两种列之间的换算散在七八个文件里，
//   每处都要自己写一遍"减一 + 夹到行长" —— 少一次夹取，光标就落在词中间。
//   现在换算只有这一处实现，且**两种口径都明确命名**：
//     CharColFromDisp    显示列 → 1-based 字符列（VBE 报的就是这个）
//     CharIndexFromDisp  显示列 → 0-based 字符下标（我们内部用的）
//     DispCol            0-based 字符下标 → 显示列（"这个字符之前"的那一列）
//
// ★"之前 / 之后"是这套换算最容易错的地方：
//   DispCol(i) 给的是"字符 i **之前**"的列 —— 想落在字符 i 的**后面**要 DispCol(i+1)。
//   （补括号时就是这个差别：写成 DispCol(end0) 会停在 `(` 左边 `Split|()`。）

namespace VbeComplete
{
    internal readonly struct CaretMapper
    {
        /// <summary>这一行的文本（null 当空行）。</summary>
        public readonly string Text;

        /// <summary>一个 Tab 等于几个显示列。</summary>
        public readonly int Tab;

        public CaretMapper(string text, int tabw = -1)
        {
            Text = text ?? "";
            Tab = tabw <= 0 ? Rules.TabWidth : tabw;
        }

        public static CaretMapper For(string text, int tabw = -1) => new CaretMapper(text, tabw);

        /// <summary>这一行有几个字符。</summary>
        public int Length => Text.Length;

        /// <summary>
        /// 0-based 字符下标 → 显示列（1-based）："字符 charIndex **之前**"的那一列。
        /// </summary>
        public int DispCol(int charIndex)
        {
            if (Text.Length == 0) return 1;
            if (charIndex > Text.Length) charIndex = Text.Length;
            if (charIndex < 0) charIndex = 0;
            int col = 0;
            for (int i = 0; i < charIndex; i++)
            {
                char c = Text[i];
                if (c == '\t') col += Tab - (col % Tab);
                else if (Rules.IsWide(c)) col += 2;
                else col += 1;
            }
            return col + 1;
        }

        /// <summary>
        /// "第 charCol 个字符**之前**" → 显示列（1-based）。
        /// ★这是 SetCaret 的列语义：DispCol(i) 本身就是"字符 i 之前"，
        ///   所以这里取 DispCol(charCol - 1) —— 差这一格，真机上就是
        ///   "光标永远比你以为的右一格"。
        /// </summary>
        public int CaretColForCharCol(int charCol)
        {
            if (charCol < 1) charCol = 1;
            return DispCol(charCol - 1);
        }

        /// <summary>
        /// 显示列（1-based）→ 1-based 字符列。
        /// ★GetSelection 返回的是**显示列**（Tab 展开、全角占 2），当字符列用会取错词
        ///   甚至取到空词，症状是"这一行根本不弹候选"。吃 CaretCol 的判据都得先过这一道。
        /// </summary>
        public int CharColFromDisp(int dispCol)
        {
            if (Text.Length == 0 || dispCol <= 1) return 1;
            int col = 0;
            for (int i = 0; i < Text.Length; i++)
            {
                char c = Text[i];
                int w = c == '\t' ? Tab - (col % Tab) : (Rules.IsWide(c) ? 2 : 1);
                if (col + w >= dispCol) return i + 1;
                col += w;
            }
            return Text.Length + 1;
        }

        /// <summary>
        /// 显示列（1-based）→ 0-based 字符下标（自动夹在 [0, Length] 内）。
        /// ★我们内部一律用 0-based 下标，所以这一路最常用；夹取**必须**在这一处做 ——
        ///   漏一次夹取，光标就会落到行外（SetCaret 直接失败，什么都不发生）。
        /// </summary>
        public int CharIndexFromDisp(int dispCol)
        {
            int i = CharColFromDisp(dispCol) - 1;
            if (i < 0) return 0;
            if (i > Text.Length) return Text.Length;
            return i;
        }

        /// <summary>行尾那一列（= 最后一个字符之前的那一列）。</summary>
        public int EndDispCol() => DispCol(Text.Length);

        /// <summary>这个显示列是不是已经到行尾（或更右）了。</summary>
        public bool AtEnd(int dispCol) => dispCol >= EndDispCol();
    }
}
