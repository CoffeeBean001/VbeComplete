// 设置界面里能勾的那些开关，统一在这里读取。
// 键名必须与设置界面 AddToggle / AddToggleOff 的第一个参数、settings.example.ini 里的
// 键名完全一致 —— 对不上时界面勾了不生效，而界面上看起来明明勾着，最难查。
// 全部现读：用户在设置里改完，下一次按键就得听新的。

namespace VbeComplete
{
    internal static class Switches
    {
        /// <summary>关键字 / 函数名补全后自动补一个空格。</summary>
        public static bool AutoSpace => Settings.Flag("AUTO_SPACE", true);

        /// <summary>函数名补全后自动补一对括号。</summary>
        public static bool AutoParen => Settings.Flag("AUTO_PAREN", true);

        /// <summary>输入的括号 / 引号自动配对。</summary>
        public static bool NoAutoPair => Settings.Flag("NO_AUTOPAIR", false);

        /// <summary>中文标点也一起配对。</summary>
        public static bool NoImePunct => Settings.Flag("NO_IME_PUNCT", false);

        /// <summary>回车自动缩进。</summary>
        public static bool NoEnterIndent => Settings.Flag("NO_ENTER_INDENT", false);

        /// <summary>回车自动补结构收尾。</summary>
        public static bool NoAutoClose => Settings.Flag("NO_AUTOCLOSE", false);

        /// <summary>分支缩进对齐。</summary>
        public static bool NoBranchAlign => Settings.Flag("NO_BRANCH_ALIGN", false);

        /// <summary>退格一次删掉整行空白。</summary>
        public static bool NoBsDelLine => Settings.Flag("NO_BS_DELLINE", false);

        /// <summary>退格一次删掉成对的空括号 / 引号。</summary>
        public static bool NoBsDelPair => Settings.Flag("NO_BS_DELPAIR", false);

        /// <summary>Ctrl+↑ / Ctrl+↓ 跳过程两端。</summary>
        public static bool NoCtrlNav => Settings.Flag("NO_CTRL_NAV", false);

        /// <summary>Ctrl+Q 打开代码片段窗。</summary>
        public static bool NoSnippets => Settings.Flag("NO_SNIPPETS", false);

        /// <summary>Ctrl+/ 批量注释 / 取消注释。</summary>
        public static bool NoComment => Settings.Flag("NO_COMMENT", false);

        /// <summary>Ctrl+D 复制当前行。</summary>
        public static bool NoDupLine => Settings.Flag("NO_DUP_LINE", false);

        /// <summary>Ctrl+K 删除当前行。</summary>
        public static bool NoDelLine => Settings.Flag("NO_DEL_LINE", false);

        /// <summary>Ctrl+Shift+Enter 在上方插入一行。</summary>
        public static bool NoInsertAbove => Settings.Flag("NO_INSERT_ABOVE", false);

        /// <summary>Shift+↑/↓ 跳出候选列表并上下移一行。</summary>
        public static bool NoShiftNav => Settings.Flag("NO_SHIFT_NAV", false);

        /// <summary>"最近使用"只留内存、不读也不写 recent.json。</summary>
        public static bool NoRecentPersist => Settings.Flag("NO_RECENT_PERSIST", false);
    }
}
