// 钩子接管的组合键：**一张表**。
//
// ★为什么要表："我们管哪些键"只能有**一份名单** —— 分支按这张表派发，
//   加一个快捷键只改一处。名单与分支各写各的时，漏同步就是静默失效。
//
// ★表的顺序 = 优先级：Find() 返回**第一条**命中的条目，所以次序即语义
//   （手动唤出 → 片段窗 → 注释 → 行操作 → 过程跳转）。

using System;
using System.Collections.Generic;

namespace VbeComplete
{
    /// <summary>钩子要接管的组合键对应的动作。</summary>
    internal enum HotkeyAction
    {
        None = 0,
        ManualTrigger,      // Ctrl+Space：手动唤出候选
        ToggleSnippets,     // Ctrl+Q：代码片段窗
        ToggleComment,      // Ctrl+/：整行注释开关
        DuplicateLine,      // Ctrl+D：复制当前行
        DeleteLine,         // Ctrl+K：删掉当前行
        InsertLineAbove,    // Ctrl+Shift+Enter：在上方插一行
        ProcJumpUp,         // Ctrl+↑：跳到本过程最后一个 Dim
        ProcJumpDown,       // Ctrl+↓：跳到过程收尾行上方最后一条代码
    }

    /// <summary>修饰键的要求。</summary>
    internal enum Mod
    {
        Required,    // 必须按着
        Forbidden,   // 必须没按
        Optional,    // 按不按都行
    }

    /// <summary>一条组合键。</summary>
    internal sealed class HotkeySpec
    {
        /// <summary>这个键在什么情况下算"这个键"（默认就是 vk 本身）。</summary>
        public Func<int, bool> VkTest;

        public Mod Ctrl = Mod.Forbidden;
        public Mod Shift = Mod.Forbidden;
        public Mod Alt = Mod.Forbidden;

        public HotkeyAction Action = HotkeyAction.None;

        /// <summary>关掉这条快捷键的判据（返回 true = 现在是关的）。</summary>
        public Func<bool> Off;

        public bool Matches(int vk, bool ctrl, bool shift, bool alt)
        {
            if (!VkTest(vk)) return false;
            return ModOk(Ctrl, ctrl) && ModOk(Shift, shift) && ModOk(Alt, alt);
        }

        private static bool ModOk(Mod m, bool down)
        {
            switch (m)
            {
                case Mod.Required: return down;
                case Mod.Forbidden: return !down;
                default: return true;       // Optional
            }
        }

        public override string ToString() => $"{Action} (ctrl={Ctrl}, shift={Shift}, alt={Alt})";
    }

    internal static class HotkeyMap
    {
        private static readonly List<HotkeySpec> _all = new List<HotkeySpec>
        {
            // ---- 2. 手动唤出（Ctrl+Space） ----
            new HotkeySpec
            {
                VkTest = vk => vk == Native.VK_SPACE,
                Ctrl = Mod.Required, Shift = Mod.Forbidden, Alt = Mod.Forbidden,
                Action = HotkeyAction.ManualTrigger,
            },

            // ---- 3. 代码片段窗（Ctrl+Q） ----
            new HotkeySpec
            {
                VkTest = vk => vk == 'Q',
                Ctrl = Mod.Required, Shift = Mod.Forbidden, Alt = Mod.Forbidden,
                Action = HotkeyAction.ToggleSnippets,
                Off = () => Switches.NoSnippets,
            },

            // ---- 4. 会改写文本的组合键 ----
            // ★`/` 同时认 VK_OEM_2 与小键盘 VK_DIVIDE，并允许 Shift
            //   （AZERTY 的 `/` 自带 Shift —— 判成 Forbidden 就永远按不出来）。
            new HotkeySpec
            {
                VkTest = Native.IsSlashKey,
                Ctrl = Mod.Required, Shift = Mod.Optional, Alt = Mod.Forbidden,
                Action = HotkeyAction.ToggleComment,
                Off = () => Switches.NoComment,
            },

            // ⚠️ Shift+D / Shift+K 绝不能接管 —— 那是输入大写字母
            new HotkeySpec
            {
                VkTest = vk => vk == 'D',
                Ctrl = Mod.Required, Shift = Mod.Forbidden, Alt = Mod.Forbidden,
                Action = HotkeyAction.DuplicateLine,
                Off = () => Switches.NoDupLine,
            },
            new HotkeySpec
            {
                VkTest = vk => vk == 'K',
                Ctrl = Mod.Required, Shift = Mod.Forbidden, Alt = Mod.Forbidden,
                Action = HotkeyAction.DeleteLine,
                Off = () => Switches.NoDelLine,
            },
            new HotkeySpec
            {
                VkTest = vk => vk == Native.VK_RETURN,
                Ctrl = Mod.Required, Shift = Mod.Required, Alt = Mod.Forbidden,
                Action = HotkeyAction.InsertLineAbove,
                Off = () => Switches.NoInsertAbove,
            },

            // ---- 4c. Ctrl+↑ / Ctrl+↓：过程内的两个端点 ----
            new HotkeySpec
            {
                VkTest = vk => vk == Native.VK_UP,
                Ctrl = Mod.Required, Shift = Mod.Forbidden, Alt = Mod.Forbidden,
                Action = HotkeyAction.ProcJumpUp,
                Off = () => Switches.NoCtrlNav,
            },
            new HotkeySpec
            {
                VkTest = vk => vk == Native.VK_DOWN,
                Ctrl = Mod.Required, Shift = Mod.Forbidden, Alt = Mod.Forbidden,
                Action = HotkeyAction.ProcJumpDown,
                Off = () => Switches.NoCtrlNav,
            },
        };

        /// <summary>全部条目（诊断名单从这儿派生）。</summary>
        public static IReadOnlyList<HotkeySpec> All => _all;

        /// <summary>
        /// 找出这一下按键该做什么。返回 null = 不归我们管。
        /// ★只认**第一条**命中的条目 ⇒ 表的顺序就是优先级。
        /// </summary>
        public static HotkeySpec Find(int vk, bool ctrl, bool shift, bool alt)
        {
            for (int i = 0; i < _all.Count; i++)
            {
                var s = _all[i];
                if (!s.Matches(vk, ctrl, shift, alt)) continue;
                if (s.Off != null && s.Off()) continue;      // 开关关着 = 这条不接管
                return s;
            }
            return null;
        }

        /// <summary>
        /// 这个 vk 是不是"我们该管的键"（只用于诊断日志，免得每天打的字都进日志）。
        /// ★从表里派生 —— 加了快捷键忘了同步名单的事，以后不会发生。
        /// </summary>
        public static bool HasVk(int vk)
        {
            for (int i = 0; i < _all.Count; i++)
                if (_all[i].VkTest(vk)) return true;
            return false;
        }
    }
}
