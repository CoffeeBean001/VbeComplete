// 主界面（托盘右键 →「设置…」/ 双击托盘 / --settings）：按模块分板块的配置中心。
// · 左侧是当前模块的子页，顶部是模块切换（目前「VBE 补全」「快捷收纳盒」；以后加功能
//   只需往 Modules / ModulePages / ModulePageIds 里添一行）；
// · VBE 板块：常用 / 快捷键 / 候选 / 外观 / 词库 五页（原有设置，保存/恢复默认逻辑不变）；
// · 快捷收纳盒板块：收纳项管理（增删改、排序、换图标、失焦隐藏），改动立即保存。
// ★保存只写"改过"的项；「恢复默认」= 把那行重新注释掉并写回模板默认值，不是删行
//   （注释掉 = 用默认值，行上的中文说明要留着）。
// ★绝大多数项即时生效（Settings 现读 + App.ReloadSettings）；只有候选窗字体/配色要重建样式。
// ★词库页经 WordBank 直接读写两个库，改完 Reload + 清池；界面永远显示**真实路径**。

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace VbeComplete
{
    internal sealed partial class SettingsForm : Form
    {
        // ---- 一项配置在界面上的样子 ----
        private sealed class Row
        {
            public string Key;
            public string Def;                 // 默认值（字符串形式）
            public Func<string> Read;          // 从控件读出当前值
            public Action<string> Write;       // 把值写回控件（"恢复默认"用）
            public Func<bool> Checked;         // 勾选框此刻勾着没有（非勾选项为 null）
            public string Original;            // 打开窗口时 ini 里的值（null = 没写过）
        }

        private sealed class BankView
        {
            public string Bank;
            public TabPage Page;
            public TextBox Search;
            public ListView List;
            public List<WordEntry> All = new List<WordEntry>();
            public Label Count;                // "共 N 条，启用 M 条"
            public bool Building;              // 程序性重建列表，别把 Checked 事件当成用户操作
            public ItemCheckedEventHandler OnChecked;   // 勾选处理器（重建时要能退订）
            public long UserActTs;             // 最近一次"用户真的在列表上按了鼠标/键"的时刻
        }

        // ---- 模块（板块）定义：以后新增功能按这三个数组同序往后加 ----
        private static readonly string[] ModuleNames = { "VBE 补全", "快捷收纳盒" };
        private static readonly string[][] ModulePages =
        {
            new[] { "常用", "快捷键", "候选", "外观", "词库" },
            new[] { "收纳项" },
        };
        private static readonly int[][] ModulePageIds =
        {
            new[] { 0, 1, 2, 3, 4 },
            new[] { 5 },
        };
        private const int QuickBoxPage = 5;
        private const int PageCount = 6;

        /// <summary>
        /// "用户刚在词库列表上按过鼠标/键"的认账窗口。勾选只可能紧跟在一次真实点击/按键之后，
        /// 而程序性重建列表发的 ItemChecked 前后不会有这种动作 —— 靠它把两者分开。
        /// </summary>
        private const long UserActWindowMs = 800;

        private readonly Action _onSaved;              // 设置保存后（App 重读 + 重画候选窗）
        private readonly Action _onWordBankChanged;    // 词库改动后（清候选池）
        private readonly Action _onQuickBoxChanged;    // 收纳盒数据改动后（让已经建好的收纳盒窗口重读）
        private readonly Action _onOpenQuickBox;       // 「打开收纳盒」按钮（App 唤出 Ctrl+M 那个窗）

        private readonly Font _uiFont;
        private readonly Font _boldFont;
        private readonly Font _descFont;

        private ListBox _nav;
        private Panel _host;
        private Panel[] _pages;
        private Label _status;
        private Button[] _moduleTabs;
        private Button _saveButton;
        private Button _resetButton;

        private int _module = 0;                       // 当前板块
        private int _navModule = -1;                   // 左侧导航里现在填的是哪个板块的子页
        private int _currentPage = 0;                  // 当前全局页号（_pages 下标）
        private bool _navSyncing;                      // 程序性切页/换板块，别把事件当用户点击

        private readonly List<Row> _rows = new List<Row>();
        private readonly List<BankView> _banks = new List<BankView>();

        public SettingsForm(Action onSaved, Action onWordBankChanged, int startPage = 0,
            Action onQuickBoxChanged = null, Action onOpenQuickBox = null)
        {
            _onSaved = onSaved;
            _onWordBankChanged = onWordBankChanged;
            _onQuickBoxChanged = onQuickBoxChanged;
            _onOpenQuickBox = onOpenQuickBox;

            Text = "VbeComplete 设置";
            try { Icon = IconAssets.Window(); } catch { }
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = UiTheme.Body;
            _uiFont = new Font("Microsoft YaHei UI", 9f);
            _boldFont = new Font("Microsoft YaHei UI", 10.5f, FontStyle.Bold);
            _descFont = new Font("Microsoft YaHei UI", 8.25f);
            Font = _uiFont;
            AutoScaleMode = AutoScaleMode.Font;
            MinimumSize = new Size(720, 480);
            Size = new Size(880, 620);
            ShowInTaskbar = true;
            KeyPreview = true;

            BuildUi();
            ShowPage(startPage);

            KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape) Close();
                else if (e.Control && e.KeyCode == Keys.S) SaveAll();
            };
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _uiFont?.Dispose();
                _boldFont?.Dispose();
                _descFont?.Dispose();
            }
            base.Dispose(disposing);
        }

        // ==================================================================
        // 骨架
        // ==================================================================

        private void BuildUi()
        {
            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 3,
                BackColor = UiTheme.Body,
                Margin = new Padding(0),
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 156f));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 52f));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 58f));

            // ---- 顶栏：品牌 + 板块切换（以后加功能就往 ModuleNames / ModulePages 里加） ----
            var top = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Margin = new Padding(0) };
            top.Paint += (s, e) =>
            {
                using (var pen = new Pen(UiTheme.Line))
                    e.Graphics.DrawLine(pen, 0, top.Height - 1, top.Width, top.Height - 1);
            };
            var brand = new Label
            {
                Text = "VbeComplete",
                AutoSize = true,
                Font = _boldFont,
                ForeColor = UiTheme.Accent,
                BackColor = Color.White,
                Location = new Point(18, 16),
            };
            top.Controls.Add(brand);

            var tabs = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                BackColor = Color.White,
                Padding = new Padding(150, 9, 0, 0),
                Margin = new Padding(0),
            };
            _moduleTabs = new Button[ModuleNames.Length];
            for (int m = 0; m < ModuleNames.Length; m++)
            {
                int mi = m;
                var tb = new Button
                {
                    Text = ModuleNames[m],
                    AutoSize = false,
                    Size = new Size(TextRenderer.MeasureText(ModuleNames[m], _boldFont).Width + 36, 34),
                    FlatStyle = FlatStyle.Flat,
                    BackColor = Color.White,
                    ForeColor = UiTheme.Text,
                    Font = _boldFont,
                    Cursor = Cursors.Hand,
                    Margin = new Padding(0, 0, 6, 0),
                    UseVisualStyleBackColor = false,
                    TabStop = false,
                };
                tb.FlatAppearance.BorderSize = 0;
                tb.FlatAppearance.MouseOverBackColor = UiTheme.SelectBg;
                tb.Click += (s, e) => ShowPage(ModulePageIds[mi][0]);
                tabs.Controls.Add(tb);
                _moduleTabs[m] = tb;
            }
            top.Controls.Add(tabs);
            root.Controls.Add(top, 0, 0);
            root.SetColumnSpan(top, 2);

            // ---- 左侧导航：当前板块的子页 ----
            _nav = new ListBox
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                DrawMode = DrawMode.OwnerDrawFixed,
                ItemHeight = 44,
                IntegralHeight = false,
                BackColor = UiTheme.Body,
                ForeColor = UiTheme.Text,
                Margin = new Padding(0, 8, 0, 0),
            };
            _nav.DrawItem += NavDraw;
            _nav.SelectedIndexChanged += (s, e) =>
            {
                if (_navSyncing) return;
                int i = _nav.SelectedIndex;
                if (_module < 0 || _module >= ModulePageIds.Length) return;
                if (i >= 0 && i < ModulePageIds[_module].Length) ShowPage(ModulePageIds[_module][i]);
            };
            root.Controls.Add(_nav, 0, 1);

            // ---- 右侧页面 ----
            _host = new Panel { Dock = DockStyle.Fill, BackColor = UiTheme.Body, Margin = new Padding(0) };
            root.Controls.Add(_host, 1, 1);

            _pages = new Panel[PageCount];
            _pages[0] = BuildCommonPage();
            _pages[1] = BuildHotkeyPage();
            _pages[2] = BuildCandidatePage();
            _pages[3] = BuildLookPage();
            _pages[4] = BuildWordBankPage();
            _pages[5] = BuildQuickBoxPage();
            foreach (var p in _pages) { p.Visible = false; _host.Controls.Add(p); }

            // ---- 底栏（VBE 板块用；收纳盒页的改动是即时保存的，保存/恢复默认在那边置灰） ----
            var bar = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.White,
                Margin = new Padding(0),
                Padding = new Padding(16, 0, 16, 0),
            };
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bar.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

            _status = UiTheme.Label("", UiTheme.Muted, _uiFont);
            _status.BackColor = Color.White;         // 底栏是白底
            _status.Anchor = AnchorStyles.Left;
            bar.Controls.Add(_status, 0, 0);

            var btns = new FlowLayoutPanel
            {
                AutoSize = true, WrapContents = false, FlowDirection = FlowDirection.RightToLeft,
                BackColor = UiTheme.Body, Anchor = AnchorStyles.Right, Margin = new Padding(0),
            };
            _saveButton = UiTheme.Primary("保存");
            _saveButton.Size = new Size(110, 34);
            _saveButton.Click += (s, e) => SaveAll();
            _resetButton = UiTheme.Plain("恢复默认", 110);
            _resetButton.Size = new Size(110, 34);
            _resetButton.Click += (s, e) => ResetDefaults();
            btns.Controls.Add(_saveButton);
            btns.Controls.Add(_resetButton);
            bar.Controls.Add(btns, 1, 0);

            // 底栏横跨两列
            root.SetColumnSpan(bar, 2);
            root.Controls.Add(bar, 0, 2);

            Controls.Add(root);
        }

        private void NavDraw(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0) return;
            bool sel = (e.State & DrawItemState.Selected) != 0;
            using (var b = new SolidBrush(sel ? UiTheme.SelectBg : UiTheme.Body))
                e.Graphics.FillRectangle(b, e.Bounds);
            if (sel)
                using (var b = new SolidBrush(UiTheme.Accent))
                    e.Graphics.FillRectangle(b, new Rectangle(e.Bounds.X, e.Bounds.Y + 9, 3,
                        Math.Max(6, e.Bounds.Height - 18)));
            var font = sel ? _boldFont : _uiFont;
            TextRenderer.DrawText(e.Graphics, Convert.ToString(_nav.Items[e.Index]), font,
                new Rectangle(e.Bounds.X + 18, e.Bounds.Y, e.Bounds.Width - 18, e.Bounds.Height),
                sel ? UiTheme.Accent : UiTheme.Text,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
        }

        /// <summary>从外面切页（托盘「添加关键字」直接落到词库页；收纳盒是第 5 页）。</summary>
        public void GoPage(int i) => ShowPage(i);

        /// <summary>按全局页号显示页面，并同步顶部板块、左侧导航与底栏状态。</summary>
        private void ShowPage(int pageId)
        {
            if (pageId < 0 || pageId >= PageCount || _pages[pageId] == null) return;

            int targetModule = 0, navIndex = 0;
            bool found = false;
            for (int m = 0; m < ModulePageIds.Length && !found; m++)
            {
                for (int k = 0; k < ModulePageIds[m].Length; k++)
                {
                    if (ModulePageIds[m][k] != pageId) continue;
                    targetModule = m;
                    navIndex = k;
                    found = true;
                    break;
                }
            }
            if (!found) return;

            _module = targetModule;
            for (int m = 0; m < _moduleTabs.Length; m++)
            {
                bool active = m == targetModule;
                _moduleTabs[m].BackColor = active ? UiTheme.Accent : Color.White;
                _moduleTabs[m].ForeColor = active ? Color.White : UiTheme.Text;
                _moduleTabs[m].FlatAppearance.MouseOverBackColor = active ? UiTheme.AccentDark : UiTheme.SelectBg;
            }

            if (_navModule != targetModule)
            {
                _navSyncing = true;
                _nav.BeginUpdate();
                _nav.Items.Clear();
                foreach (var name in ModulePages[targetModule]) _nav.Items.Add(name);
                _nav.EndUpdate();
                _nav.SelectedIndex = navIndex;
                _navSyncing = false;
                _navModule = targetModule;
            }
            else if (_nav.SelectedIndex != navIndex)
            {
                _navSyncing = true;
                _nav.SelectedIndex = navIndex;
                _navSyncing = false;
            }

            for (int k = 0; k < PageCount; k++)
                if (_pages[k] != null) _pages[k].Visible = k == pageId;
            _currentPage = pageId;

            bool isQuickBox = pageId == QuickBoxPage;
            if (_saveButton != null) { _saveButton.Visible = !isQuickBox; _saveButton.Enabled = !isQuickBox; }
            if (_resetButton != null) { _resetButton.Visible = !isQuickBox; _resetButton.Enabled = !isQuickBox; }

            // 进词库页时把**每个**页签都刷一遍（外面可能改过库）。
            if (pageId == 4) foreach (var v in _banks) ReloadBank(v);

            if (isQuickBox)
            {
                LoadQuickBoxFromStore();
                SetStatus("收纳盒的改动会立即保存，不需要点「保存」。", false);
            }
            else if (_status != null && _status.Text.StartsWith("收纳盒的改动", StringComparison.Ordinal))
            {
                _status.Text = "";
            }
        }

        // ==================================================================
        // 行构件
        // ==================================================================

        private static TableLayoutPanel Page()
        {
            var t = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                BackColor = UiTheme.Body,
                AutoScroll = true,
                Padding = new Padding(20, 10, 20, 14),
            };
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            return t;
        }

        private static void Add(TableLayoutPanel page, Control c)
        {
            int i = page.RowCount;
            page.RowCount = i + 1;
            page.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            page.Controls.Add(c, 0, i);
        }

        /// <summary>小节标题（一行粗体 + 上面留白）。</summary>
        private Label Section(string text)
        {
            var l = UiTheme.Label(text, UiTheme.Text, _boldFont);
            l.Margin = new Padding(0, 16, 0, 8);
            return l;
        }

        /// <summary>勾选项：标题一行、说明一行（说明自动换行，不会被切掉）。</summary>
        /// <param name="invert">
        /// 反向项：ini 键名是 `NO_XXX`（写了 = 关掉功能），而标签说的是功能本身，所以勾上
        /// 必须对应"ini 里没有这一项"。★凡"键名带 NO_ / 标签说的是功能"的都走这个口子，
        /// 否则框是空的、功能却开着，正好和用户的心智反着来。
        /// </param>
        private void AddToggle(TableLayoutPanel page, string key, bool def,
            string title, string desc, bool invert = false)
        {
            var box = new TableLayoutPanel
            {
                ColumnCount = 1,
                RowCount = 2,                     // ★必须显式写：RowCount 默认 0 时
                AutoSize = true,                  //   加到 (0,1) 的那一行不会占高度，
                AutoSizeMode = AutoSizeMode.GrowAndShrink,   //   说明文字就整行看不见
                BackColor = UiTheme.Body,
                Margin = new Padding(0, 0, 0, 10),
            };
            box.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            box.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            box.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var cb = UiTheme.Check(title, invert ? !Settings.Flag(key, def) : Settings.Flag(key, def));
            cb.Margin = new Padding(0, 0, 0, 1);
            box.Controls.Add(cb, 0, 0);

            var lb = UiTheme.Label(desc, UiTheme.Muted, _descFont, true);
            lb.Margin = new Padding(20, 0, 0, 0);
            box.Controls.Add(lb, 0, 1);

            Add(page, box);
            _rows.Add(new Row
            {
                Key = key,
                Def = def ? "1" : "0",
                Original = Settings.IniValue(key),
                // 反向项：勾上 = 不写这个 NO_ 键（"0" 与"没写过"等价，SaveAll 会跳过默认值，
                // 所以来回点也不会把 ini 塞满）。
                Read = () => (cb.Checked ^ invert) ? "1" : "0",
                Write = v =>
                {
                    bool on = v != "0";
                    cb.Checked = invert ? !on : on;
                },
                Checked = () => cb.Checked,
            });
        }

        /// <summary>反向项（键名 `NO_XXX`，勾上 = 功能开着）。见 <see cref="AddToggle"/>。</summary>
        private void AddToggleOff(TableLayoutPanel page, string key, bool def,
            string title, string desc)
            => AddToggle(page, key, def, title, desc, invert: true);

        /// <summary>带输入框的一行：左边标题 + 说明，右边控件。</summary>
        private void AddField(TableLayoutPanel page, string key, string def,
            string title, string desc, Control value, Func<string> read, Action<string> write)
        {
            var row = new TableLayoutPanel
            {
                ColumnCount = 2,
                RowCount = 1,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = UiTheme.Body,
                Margin = new Padding(0, 0, 0, 10),
            };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            var left = new TableLayoutPanel
            {
                ColumnCount = 1, RowCount = 2,     // 同上：不写 RowCount 说明行会消失
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = UiTheme.Body, Margin = new Padding(0),
            };
            left.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var t = UiTheme.Label(title, UiTheme.Text, _uiFont);
            t.Margin = new Padding(0, 0, 0, 1);
            left.Controls.Add(t, 0, 0);
            if (!string.IsNullOrEmpty(desc))
            {
                var d = UiTheme.Label(desc, UiTheme.Muted, _descFont, true);
                d.Margin = new Padding(0);
                left.Controls.Add(d, 0, 1);
            }
            row.Controls.Add(left, 0, 0);

            value.Anchor = AnchorStyles.Right;
            value.Margin = new Padding(12, 2, 0, 0);
            row.Controls.Add(value, 1, 0);

            Add(page, row);
            _rows.Add(new Row
            {
                Key = key,
                Def = def,
                Original = Settings.IniValue(key),
                Read = read,
                Write = write,
            });
        }

        private NumericUpDown Number(int min, int max, int value, int width = 90)
            => new NumericUpDown
            {
                Minimum = min, Maximum = max, Value = Math.Max(min, Math.Min(max, value)),
                Width = width, TextAlign = HorizontalAlignment.Right,
                BackColor = UiTheme.Card, ForeColor = UiTheme.Text,
                BorderStyle = BorderStyle.FixedSingle,
            };

        private ComboBox Combo(string[] items, int index, int width)
        {
            var c = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList, Width = width,
                BackColor = UiTheme.Card, ForeColor = UiTheme.Text,
            };
            c.Items.AddRange(items);
            c.SelectedIndex = Math.Max(0, Math.Min(items.Length - 1, index));
            return c;
        }

        // ==================================================================
        // 第 1 页：常用
        // ==================================================================

        private Panel BuildCommonPage()
        {
            var page = Page();

            Add(page, Section("补全行为"));
            AddToggle(page, "AUTO_SPACE", true, "关键字后自动补空格",
                "敲完 `End If` 补一个空格。关掉之后补全只替换词本身。");
            AddToggle(page, "AUTO_PAREN", true, "函数名后自动补一对括号",
                "补全 `MsgBox` 得到 `MsgBox()`；类型名（String / Long）永远不补括号。");
            AddToggle(page, "REQUIRE_KEY_TRIGGER", true, "只有真的在打字时才自动弹候选",
                "鼠标右键粘贴、拖拽、别的程序改代码造成的文本变化只收窗、不弹窗。");
            AddToggle(page, "HIDE_ON_COMPLETE", true, "词打全了就收窗",
                "例如已经打完 `Select` 时不再挂在屏幕上。Ctrl+Space 不受影响。");

            Add(page, Section("括号与缩进"));
            AddToggleOff(page, "NO_AUTOPAIR", false, "自动配对括号 / 引号",
                "敲 `(` 补 `)`，敲 `\"` 补另一个 `\"`。只在半角下补：输入法切在中文标点 / " +
                "全角档时完全不接管，敲 `（` 就只有一个 `（`。" +
                "不勾 = 只敲你按的那一个字符。");
            AddToggleOff(page, "NO_ENTER_INDENT", false, "回车自动缩进",
                "回车后新行沿用上一行的缩进，`If` / `For` / `Sub` 这类块头自动再进一级。" +
                "不勾 = 回车完全交还给 VBE 原生行为。");
            AddToggleOff(page, "NO_AUTOCLOSE", false, "回车自动补结构收尾",
                "`Sub` / `If` / `For` 回车后自动补 `End Sub` / `End If` / `Next`，光标落在两行中间。" +
                "不勾 = 只缩进、不补收尾。");
            AddToggleOff(page, "NO_BRANCH_ALIGN", false, "分支缩进对齐",
                "`Else` / `Case` 自动对齐到所属块的层级。不勾 = 按你敲的列原样放着。");

            var unit = Combo(new[] { "自动（看工程里既有的写法）", "2 个空格", "4 个空格", "Tab" },
                IndentIndex(Settings.Raw("INDENT_UNIT")), 220);
            AddField(page, "INDENT_UNIT", "", "一级缩进",
                "留空 / 自动 = 按工程里已有的缩进风格判断。",
                unit,
                () => new[] { "", "2", "4", "tab" }[Math.Max(0, unit.SelectedIndex)],
                v =>
                {
                    int i = Array.IndexOf(new[] { "", "2", "4", "tab" }, v ?? "");
                    unit.SelectedIndex = i < 0 ? 0 : i;
                });

            AddToggleOff(page, "NO_BS_DELLINE", false, "退格一次删掉整行空白",
                "行首只有缩进时，按一下退格就删掉整段空白。不勾 = 一格一格退。");
            AddToggleOff(page, "NO_BS_DELPAIR", false, "退格一次删掉成对的空括号 / 引号",
                "`()` 中间按退格，两个一起删。不勾 = 只删前一个字符，留下一个孤零零的 `）`。");

            Add(page, Section("排障"));
            AddToggle(page, "NO_WORDDB", false, "跳过两个词库，只用内置种子",
                "只在怀疑词库被改坏时临时打开。打开后你加的词条一条都不会出现。");

            return Wrap(page);
        }

        private static int IndentIndex(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return 0;
            switch (raw.Trim().ToLowerInvariant())
            {
                case "2": return 1;
                case "4": return 2;
                case "tab": return 3;
                default: return 0;
            }
        }

        // ==================================================================
        // 第 2 页：快捷键
        // ==================================================================

        private Panel BuildHotkeyPage()
        {
            var page = Page();

            Add(page, Section("自己的组合键"));
            AddToggleOff(page, "NO_SNIPPETS", false, "Ctrl+Q 打开代码片段窗",
                "在 VBE 代码窗里按 Ctrl+Q。不勾 = 把这个键还给 VBE。");
            AddToggleOff(page, "NO_COMMENT", false, "Ctrl+/ 批量注释 / 取消注释",
                "走 VBE 自己的命令，Undo 归 VBE。不勾 = 还给 VBE。");
            AddToggleOff(page, "NO_CTRL_NAV", false, "Ctrl+↑ / Ctrl+↓ 跳过程两端",
                "Ctrl+↑ 跳到本过程最后一个 Dim 行，Ctrl+↓ 跳到收尾行上方最后一条代码。");
            AddToggleOff(page, "NO_SHIFT_NAV", false, "Shift+↑/↓ 跳出候选列表并上下移一行",
                "候选窗开着时，先按 Shift+方向键关掉候选、再按方向键正常移光标。" +
                "不勾 = 交还 VBE（效果是选中文本）。");

            Add(page, Section("行操作"));
            AddToggleOff(page, "NO_DUP_LINE", false, "Ctrl+D 复制当前行",
                "不勾 = 还给 VBE。");
            AddToggleOff(page, "NO_DEL_LINE", false, "Ctrl+Shift+K 删除当前行",
                "不勾 = 还给 VBE。");
            AddToggleOff(page, "NO_INSERT_ABOVE", false, "Ctrl+Enter 在上方插入一行",
                "不勾 = 还给 VBE（回车就是普通回车）。");

            return Wrap(page);
        }

        // ==================================================================
        // 第 3 页：候选
        // ==================================================================

        private Panel BuildCandidatePage()
        {
            var page = Page();

            Add(page, Section("候选里放什么"));
            AddToggle(page, "VBA_BUILTINS", true, "VBA 内建函数与内建类型",
                "`MsgBox` / `Split` / `String` / `Long` 这些。");
            AddToggle(page, "VBA_KEYWORDS", true, "VBA 语言关键字",
                "`If` / `For` / `Dim` 这些。关掉 = 关键字一条都不提示，函数与类型照旧。");

            Add(page, Section("什么位置弹"));
            AddToggle(page, "MEMBER_POPUP", false, "`对象.` 之后也弹候选",
                "不勾 = 一个都不出，整个让给 VBE 自己的成员列表（它的类型信息更准）。" +
                "勾上 = 出：能定出类型的按类型收窄。Ctrl+Space 不受这个开关影响。");
            AddToggle(page, "DECL_POPUP", false, "声明位置（正在起新名字）也弹候选",
                "`Dim x As |` 这种位置默认不弹。");

            var rows = Number(3, 30, Settings.Int("VIEW_ROWS", 15, 3, 30));
            AddField(page, "VIEW_ROWS", "15", "候选窗最多显示几行",
                "超过就滚动。屏幕小可以调到 8~10。", rows,
                () => ((int)rows.Value).ToString(),
                v => { int n; if (int.TryParse(v, out n)) rows.Value = Math.Max(3, Math.Min(30, n)); });

            return Wrap(page);
        }

        // ==================================================================
        // 第 4 页：外观
        // ==================================================================

        private Panel BuildLookPage()
        {
            var page = Page();

            Add(page, Section("字体"));
            var faces = new List<string> { "自动（跟 VBE 编辑器，小一号）" };
            try
            {
                // 只列等宽字体：候选列表里参差不齐的宽度比 VBE 还乱。
                // ★FontFamily 没有"我是不是等宽"的查询接口，只能按名字认（下面这几个词
                //   覆盖了 Windows 上能见到的绝大多数等宽字体）。认不出来也没关系 ——
                //   下拉框是可编辑的，手打字体名照样生效。
                var monoHints = new[] { "mono", "console", "consolas", "courier", "code",
                                        "hack", "menlo", "inconsolata", "iosevka", "fira",
                                        "source code", "noto sans mono", "sarasa", "等距" };
                foreach (var f in FontFamily.Families)
                {
                    try
                    {
                        if (!f.IsStyleAvailable(FontStyle.Regular)) continue;
                        string n = f.Name.ToLowerInvariant();
                        if (monoHints.Any(h => n.Contains(h))) faces.Add(f.Name);
                    }
                    catch { }
                }
            }
            catch { }
            string curFace = Settings.Raw("POPUP_FONT") ?? "";
            int faceIdx = 0;
            for (int i = 1; i < faces.Count; i++)
                if (string.Equals(faces[i], curFace, StringComparison.OrdinalIgnoreCase)) { faceIdx = i; break; }

            var face = Combo(faces.ToArray(), faceIdx, 240);
            face.DropDownStyle = ComboBoxStyle.DropDown;        // 允许手打没列出来的字体
            AddField(page, "POPUP_FONT", "", "候选窗字体",
                "留空 / 自动 = 先跟 VBE 编辑器字体（去掉 Light/Thin），再退到等宽字体。",
                face,
                () => face.SelectedIndex <= 0 ? "" : face.Text.Trim(),
                v =>
                {
                    face.SelectedIndex = string.IsNullOrEmpty(v) ? 0 : -1;
                    face.Text = string.IsNullOrEmpty(v) ? faces[0] : v;
                });

            var size = Number(-6, 24, Settings.Int("POPUP_FONT_SIZE", 0, -6, 24));
            AddField(page, "POPUP_FONT_SIZE", "0", "字号",
                "0 = 比 VBE 小一号（默认）；-2 = 小两号；正数 = 直接用这个磅值。",
                size,
                () => ((int)size.Value).ToString(),
                v => { int n; if (int.TryParse(v, out n)) size.Value = Math.Max(-6, Math.Min(24, n)); });

            Add(page, Section("配色"));
            AddColor(page, "POPUP_SEL_BG", "#0A62B0", "选中行底色",
                "默认是深蓝（和 VBE 里选中文本一个观感）。");
            AddColor(page, "POPUP_SEL_FG", "#FFFFFF", "选中行文字色", "");
            AddColor(page, "POPUP_SEL_HIT", "#FFD97A", "选中行里命中字母的颜色",
                "深蓝底上用亮黄，比黑色加粗更清楚。");

            return Wrap(page);
        }

        private void AddColor(TableLayoutPanel page, string key, string def, string title, string desc)
        {
            string cur = Settings.Raw(key);
            var color = ParseColor(string.IsNullOrWhiteSpace(cur) ? def : cur);
            var btn = new Button
            {
                Text = ToHex(color),
                Size = new Size(110, 28),
                FlatStyle = FlatStyle.Flat,
                BackColor = color,
                ForeColor = Contrast(color),
                Margin = new Padding(12, 2, 0, 0),
            };
            btn.FlatAppearance.BorderColor = UiTheme.Line;
            btn.Click += (s, e) =>
            {
                using (var dlg = new ColorDialog { Color = btn.BackColor, FullOpen = true })
                {
                    if (dlg.ShowDialog(this) != DialogResult.OK) return;
                    btn.BackColor = dlg.Color;
                    btn.ForeColor = Contrast(dlg.Color);
                    btn.Text = ToHex(dlg.Color);
                }
            };
            AddField(page, key, def, title, desc, btn,
                () => ToHex(btn.BackColor),
                v =>
                {
                    var c = ParseColor(string.IsNullOrWhiteSpace(v) ? def : v);
                    btn.BackColor = c;
                    btn.ForeColor = Contrast(c);
                    btn.Text = ToHex(c);
                });
        }

        private static Color ParseColor(string s)
        {
            try { return ColorTranslator.FromHtml(s); } catch { return Color.Black; }
        }

        private static string ToHex(Color c) => "#" + c.R.ToString("X2") + c.G.ToString("X2") + c.B.ToString("X2");

        private static Color Contrast(Color c)
            => (c.R * 299 + c.G * 587 + c.B * 114) / 1000 > 140 ? Color.Black : Color.White;

        // ==================================================================
        // 第 5 页：词库
        // ==================================================================

        private Panel BuildWordBankPage()
        {
            var page = Page();
            page.AutoScroll = false;
            page.RowCount = 3;
            page.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // 说明
            page.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));  // 两个库
            page.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // 路径

            var intro = UiTheme.Label(
                "这两个库就是候选的全部来源。改完立刻生效（不用重启）：新加的词下一次按键就能补出来。" +
                "勾掉最左边的框 = 先停用，但不删。",
                UiTheme.Muted, _descFont, true);
            intro.Margin = new Padding(0, 0, 0, 10);
            page.Controls.Add(intro, 0, 0);

            var tabs = new TabControl { Dock = DockStyle.Fill, Font = _uiFont };
            tabs.TabPages.Add(BuildBankTab(WordBank.Keywords, "关键字", "keywords-cs.db"));
            tabs.TabPages.Add(BuildBankTab(WordBank.Functions, "函数与类型", "functions-cs.db"));
            // 切页签就刷那一个（_banks 与 TabPages 同序，都是上面这两行的顺序）。
            tabs.SelectedIndexChanged += (s, e) =>
            {
                int i = tabs.SelectedIndex;
                if (i >= 0 && i < _banks.Count) ReloadBank(_banks[i]);
            };
            page.Controls.Add(tabs, 0, 1);

            var paths = UiTheme.Label("", UiTheme.Muted, _descFont, true);
            paths.Name = "paths";
            paths.Margin = new Padding(0, 8, 0, 0);
            paths.Text = "关键字库：" + WordLibrary.KeywordPath() +
                         "\r\n函数库：" + WordLibrary.FunctionPath();
            page.Controls.Add(paths, 0, 2);

            return Wrap(page);
        }

        private TabPage BuildBankTab(string bank, string title, string fileName)
        {
            var tab = new TabPage(title) { BackColor = UiTheme.Body, Padding = new Padding(8) };

            var grid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4,
                BackColor = UiTheme.Body, Margin = new Padding(0),
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 40f));   // 搜索 + 刷新
            grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));   // 列表
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 44f));   // 按钮
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));        // 状态

            var top = new TableLayoutPanel
            {
                Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1,
                BackColor = UiTheme.Body, Margin = new Padding(0),
            };
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            var search = new TextBox
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = UiTheme.Card,
                ForeColor = UiTheme.Text,
                PlaceholderText = "搜索 " + fileName + "（含未启用的条目）",
                Margin = new Padding(0, 4, 8, 4),
            };
            top.Controls.Add(search, 0, 0);
            var refresh = UiTheme.Plain("刷新", 76);
            refresh.Margin = new Padding(0, 4, 0, 4);
            top.Controls.Add(refresh, 1, 0);
            grid.Controls.Add(top, 0, 0);

            var list = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                CheckBoxes = true,
                FullRowSelect = true,
                HideSelection = false,
                MultiSelect = true,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = UiTheme.Card,
                ForeColor = UiTheme.Text,
                Font = _uiFont,
                Margin = new Padding(0),
            };
            list.Columns.Add("词", 260);
            if (bank == WordBank.Keywords) list.Columns.Add("补完跟空格", 110);
            else
            {
                list.Columns.Add("种类", 100);
                list.Columns.Add("补括号", 90);
            }
            list.Columns.Add("状态", 90);
            grid.Controls.Add(list, 0, 1);

            var bar = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill, WrapContents = false, BackColor = UiTheme.Body,
                Margin = new Padding(0, 8, 0, 0),
            };
            var add = UiTheme.Primary("新增…");
            add.Size = new Size(100, 32);
            var edit = UiTheme.Plain("编辑…", 90);
            var del = UiTheme.Plain("删除", 90);
            var open = UiTheme.Plain("打开库所在文件夹", 150);
            bar.Controls.Add(add);
            bar.Controls.Add(edit);
            bar.Controls.Add(del);
            bar.Controls.Add(open);
            grid.Controls.Add(bar, 0, 2);

            var status = UiTheme.Label("", UiTheme.Muted, _descFont, true);
            status.Margin = new Padding(0, 4, 0, 0);
            grid.Controls.Add(status, 0, 3);

            tab.Controls.Add(grid);

            var view = new BankView
            {
                Bank = bank, Page = tab, Search = search, List = list, Count = status,
            };
            _banks.Add(view);

            // ---- 事件 ----
            search.TextChanged += (s, e) => Refilter(view);
            refresh.Click += (s, e) => ReloadBank(view);
            add.Click += (s, e) => AddWord(view);
            edit.Click += (s, e) => EditWord(view);
            del.Click += (s, e) => DeleteWords(view);
            open.Click += (s, e) => RevealFile(WordBank.PathOf(bank));
            list.DoubleClick += (s, e) => EditWord(view);
            // "用户真的动过这个列表"的凭证：重建列表（Clear + 重新 Add）也会发
            // ItemChecked，但**不会有鼠标/键盘事件**，靠这个把两者分开。
            list.MouseDown += (s, e) => view.UserActTs = Environment.TickCount64;
            list.KeyDown += (s, e) => view.UserActTs = Environment.TickCount64;
            list.ItemChecked += view.OnChecked = (s, e) =>
            {
                if (view.Building) return;
                // `Items.Clear()` 会为每个被清掉的项发一条通知，而这些通知可能在
                //   EndUpdate 之后才投递 —— 那时 Building 已经是 false，`e.Item` 要么是
                //   null（空引用，实测往 crash.log 写了 1805 条），要么是**已经移出列表的
                //   旧项**，要么索引复用后指向新项但 `Checked` 还读不到真值（读成 false）。
                //   最后那种最阴：会把整库"停用"再"启用"各写一遍（实测每个词写两次）。
                if (e == null || e.Item == null) return;
                if (!list.Items.Contains(e.Item)) return;    // Clear 的残响，不是用户点的
                if (Environment.TickCount64 - view.UserActTs > UserActWindowMs) return;
                string w = ItemWord(e.Item);
                if (w.Length == 0) return;
                var mem = view.All.FirstOrDefault(x => string.Equals(x.Word, w,
                    StringComparison.OrdinalIgnoreCase));
                if (mem == null) return;
                // 只处理"这一项真的被改了"：用户勾一项就写一项，不再遍历全表比对
                // （全表比对一旦有个 item 状态没同步上，就会连带把别的条目写错）。
                bool now = e.Item.Checked;
                if (mem.Enabled == now) return;
                string err = "";
                if (!WordBank.SetEnabled(bank, new[] { w }, now, out err))
                {
                    SetStatus("改启用状态失败：" + err, true);
                    // 回滚显示，别让界面和库不一致。★改 Checked 会再触发本事件，
                    //   不退订就会递归（mem.Enabled 还是旧值 ⇒ 又判定"变了"⇒ 又写一次）。
                    if (view.OnChecked != null) list.ItemChecked -= view.OnChecked;
                    e.Item.Checked = !now;
                    if (view.OnChecked != null) list.ItemChecked += view.OnChecked;
                    return;
                }
                mem.Enabled = now;
                if (e.Item.SubItems.Count > 0)
                    e.Item.SubItems[e.Item.SubItems.Count - 1].Text = now ? "启用" : "已停用";
                e.Item.ForeColor = now ? UiTheme.Text : UiTheme.Muted;
                AfterBankChange("已" + (now ? "启用" : "停用") + "「" + w + "」");
            };

            return tab;
        }

        private static string ItemWord(ListViewItem it)
            => it == null ? "" : (it.Tag as string ?? (it.Text ?? "").Trim());

        private void ReloadBank(BankView v)
        {
            string err;
            var all = WordBank.All(v.Bank, out err);
            v.All = all;
            Refilter(v);
            if (!string.IsNullOrEmpty(err)) SetStatus("读词库失败：" + err, true);
        }

        private void Refilter(BankView v)
        {
            string q = (v.Search.Text ?? "").Trim();
            var words = string.IsNullOrEmpty(q)
                ? v.All
                : v.All.Where(x => x.Word.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0).ToList();

            // 重建列表期间必须把勾选处理器**退订**，不能只靠 Building 标志。
            //   实测：页签还没显示时，ListView 把 Checked 的变更通知
            //   延到 EndUpdate 之后才投递，那时 Building 已经是 false ⇒ 被当成用户勾选 ⇒
            //   程序性刷新把 functions-cs.db 重写了一遍（状态栏还冒出"已启用 1 条"）。
            var onChecked = v.OnChecked;
            if (onChecked != null) v.List.ItemChecked -= onChecked;
            v.Building = true;
            v.List.BeginUpdate();
            try
            {
                v.List.Items.Clear();
                foreach (var e in words)
                {
                    var it = new ListViewItem(e.Word) { Tag = e.Word, Checked = e.Enabled };
                    if (v.Bank == WordBank.Keywords)
                        it.SubItems.Add(e.WantsSpace ? "是" : "否");
                    else
                    {
                        it.SubItems.Add(e.IsType ? "类型" : "函数");
                        it.SubItems.Add(e.IsType ? "—" : (e.WantsParens ? "是" : "否"));
                    }
                    it.SubItems.Add(e.Enabled ? "启用" : "已停用");
                    if (!e.Enabled) it.ForeColor = UiTheme.Muted;
                    v.List.Items.Add(it);
                }
            }
            finally
            {
                v.List.EndUpdate();
                if (onChecked == null) v.Building = false;
                else if (!v.List.IsHandleCreated)
                {
                    // 还没有句柄（构造期/离屏），没有消息队列可排，直接挂回
                    v.Building = false;
                    v.List.ItemChecked += onChecked;
                }
                else
                {
                    // 把"挂回"排到消息队列末尾 —— `Items.Clear()` 的残留通知
                    //   会先被处理，那时处理器还没挂上，一律丢弃。光靠 Building 标志
                    //   挡不住：那些通知（以及 e.Item 已失效/索引复用的通知）会拖到
                    //   EndUpdate 之后才到，Building 早已是 false。
                    try
                    {
                        v.List.BeginInvoke((Action)(() =>
                        {
                            v.Building = false;
                            if (v.List.IsDisposed) return;
                            v.List.ItemChecked -= onChecked;   // 连刷几次也只挂一份
                            v.List.ItemChecked += onChecked;
                        }));
                    }
                    catch
                    {
                        v.Building = false;
                        v.List.ItemChecked += onChecked;
                    }
                }
            }

            int on = v.All.Count(x => x.Enabled);
            string count = string.IsNullOrEmpty(q)
                ? "共 " + v.All.Count + " 条，启用 " + on + " 条"
                : "命中 " + words.Count + " 条（全部 " + v.All.Count + " 条，启用 " + on + " 条）";
            if (v.List.Items.Count > 0) v.List.EnsureVisible(0);
            if (v.Count != null) v.Count.Text = count;
        }

        private void AddWord(BankView v)
        {
            var list = WordEditForm.Ask(this, v.Bank, null);
            if (list == null || list.Count == 0) return;

            var existing = new HashSet<string>(v.All.Select(x => x.Word), StringComparer.OrdinalIgnoreCase);
            int added = 0, updated = 0;
            string err = "";
            foreach (var e in list)
            {
                bool isNew = !existing.Contains(e.Word);
                if (!WordBank.Save(v.Bank, e, null, out err))
                {
                    SetStatus("写入失败：" + err, true);
                    ReloadBank(v);
                    return;
                }
                if (isNew) added++; else updated++;
            }
            ReloadBank(v);
            SearchFor(v, list.Count == 1 ? list[0].Word : null);
            AfterBankChange("新增 " + added + " 条" + (updated > 0 ? "、覆盖 " + updated + " 条" : ""));
        }

        private void EditWord(BankView v)
        {
            if (v.List.SelectedItems.Count == 0) { SetStatus("先在列表里选一条。", true); return; }
            var word = ItemWord(v.List.SelectedItems[0]);
            var mem = v.All.FirstOrDefault(x => string.Equals(x.Word, word,
                StringComparison.OrdinalIgnoreCase));
            if (mem == null) { SetStatus("这一条刚从库里被别人删掉了，刷新一下。", true); return; }

            var list = WordEditForm.Ask(this, v.Bank, mem);
            if (list == null || list.Count == 0) return;
            string err;
            if (!WordBank.Save(v.Bank, list[0], mem.Word, out err))
            {
                SetStatus("写入失败：" + err, true);
                return;
            }
            ReloadBank(v);
            SearchFor(v, list[0].Word);
            AfterBankChange("已保存「" + list[0].Word + "」");
        }

        private void DeleteWords(BankView v)
        {
            if (v.List.SelectedItems.Count == 0) { SetStatus("先在列表里选一条（可多选）。", true); return; }
            var words = v.List.SelectedItems.Cast<ListViewItem>().Select(ItemWord).ToList();
            var ask = words.Count == 1
                ? "从词库里删掉「" + words[0] + "」？\r\n\r\n删掉之后它不会再出现在候选里。"
                : "从词库里删掉这 " + words.Count + " 条？";
            if (InfoBox.Confirm(ask, "删除词条") != DialogResult.OK) return;

            string err;
            int n = WordBank.Delete(v.Bank, words, out err);
            if (!string.IsNullOrEmpty(err)) { SetStatus("删除失败：" + err, true); return; }
            ReloadBank(v);
            AfterBankChange("删掉 " + n + " 条");
        }

        private void SearchFor(BankView v, string word)
        {
            if (string.IsNullOrEmpty(word)) return;
            foreach (ListViewItem it in v.List.Items)
                if (string.Equals(ItemWord(it), word, StringComparison.OrdinalIgnoreCase))
                {
                    it.Selected = true;
                    it.Focused = true;
                    it.EnsureVisible();
                    return;
                }
        }

        /// <summary>写完库的统一收尾：重灌内存镜像 + 清候选池 + 报状态。</summary>
        private void AfterBankChange(string what)
        {
            WordBank.Reload();
            try { _onWordBankChanged?.Invoke(); } catch { }
            SetStatus(what + " —— 已经生效，不用重启。", false);
        }

        private static void RevealFile(string path)
        {
            try
            {
                if (!File.Exists(path))
                {
                    InfoBox.Show("词库文件不存在", "路径：" + path);
                    return;
                }
                Process.Start(new ProcessStartInfo("explorer.exe", "/select,\"" + path + "\"")
                { UseShellExecute = true });
            }
            catch { }
        }

        // ==================================================================
        // 保存 / 恢复默认
        // ==================================================================

        private void SaveAll()
        {
            // ★整页改动攒成**一个批次**：只读一次 ini、只写一次、只 Load 一次。
            //   逐项 Settings.Set 是改 20 项就把整张 ini 重写 20 遍（OneDrive 目录下
            //   点一次「保存」要卡一下），中途失败还会留下半新半旧的配置。
            var edits = new List<Settings.IniEdit>();
            var pending = new List<KeyValuePair<Row, string>>();   // Row -> 要记进 Original 的值
            foreach (var r in _rows)
            {
                string now;
                try { now = r.Read(); } catch { continue; }
                bool atDefault = string.Equals(now, r.Def, StringComparison.Ordinal);
                if (string.Equals(now, r.Original ?? r.Def, StringComparison.Ordinal) &&
                    r.Original != null)
                    continue;                                  // 没动过
                if (r.Original == null && atDefault)
                    continue;                                  // 仍然是默认值，别往 ini 里塞
                // 改回默认值 = 把那一行重新注释掉（模板里的中文说明和默认值都留着），
                // 不然来回点几次就会在 ini 里攒下一堆 `; NO_XXX = 0` 这样的活行。
                string target = atDefault ? null : now;
                edits.Add(target == null
                    ? new Settings.IniEdit(r.Key, null, r.Def)
                    : new Settings.IniEdit(r.Key, target, null));
                pending.Add(new KeyValuePair<Row, string>(r, target));
            }

            if (edits.Count > 0 && !Settings.ApplyBatch(edits))
            {
                SetStatus("写 settings.ini 失败：" + Settings.LastError() +
                          "（这一页一项都没改，原文件未动）", true);
                return;
            }

            int n = 0;
            foreach (var p in pending) { p.Key.Original = p.Value; n++; }

            try { _onSaved?.Invoke(); } catch { }
            SetStatus(n == 0 ? "没有改动，settings.ini 原样未动。" : "已保存 " + n + " 项，立刻生效。", false);
        }

        private void ResetDefaults()
        {
            if (InfoBox.Confirm("把这一页能调的项全部恢复成默认值？\r\n\r\n" +
                    "做法是把 settings.ini 里那几行重新注释掉（模板本身就是「注释掉 = 默认」），" +
                    "行上面的中文说明会留着。", "恢复默认") != DialogResult.OK) return;

            int n = 0, already = 0;
            var edits = new List<Settings.IniEdit>();
            foreach (var r in _rows)
            {
                // 只处理"ini 里真的写过"的项：没写过的本来就是默认值，
                // 再去写一条注释行只会把 ini 越堆越长。
                if (Settings.IniValue(r.Key) == null) { r.Write(r.Def); already++; continue; }
                edits.Add(new Settings.IniEdit(r.Key, null, r.Def));
            }
            if (edits.Count > 0 && !Settings.ApplyBatch(edits))
            {
                SetStatus("恢复默认失败：" + Settings.LastError(), true);
                return;
            }
            foreach (var e in edits)
            {
                var r = _rows.FirstOrDefault(x => x.Key == e.Key);
                if (r == null) continue;
                r.Write(r.Def);
                r.Original = null;
                n++;
            }
            try { _onSaved?.Invoke(); } catch { }
            // ★"本来就等于默认值"的项也要说清楚 —— 一律 continue 不计入的话，
            //   用户看到"已把 3 项恢复默认"，会以为其余十几项没被处理。
            SetStatus("已把 " + n + " 项恢复成默认值（settings.ini 里那几行已注释掉）" +
                      (already > 0 ? "；另外 " + already + " 项本来就是默认值，未改动。" : "。"), false);
        }

        private void SetStatus(string text, bool error)
        {
            if (_status == null) return;
            _status.Text = text;
            _status.ForeColor = error ? UiTheme.Err : UiTheme.Ok;
        }

        /// <summary>把页面套进一个 Fill 容器里（TableLayoutPanel 直接当页用会丢失滚动条）。</summary>
        private static Panel Wrap(TableLayoutPanel page)
        {
            var p = new Panel { Dock = DockStyle.Fill, BackColor = UiTheme.Body, Visible = false };
            p.Controls.Add(page);
            return p;
        }
    }
}
