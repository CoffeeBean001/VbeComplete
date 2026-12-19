// 主界面「快捷收纳盒」板块（SettingsForm 的 partial）：直接管理 %AppData%\QuickBox\data.json
// 里的收纳项。改动立即 Store.Save + 通知 QuickBoxHost.ReloadData()，不用点底栏的「保存」。
// 收纳盒本体（Ctrl+M 唤出的 WPF 小窗）仍保留原有卡片 / 右键菜单交互，两边改的是同一份数据。

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using QuickBox.Models;
using QuickBox.Services;

namespace VbeComplete
{
    internal sealed partial class SettingsForm
    {
        private AppData _qbData;
        private ListView _qbList;
        private ImageList _qbImages;
        private Label _qbStatus;
        private CheckBox _qbHideOnBlur;
        private Button _qbOpenBtn, _qbAddApp, _qbAddFolder, _qbAddFile;
        private Button _qbUp, _qbDown, _qbRename, _qbArgs, _qbIcon, _qbExtract, _qbRemove;
        private bool _qbSyncing;       // 程序性重建列表 / 回填勾选框
        private bool _qbModalOpen;     // 正在弹文件框 / 输入框：期间的 OnActivated 不要去重读库

        // ==================================================================
        // 页面
        // ==================================================================

        private Panel BuildQuickBoxPage()
        {
            var grid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 6,
                BackColor = UiTheme.Body,
                Padding = new Padding(20, 10, 20, 12),
                Margin = new Padding(0),
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));        // 说明
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));        // 添加 / 打开
            grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));   // 列表
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));        // 列表操作
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));        // 选项
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));        // 状态 / 路径

            var intro = UiTheme.Label(
                "常用软件 / 文件夹 / 文件都可以收进来。按 Ctrl+M 随时唤出收纳盒；下面的改动会立即保存，下次唤出即生效。",
                UiTheme.Muted, _descFont, true);
            intro.MaximumSize = new Size(680, 0);
            intro.Margin = new Padding(0, 2, 0, 10);
            grid.Controls.Add(intro, 0, 0);

            var toolbar = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill, AutoSize = true, WrapContents = true,
                BackColor = UiTheme.Body, Margin = new Padding(0, 0, 0, 6),
            };
            _qbOpenBtn = UiTheme.Primary("打开收纳盒 (Ctrl+M)");
            _qbOpenBtn.Size = new Size(176, 32);
            _qbOpenBtn.Margin = new Padding(0, 2, 14, 4);
            _qbOpenBtn.Click += (s, e) => { try { _onOpenQuickBox?.Invoke(); } catch { } };
            _qbAddApp = UiTheme.Plain("添加应用…", 98);
            _qbAddFolder = UiTheme.Plain("添加文件夹…", 110);
            _qbAddFile = UiTheme.Plain("添加文件…", 98);
            foreach (var b in new[] { _qbAddApp, _qbAddFolder, _qbAddFile })
            {
                b.Margin = new Padding(0, 2, 8, 4);
                toolbar.Controls.Add(b);
            }
            _qbAddApp.Click += QbAddApp_Click;
            _qbAddFolder.Click += QbAddFolder_Click;
            _qbAddFile.Click += QbAddFile_Click;
            toolbar.Controls.Add(_qbOpenBtn);
            toolbar.Controls.SetChildIndex(_qbOpenBtn, 0);
            grid.Controls.Add(toolbar, 0, 1);

            _qbImages = new ImageList
            {
                ColorDepth = ColorDepth.Depth32Bit,
                ImageSize = new Size(24, 24),
                TransparentColor = Color.Transparent,
            };
            _qbList = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                HideSelection = false,
                MultiSelect = false,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = UiTheme.Card,
                ForeColor = UiTheme.Text,
                Font = _uiFont,
                SmallImageList = _qbImages,
                Margin = new Padding(0),
            };
            _qbList.Columns.Add("名称", 168);
            _qbList.Columns.Add("类型", 62);
            _qbList.Columns.Add("目标", 236);
            _qbList.Columns.Add("启动参数", 96);
            _qbList.SelectedIndexChanged += (s, e) => UpdateQbButtons();
            _qbList.Resize += (s, e) => LayoutQbColumns();
            grid.Controls.Add(_qbList, 0, 2);

            var actions = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill, AutoSize = true, WrapContents = true,
                BackColor = UiTheme.Body, Margin = new Padding(0, 8, 0, 0),
            };
            _qbUp = UiTheme.Plain("上移", 62);
            _qbDown = UiTheme.Plain("下移", 62);
            _qbRename = UiTheme.Plain("重命名…", 88);
            _qbArgs = UiTheme.Plain("启动参数…", 96);
            _qbIcon = UiTheme.Plain("更换图标…", 98);
            _qbExtract = UiTheme.Plain("提取图标…", 98);
            _qbRemove = UiTheme.Plain("移除", 62);
            foreach (var b in new[] { _qbUp, _qbDown, _qbRename, _qbArgs, _qbIcon, _qbExtract, _qbRemove })
            {
                b.Margin = new Padding(0, 0, 6, 4);
                actions.Controls.Add(b);
            }
            _qbUp.Click += (s, e) => MoveQb(-1);
            _qbDown.Click += (s, e) => MoveQb(+1);
            _qbRename.Click += QbRename_Click;
            _qbArgs.Click += QbArgs_Click;
            _qbIcon.Click += QbIcon_Click;
            _qbExtract.Click += QbExtract_Click;
            _qbRemove.Click += QbRemove_Click;
            grid.Controls.Add(actions, 0, 3);

            var options = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill, AutoSize = true, WrapContents = true,
                BackColor = UiTheme.Body, Margin = new Padding(0, 4, 0, 0),
            };
            _qbHideOnBlur = UiTheme.Check("失去焦点时自动隐藏", true);
            _qbHideOnBlur.AutoSize = true;
            _qbHideOnBlur.Margin = new Padding(0, 3, 12, 0);
            _qbHideOnBlur.CheckedChanged += QbHideOnBlur_Changed;
            var hint = UiTheme.Label("开机自启跟随 VbeComplete 托盘的全局设置", UiTheme.Muted, _descFont);
            hint.Margin = new Padding(0, 7, 0, 0);
            options.Controls.Add(_qbHideOnBlur);
            options.Controls.Add(hint);
            grid.Controls.Add(options, 0, 4);

            _qbStatus = UiTheme.Label("", UiTheme.Muted, _descFont, true);
            _qbStatus.MaximumSize = new Size(680, 0);
            _qbStatus.Margin = new Padding(0, 8, 0, 0);
            grid.Controls.Add(_qbStatus, 0, 5);

            return grid;
        }

        private void LayoutQbColumns()
        {
            if (_qbList == null || _qbList.Columns.Count < 4) return;
            int fixedWidth = _qbList.Columns[0].Width + _qbList.Columns[1].Width + _qbList.Columns[3].Width;
            int target = Math.Max(140, _qbList.ClientSize.Width - fixedWidth - 6);
            _qbList.Columns[2].Width = target;
        }

        /// <summary>窗口重新激活时（例如刚从收纳盒小窗里加完东西回来）重读数据。</summary>
        protected override void OnActivated(EventArgs e)
        {
            base.OnActivated(e);
            if (_currentPage == QuickBoxPage && !_qbModalOpen && _qbList != null)
                LoadQuickBoxFromStore();
        }

        // ==================================================================
        // 读 / 写
        // ==================================================================

        private void LoadQuickBoxFromStore()
        {
            // 尽量保住当前选中项（窗口重新激活会重读数据，别让用户刚选的项丢掉）
            var sel = SelectedQbItem();
            var prevId = sel?.Id;
            _qbData = Store.Load();
            ShortcutItem reselect = null;
            if (!string.IsNullOrEmpty(prevId))
                reselect = _qbData.Items.FirstOrDefault(i => i.Id == prevId);
            RebuildQuickBoxList(reselect);
        }

        private void RebuildQuickBoxList(ShortcutItem select)
        {
            if (_qbList == null || _qbData == null) return;
            _qbSyncing = true;
            try
            {
                _qbList.BeginUpdate();
                _qbList.Items.Clear();
                _qbImages.Images.Clear();
                foreach (var item in _qbData.Items)
                {
                    _qbImages.Images.Add(LoadQbIcon(item, 24));
                    var row = new ListViewItem(item.Name ?? string.Empty, _qbImages.Images.Count - 1)
                    {
                        Tag = item,
                    };
                    row.SubItems.Add(item.Kind switch
                    {
                        ItemKind.App => "应用",
                        ItemKind.Folder => "文件夹",
                        _ => "文件",
                    });
                    row.SubItems.Add(item.Target ?? string.Empty);
                    row.SubItems.Add(item.Arguments ?? string.Empty);
                    _qbList.Items.Add(row);
                    if (ReferenceEquals(item, select))
                    {
                        row.Selected = true;
                        row.EnsureVisible();
                    }
                }
                _qbList.EndUpdate();

                _qbHideOnBlur.Checked = _qbData.Settings.HideOnBlur;
                UpdateQbButtons();
                SetQbSummary();
            }
            finally
            {
                _qbSyncing = false;
            }
        }

        private void SetQbSummary(string prefix = null)
        {
            if (_qbStatus == null || _qbData == null) return;
            string head = _qbData.Items.Count == 0
                ? "还没有收纳项，点上面的按钮添加应用 / 文件夹 / 文件。"
                : "共 " + _qbData.Items.Count + " 项";
            string text = head + " · 数据保存在：" + AppPaths.DataFile;
            if (!string.IsNullOrEmpty(prefix)) text = prefix + "  " + text;
            _qbStatus.Text = text;
        }

        private static Image LoadQbIcon(ShortcutItem item, int size)
        {
            string rel = item.Icon;
            if (string.IsNullOrWhiteSpace(rel))
            {
                rel = item.Kind switch
                {
                    ItemKind.Folder => "icons/folder.png",
                    ItemKind.App => "icons/window.png",
                    _ => "icons/file-earmark.png",
                };
            }
            try
            {
                var full = AppPaths.Resolve(rel);
                if (File.Exists(full))
                {
                    using (var fs = new FileStream(full, FileMode.Open, FileAccess.Read,
                               FileShare.ReadWrite | FileShare.Delete))
                    using (var src = Image.FromStream(fs))
                        return new Bitmap(src, new Size(size, size));
                }
            }
            catch { }
            try { return new Bitmap(SystemIcons.Application.ToBitmap(), new Size(size, size)); }
            catch { return new Bitmap(size, size); }
        }

        private ShortcutItem SelectedQbItem()
        {
            if (_qbList == null || _qbList.SelectedItems.Count == 0) return null;
            return _qbList.SelectedItems[0].Tag as ShortcutItem;
        }

        private void UpdateQbButtons()
        {
            if (_qbUp == null) return;
            var item = SelectedQbItem();
            int idx = item == null || _qbData == null ? -1 : _qbData.Items.IndexOf(item);
            int count = _qbData == null ? 0 : _qbData.Items.Count;
            bool has = item != null;
            _qbUp.Enabled = has && idx > 0;
            _qbDown.Enabled = has && idx >= 0 && idx < count - 1;
            foreach (var b in new[] { _qbRename, _qbArgs, _qbIcon, _qbExtract, _qbRemove })
                b.Enabled = has;
        }

        /// <summary>落盘 → 通知已建好的收纳盒窗口重读 → 重画列表并保持选中。</summary>
        private void CommitQuickBox(ShortcutItem select, string prefix = null)
        {
            Store.Save(_qbData);
            try { _onQuickBoxChanged?.Invoke(); } catch { }
            RebuildQuickBoxList(select);
            SetQbSummary(prefix);
        }

        // ==================================================================
        // 添加
        // ==================================================================

        private void QbAddApp_Click(object sender, EventArgs e)
        {
            using (var dlg = new OpenFileDialog
            {
                Title = "选择要收纳的应用程序",
                Filter = "程序 (*.exe;*.lnk;*.bat;*.cmd)|*.exe;*.lnk;*.bat;*.cmd|所有文件 (*.*)|*.*",
                Multiselect = true,
            })
            {
                if (dlg.ShowDialog(this) == DialogResult.OK) AddQbPaths(dlg.FileNames);
            }
        }

        private void QbAddFolder_Click(object sender, EventArgs e)
        {
            using (var dlg = new FolderBrowserDialog
            {
                Description = "选择要收纳的文件夹",
                ShowNewFolderButton = false,
            })
            {
                if (dlg.ShowDialog(this) == DialogResult.OK) AddQbPaths(new[] { dlg.SelectedPath });
            }
        }

        private void QbAddFile_Click(object sender, EventArgs e)
        {
            using (var dlg = new OpenFileDialog
            {
                Title = "选择要收纳的文件",
                Filter = "所有文件 (*.*)|*.*",
                Multiselect = true,
            })
            {
                if (dlg.ShowDialog(this) == DialogResult.OK) AddQbPaths(dlg.FileNames);
            }
        }

        private void AddQbPaths(IEnumerable<string> paths)
        {
            if (_qbData == null) return;
            int added = 0;
            ShortcutItem last = null;
            var duplicates = new List<string>();
            foreach (var raw in paths)
            {
                var path = raw == null ? null : raw.Trim();
                if (string.IsNullOrEmpty(path)) continue;
                if (!File.Exists(path) && !Directory.Exists(path)) continue;
                if (_qbData.Items.Any(i => string.Equals(i.Target, path, StringComparison.OrdinalIgnoreCase)))
                {
                    duplicates.Add(Path.GetFileName(path));
                    continue;
                }

                var kind = Directory.Exists(path)
                    ? ItemKind.Folder
                    : (IsAppLikeItem(path) ? ItemKind.App : ItemKind.File);
                var name = SuggestShortcutName(path, kind);
                if (string.IsNullOrWhiteSpace(name)) name = path;

                var item = new ShortcutItem
                {
                    Name = name,
                    Target = path,
                    Kind = kind,
                    Icon = IconService.CreateFromTarget(path),
                };
                _qbData.Items.Add(item);
                last = item;
                added++;
            }

            if (added > 0) CommitQuickBox(last, "已添加 " + added + " 项。");
            if (duplicates.Count > 0)
                InfoBox.Show("已经在收纳里了", string.Join("\r\n", duplicates));
        }

        private static bool IsAppLikeItem(string path)
        {
            var ext = Path.GetExtension(path).ToLowerInvariant();
            return ext is ".exe" or ".lnk" or ".bat" or ".cmd" or ".msi" or ".url";
        }

        private static string SuggestShortcutName(string path, ItemKind kind)
        {
            if (kind == ItemKind.Folder)
            {
                var display = ShellIcon.GetDisplayName(path);
                if (!string.IsNullOrWhiteSpace(display)) return display.Trim();
                return new DirectoryInfo(path).Name;
            }

            try
            {
                var desc = FileVersionInfo.GetVersionInfo(path).FileDescription;
                if (!string.IsNullOrWhiteSpace(desc))
                {
                    desc = desc.Trim();
                    if (desc.Length <= 12) return desc;
                }
            }
            catch { }

            var name = Path.GetFileNameWithoutExtension(path);
            return string.IsNullOrWhiteSpace(name) ? path : name;
        }

        // ==================================================================
        // 列表操作
        // ==================================================================

        private void MoveQb(int delta)
        {
            var item = SelectedQbItem();
            if (item == null || _qbData == null) return;
            int i = _qbData.Items.IndexOf(item);
            int j = i + delta;
            if (i < 0 || j < 0 || j >= _qbData.Items.Count) return;
            _qbData.Items.RemoveAt(i);
            _qbData.Items.Insert(j, item);
            CommitQuickBox(item, delta < 0 ? "已上移。" : "已下移。");
        }

        private void QbRename_Click(object sender, EventArgs e)
        {
            var item = SelectedQbItem();
            if (item == null) return;
            var text = QbPrompt("重命名", "显示名称", item.Name);
            if (text == null) return;
            text = text.Trim();
            if (text.Length == 0) return;
            item.Name = text;
            CommitQuickBox(item, "已重命名。");
        }

        private void QbArgs_Click(object sender, EventArgs e)
        {
            var item = SelectedQbItem();
            if (item == null) return;
            var text = QbPrompt("启动参数", "启动时附加的参数（留空表示不带参数）", item.Arguments ?? string.Empty);
            if (text == null) return;
            item.Arguments = string.IsNullOrWhiteSpace(text) ? null : text.Trim();
            CommitQuickBox(item, "已更新启动参数。");
        }

        private void QbIcon_Click(object sender, EventArgs e)
        {
            var item = SelectedQbItem();
            if (item == null) return;

            string picked = null;
            bool prev = _qbModalOpen;
            _qbModalOpen = true;
            try
            {
                using (var dlg = new QuickBoxIconPickerForm(item.Icon))
                {
                    if (dlg.ShowDialog(this) == DialogResult.OK) picked = dlg.SelectedFile;
                }
            }
            finally { _qbModalOpen = prev; }

            if (string.IsNullOrEmpty(picked)) return;
            var stored = IconService.StoreIcon(picked);
            if (string.IsNullOrEmpty(stored))
            {
                InfoBox.Show("更换图标失败", "没能把这张图片用作图标。");
                return;
            }
            item.Icon = stored;
            CommitQuickBox(item, "已更换图标。");
        }

        private void QbExtract_Click(object sender, EventArgs e)
        {
            var item = SelectedQbItem();
            if (item == null) return;

            string file = null;
            bool prev = _qbModalOpen;
            _qbModalOpen = true;
            try
            {
                using (var dlg = new OpenFileDialog
                {
                    Title = "选择要提取图标的程序或图片",
                    Filter = "程序或图片 (*.exe;*.dll;*.ico;*.png;*.jpg;*.jpeg;*.bmp)|*.exe;*.dll;*.ico;*.png;*.jpg;*.jpeg;*.bmp|所有文件 (*.*)|*.*",
                })
                {
                    if (dlg.ShowDialog(this) == DialogResult.OK) file = dlg.FileName;
                }
            }
            finally { _qbModalOpen = prev; }

            if (string.IsNullOrEmpty(file)) return;
            var stored = IconService.StoreIcon(file);
            if (string.IsNullOrEmpty(stored))
            {
                InfoBox.Show("提取图标失败", "没能从这个文件里提取到图标。");
                return;
            }
            item.Icon = stored;
            CommitQuickBox(item, "已提取并更换图标。");
        }

        private void QbRemove_Click(object sender, EventArgs e)
        {
            var item = SelectedQbItem();
            if (item == null || _qbData == null) return;

            bool prev = _qbModalOpen;
            _qbModalOpen = true;
            DialogResult ok;
            try
            {
                ok = InfoBox.Confirm(
                    "确定把「" + item.Name + "」从收纳盒移除吗？\r\n\r\n只删除收纳项，不会删除它指向的文件。",
                    "移除收纳项");
            }
            finally { _qbModalOpen = prev; }
            if (ok != DialogResult.OK) return;

            int idx = _qbData.Items.IndexOf(item);
            _qbData.Items.Remove(item);
            var next = _qbData.Items.Count == 0
                ? null
                : _qbData.Items[Math.Min(Math.Max(idx, 0), _qbData.Items.Count - 1)];
            CommitQuickBox(next, "已移除，指向的文件未删除。");
        }

        private void QbHideOnBlur_Changed(object sender, EventArgs e)
        {
            if (_qbSyncing || _qbData == null) return;
            _qbData.Settings.HideOnBlur = _qbHideOnBlur.Checked;
            Store.Save(_qbData);
            try { _onQuickBoxChanged?.Invoke(); } catch { }
            SetQbSummary(_qbHideOnBlur.Checked ? "已开启「失去焦点时自动隐藏」。" : "已关闭「失去焦点时自动隐藏」。");
        }

        // ==================================================================
        // 小工具
        // ==================================================================

        private string QbPrompt(string title, string label, string initial)
        {
            bool prev = _qbModalOpen;
            _qbModalOpen = true;
            try { return PromptText(title, label, initial); }
            finally { _qbModalOpen = prev; }
        }

        private string PromptText(string title, string label, string initial)
        {
            using (var form = new Form
            {
                Text = title,
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                ShowInTaskbar = false,
                BackColor = UiTheme.Body,
                Font = _uiFont,
                ClientSize = new Size(430, 152),
            })
            {
                var lb = UiTheme.Label(label, UiTheme.Text, _uiFont);
                lb.AutoSize = true;
                lb.MaximumSize = new Size(394, 0);
                lb.Location = new Point(18, 16);
                var tb = new TextBox
                {
                    Text = initial ?? string.Empty,
                    Location = new Point(18, 50),
                    Width = 394,
                    BorderStyle = BorderStyle.FixedSingle,
                    BackColor = UiTheme.Card,
                    ForeColor = UiTheme.Text,
                };
                var ok = UiTheme.Primary("确定");
                ok.Size = new Size(86, 30);
                ok.Location = new Point(230, 104);
                var cancel = UiTheme.Plain("取消", 86);
                cancel.Size = new Size(86, 30);
                cancel.Location = new Point(326, 104);
                cancel.DialogResult = DialogResult.Cancel;
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                string result = null;
                ok.Click += (s, e) => { result = tb.Text; form.DialogResult = DialogResult.OK; };
                form.Controls.AddRange(new Control[] { lb, tb, ok, cancel });
                form.Shown += (s, e) => { tb.Focus(); tb.SelectAll(); };

                InfoBox.ModalOpen = true;
                try
                {
                    return form.ShowDialog(this) == DialogResult.OK ? result : null;
                }
                finally { InfoBox.ModalOpen = false; }
            }
        }
    }
}
