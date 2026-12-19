// 主界面「更换图标…」用的 WinForms 图标选择框：列出 exe 旁边 icons\ 里的图片，
// 支持搜索、双击直接选中，也可以打开图标库文件夹往里丢自己的图片。
// 和收纳盒小窗里的 WPF 图标库读的是同一个目录、同一套 IconService。

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using QuickBox.Services;

namespace VbeComplete
{
    internal sealed class QuickBoxIconPickerForm : Form
    {
        private sealed class IconRow
        {
            public string File;
            public string Name;
            public int ImageIndex;
        }

        private readonly TextBox _search;
        private readonly ListView _list;
        private readonly ImageList _images;
        private readonly Label _count;
        private readonly List<IconRow> _all = new List<IconRow>();
        private readonly Font _uiFont;
        private readonly Font _descFont;
        private string _filter = string.Empty;

        public string SelectedFile { get; private set; }

        public QuickBoxIconPickerForm(string currentIcon)
        {
            Text = "更换图标";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            BackColor = UiTheme.Body;
            ClientSize = new Size(760, 560);
            MinimumSize = new Size(560, 420);
            KeyPreview = true;
            _uiFont = new Font("Microsoft YaHei UI", 9f);
            _descFont = new Font("Microsoft YaHei UI", 8.25f);
            Font = _uiFont;

            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = UiTheme.Body,
                Padding = new Padding(14, 12, 14, 12),
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var top = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                WrapContents = true,
                BackColor = UiTheme.Body,
                Margin = new Padding(0, 0, 0, 6),
            };
            var searchLabel = UiTheme.Label("搜索", UiTheme.Muted, _descFont);
            searchLabel.Margin = new Padding(0, 9, 6, 0);
            _search = new TextBox
            {
                Width = 200,
                PlaceholderText = "图标名称…",
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = UiTheme.Card,
                ForeColor = UiTheme.Text,
                Margin = new Padding(0, 4, 12, 4),
            };
            _count = UiTheme.Label("共 0 个图标", UiTheme.Muted, _descFont);
            _count.Margin = new Padding(0, 9, 12, 0);
            var openFolder = UiTheme.Plain("打开图标库文件夹", 136);
            openFolder.Margin = new Padding(0, 2, 8, 4);
            openFolder.Click += (s, e) =>
            {
                try
                {
                    AppPaths.EnsureDirs();
                    Process.Start("explorer.exe", "\"" + AppPaths.IconsDir + "\"");
                }
                catch (Exception ex) { AppPaths.Log("打开图标库失败: " + ex.Message); }
            };
            var refresh = UiTheme.Plain("刷新", 62);
            refresh.Margin = new Padding(0, 2, 0, 4);
            refresh.Click += (s, e) => Reload(currentIcon);
            top.Controls.Add(searchLabel);
            top.Controls.Add(_search);
            top.Controls.Add(_count);
            top.Controls.Add(openFolder);
            top.Controls.Add(refresh);
            root.Controls.Add(top, 0, 0);

            _images = new ImageList
            {
                ColorDepth = ColorDepth.Depth32Bit,
                ImageSize = new Size(56, 56),
                TransparentColor = Color.Transparent,
            };
            _list = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.LargeIcon,
                LargeImageList = _images,
                MultiSelect = false,
                HideSelection = false,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = UiTheme.Card,
                ForeColor = UiTheme.Text,
                Font = _uiFont,
                Margin = new Padding(0),
            };
            _list.DoubleClick += (s, e) => Accept();
            _list.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) { Accept(); e.Handled = true; }
            };
            root.Controls.Add(_list, 0, 1);

            var bottom = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                AutoSize = true,
                BackColor = UiTheme.Body,
                Margin = new Padding(0, 8, 0, 0),
            };
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var hint = UiTheme.Label("双击图标直接使用；自定义图片放进 icons 文件夹后点「刷新」",
                UiTheme.Muted, _descFont);
            hint.Anchor = AnchorStyles.Left;
            bottom.Controls.Add(hint, 0, 0);
            var btns = new FlowLayoutPanel
            {
                AutoSize = true,
                WrapContents = false,
                FlowDirection = FlowDirection.RightToLeft,
                BackColor = UiTheme.Body,
                Margin = new Padding(0),
            };
            var ok = UiTheme.Primary("使用此图标");
            ok.Size = new Size(108, 32);
            ok.Margin = new Padding(0, 0, 8, 0);
            ok.Click += (s, e) => Accept();
            var cancel = UiTheme.Plain("取消", 86);
            cancel.Size = new Size(86, 32);
            cancel.DialogResult = DialogResult.Cancel;
            btns.Controls.Add(ok);
            btns.Controls.Add(cancel);
            bottom.Controls.Add(btns, 1, 0);
            root.Controls.Add(bottom, 0, 2);

            Controls.Add(root);
            AcceptButton = ok;
            CancelButton = cancel;

            _search.TextChanged += (s, e) =>
            {
                _filter = _search.Text.Trim();
                FilterList();
            };

            Shown += (s, e) =>
            {
                Reload(currentIcon);
                _search.Focus();
            };
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _images?.Dispose();
                _uiFont?.Dispose();
                _descFont?.Dispose();
            }
            base.Dispose(disposing);
        }

        private void Reload(string currentIcon)
        {
            _all.Clear();
            _list.BeginUpdate();
            _list.Items.Clear();
            _images.Images.Clear();
            _list.EndUpdate();

            try
            {
                AppPaths.EnsureDirs();
                var files = Directory.EnumerateFiles(AppPaths.IconsDir)
                    .Where(IconService.IsSupportedImage)
                    .OrderBy(f => Path.GetFileName(f), StringComparer.OrdinalIgnoreCase)
                    .ToList();
                foreach (var file in files)
                {
                    var bmp = LoadIcon(file, 56);
                    if (bmp == null) continue;
                    _images.Images.Add(bmp);
                    _all.Add(new IconRow
                    {
                        File = file,
                        Name = Path.GetFileNameWithoutExtension(file),
                        ImageIndex = _images.Images.Count - 1,
                    });
                }
            }
            catch (Exception ex)
            {
                AppPaths.Log("加载图标库失败: " + ex.Message);
            }

            _count.Text = "共 " + _all.Count + " 个图标";
            FilterList();

            if (!string.IsNullOrWhiteSpace(currentIcon))
            {
                try
                {
                    var full = AppPaths.Resolve(currentIcon);
                    foreach (ListViewItem lvi in _list.Items)
                    {
                        var row = lvi.Tag as IconRow;
                        if (row == null) continue;
                        if (!string.Equals(row.File, full, StringComparison.OrdinalIgnoreCase)) continue;
                        lvi.Selected = true;
                        lvi.EnsureVisible();
                        break;
                    }
                }
                catch { }
            }
        }

        private void FilterList()
        {
            _list.BeginUpdate();
            _list.Items.Clear();
            foreach (var row in _all)
            {
                if (_filter.Length > 0 &&
                    row.Name.IndexOf(_filter, StringComparison.OrdinalIgnoreCase) < 0) continue;
                _list.Items.Add(new ListViewItem(row.Name, row.ImageIndex) { Tag = row });
            }
            _list.EndUpdate();
        }

        private static Bitmap LoadIcon(string file, int size)
        {
            try
            {
                using (var fs = new FileStream(file, FileMode.Open, FileAccess.Read,
                           FileShare.ReadWrite | FileShare.Delete))
                using (var src = Image.FromStream(fs))
                    return new Bitmap(src, new Size(size, size));
            }
            catch { return null; }
        }

        private void Accept()
        {
            if (_list.SelectedItems.Count == 0)
            {
                InfoBox.Show("更换图标", "先选一个图标吧。");
                return;
            }
            var row = _list.SelectedItems[0].Tag as IconRow;
            if (row == null) return;
            SelectedFile = row.File;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
