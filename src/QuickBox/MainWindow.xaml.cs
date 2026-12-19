#nullable enable
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media.Animation;
using System.Windows.Threading;
using Microsoft.Win32;
using QuickBox.Models;
using QuickBox.Services;
using QuickBox.Views;

namespace QuickBox
{
    public partial class MainWindow : Window
    {
        private AppData _data;
        private readonly ObservableCollection<ShortcutItem> _items;
        private readonly ICollectionView _view;

        private string _filter = string.Empty;
        private bool _dialogOpen;
        private bool _positionRestored;
        private bool _hotkeyFailed;
        private bool _exiting;
        private DispatcherTimer? _toastTimer;
        private DispatcherTimer? _trimTimer;

        public MainWindow(AppData data, bool hotkeyFailed = false)
        {
            InitializeComponent();

            _data = data;
            _hotkeyFailed = hotkeyFailed;
            _items = new ObservableCollection<ShortcutItem>(data.Items);
            foreach (var item in _items)
                item.IconSource = IconService.LoadBitmap(item.Icon) ?? IconService.DefaultIcon(item.Kind);

            _view = CollectionViewSource.GetDefaultView(_items);
            _view.Filter = FilterItem;
            ItemsList.ItemsSource = _view;

            LogoImage.Source = IconService.LoadBitmap("app.png", 128);
            EmptyImage.Source = IconService.LoadBitmap("icons/inbox.png", 128)
                                ?? IconService.LoadBitmap("app.png", 128);

            Loaded += OnLoaded;
            Deactivated += OnDeactivated;
            Closing += OnClosing;
            Closed += OnClosed;
        }

        /// <summary>Ctrl+M 被别的程序占用时，在窗口底部提示一次。</summary>
        internal void ShowHotkeyFailedHint()
        {
            if (_hotkeyFailed)
                ShowToast("快捷键 Ctrl+M 已被别的程序占用，收纳盒暂时打不开");
        }

        #region 显示 / 隐藏

        public void ShowFirstTime()
        {
            Show();
            RestorePosition();
            Activate();
            RefreshUi();
            Dispatcher.BeginInvoke(new Action(() =>
            {
                SearchBox.Focus();
                if (_hotkeyFailed) ShowToast("快捷键 Ctrl+M 被占用，注册失败");
            }), DispatcherPriority.ApplicationIdle);
        }

        public void Toggle()
        {
            if (IsVisible) HideToBackground();
            else ShowFromBackground();
        }

        public void ShowFromBackground()
        {
            if (!IsVisible)
            {
                RestorePosition();
                Show();
            }

            Topmost = true;
            Activate();
            try { Focus(); } catch { }

            PlayShowAnimation();
            SearchBox.Text = string.Empty;
            _filter = string.Empty;
            _view.Refresh();
            RefreshUi();
            Dispatcher.BeginInvoke(new Action(() =>
            {
                SearchBox.Focus();
                SearchBox.SelectAll();
            }), DispatcherPriority.Input);
        }

        public void HideToBackground()
        {
            if (!IsVisible) return;
            SavePosition();
            Hide();
            ScheduleMemoryTrim();
        }

        /// <summary>隐藏后稍等一下再回收工作集，避免刚收起来就把页面又换回来。</summary>
        private void ScheduleMemoryTrim()
        {
            _trimTimer?.Stop();
            _trimTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(1200) };
            _trimTimer.Tick += (_, _) =>
            {
                _trimTimer!.Stop();
                if (!IsVisible) MemoryTrim.Trim();
            };
            _trimTimer.Start();
        }

        private void PlayShowAnimation()
        {
            var tt = new System.Windows.Media.TranslateTransform(0, 12);
            Shell.RenderTransform = tt;

            var ease = new CubicEase { EasingMode = EasingMode.EaseOut };
            Shell.BeginAnimation(OpacityProperty,
                new DoubleAnimation(0, 1, TimeSpan.FromMilliseconds(130)) { EasingFunction = ease });
            tt.BeginAnimation(System.Windows.Media.TranslateTransform.YProperty,
                new DoubleAnimation(12, 0, TimeSpan.FromMilliseconds(160)) { EasingFunction = ease });
        }

        private void OnLoaded(object sender, RoutedEventArgs e)
        {
            if (!_positionRestored)
            {
                _positionRestored = true;
                RestorePosition();
            }
            RefreshUi();
        }

        private void OnDeactivated(object? sender, EventArgs e)
        {
            if (_dialogOpen) return;
            if (IsVisible && _data.Settings.HideOnBlur) HideToBackground();
        }

        private void OnClosing(object? sender, CancelEventArgs e)
        {
            if (_exiting) return;      // 真正退出
            e.Cancel = true;           // 关闭按钮 = 隐藏，退出走设置里的「退出程序」
            HideToBackground();
        }

        /// <summary>允许本次真正关闭（退出程序时调用）。</summary>
        public void AllowExit()
        {
            _exiting = true;
            SavePosition();
        }

        private void OnClosed(object? sender, EventArgs e)
        {
        }

        private void RestorePosition()
        {
            if (_data.Settings.LastX is not double x || _data.Settings.LastY is not double y)
            {
                Left = (SystemParameters.PrimaryScreenWidth - Width) / 2;
                Top = (SystemParameters.PrimaryScreenHeight - Height) / 2;
            }
            else
            {
                Left = x;
                Top = y;
            }
            ClampToScreen();
        }

        private void ClampToScreen()
        {
            var virtualLeft = SystemParameters.VirtualScreenLeft;
            var virtualTop = SystemParameters.VirtualScreenTop;
            var virtualWidth = SystemParameters.VirtualScreenWidth;
            var virtualHeight = SystemParameters.VirtualScreenHeight;

            if (double.IsNaN(Left) || Left < virtualLeft) Left = virtualLeft + 40;
            if (double.IsNaN(Top) || Top < virtualTop) Top = virtualTop + 40;
            if (Left + Width > virtualLeft + virtualWidth) Left = virtualLeft + virtualWidth - Width - 40;
            if (Top + Height > virtualTop + virtualHeight) Top = virtualTop + virtualHeight - Height - 40;
        }

        private void SavePosition()
        {
            if (double.IsNaN(Left) || double.IsNaN(Top)) return;
            _data.Settings.LastX = Left;
            _data.Settings.LastY = Top;
            Save();
        }

        #endregion

        #region 界面刷新

        private bool FilterItem(object obj)
        {
            if (obj is not ShortcutItem item) return false;
            if (_filter.Length == 0) return true;
            return item.Name.Contains(_filter, StringComparison.OrdinalIgnoreCase)
                   || item.Target.Contains(_filter, StringComparison.OrdinalIgnoreCase);
        }

        private void RefreshUi()
        {
            SearchHint.Visibility = SearchBox.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
            EmptyState.Visibility = _items.Count == 0 ? Visibility.Visible : Visibility.Collapsed;

            CountText.Text = _items.Count == 0
                ? "空空如也"
                : (_filter.Length > 0
                    ? $"共 {_items.Count} 个项目 · 匹配 {_view.Cast<object>().Count()} 个"
                    : $"共 {_items.Count} 个项目");
        }

        /// <summary>主界面「快捷收纳盒」板块改了 data.json 后调用：重读数据并刷新卡片。</summary>
        public void ReloadFromStore()
        {
            var data = Store.Load();
            _data = data;
            _items.Clear();
            foreach (var item in data.Items)
            {
                item.IconSource = IconService.LoadBitmap(item.Icon) ?? IconService.DefaultIcon(item.Kind);
                _items.Add(item);
            }
            _view.Refresh();
            RefreshUi();
        }

        private void SearchBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            _filter = SearchBox.Text.Trim();
            _view.Refresh();
            RefreshUi();
            if (_filter.Length > 0) ItemsList.SelectedIndex = _view.IsEmpty ? -1 : 0;
        }

        internal void ShowToast(string message)
        {
            ToastText.Text = message;
            Toast.Visibility = Visibility.Visible;
            Toast.BeginAnimation(OpacityProperty,
                new DoubleAnimation(0, 1, TimeSpan.FromMilliseconds(120)));

            _toastTimer?.Stop();
            _toastTimer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(2.6) };
            _toastTimer.Tick += (_, _) =>
            {
                _toastTimer!.Stop();
                var fade = new DoubleAnimation(1, 0, TimeSpan.FromMilliseconds(220));
                fade.Completed += (_, _) => Toast.Visibility = Visibility.Collapsed;
                Toast.BeginAnimation(OpacityProperty, fade);
            };
            _toastTimer.Start();
        }

        #endregion

        #region 增删改

        private void Save()
        {
            _data.Items = _items.ToList();
            Store.Save(_data);
        }

        private void AddPaths(IEnumerable<string> paths)
        {
            var added = 0;
            foreach (var raw in paths)
            {
                var path = raw?.Trim();
                if (string.IsNullOrEmpty(path)) continue;
                if (!File.Exists(path) && !Directory.Exists(path)) continue;
                if (_items.Any(i => string.Equals(i.Target, path, StringComparison.OrdinalIgnoreCase)))
                {
                    ShowToast("已经在收纳里了：" + Path.GetFileName(path));
                    continue;
                }

                var kind = Directory.Exists(path)
                    ? ItemKind.Folder
                    : (IsAppLike(path) ? ItemKind.App : ItemKind.File);

                var name = SuggestName(path, kind);
                if (string.IsNullOrWhiteSpace(name)) name = path;

                var icon = IconService.CreateFromTarget(path);
                var item = new ShortcutItem
                {
                    Name = name,
                    Target = path,
                    Kind = kind,
                    Icon = icon
                };
                item.IconSource = IconService.LoadBitmap(icon) ?? IconService.DefaultIcon(kind);
                _items.Add(item);
                added++;
            }

            if (added > 0)
            {
                Save();
                RefreshUi();
                ShowToast($"已收纳 {added} 个项目");
            }
        }

        /// <summary>尽量给一个好认的名字：文件夹用资源管理器显示名，程序用文件描述，其余用文件名。</summary>
        private static string SuggestName(string path, ItemKind kind)
        {
            if (kind == ItemKind.Folder)
            {
                var display = ShellIcon.GetDisplayName(path);
                if (!string.IsNullOrWhiteSpace(display)) return display!.Trim();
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

        private static bool IsAppLike(string path)        {
            var ext = Path.GetExtension(path).ToLowerInvariant();
            return ext is ".exe" or ".lnk" or ".bat" or ".cmd" or ".msi" or ".url";
        }

        private void AddApp_Click()
        {
            var dialog = new OpenFileDialog
            {
                Title = "选择要收纳的应用程序",
                Filter = "程序 (*.exe;*.lnk;*.bat;*.cmd)|*.exe;*.lnk;*.bat;*.cmd|所有文件 (*.*)|*.*",
                Multiselect = true
            };
            if (dialog.ShowDialog(this) == true) AddPaths(dialog.FileNames);
        }

        private void AddFolder_Click()
        {
            var dialog = new OpenFolderDialog
            {
                Title = "选择要收纳的文件夹",
                Multiselect = true
            };
            if (dialog.ShowDialog(this) == true) AddPaths(dialog.FolderNames);
        }

        private void AddFile_Click()
        {
            var dialog = new OpenFileDialog
            {
                Title = "选择要收纳的文件",
                Filter = "所有文件 (*.*)|*.*",
                Multiselect = true
            };
            if (dialog.ShowDialog(this) == true) AddPaths(dialog.FileNames);
        }

        private void Remove(ShortcutItem item)
        {
            _items.Remove(item);
            Save();
            RefreshUi();
            ShowToast("已从收纳中移除（原文件未删除）");
        }

        #endregion

        #region 打开

        private void OpenItem(ShortcutItem item)
        {
            if (string.IsNullOrWhiteSpace(item.Target)) return;

            if (!File.Exists(item.Target) && !Directory.Exists(item.Target))
            {
                using (Modal())
                {
                    var result = MessageBox.Show(this,
                        $"找不到目标：\n{item.Target}\n\n是否把它从收纳中移除？", "快捷收纳盒",
                        MessageBoxButton.YesNo, MessageBoxImage.Warning);
                    if (result == MessageBoxResult.Yes) Remove(item);
                }
                return;
            }

            try
            {
                var psi = new ProcessStartInfo
                {
                    FileName = item.Target,
                    UseShellExecute = true
                };
                if (!string.IsNullOrWhiteSpace(item.Arguments))
                    psi.Arguments = item.Arguments;
                if (item.Kind != ItemKind.Folder)
                {
                    var dir = Path.GetDirectoryName(item.Target);
                    if (!string.IsNullOrEmpty(dir)) psi.WorkingDirectory = dir;
                }

                Process.Start(psi);
                HideToBackground();
            }
            catch (Exception ex)
            {
                AppPaths.Log("打开失败: " + item.Target + " -> " + ex.Message);
                ShowToast("打开失败：" + ex.Message);
            }
        }

        private void RunAsAdmin(ShortcutItem item)
        {
            try
            {
                var psi = new ProcessStartInfo
                {
                    FileName = item.Target,
                    UseShellExecute = true,
                    Verb = "runas"
                };
                if (!string.IsNullOrWhiteSpace(item.Arguments)) psi.Arguments = item.Arguments;
                Process.Start(psi);
                HideToBackground();
            }
            catch (Exception ex)
            {
                ShowToast("无法以管理员身份运行：" + ex.Message);
            }
        }

        private void LocateItem(ShortcutItem item)
        {
            try
            {
                if (Directory.Exists(item.Target))
                    Process.Start("explorer.exe", "\"" + item.Target + "\"");
                else
                    Process.Start("explorer.exe", "/select,\"" + item.Target + "\"");
                HideToBackground();
            }
            catch (Exception ex)
            {
                ShowToast("打开位置失败：" + ex.Message);
            }
        }

        #endregion

        #region 窗口事件

        private IDisposable Modal() => new DialogScope(this);

        private sealed class DialogScope : IDisposable
        {
            private readonly MainWindow _owner;
            public DialogScope(MainWindow owner)
            {
                _owner = owner;
                _owner._dialogOpen = true;
            }
            public void Dispose()
            {
                _owner._dialogOpen = false;
                try { if (_owner.IsVisible) _owner.Activate(); } catch { }
            }
        }

        private void Root_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
            => DragHelper.Handle(this, e);

        private void Window_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape)
            {
                HideToBackground();
                e.Handled = true;
            }
            else if (e.Key == Key.F && Keyboard.Modifiers == ModifierKeys.Control)
            {
                SearchBox.Focus();
                SearchBox.SelectAll();
                e.Handled = true;
            }
        }

        private void ItemsList_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter && ItemsList.SelectedItem is ShortcutItem item)
            {
                OpenItem(item);
                e.Handled = true;
            }
            else if (e.Key == Key.Down && ItemsList.SelectedIndex < 0 && !_view.IsEmpty)
            {
                ItemsList.SelectedIndex = 0;
                e.Handled = true;
            }
        }

        private void Tile_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (sender is ListBoxItem { DataContext: ShortcutItem item })
            {
                e.Handled = true;
                OpenItem(item);
            }
        }

        private void Root_DragOver(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                e.Effects = DragDropEffects.Copy;
                DropHint.Visibility = Visibility.Visible;
            }
            else
            {
                e.Effects = DragDropEffects.None;
            }
            e.Handled = true;
        }

        private void Root_DragLeave(object sender, DragEventArgs e)
        {
            DropHint.Visibility = Visibility.Collapsed;
        }

        private void Root_Drop(object sender, DragEventArgs e)
        {
            DropHint.Visibility = Visibility.Collapsed;
            if (e.Data.GetData(DataFormats.FileDrop) is string[] files)
                AddPaths(files);
            e.Handled = true;
        }

        #endregion

        #region 顶栏按钮

        private void AddButton_Click(object sender, RoutedEventArgs e)
        {
            if (AddButton.ContextMenu == null) return;
            AddButton.ContextMenu.PlacementTarget = AddButton;
            AddButton.ContextMenu.Placement = PlacementMode.Bottom;
            AddButton.ContextMenu.IsOpen = true;
        }

        private void MenuAddApp_Click(object sender, RoutedEventArgs e)
        {
            using (Modal()) AddApp_Click();
        }

        private void MenuAddFolder_Click(object sender, RoutedEventArgs e)
        {
            using (Modal()) AddFolder_Click();
        }

        private void MenuAddFile_Click(object sender, RoutedEventArgs e)
        {
            using (Modal()) AddFile_Click();
        }

        private void MenuOpenIcons_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                AppPaths.EnsureDirs();
                Process.Start("explorer.exe", "\"" + AppPaths.IconsDir + "\"");
            }
            catch (Exception ex) { ShowToast("打开图标库失败：" + ex.Message); }
        }

        private void SettingsButton_Click(object sender, RoutedEventArgs e) => OpenSettings();

        public void OpenSettings()
        {
            using (Modal())
            {
                var window = new SettingsWindow(_data.Settings) { Owner = this };
                if (window.ShowDialog() == true)
                {
                    _data.Settings.HideOnBlur = window.HideOnBlur;
                    Save();
                    ShowToast("设置已保存");
                }
            }
        }

        private void HideButton_Click(object sender, RoutedEventArgs e) => HideToBackground();

        #endregion

        #region 卡片右键菜单

        private static ShortcutItem? ItemOf(object sender)
        {
            if (sender is MenuItem mi)
            {
                if (mi.DataContext is ShortcutItem item) return item;
                if (mi.Parent is ContextMenu cm && cm.PlacementTarget is FrameworkElement fe)
                    return fe.DataContext as ShortcutItem;
            }
            return null;
        }

        private void ItemMenu_Opened(object sender, RoutedEventArgs e)
        {
            _dialogOpen = true;
            if (sender is ContextMenu menu)
            {
                var item = (menu.PlacementTarget as FrameworkElement)?.DataContext as ShortcutItem;
                foreach (var obj in menu.Items)
                {
                    if (obj is MenuItem mi && (mi.Tag as string) == "admin")
                        mi.Visibility = item != null && item.Kind == ItemKind.App
                            ? Visibility.Visible
                            : Visibility.Collapsed;
                }
            }
        }

        private void ItemMenu_Closed(object sender, RoutedEventArgs e)
        {
            _dialogOpen = false;
        }

        private void MenuOpen_Click(object sender, RoutedEventArgs e)
        {
            if (ItemOf(sender) is { } item) OpenItem(item);
        }

        private void MenuRunAsAdmin_Click(object sender, RoutedEventArgs e)
        {
            if (ItemOf(sender) is { } item) RunAsAdmin(item);
        }

        private void MenuLocate_Click(object sender, RoutedEventArgs e)
        {
            if (ItemOf(sender) is { } item) LocateItem(item);
        }

        private void MenuChangeIcon_Click(object sender, RoutedEventArgs e)
        {
            if (ItemOf(sender) is not { } item) return;
            using (Modal())
            {
                var picker = new IconPickerWindow(item.Icon) { Owner = this };
                if (picker.ShowDialog() != true || string.IsNullOrEmpty(picker.SelectedFile)) return;

                var stored = IconService.StoreIcon(picker.SelectedFile!);
                if (stored == null)
                {
                    ShowToast("这个图标无法使用，换一个试试");
                    return;
                }

                item.Icon = stored;
                item.IconSource = IconService.LoadBitmap(stored) ?? IconService.DefaultIcon(item.Kind);
                Save();
                ShowToast("图标已更新");
            }
        }

        private void MenuExtractIcon_Click(object sender, RoutedEventArgs e)
        {
            if (ItemOf(sender) is not { } item) return;
            using (Modal())
            {
                var dialog = new OpenFileDialog
                {
                    Title = "选择要提取图标的文件",
                    Filter = "程序与图标 (*.exe;*.dll;*.lnk;*.ico)|*.exe;*.dll;*.lnk;*.ico|所有文件 (*.*)|*.*"
                };
                if (dialog.ShowDialog(this) != true) return;

                var stored = IconService.StoreIcon(dialog.FileName);
                if (stored == null)
                {
                    ShowToast("没能从这个文件里提取到图标");
                    return;
                }
                item.Icon = stored;
                item.IconSource = IconService.LoadBitmap(stored) ?? IconService.DefaultIcon(item.Kind);
                Save();
                ShowToast("图标已更新");
            }
        }

        private void MenuRename_Click(object sender, RoutedEventArgs e)
        {
            if (ItemOf(sender) is not { } item) return;
            using (Modal())
            {
                var dialog = new InputDialog("重命名", "显示名称", item.Name) { Owner = this };
                if (dialog.ShowDialog() != true) return;
                var name = dialog.Value.Trim();
                if (name.Length == 0) return;
                item.Name = name;
                Save();
            }
        }

        private void MenuArguments_Click(object sender, RoutedEventArgs e)
        {
            if (ItemOf(sender) is not { } item) return;
            using (Modal())
            {
                var dialog = new InputDialog("启动参数", "留空表示不带参数", item.Arguments ?? string.Empty) { Owner = this };
                if (dialog.ShowDialog() != true) return;
                item.Arguments = string.IsNullOrWhiteSpace(dialog.Value) ? null : dialog.Value.Trim();
                Save();
                ShowToast("启动参数已保存");
            }
        }

        private void MenuMoveUp_Click(object sender, RoutedEventArgs e)
        {
            if (ItemOf(sender) is not { } item) return;
            var index = _items.IndexOf(item);
            if (index <= 0) return;
            _items.Move(index, index - 1);
            Save();
            ItemsList.SelectedItem = item;
        }

        private void MenuMoveDown_Click(object sender, RoutedEventArgs e)
        {
            if (ItemOf(sender) is not { } item) return;
            var index = _items.IndexOf(item);
            if (index < 0 || index >= _items.Count - 1) return;
            _items.Move(index, index + 1);
            Save();
            ItemsList.SelectedItem = item;
        }

        private void MenuRemove_Click(object sender, RoutedEventArgs e)
        {
            if (ItemOf(sender) is { } item) Remove(item);
        }

        #endregion
    }
}
