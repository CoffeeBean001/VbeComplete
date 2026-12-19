#nullable enable
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using Microsoft.Win32;
using QuickBox.Services;

namespace QuickBox.Views
{
    public partial class IconPickerWindow : Window
    {
        private readonly ObservableCollection<IconEntry> _entries = new();
        private readonly ICollectionView _view;
        private string _filter = string.Empty;
        private bool _loadedOnce;

        public string? SelectedFile { get; private set; }

        public IconPickerWindow(string? currentIcon)
        {
            InitializeComponent();

            _view = CollectionViewSource.GetDefaultView(_entries);
            _view.Filter = o => o is IconEntry entry &&
                                (_filter.Length == 0 ||
                                 entry.Name.Contains(_filter, StringComparison.OrdinalIgnoreCase));
            IconList.ItemsSource = _view;

            var currentFull = currentIcon == null ? null : AppPaths.Resolve(currentIcon);

            Loaded += (_, _) =>
            {
                if (_loadedOnce) return;
                _loadedOnce = true;
                LoadIcons();

                if (currentFull != null)
                {
                    var match = _entries.FirstOrDefault(e =>
                        string.Equals(e.Path, currentFull, StringComparison.OrdinalIgnoreCase));
                    if (match != null)
                    {
                        IconList.SelectedItem = match;
                        IconList.ScrollIntoView(match);
                    }
                }

                SearchBox.Focus();
            };
        }

        private void LoadIcons()
        {
            _entries.Clear();
            try
            {
                AppPaths.EnsureDirs();
                if (!Directory.Exists(AppPaths.IconsDir))
                {
                    EmptyLabel.Visibility = Visibility.Visible;
                    CountLabel.Text = "共 0 个图标";
                    return;
                }

                var files = Directory.EnumerateFiles(AppPaths.IconsDir)
                    .Where(IconService.IsSupportedImage)
                    .OrderBy(f => Path.GetFileName(f), StringComparer.OrdinalIgnoreCase)
                    .ToList();

                foreach (var file in files)
                {
                    var image = SafeLoad(file);
                    if (image == null) continue;
                    _entries.Add(new IconEntry
                    {
                        Path = file,
                        Name = Path.GetFileNameWithoutExtension(file),
                        Image = image
                    });
                }

                CountLabel.Text = $"共 {_entries.Count} 个图标";
                EmptyLabel.Visibility = _entries.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            }
            catch (Exception ex)
            {
                AppPaths.Log("加载图标库失败: " + ex.Message);
            }
        }

        private static BitmapImage? SafeLoad(string file)
        {
            try
            {
                var bmp = new BitmapImage();
                bmp.BeginInit();
                bmp.CacheOption = BitmapCacheOption.OnLoad;
                bmp.CreateOptions = BitmapCreateOptions.IgnoreImageCache;
                bmp.DecodePixelWidth = 72;
                bmp.UriSource = new Uri(file, UriKind.Absolute);
                bmp.EndInit();
                bmp.Freeze();
                return bmp;
            }
            catch { return null; }
        }

        private void SearchBox_TextChanged(object sender, System.Windows.Controls.TextChangedEventArgs e)
        {
            _filter = SearchBox.Text.Trim();
            _view.Refresh();
        }

        private void Root_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
            => DragHelper.Handle(this, e);

        private void Window_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape)
            {
                DialogResult = false;
                e.Handled = true;
            }
            else if (e.Key == Key.Enter && IconList.SelectedItem is IconEntry entry)
            {
                SelectedFile = entry.Path;
                DialogResult = true;
                e.Handled = true;
            }
        }

        private void IconList_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (IconList.SelectedItem is IconEntry entry)
            {
                SelectedFile = entry.Path;
                DialogResult = true;
            }
        }

        private void OpenFolder_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                AppPaths.EnsureDirs();
                Process.Start("explorer.exe", "\"" + AppPaths.IconsDir + "\"");
            }
            catch (Exception ex) { AppPaths.Log("打开图标库失败: " + ex.Message); }
        }

        private void Browse_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFileDialog
            {
                Title = "选择图标图片",
                Filter = "图片 (*.png;*.jpg;*.jpeg;*.ico;*.bmp)|*.png;*.jpg;*.jpeg;*.ico;*.bmp|程序 (*.exe;*.dll)|*.exe;*.dll|所有文件 (*.*)|*.*"
            };
            if (dialog.ShowDialog(this) == true)
            {
                SelectedFile = dialog.FileName;
                DialogResult = true;
            }
        }

        private void Apply_Click(object sender, RoutedEventArgs e)
        {
            if (IconList.SelectedItem is IconEntry entry)
            {
                SelectedFile = entry.Path;
                DialogResult = true;
                return;
            }
            MessageBox.Show(this, "先选一个图标吧。", "图标库", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void Cancel_Click(object sender, RoutedEventArgs e) => DialogResult = false;
    }

    public class IconEntry
    {
        public string Path { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public BitmapImage? Image { get; set; }
    }
}
