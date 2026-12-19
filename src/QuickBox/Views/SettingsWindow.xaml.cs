#nullable enable
using System;
using System.Diagnostics;
using System.Windows;
using System.Windows.Input;
using QuickBox.Models;
using QuickBox.Services;
using VbeComplete;

namespace QuickBox.Views
{
    public partial class SettingsWindow : Window
    {
        public bool HideOnBlur { get; private set; }

        public SettingsWindow(AppSettings settings)
        {
            InitializeComponent();

            HideOnBlur = settings.HideOnBlur;
            HideOnBlurCheck.IsChecked = settings.HideOnBlur;
            AutoStartCheck.IsChecked = AutoStart.IsRegistered(out _);
            IconsPathText.Text = AppPaths.IconsDir;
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
        }

        private void OpenIcons_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                AppPaths.EnsureDirs();
                Process.Start("explorer.exe", "\"" + AppPaths.IconsDir + "\"");
            }
            catch (Exception ex) { AppPaths.Log("打开图标库失败: " + ex.Message); }
        }

        private void Save_Click(object sender, RoutedEventArgs e)
        {
            var wantAutoStart = AutoStartCheck.IsChecked == true;
            if (!AutoStart.SetEnabled(wantAutoStart))
            {
                MessageBox.Show(this, "写入开机启动项失败（注册表可能被安全软件拦截）。", "快捷收纳盒",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }

            HideOnBlur = HideOnBlurCheck.IsChecked == true;
            DialogResult = true;
        }

        private void Cancel_Click(object sender, RoutedEventArgs e) => DialogResult = false;

        private void Exit_Click(object sender, RoutedEventArgs e)
        {
            try { QuickBoxHost.ExitRequested?.Invoke(); } catch { }
        }
    }
}
