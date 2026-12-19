#nullable enable
using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Media3D;

namespace QuickBox.Services
{
    /// <summary>
    /// 无边框窗口的拖动：在没有控件的区域按住左键即可拖窗口。
    /// 注意：窗口 AllowsTransparency=True 时是分层窗口，Alpha=0 的像素不接收鼠标，
    /// 所以根容器要放一层 Alpha=1 的近乎透明背景（#01000000），否则顶边/边角会点不到。
    /// </summary>
    public static class DragHelper
    {
        public static void Enable(Window window, UIElement surface)
            => surface.PreviewMouseLeftButtonDown += (_, e) => Handle(window, e);

        /// <summary>供 XAML 事件直接调用。</summary>
        public static void Handle(Window window, MouseButtonEventArgs e)
        {
            if (e.ChangedButton != MouseButton.Left) return;
            if (IsInteractive(e.OriginalSource as DependencyObject)) return;
            try { window.DragMove(); } catch { }
        }

        private static bool IsInteractive(DependencyObject? node)
        {
            while (node != null)
            {
                // 卡片、按钮、输入框、滚动条：交给控件自己处理，不拖窗口
                if (node is ListBoxItem || node is ButtonBase || node is TextBoxBase
                    || node is ScrollBar || node is Thumb || node is MenuBase)
                    return true;

                node = node is Visual or Visual3D
                    ? VisualTreeHelper.GetParent(node)
                    : LogicalTreeHelper.GetParent(node);
            }
            return false;
        }
    }
}
