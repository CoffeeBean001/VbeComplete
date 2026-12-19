#nullable enable
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Text.Json.Serialization;
using System.Windows.Media.Imaging;

namespace QuickBox.Models
{
    public enum ItemKind
    {
        App,
        Folder,
        File
    }

    public class ShortcutItem : INotifyPropertyChanged
    {
        private string _name = string.Empty;
        private string? _icon;
        private BitmapImage? _iconSource;

        public string Id { get; set; } = Guid.NewGuid().ToString("N");

        public string Name
        {
            get => _name;
            set { if (_name != value) { _name = value; Raise(); } }
        }

        /// <summary>目标路径（exe / 文件夹 / 任意文件）</summary>
        public string Target { get; set; } = string.Empty;

        public string? Arguments { get; set; }

        public ItemKind Kind { get; set; } = ItemKind.File;

        /// <summary>图标路径（相对程序目录，或以 icons/ 开头）</summary>
        public string? Icon
        {
            get => _icon;
            set { if (_icon != value) { _icon = value; Raise(); } }
        }

        public string? Note { get; set; }

        /// <summary>界面上显示的位图。换图标后必须触发变更通知，卡片才会立刻重画。</summary>
        [JsonIgnore]
        public BitmapImage? IconSource
        {
            get => _iconSource;
            set { if (!ReferenceEquals(_iconSource, value)) { _iconSource = value; Raise(); } }
        }

        public event PropertyChangedEventHandler? PropertyChanged;

        public void Raise([CallerMemberName] string? name = null)
            => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
    }

    public class AppSettings
    {
        public bool HideOnBlur { get; set; } = true;
        public double? LastX { get; set; }
        public double? LastY { get; set; }
    }

    public class AppData
    {
        public List<ShortcutItem> Items { get; set; } = new();
        public AppSettings Settings { get; set; } = new();
    }
}
