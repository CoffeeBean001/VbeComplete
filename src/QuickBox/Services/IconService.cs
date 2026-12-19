#nullable enable
using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Media.Imaging;
using QuickBox.Models;

namespace QuickBox.Services
{
    /// <summary>
    /// 图标加载：全部来自磁盘（exe 旁边的 icons\ 图标库，或用户数据目录 data\icons\），
    /// 不再把 500 个内置图标打进 exe —— 与原版 QuickBox 的目录结构一致。
    /// </summary>
    public static class IconService
    {
        private static readonly string[] ImageExtensions = { ".png", ".jpg", ".jpeg", ".ico", ".bmp", ".gif" };

        public static bool IsSupportedImage(string path)
        {
            var ext = Path.GetExtension(path).ToLowerInvariant();
            return Array.IndexOf(ImageExtensions, ext) >= 0;
        }

        public static BitmapImage? LoadBitmap(string? storedPath, int decodeWidth = 128)
        {
            if (string.IsNullOrWhiteSpace(storedPath)) return null;
            var full = AppPaths.Resolve(storedPath);
            if (!File.Exists(full)) return null;
            try
            {
                var bmp = new BitmapImage();
                bmp.BeginInit();
                bmp.CacheOption = BitmapCacheOption.OnLoad;
                bmp.CreateOptions = BitmapCreateOptions.IgnoreImageCache;
                if (decodeWidth > 0) bmp.DecodePixelWidth = decodeWidth;
                bmp.UriSource = new Uri(full, UriKind.Absolute);
                bmp.EndInit();
                bmp.Freeze();
                return bmp;
            }
            catch { return null; }
        }

        /// <summary>按类型给一个默认图标（来自图标库）。</summary>
        public static BitmapImage? DefaultIcon(ItemKind kind)
        {
            string name = kind switch
            {
                ItemKind.Folder => "folder.png",
                ItemKind.App => "window.png",
                _ => "file-earmark.png"
            };
            return LoadBitmap("icons/" + name) ?? LoadBitmap("app.png");
        }

        /// <summary>从目标文件/文件夹提取图标，保存为 png，返回存储路径（相对数据目录）。</summary>
        public static string? CreateFromTarget(string target)
        {
            AppPaths.EnsureDirs();
            var rel = "data/icons/" + HashKey(target) + ".png";
            var full = AppPaths.Resolve(rel);
            if (File.Exists(full)) return rel;

            var src = ShellIcon.Get(target, 256);
            if (src == null) return null;

            try
            {
                var encoder = new PngBitmapEncoder();
                encoder.Frames.Add(BitmapFrame.Create(src));
                using var fs = File.Create(full);
                encoder.Save(fs);
                return rel;
            }
            catch (Exception ex)
            {
                AppPaths.Log("保存提取图标失败: " + target + " -> " + ex.Message);
                return null;
            }
        }

        /// <summary>把外部图片复制进 data/icons，返回存储路径。</summary>
        public static string? ImportImage(string sourceFile)
        {
            try
            {
                AppPaths.EnsureDirs();
                var ext = Path.GetExtension(sourceFile).ToLowerInvariant();
                if (!IsSupportedImage(sourceFile)) ext = ".png";
                var rel = "data/icons/import_" + HashKey(sourceFile) + ext;
                var full = AppPaths.Resolve(rel);
                if (!File.Exists(full)) File.Copy(sourceFile, full, true);
                return rel;
            }
            catch (Exception ex)
            {
                AppPaths.Log("导入图标失败: " + sourceFile + " -> " + ex.Message);
                return null;
            }
        }

        /// <summary>把用户选定的图标文件“落库”：图标库内直接引用，外部图片复制进 data/icons，其它则尝试提取图标。</summary>
        public static string? StoreIcon(string sourceFile)
        {
            if (string.IsNullOrWhiteSpace(sourceFile) || !File.Exists(sourceFile)) return null;

            var full = Path.GetFullPath(sourceFile);
            try
            {
                var iconsRoot = Path.GetFullPath(AppPaths.IconsDir) + Path.DirectorySeparatorChar;
                if (full.StartsWith(iconsRoot, StringComparison.OrdinalIgnoreCase))
                    return AppPaths.ToStoredPath(full);
            }
            catch { }

            if (IsSupportedImage(full)) return ImportImage(full);
            return CreateFromTarget(full);
        }

        private static string HashKey(string target)
        {
            string stamp = "0";
            try
            {
                var fi = new FileInfo(target);
                if (fi.Exists) stamp = fi.LastWriteTimeUtc.Ticks.ToString();
                else if (Directory.Exists(target)) stamp = "dir";
            }
            catch { }

            var raw = target.ToLowerInvariant() + "|" + stamp;
            var bytes = MD5.HashData(Encoding.UTF8.GetBytes(raw));
            var sb = new StringBuilder();
            foreach (var b in bytes) sb.Append(b.ToString("x2"));
            return sb.ToString()[..16];
        }
    }
}
