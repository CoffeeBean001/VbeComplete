#nullable enable
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace QuickBox.Services
{
    /// <summary>通过 Windows Shell 取真实图标（exe / 快捷方式 / 文件夹 / 任意文件）。</summary>
    public static class ShellIcon
    {
        public static BitmapSource? Get(string path, int size = 256)
        {
            try
            {
                var img = FromImageFactory(path, size);
                if (img != null) return img;
            }
            catch (Exception ex) { AppPaths.Log("GetImage 失败: " + path + " -> " + ex.Message); }

            try { return FromShellIcon(path); }
            catch (Exception ex) { AppPaths.Log("SHGetFileInfo 失败: " + path + " -> " + ex.Message); }

            return null;
        }

        // ---------- IShellItemImageFactory ----------

        [StructLayout(LayoutKind.Sequential)]
        private struct SIZE { public int cx; public int cy; }

        [ComImport]
        [Guid("bcc18b79-ba16-442f-80c4-8a59c30c463b")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IShellItemImageFactory
        {
            [PreserveSig]
            int GetImage(SIZE size, int flags, out IntPtr phbm);
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = true)]
        private static extern int SHCreateItemFromParsingName(
            string pszPath, IntPtr pbc, ref Guid riid,
            [MarshalAs(UnmanagedType.Interface)] out IShellItemImageFactory ppv);

        private static BitmapSource? FromImageFactory(string path, int size)
        {
            if (!File.Exists(path) && !Directory.Exists(path)) return null;

            var iid = typeof(IShellItemImageFactory).GUID;
            var hr = SHCreateItemFromParsingName(path, IntPtr.Zero, ref iid, out var factory);
            if (hr != 0 || factory == null) return null;

            try
            {
                var sz = new SIZE { cx = size, cy = size };
                hr = factory.GetImage(sz, 0, out var hbmp);
                if (hr != 0 || hbmp == IntPtr.Zero) return null;
                try { return FromHBitmap(hbmp); }
                finally { DeleteObject(hbmp); }
            }
            finally { Marshal.ReleaseComObject(factory); }
        }

        // ---------- HBITMAP -> BitmapSource ----------

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAP
        {
            public int bmType;
            public int bmWidth;
            public int bmHeight;
            public int bmWidthBytes;
            public ushort bmPlanes;
            public ushort bmBitsPixel;
            public IntPtr bmBits;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFOHEADER
        {
            public uint biSize;
            public int biWidth;
            public int biHeight;
            public ushort biPlanes;
            public ushort biBitCount;
            public uint biCompression;
            public uint biSizeImage;
            public int biXPelsPerMeter;
            public int biYPelsPerMeter;
            public uint biClrUsed;
            public uint biClrImportant;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFO
        {
            public BITMAPINFOHEADER bmiHeader;
        }

        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr hObject);

        [DllImport("gdi32.dll")]
        private static extern int GetObject(IntPtr hgdiobj, int cbBuffer, out BITMAP lpvObject);

        [DllImport("gdi32.dll")]
        private static extern int GetDIBits(IntPtr hdc, IntPtr hbm, uint start, uint cLines,
            byte[] lpvBits, ref BITMAPINFO lpbmi, uint usage);

        [DllImport("user32.dll")]
        private static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);

        private static BitmapSource? FromHBitmap(IntPtr hbmp)
        {
            if (GetObject(hbmp, Marshal.SizeOf<BITMAP>(), out var bm) == 0) return null;
            int w = bm.bmWidth, h = bm.bmHeight;
            if (w <= 0 || h <= 0) return null;

            var bmi = new BITMAPINFO();
            bmi.bmiHeader.biSize = (uint)Marshal.SizeOf<BITMAPINFOHEADER>();
            bmi.bmiHeader.biWidth = w;
            bmi.bmiHeader.biHeight = -h;
            bmi.bmiHeader.biPlanes = 1;
            bmi.bmiHeader.biBitCount = 32;
            bmi.bmiHeader.biCompression = 0;

            int stride = w * 4;
            var buf = new byte[stride * h];
            var hdc = GetDC(IntPtr.Zero);
            try
            {
                if (GetDIBits(hdc, hbmp, 0, (uint)h, buf, ref bmi, 0) == 0) return null;
            }
            finally { ReleaseDC(IntPtr.Zero, hdc); }

            bool hasAlpha = false;
            for (int i = 3; i < buf.Length; i += 4)
            {
                if (buf[i] != 0) { hasAlpha = true; break; }
            }

            var fmt = hasAlpha ? PixelFormats.Pbgra32 : PixelFormats.Bgr32;
            var src = BitmapSource.Create(w, h, 96, 96, fmt, null, buf, stride);
            src.Freeze();
            return src;
        }

        // ---------- 备用：SHGetFileInfo 32px 图标 ----------

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct SHFILEINFO
        {
            public IntPtr hIcon;
            public int iIcon;
            public uint dwAttributes;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)]
            public string szDisplayName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)]
            public string szTypeName;
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SHGetFileInfo(string pszPath, uint dwFileAttributes,
            ref SHFILEINFO psfi, uint cbFileInfo, uint uFlags);

        [DllImport("user32.dll")]
        private static extern bool DestroyIcon(IntPtr hIcon);

        private const uint SHGFI_ICON = 0x000000100;
        private const uint SHGFI_LARGEICON = 0x000000000;
        private const uint SHGFI_DISPLAYNAME = 0x000000200;
        private const uint SHGFI_USEFILEATTRIBUTES = 0x000000010;

        /// <summary>取资源管理器里显示的名字（例如 Desktop 会显示为「桌面」）。</summary>
        public static string? GetDisplayName(string path)
        {
            try
            {
                var info = new SHFILEINFO();
                var r = SHGetFileInfo(path, 0, ref info, (uint)Marshal.SizeOf<SHFILEINFO>(), SHGFI_DISPLAYNAME);
                if (r == IntPtr.Zero) return null;
                return string.IsNullOrWhiteSpace(info.szDisplayName) ? null : info.szDisplayName;
            }
            catch { return null; }
        }

        private static BitmapSource? FromShellIcon(string path)
        {
            var info = new SHFILEINFO();
            var r = SHGetFileInfo(path, 0, ref info, (uint)Marshal.SizeOf<SHFILEINFO>(),
                SHGFI_ICON | SHGFI_LARGEICON);
            if (r == IntPtr.Zero || info.hIcon == IntPtr.Zero) return null;

            try
            {
                var src = Imaging.CreateBitmapSourceFromHIcon(
                    info.hIcon, Int32Rect.Empty, BitmapSizeOptions.FromEmptyOptions());
                src.Freeze();
                return src;
            }
            finally { DestroyIcon(info.hIcon); }
        }
    }
}
