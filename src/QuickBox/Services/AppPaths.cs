#nullable enable
using System;
using System.IO;

namespace QuickBox.Services
{
    /// <summary>
    /// 目录约定：
    /// · AppRoot：exe 所在目录（程序本体、图标库 icons\）；
    /// · Root   ：用户数据目录 %AppData%\QuickBox（data.json、data\）。
    ///   数据放在用户目录而不是 exe 旁边：重新下载一份新程序、换目录、开机自启都不会找不到列表。
    /// </summary>
    public static class AppPaths
    {
        /// <summary>程序目录（exe 同级）</summary>
        public static string AppRoot { get; }

        /// <summary>用户数据目录（%AppData%\QuickBox）</summary>
        public static string Root { get; }

        /// <summary>图标库（程序目录下的 icons\，用户可自行往里丢 png / jpg / ico）</summary>
        public static string IconsDir => Path.Combine(AppRoot, "icons");

        /// <summary>程序自动生成的数据（提取出来的图标、日志等）</summary>
        public static string DataDir => Path.Combine(Root, "data");

        public static string GeneratedIconsDir => Path.Combine(DataDir, "icons");

        public static string DataFile => Path.Combine(Root, "data.json");

        /// <summary>上一次保存的副本，主文件损坏时用来恢复</summary>
        public static string BackupFile => DataFile + ".bak";

        public static string LogFile => Path.Combine(DataDir, "error.log");

        public static string ExePath => Environment.ProcessPath ?? Path.Combine(AppRoot, "QuickBox.exe");

        static AppPaths()
        {
            AppRoot = ResolveAppRoot();
            Root = ResolveDataRoot();
        }

        private static string ResolveAppRoot()
        {
            var dir = AppContext.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar);
            if (string.IsNullOrEmpty(dir)) dir = Environment.CurrentDirectory;
            return dir;
        }

        private static string ResolveDataRoot()
        {
            try
            {
                var dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "QuickBox");
                Directory.CreateDirectory(dir);
                var probe = Path.Combine(dir, ".qb_write_probe");
                File.WriteAllText(probe, "1");
                File.Delete(probe);
                return dir;
            }
            catch
            {
                // 极端环境（AppData 不可写）：退回程序目录
                return AppRoot;
            }
        }

        public static void EnsureDirs()
        {
            try
            {
                Directory.CreateDirectory(IconsDir);
                Directory.CreateDirectory(DataDir);
                Directory.CreateDirectory(GeneratedIconsDir);
            }
            catch { /* 忽略：只影响图标写入 */ }
        }

        /// <summary>
        /// 旧版本把 data.json / data\ 存在 exe 旁边。启动时若用户目录里还没有数据，
        /// 就把旧位置的数据搬过来（只搬一次，旧文件保留不动，方便回退）。
        /// </summary>
        public static bool MigrateLegacyData()
        {
            try
            {
                if (string.Equals(Root, AppRoot, StringComparison.OrdinalIgnoreCase)) return false;
                if (File.Exists(DataFile)) return false;

                var legacyFile = Path.Combine(AppRoot, "data.json");
                var legacyDir = Path.Combine(AppRoot, "data");
                if (!File.Exists(legacyFile) && !Directory.Exists(legacyDir)) return false;

                Directory.CreateDirectory(Root);
                if (File.Exists(legacyFile)) File.Copy(legacyFile, DataFile, true);
                if (Directory.Exists(legacyDir))
                {
                    foreach (var src in Directory.EnumerateFiles(legacyDir, "*", SearchOption.AllDirectories))
                    {
                        var rel = Path.GetRelativePath(AppRoot, src);
                        var dst = Path.Combine(Root, rel);
                        var parent = Path.GetDirectoryName(dst);
                        if (!string.IsNullOrEmpty(parent)) Directory.CreateDirectory(parent);
                        if (!File.Exists(dst)) File.Copy(src, dst, true);
                    }
                }
                return true;
            }
            catch (Exception ex)
            {
                Log("迁移旧版数据失败: " + ex.Message);
                return false;
            }
        }

        /// <summary>图标存储路径 → 绝对路径（图标库在程序目录，其余在数据目录）。</summary>
        public static string Resolve(string? relativeOrAbsolute)
        {
            if (string.IsNullOrWhiteSpace(relativeOrAbsolute)) return string.Empty;
            if (Path.IsPathRooted(relativeOrAbsolute)) return relativeOrAbsolute;

            var rel = relativeOrAbsolute.Replace('/', Path.DirectorySeparatorChar);
            if (rel.StartsWith("icons" + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                return Path.Combine(AppRoot, rel);

            var inData = Path.Combine(Root, rel);
            if (File.Exists(inData)) return inData;
            var inApp = Path.Combine(AppRoot, rel);
            if (File.Exists(inApp)) return inApp;
            return inData;
        }

        /// <summary>转成存储用的相对路径：图标库 → icons/xxx；数据目录 → 相对数据目录；其余保持绝对。</summary>
        public static string ToStoredPath(string absolute)
        {
            try
            {
                var full = Path.GetFullPath(absolute);
                var iconsRoot = Path.GetFullPath(IconsDir).TrimEnd(Path.DirectorySeparatorChar)
                                + Path.DirectorySeparatorChar;
                if (full.StartsWith(iconsRoot, StringComparison.OrdinalIgnoreCase))
                    return "icons/" + Path.GetFileName(full);

                var dataPrefix = Path.GetFullPath(Root).TrimEnd(Path.DirectorySeparatorChar)
                                 + Path.DirectorySeparatorChar;
                if (full.StartsWith(dataPrefix, StringComparison.OrdinalIgnoreCase))
                    return Path.GetRelativePath(Root, full).Replace('\\', '/');
            }
            catch { }
            return absolute;
        }

        public static void Log(string message)
        {
            try
            {
                Directory.CreateDirectory(DataDir);
                File.AppendAllText(LogFile,
                    $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}{Environment.NewLine}");
            }
            catch { }
        }
    }
}
