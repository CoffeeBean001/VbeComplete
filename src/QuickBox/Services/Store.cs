#nullable enable
using System;
using System.IO;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;
using QuickBox.Models;

namespace QuickBox.Services
{
    public static class Store
    {
        private static readonly JsonSerializerOptions Options = new()
        {
            WriteIndented = true,
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
            Converters = { new JsonStringEnumConverter() },
            PropertyNameCaseInsensitive = true
        };

        public static AppData Load()
        {
            var main = TryLoad(AppPaths.DataFile, out var mainError);
            if (main != null) return main;

            if (mainError != null)
            {
                AppPaths.Log("读取数据失败：" + mainError.Message);
                BackupBroken();
            }

            // 主文件缺失或损坏：退回上一次保存的备份
            var backup = TryLoad(AppPaths.BackupFile, out _);
            if (backup != null)
            {
                AppPaths.Log("已从备份 data.json.bak 恢复数据");
                try { File.Copy(AppPaths.BackupFile, AppPaths.DataFile, true); } catch { }
                return backup;
            }

            return new AppData();
        }

        private static AppData? TryLoad(string path, out Exception? error)
        {
            error = null;
            try
            {
                if (!File.Exists(path)) return null;
                var json = File.ReadAllText(path);
                if (string.IsNullOrWhiteSpace(json))
                {
                    error = new InvalidDataException("文件为空");
                    return null;
                }
                var data = JsonSerializer.Deserialize<AppData>(json, Options);
                if (data == null)
                {
                    error = new InvalidDataException("内容无法解析");
                    return null;
                }
                return data;
            }
            catch (Exception ex)
            {
                error = ex;
                return null;
            }
        }

        private static void BackupBroken()
        {
            try
            {
                if (File.Exists(AppPaths.DataFile))
                    File.Copy(AppPaths.DataFile,
                        AppPaths.DataFile + ".broken-" + DateTime.Now.ToString("yyyyMMddHHmmss"), true);
            }
            catch { }
        }

        public static void Save(AppData data)
        {
            try
            {
                Directory.CreateDirectory(AppPaths.Root);
                var tmp = AppPaths.DataFile + ".tmp";
                File.WriteAllText(tmp, JsonSerializer.Serialize(data, Options));

                // 覆盖前先留一份上一次的内容，主文件万一坏了还能恢复
                if (File.Exists(AppPaths.DataFile))
                {
                    try { File.Copy(AppPaths.DataFile, AppPaths.BackupFile, true); } catch { }
                }

                File.Copy(tmp, AppPaths.DataFile, true);
                File.Delete(tmp);
            }
            catch (Exception ex)
            {
                AppPaths.Log("保存数据失败：" + ex);
            }
        }
    }
}
