#nullable enable
using System;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace QuickBox.Services
{
    /// <summary>
    /// 窗口隐藏后把工作集还给系统。WPF 的托管堆/图形资源本身不会立刻释放，
    /// 但闲置时把它们挪到系统的备用内存里，常驻占用能明显下降（再次唤出时系统会很快换回来）。
    /// </summary>
    public static class MemoryTrim
    {
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool SetProcessWorkingSetSize(IntPtr process, IntPtr min, IntPtr max);

        public static void Trim()
        {
            try
            {
                using var p = Process.GetCurrentProcess();
                SetProcessWorkingSetSize(p.Handle, new IntPtr(-1), new IntPtr(-1));
            }
            catch { }
        }
    }
}
