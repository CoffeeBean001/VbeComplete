// 入口：单实例 + 启动。

using System;
using System.Threading;
using System.Windows.Forms;

namespace VbeComplete
{
    internal static partial class Program
    {
        private static Mutex _mutex;

        /// <summary>已经有一份在跑时，用它叫那一份把托盘图标提示出来。</summary>
        public const string ShowEventName = @"Local\VbeComplete_CSharp_v1_show";

        [STAThread]
        private static int Main(string[] args)
        {
            try { return RunMain(args); }
            catch (Exception e)
            {
                // WinExe 没有控制台，用户只看到"双击没反应" —— 至少把原因摆出来
                try
                {
                    MessageBox.Show("启动失败：" + e.Message, "VbeComplete",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                catch { }
                return 1;
            }
        }

        private static int RunMain(string[] args)
        {
            bool openSettings = false;
            Settings.Load();

            // 只接受一个开关；多余 / 认不出的一律报错退出，不能顺手当成"正常启动"
            // （那会静默起一个托盘实例，让人以为"设置打开了"，其实什么都没发生）。
            if (args.Length > 1)
            {
                Console.WriteLine("最多只接受一个开关，这次收到 " + args.Length + " 个：" +
                    string.Join(" ", args));
                return 2;
            }

            if (args.Length == 1)
            {
                switch (args[0])
                {
                    // 正常启动 + 顺带打开设置窗口（桌面快捷方式可以绑这个）。
                    // 不加这个开关的话，"设置"只能从托盘右键进来，而托盘图标常被
                    // Win11 收进 ^ 溢出区，用户找不到。
                    case "--settings": openSettings = true; break;
                }
            }

            // --settings 是唯一不 return 的开关（它要继续正常启动），所以这里必须排除掉。
            if (args.Length > 0 && !openSettings)
            {
                Console.WriteLine("未知开关：" + args[0]);
                Console.WriteLine(
                    "用法：VbeComplete.exe [开关]\r\n" +
                    "  （不带参数 = 正常启动）\r\n" +
                    "  --settings    正常启动，并直接打开设置窗口\r\n");
                return 2;
            }

            // 单实例：同名互斥体已经存在就说明有一份在跑。
            bool created;
            _mutex = new Mutex(true, "VbeComplete_CSharp_v1", out created);
            if (!created)
            {
                // 只退出是不够的 —— 用户看到的就是"双击了，什么都没发生"。
                // 叫已经在跑的那一份弹个气泡，把托盘图标指出来。
                SignalExisting();
                return 0;
            }

            // 必须在任何窗口创建之前设置：候选窗按物理像素定位，缩放 125%/150% 时
            // DependentAware 会落错位置。
            try { Application.SetHighDpiMode(HighDpiMode.PerMonitorV2); } catch { }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            var app = new App();
            app.Start();
            // --settings：启动后直接把设置窗口摆到前面。顺序必须在 Start 之后 ——
            // 托盘、钩子、词库都要先就绪，设置窗口里那些状态才有意义。
            if (openSettings) app.RunOnUi(() => app.OpenSettings(0));

            // Ctrl+C / 关控制台时收干净。必须回 UI 线程：Shutdown 要释放 NotifyIcon
            // 和窗口，从控制台线程直接 Dispose 是跨线程操作，托盘图标会残留。
            Console.CancelKeyPress += (s, e) => { e.Cancel = true; app.RunOnUi(app.Shutdown); };

            Application.Run(app);
            app.Shutdown();
            try { _mutex.ReleaseMutex(); } catch { }
            return 0;
        }

        private static void SignalExisting()
        {
            EventWaitHandle h;
            if (EventWaitHandle.TryOpenExisting(ShowEventName, out h))
            {
                try { h.Set(); } catch { }
                h.Dispose();
            }
        }
    }
}
