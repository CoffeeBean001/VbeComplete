// Win32 层：全局键盘钩子、按键注入、窗口/进程探测。
//
// ★这是"钩子线程"能碰的全部东西 —— 只有纯 Win32 和本进程内存。
//   钩子回调里【绝不允许】出现任何 COM 调用：VBE 可能正忙，一次阻塞就会
//   让整个系统的键盘卡住（低级钩子在输入队列里串行执行）。

using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

namespace VbeComplete
{
    internal static class Native
    {
        // ---- 虚拟键码（只列本项目用到的） ----
        public const int VK_BACK = 0x08;
        public const int VK_TAB = 0x09;
        public const int VK_RETURN = 0x0D;
        public const int VK_ESCAPE = 0x1B;
        public const int VK_SPACE = 0x20;
        public const int VK_PRIOR = 0x21;
        public const int VK_NEXT = 0x22;
        public const int VK_END = 0x23;
        public const int VK_HOME = 0x24;
        public const int VK_LEFT = 0x25;
        public const int VK_UP = 0x26;
        public const int VK_RIGHT = 0x27;
        public const int VK_DOWN = 0x28;
        public const int VK_DELETE = 0x2E;
        public const int VK_OEM_2 = 0xBF;   // /
        public const int VK_DIVIDE = 0x6F;  // 小键盘 /
        public const int VK_S = 0x53;       // S —— 只用来认 Ctrl+S（保存会重排当前行）

        /// <summary>
        /// 这个 vk 是不是"`/` 键"—— 主键盘与**小键盘除号**都算。
        /// 用户报"Ctrl+/ 失效"，而代码里只认 VK_OEM_2；小键盘除号是
        ///   VK_DIVIDE，两者差着一个键区。判定只此一处，别再散落到各处比 ==。
        /// </summary>
        public static bool IsSlashKey(int vk) => vk == VK_OEM_2 || vk == VK_DIVIDE;
        public const int VK_OEM_5 = 0xDC;   // \
        public const int VK_SHIFT = 0x10;
        public const int VK_CONTROL = 0x11;
        public const int VK_MENU = 0x12;    // Alt
        public const int VK_LWIN = 0x5B;
        public const int VK_RWIN = 0x5C;

        // ---- 钩子 ----
        public const int WH_KEYBOARD_LL = 13;
        public const int HC_ACTION = 0;
        public const int WM_KEYDOWN = 0x0100;
        public const int WM_KEYUP = 0x0101;
        public const int WM_SYSKEYDOWN = 0x0104;
        public const int WM_SYSKEYUP = 0x0105;

        // KBDLLHOOKSTRUCT.flags
        public const uint LLKHF_EXTENDED = 0x01;
        public const uint LLKHF_INJECTED = 0x10;
        public const uint LLKHF_UP = 0x80;

        [StructLayout(LayoutKind.Sequential)]
        public struct KBDLLHOOKSTRUCT
        {
            public uint vkCode;
            public uint scanCode;
            public uint flags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        public delegate IntPtr LowLevelKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr SetWindowsHookEx(int idHook, LowLevelKeyboardProc lpfn,
            IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        public static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        public static extern IntPtr GetModuleHandle(string lpModuleName);

        // ---- 系统定时器精度 ----
        // WinForms Timer 的 Interval 只是"至少这么久"，实际一跳受系统时钟中断
        //   粒度限制（默认 15.6ms）—— 于是 timer.Interval = 10 也要等 ~15.6ms 才响。
        //   打字那一小段（见 App.WakePoll）把它提到 1ms，让"补一跳"真的 1~2ms 就到。
        //   ★必须在用完时 timeEndPeriod 还原：它会抬高整机时钟频率、费电。
        [DllImport("winmm.dll", EntryPoint = "timeBeginPeriod")]
        public static extern uint TimeBeginPeriod(uint uMilliseconds);

        [DllImport("winmm.dll", EntryPoint = "timeEndPeriod")]
        public static extern uint TimeEndPeriod(uint uMilliseconds);

        // ---- 消息循环 ----
        [StructLayout(LayoutKind.Sequential)]
        public struct MSG
        {
            public IntPtr hwnd;
            public uint message;
            public IntPtr wParam;
            public IntPtr lParam;
            public uint time;
            public int ptX;
            public int ptY;
        }

        [DllImport("user32.dll")]
        public static extern int GetMessage(out MSG lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool TranslateMessage(ref MSG lpMsg);

        [DllImport("user32.dll")]
        public static extern IntPtr DispatchMessage(ref MSG lpMsg);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool PostThreadMessage(uint idThread, uint msg, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll")]
        public static extern uint GetCurrentThreadId();

        public const uint WM_QUIT = 0x0012;
        public const uint WM_APP_QUIT = 0x8000 + 17;

        // ---- 按键状态 ----
        [DllImport("user32.dll")]
        public static extern short GetAsyncKeyState(int vKey);

        public static bool Down(int vk) => (GetAsyncKeyState(vk) & 0x8000) != 0;

        // ---- 窗口 / 进程 ----
        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        /// <summary>
        /// 按类名定向枚举窗口（NULL 父窗口 = 顶层窗口）。★比 EnumWindows 便宜两个量级：
        /// 后者要把**全系统**所有顶层窗口都过一遍（实测 1.75ms），而这里只走同类的那些。
        /// </summary>
        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern IntPtr FindWindowEx(IntPtr hWndParent, IntPtr hWndChildAfter,
            string lpszClass, string lpszWindow);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int Left, Top, Right, Bottom;
            public int Width => Right - Left;
            public int Height => Bottom - Top;
        }

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter,
            int X, int Y, int cx, int cy, uint uFlags);

        public const uint SWP_NOSIZE = 0x0001;
        public const uint SWP_NOMOVE = 0x0002;
        public const uint SWP_NOZORDER = 0x0004;
        public const uint SWP_NOACTIVATE = 0x0010;
        public const uint SWP_SHOWWINDOW = 0x0040;

        public static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);

        [DllImport("user32.dll")]
        public static extern int GetSystemMetrics(int nIndex);

        public const int SM_XVIRTUALSCREEN = 76;
        public const int SM_YVIRTUALSCREEN = 77;
        public const int SM_CXVIRTUALSCREEN = 78;
        public const int SM_CYVIRTUALSCREEN = 79;

        [DllImport("user32.dll")]
        public static extern uint GetDpiForWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        public static extern IntPtr WindowFromPoint(POINT p);

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT { public int X, Y; }

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetCursorPos(out POINT lpPoint);

        // ---- 按键注入 ----
        [StructLayout(LayoutKind.Sequential)]
        public struct MOUSEINPUT
        {
            public int dx, dy;
            public uint mouseData, dwFlags, time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct KEYBDINPUT
        {
            public ushort wVk, wScan;
            public uint dwFlags, time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct HARDWAREINPUT
        {
            public uint uMsg;
            public ushort wParamL, wParamH;
        }

        [StructLayout(LayoutKind.Explicit)]
        public struct INPUTUNION
        {
            [FieldOffset(0)] public MOUSEINPUT mi;
            [FieldOffset(0)] public KEYBDINPUT ki;
            [FieldOffset(0)] public HARDWAREINPUT hi;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct INPUT
        {
            public uint type;
            public INPUTUNION u;
        }

        public const uint INPUT_KEYBOARD = 1;
        public const uint KEYEVENTF_EXTENDEDKEY = 0x0001;
        public const uint KEYEVENTF_KEYUP = 0x0002;
        public const uint KEYEVENTF_UNICODE = 0x0004;

        [DllImport("user32.dll", SetLastError = true)]
        public static extern uint SendInput(uint nInputs, INPUT[] pInputs, int cbSize);

        /// <summary>注入一个 Unicode 字符（绕过输入法，直接进 WM_CHAR）。</summary>
        public static bool SendUnicodeChar(char ch)
        {
            INPUT[] seq = new INPUT[2];
            seq[0].type = INPUT_KEYBOARD;
            seq[0].u.ki.wVk = 0;
            seq[0].u.ki.wScan = ch;
            seq[0].u.ki.dwFlags = KEYEVENTF_UNICODE;
            seq[1] = seq[0];
            seq[1].u.ki.dwFlags = KEYEVENTF_UNICODE | KEYEVENTF_KEYUP;
            return SendInput(2, seq, Marshal.SizeOf(typeof(INPUT))) == 2;
        }

        /// <summary>注入一个虚拟键（不做修饰键合成，调用方自己决定按不按修饰键）。</summary>
        public static bool SendVk(int vk, bool ctrl = false, bool shift = false, bool alt = false)
        {
            // ★物理按住的修饰键不要合成。命令失败、把原键还回去时，用户的手还按在
            //   Ctrl 上；我们再注入一对 Ctrl down/up，逻辑键状态会被"up"清掉 ——
            //   之后 Ctrl+C/V/Z 全失灵，按 D 直接把字母打进代码，直到用户松手重按。
            //   物理按着就一直按着：只发目标键，修饰状态由真实键盘维持。
            ctrl = ctrl && !Down(VK_CONTROL);
            shift = shift && !Down(VK_SHIFT);
            alt = alt && !Down(VK_MENU);

            int n = 0;
            INPUT[] seq = new INPUT[8];

            if (ctrl) { seq[n++] = VkInput(VK_CONTROL, false); }
            if (shift) { seq[n++] = VkInput(VK_SHIFT, false); }
            if (alt) { seq[n++] = VkInput(VK_MENU, false); }
            seq[n++] = VkInput(vk, false);
            seq[n++] = VkInput(vk, true);
            if (alt) { seq[n++] = VkInput(VK_MENU, true); }
            if (shift) { seq[n++] = VkInput(VK_SHIFT, true); }
            if (ctrl) { seq[n++] = VkInput(VK_CONTROL, true); }

            INPUT[] exact = new INPUT[n];
            Array.Copy(seq, exact, n);
            return SendInput((uint)n, exact, Marshal.SizeOf(typeof(INPUT))) == (uint)n;
        }

        /// <summary>
        /// 注入一次"轻敲"：按下立刻抬起。给输入法看的 —— 它把"Shift 按住期间没有别
        /// 的键"判成一次 Shift 轻敲并切中/英，所以吞键时要补这么一下（见 App.Swallow）。
        /// </summary>
        public static bool SendTap(int vk) => SendVk(vk);

        private static INPUT VkInput(int vk, bool up)
        {
            INPUT it = new INPUT();
            it.type = INPUT_KEYBOARD;
            it.u.ki.wVk = (ushort)vk;
            it.u.ki.wScan = 0;
            it.u.ki.dwFlags = up ? KEYEVENTF_KEYUP : 0;
            // 方向键 / Delete 等需要 EXTENDED 位，否则某些应用收不到
            if (vk == VK_UP || vk == VK_DOWN || vk == VK_LEFT || vk == VK_RIGHT ||
                vk == VK_DELETE || vk == VK_HOME || vk == VK_END ||
                vk == VK_PRIOR || vk == VK_NEXT)
            {
                it.u.ki.dwFlags |= KEYEVENTF_EXTENDEDKEY;
            }
            return it;
        }

        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern IntPtr FindWindow(string lpClassName, string lpWindowName);

        [DllImport("user32.dll")]
        public static extern IntPtr GetParent(IntPtr hWnd);

        // ---- VBE 自己的提示窗（成员列表 / 参数信息）----
        // ★要做的是"让位"：VBE 的形参签名画在光标下方，我们的候选窗也在那儿。
        // ★判据只认类名 + 可见 + 尺寸正常：句柄会被 Windows 回收复用，只凭"还记得这个
        //   句柄"就相信它，复用之后会"永远以为 VBE 在弹提示"。
        // ★只有这一份：两个类各抄一份时，改一处漏一处
        //   就会出现"让位判据说在弹、光标判定说不认识"这种自相矛盾。
        internal static readonly string[] VbePopupClasses = { "NameListWndClass", "PopupTipWndClass" };

        private static long _popupRectsAt;
        private static bool _hasPopupCache;
        private static RECT[] _popupRectsCache = Array.Empty<RECT>();
        private static bool _memberListVisible;

        /// <summary>
        /// VBE 主窗口在不在。★WPS 上这条判据很关键：VBE 没打开时 Application.VBE
        /// 直接 E_FAIL（不是"被禁止访问"），此时不该提示用户去改信任设置。
        /// </summary>
        public static bool VbeFrameExists() =>
            FindWindow("wndclass_desked_gsk", null) != IntPtr.Zero;

        /// <summary>
        /// WPS 的文档主窗口（类名 OpusApp）是不是已经没了/被隐藏 —— 用户点了关闭。
        /// ★WPS 关主窗时 VBE 那个独立顶层窗口还在，光看 VbeFrameExists 会以为"还在编辑"，
        ///   于是继续调 COM，正好卡在它退出的节骨眼上（用户报的"关 WPS 卡死"）。
        /// </summary>
        public static bool WpsMainWindowGone()
        {
            IntPtr h = FindWindow("OpusApp", null);
            return h == IntPtr.Zero || !IsWindowVisible(h);
        }

        /// <summary>
        /// VBE 自己的【成员列表】(NameListWndClass) 此刻是不是画在屏幕上。
        /// 是的话我们就得让位 —— 两个列表叠在一起，用户根本不知道在看哪一个。
        /// 参数信息窗 (PopupTipWndClass) 不算：那个只要求我们挪开，不要求消失。
        /// </summary>
        public static bool VbeMemberListVisible()
        {
            VbePopupRects();        // 顺带刷新缓存
            return _memberListVisible;
        }

        /// <summary>
        /// 当前可见的 VBE 提示窗屏幕矩形。拿不到返回空数组 ——
        /// 宁可重叠，也不因为探测失败把窗挪到奇怪的角落。
        /// 缓存 150ms：枚举顶层窗口约 1.75ms，每轮都做不可取，但太久会让位不及时。
        /// </summary>
        public static RECT[] VbePopupRects()
        {
            long now = Environment.TickCount64;
            // ★不能用哨兵值做算术：`long.MinValue` 配上 `now - x < 150` 会**溢出**成负数，
            //   于是缓存永远"新鲜"，让位判据从头到尾没生效过。用显式的 _hasPopupCache。
            if (_hasPopupCache && now - _popupRectsAt < 150) return _popupRectsCache;

            var found = new List<RECT>(4);
            bool memberList = false;
            try
            {
                IntPtr frame = FindWindow("wndclass_desked_gsk", null);
                uint hostPid = 0;
                if (frame != IntPtr.Zero) GetWindowThreadProcessId(frame, out hostPid);

                // 改成按类名定向找。这两个窗口都是顶层窗口，FindWindowEx(NULL, ...)
                //   只走同类的那几个，实测 ~0.03ms；EnumWindows 要枚举全系统所有顶层窗口
                //   顶层窗口（1.75ms × 每 150ms 一次 = 常驻 1.2% 单核），纯属白烧。
                foreach (var cls in VbePopupClasses)
                {
                    IntPtr h = IntPtr.Zero;
                    while ((h = FindWindowEx(IntPtr.Zero, h, cls, null)) != IntPtr.Zero)
                    {
                        try
                        {
                            if (!IsWindowVisible(h)) continue;
                            if (hostPid != 0)
                            {
                                uint pid;
                                GetWindowThreadProcessId(h, out pid);
                                if (pid != hostPid) continue;
                            }
                            RECT r;
                            if (!GetWindowRect(h, out r)) continue;
                            if (r.Right - r.Left <= 0 || r.Bottom - r.Top <= 0) continue;
                            found.Add(r);
                            if (string.Equals(cls, "NameListWndClass", StringComparison.OrdinalIgnoreCase))
                                memberList = true;
                        }
                        catch { }
                    }
                }
            }
            catch { }

            _popupRectsCache = found.ToArray();
            _memberListVisible = memberList;
            _popupRectsAt = now;
            _hasPopupCache = true;
            return _popupRectsCache;
        }

        /// <summary>两个矩形是否真的重叠（只共边/共点不算）。</summary>
        public static bool Overlap(RECT a, RECT b) =>
            !(a.Right <= b.Left || a.Left >= b.Right || a.Bottom <= b.Top || a.Top >= b.Bottom);

        // ---- 线程焦点 / 插入符矩形 ----
        [StructLayout(LayoutKind.Sequential)]
        public struct GUITHREADINFO
        {
            public int cbSize;
            public int flags;
            public IntPtr hwndActive;
            public IntPtr hwndFocus;
            public IntPtr hwndCapture;
            public IntPtr hwndMenuOwner;
            public IntPtr hwndMoveSize;
            public IntPtr hwndCaret;
            public RECT rcCaret;
        }

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetGUIThreadInfo(uint idThread, ref GUITHREADINFO pgui);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool ClientToScreen(IntPtr hWnd, ref POINT lpPoint);

        /// <summary>线程里当前拥有键盘焦点的那个窗口（拿不到返回 Zero）。</summary>
        public static IntPtr FocusedHwndOf(uint tid)
        {
            if (tid == 0) return IntPtr.Zero;
            var gti = new GUITHREADINFO();
            gti.cbSize = Marshal.SizeOf(typeof(GUITHREADINFO));
            if (!GetGUIThreadInfo(tid, ref gti)) return IntPtr.Zero;
            return gti.hwndFocus;
        }

        /// <summary>VBE 线程里当前拥有键盘焦点的那个窗口（没有 VBE 就是 Zero）。</summary>
        public static IntPtr FocusedVbeWindow()
        {
            IntPtr frame = FindWindow("wndclass_desked_gsk", null);
            if (frame == IntPtr.Zero) return IntPtr.Zero;
            uint pid;
            uint tid = GetWindowThreadProcessId(frame, out pid);
            return FocusedHwndOf(tid);
        }

        // ---- 输入法组字状态 ----
        // 判"输入法正在组字"不能只看"按了键但文档没变"这个计数 —— 它把"刚敲完最后
        //   一个字符就按回车"（快照还没追上）也算进去了，于是回车被放行、结构收尾补不出来。
        //   直接问输入法：有组字串 = 回车是【上屏键】，绝不能抢；没有 = 放心接管。
        [DllImport("imm32.dll")]
        private static extern IntPtr ImmGetContext(IntPtr hWnd);

        [DllImport("imm32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ImmReleaseContext(IntPtr hWnd, IntPtr hIMC);

        [DllImport("imm32.dll", CharSet = CharSet.Unicode)]
        private static extern int ImmGetCompositionStringW(IntPtr hIMC, int dwIndex,
            byte[] lpBuf, int dwBufLen);

        [DllImport("imm32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ImmSetConversionMode(IntPtr hIMC, int dwMode);

        private const int GCS_COMPSTR = 0x0008;

        /// <summary>这个窗口此刻有没有输入法组字串？没有/拿不到一律 false。</summary>
        public static bool ImeComposing(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return false;
            try
            {
                IntPtr himc = ImmGetContext(hwnd);
                if (himc == IntPtr.Zero) return false;
                try { return ImmGetCompositionStringW(himc, GCS_COMPSTR, null, 0) > 0; }
                finally { ImmReleaseContext(hwnd, himc); }
            }
            catch { return false; }
        }

        /// <summary>当前插入符的屏幕矩形：(x, top, bottom)。VBE 是自绘的，但它仍然
        /// 维护一个真的 caret（GetGUIThreadInfo.rcCaret），这是唯一可靠的位置来源。</summary>
        public static bool CaretRect(out int x, out int top, out int bottom)
        {
            x = top = bottom = 0;
            IntPtr fg = GetForegroundWindow();
            if (fg == IntPtr.Zero) return false;
            uint pid;
            uint tid = GetWindowThreadProcessId(fg, out pid);
            if (tid == 0) return false;

            var gti = new GUITHREADINFO();
            gti.cbSize = Marshal.SizeOf(typeof(GUITHREADINFO));
            if (!GetGUIThreadInfo(tid, ref gti)) return false;
            if (gti.hwndCaret == IntPtr.Zero) return false;

            POINT p1 = new POINT { X = gti.rcCaret.Left, Y = gti.rcCaret.Top };
            POINT p2 = new POINT { X = gti.rcCaret.Left, Y = gti.rcCaret.Bottom };
            if (!ClientToScreen(gti.hwndCaret, ref p1)) return false;
            if (!ClientToScreen(gti.hwndCaret, ref p2)) return false;
            x = p1.X; top = p1.Y; bottom = p2.Y;
            return true;
        }

        // ★每个线程一个复用缓冲。ClassNameOf 在打字热路径上每轮要调 12 次
        //   （InVbeCodePane 顺着父链找 VbaWindow），每次 `new StringBuilder(256)`
        //   + ToString ⇒ 约 480 个小分配/秒，全是给 GC 的免费午餐。
        [ThreadStatic] private static StringBuilder _clsBuf;

        public static string ClassNameOf(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return "";
            var sb = _clsBuf;
            if (sb == null) { sb = new StringBuilder(256); _clsBuf = sb; }
            sb.Clear();
            int n = GetClassName(hwnd, sb, sb.Capacity);
            return n > 0 ? sb.ToString(0, n) : "";
        }

        public static uint PidOf(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return 0;
            uint pid;
            GetWindowThreadProcessId(hwnd, out pid);
            return pid;
        }

        public static string ProcessNameOfPid(uint pid)
        {
            if (pid == 0) return "";
            try
            {
                using (var p = System.Diagnostics.Process.GetProcessById((int)pid))
                    return p.ProcessName;
            }
            catch { return ""; }
        }

        // ------------------------------------------------------------------
        // 输入法：中文标点档下 Shift+9 敲的是 `（`，自动配对不能一律插半角。
        // 跨进程拿不到 ImmGetContext，只能 ImmGetDefaultIMEWnd + SendMessageTimeout
        // (WM_IME_CONTROL / IMC_GETCONVERSIONMODE)。
        // ★必须带 SMTO_ABORTIFHUNG：目标卡死时要立刻返回，绝不能让钩子线程被钉住
        //   （低级键盘钩子超时会被系统悄悄摘掉）。
        // ------------------------------------------------------------------
        private const uint WM_IME_CONTROL = 0x0283;
        private const int IMC_GETCONVERSIONMODE = 0x0001;
        private const int IMC_SETCONVERSIONMODE = 0x0002;
        private const int IME_CMODE_NATIVE = 0x0001;
        private const int IME_CMODE_FULLSHAPE = 0x0008;
        private const int IME_CMODE_SYMBOL = 0x0400;
        private const uint SMTO_ABORTIFHUNG = 0x0002;

        [DllImport("imm32.dll")]
        private static extern IntPtr ImmGetDefaultIMEWnd(IntPtr hwnd);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SendMessageTimeout(IntPtr hWnd, uint msg, IntPtr wParam,
            IntPtr lParam, uint flags, uint timeout, out IntPtr result);

        [DllImport("user32.dll")]
        private static extern uint MapVirtualKey(uint uCode, uint uMapType);

        /// <summary>问一次窗口所属输入法的转换模式；问不到返回 -1（纯 Win32）。</summary>
        public static int ImeConversionMode(IntPtr hwnd)
        {
            try
            {
                if (hwnd == IntPtr.Zero) return -1;
                IntPtr ime = ImmGetDefaultIMEWnd(hwnd);
                if (ime == IntPtr.Zero) return -1;
                IntPtr res;
                IntPtr got = SendMessageTimeout(ime, WM_IME_CONTROL,
                    (IntPtr)IMC_GETCONVERSIONMODE, IntPtr.Zero, SMTO_ABORTIFHUNG, 50, out res);
                if (got == IntPtr.Zero) return -1;
                return (int)(res.ToInt64() & 0xFFFF);
            }
            catch { return -1; }
        }

        /// <summary>
        /// 此刻敲出来的标点是不是全角中文标点（必须在中文模式 + 中文标点/全角）。
        /// ★这里没有开关：输入法什么档就补什么档。曾经有个"强制半角"的选项，一勾上，
        ///   中文标点档下敲 Shift+9 也被换成半角 `()`，等于中文标点彻底打不出来。
        /// </summary>
        public static bool ImeFullwidthPunct(IntPtr hwnd)
        {
            int m = ImeConversionMode(hwnd);
            if (m < 0) return false;
            return (m & IME_CMODE_NATIVE) != 0 &&
                   (m & (IME_CMODE_SYMBOL | IME_CMODE_FULLSHAPE)) != 0;
        }

        /// <summary>
        /// 这个键敲出来的是不是需要自动配对的符号 —— 返回半角字符，否则 '\0'。
        /// ★问系统"这个 vk 在当前布局下的基础字符"（MapVirtualKey mode 2），别写死 vk 常量，
        ///   也别换成 mode 0（那返回的是扫描码）。
        /// </summary>
        public static char PairCharForKey(int vk, bool shift)
        {
            if (!shift) return '\0';
            if (vk >= 0x60 && vk <= 0x69) return '\0';      // 小键盘不管
            try
            {
                uint baseCh = MapVirtualKey((uint)vk, 2) & 0xFFFF;
                if (baseCh == 0) return '\0';
                char ch = (char)baseCh;
                if (ch == '9') return '(';
                if (ch == '0') return ')';                 // 右半边已在右边时"跨过去"
                if (ch == '\'' || ch == '"') return '"';
                return '\0';
            }
            catch { return '\0'; }
        }

        /// <summary>半角配对字符 -> 输入法此刻真正会打出来的那个（中文标点档换全角）。</summary>
        public static char PairCharForIme(char half, IntPtr hwnd)
        {
            if (half == '(') return ImeFullwidthPunct(hwnd) ? '（' : half;
            // ★右括号必须一起映射：少了这一条，中文标点档下自动配出的 `（` 按
            //   `)` 会走"跨过去"判定失败 → 注入半角 `)`，屏幕上是 `（)）`。
            if (half == ')') return ImeFullwidthPunct(hwnd) ? '）' : half;
            if (half == '"') return ImeFullwidthPunct(hwnd) ? '“' : half;
            return half;
        }

    }
}
