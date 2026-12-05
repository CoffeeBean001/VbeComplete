// COM 接入层：拿到运行中的 VBE 并缓存（全走 IDispatch 后期绑定，不绑 Office 版本）。
// ★三条硬规矩：只有 UI 线程（STA）能调；宿主不在就退避、绝不反复试（失败调用会阻塞
//   到超时，"卡死"就是这么来的）；缓存代理每次用前探活，探活失败立刻丢弃。

using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace VbeComplete
{
    internal static class ComCtx
    {
        // ---- oleaut32!GetActiveObject（.NET 5+ 把这个 API 从 Marshal 上删了） ----
        [DllImport("oleaut32.dll", PreserveSig = false)]
        private static extern void GetActiveObject(ref Guid rclsid, IntPtr pvReserved,
            [MarshalAs(UnmanagedType.IUnknown)] out object ppunk);

        [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
        private static extern int CLSIDFromProgID(string progId, out Guid pclsid);

        /// <summary>按 ProgID 取正在运行的实例；没有实例返回 null（绝不启动新实例）。</summary>
        public static object GetActive(string progId)
        {
            Guid clsid;
            if (CLSIDFromProgID(progId, out clsid) != 0) return null;
            try
            {
                object o;
                GetActiveObject(ref clsid, IntPtr.Zero, out o);
                return o;
            }
            catch (Exception)
            {
                // MK_E_UNAVAILABLE(0x800401E3) = 宿主没在跑，这是正常情况，不是错误
                return null;
            }
        }

        // ------------------------------------------------------------------
        // 宿主探测
        // ★WPS 12 的文字/表格/演示全在同一个 wps.exe（et.exe / wpp.exe 只是转发器），且 WPS
        //   表格在 ROT 里同时注册成 KET.Application 与 Excel.Application。⇒ 不猜单个 ProgID，
        //   改用**候选链**：按前台进程名决定先试谁，先试 KET，免得多宿主同时开着时连错。
        // ------------------------------------------------------------------

        private static string ForegroundProcess()
        {
            try { return Native.ProcessNameOfPid(Native.PidOf(Native.GetForegroundWindow())) ?? ""; }
            catch { return ""; }
        }

        private static bool IsWpsProcess(string proc) =>
            string.Equals(proc, "wps", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(proc, "et", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(proc, "wpp", StringComparison.OrdinalIgnoreCase);

        private static bool IsOfficeProcess(string proc) =>
            string.Equals(proc, "EXCEL", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(proc, "WINWORD", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(proc, "POWERPNT", StringComparison.OrdinalIgnoreCase);

        private static bool IsHostProcess(string proc) => IsWpsProcess(proc) || IsOfficeProcess(proc);

        /// <summary>
        /// 连到的 Application 是不是"前台那个宿主"。
        /// ★Excel 与 WPS 同时开着时 ROT 里两个都在，按候选顺序试会连错 —— 后果是读另一个
        ///   工程的代码（甚至把候选写进另一个宿主）。比 Application.Hwnd 的进程号最准。
        /// </summary>
        private static bool HostPidMatches(object app, uint fgPid)
        {
            if (fgPid == 0) return true;
            try
            {
                long hw = Convert.ToInt64(((dynamic)app).Hwnd);
                if (hw == 0) return true;
                return Native.PidOf(new IntPtr(hw)) == fgPid;
            }
            catch
            {
                // 取不到 Hwnd（个别宿主没这个属性）：别拦着，宁可连上
                return true;
            }
        }

        /// <summary>候选 ProgID（有序）。</summary>
        public static List<string> HostCandidates() => HostCandidates(ForegroundProcess());

        public static List<string> HostCandidates(string proc)
        {
            var list = new List<string>();
            void Add(string id)
            {
                if (!string.IsNullOrEmpty(id) && !list.Contains(id)) list.Add(id);
            }

            if (IsWpsProcess(proc))
            {
                Add("KET.Application");      // WPS 表格
                Add("KWPS.Application");     // WPS 文字
                Add("KWPP.Application");     // WPS 演示
                Add("Excel.Application");    // WPS 表格同时也挂成 Excel.Application
                Add("Word.Application");
                Add("PowerPoint.Application");
                return list;
            }

            // 非 WPS：上次成功的排前面（装多个 Office 时别来回跳）
            if (!string.IsNullOrEmpty(_lastOk)) Add(_lastOk);
            if (string.Equals(proc, "EXCEL", StringComparison.OrdinalIgnoreCase)) Add("Excel.Application");
            else if (string.Equals(proc, "WINWORD", StringComparison.OrdinalIgnoreCase)) Add("Word.Application");
            else if (string.Equals(proc, "POWERPNT", StringComparison.OrdinalIgnoreCase)) Add("PowerPoint.Application");
            Add("Excel.Application");
            Add("Word.Application");
            Add("PowerPoint.Application");
            Add("KET.Application");
            Add("KWPS.Application");
            Add("KWPP.Application");
            return list;
        }

        private static string _lastOk = "";

        public static void NoteHost(string progid) => _lastOk = progid;

        private static object _app;
        private static object _vbe;
        private static DateTime _lastVerify = DateTime.MinValue;

        // ---- 引用份数记账 ----
        // GetActive 每调用一次就给那个 COM 对象的 RCW 计数 +1；多个 ProgID 可能指向
        //   同一个宿主（WPS 的 KET/Excel 都是它），于是同一个 RCW 计数会 >1。
        //   只减一格放不掉 ⇒ WPS 的引用一直挂着 ⇒ 用户关不掉 WPS —— 这正是
        //   "每轮释放"要解决的事。所以自己记着拿了几份，还的时候还同样多。
        private static int _appRefs;
        private static int _vbeRefs;

        // ---- 记账式释放 ----
        // ★出错时（Fail）调用栈上还活着 CodePane / CodeModule 这些**子 RCW**。
        //   这时把父 RCW（VBE / Application）FinalReleaseComObject 掉，父子关系就断了：
        //   子 RCW 成了孤儿，后续一碰就 InvalidComObjectException；而同一个 COM 对象的
        //   RCW 是**共享**的（运行时按 IUnknown 缓存），父 RCW 断开之后重新连上拿到的
        //   可能还是那个已经不能用的 RCW ⇒ "宿主明明在，补全却一直连不上"。
        //   所以 Reset 只**记账**，真正释放推迟到下一次用 COM 之前（那时栈已经干净）。
        private static bool _releasePending;
        private static object _pendApp;
        private static object _pendVbe;
        private static int _pendAppRefs;
        private static int _pendVbeRefs;

        // 失败退避：同一个前台进程 2 秒内不重试。
        // ★键必须是"前台进程名"而不是"时间"：宿主切换了（用户从 WPS 切到 Excel）要立刻重试，
        //   否则"宿主回来了"会被上一次的退避挡死，表现为永远连不上。
        private static string _failKey;
        private static long _failAt;
        private const long FailBackoffMs = 2000;

        /// <summary>VBE 明明有实例、却拿不到 VBE 对象（最常见原因：AccessVBOM=0）。</summary>
        public static bool VbeAccessDenied { get; private set; }

        // ------------------------------------------------------------------
        // WPS 的引用不能常驻
        // ★持有 WPS 的 Application 引用时，用户关 WPS 窗口退不掉（等 25 秒也不动）；
        //   杀掉客户端立刻 1 秒关。⇒ 每轮用完就释放：Begin / End + FinalReleaseComObject，
        //   代价是每轮重新 GetActiveObject（ROT 查找，微秒级）。Office 不在乎这个。
        // ------------------------------------------------------------------
        private static bool _wpsHost;
        private static int _depth;
        private static long _lastReleaseAt;

        public static bool IsWpsHost => _wpsHost;

        public static void Begin() => _depth++;

        /// <summary>
        /// 结束一次 COM 使用期。typing=true（用户正在打字）时不释放 —— 每 80ms 重建连接的
        /// 耗时会盖过快照的 800ms 保鲜期，回车补结构直接失灵。停手就释放。
        /// ★连续打字超过 2 秒强制断一次，避免"边打字边点关闭"时引用一直挂着。
        /// </summary>
        public static void End(bool typing = false)
        {
            if (_depth > 0) _depth--;
            if (_depth > 0 || !_wpsHost) return;
            if (typing && Environment.TickCount64 - _lastReleaseAt < 2000) return;
            Release();
        }

        /// <summary>释放缓存的对象（WPS 上每轮结束都要调；别的宿主只在出错时调）。</summary>
        public static void Release()
        {
            object vbe = _vbe, app = _app;
            int vbeRefs = _vbeRefs, appRefs = _appRefs;
            _vbe = null;
            _app = null;
            _vbeRefs = 0;
            _appRefs = 0;
            _lastVerify = DateTime.MinValue;
            _lastReleaseAt = Environment.TickCount64;
            ReleaseRef(vbe, vbeRefs);
            ReleaseRef(app, appRefs);
            // 之前记账等着释放的，一并还掉（Release 是在一轮轮询结束时调的，栈已经干净）
            ReleaseRef(_pendVbe, _pendVbeRefs);
            ReleaseRef(_pendApp, _pendAppRefs);
            _pendVbe = null;
            _pendApp = null;
            _pendVbeRefs = 0;
            _pendAppRefs = 0;
            _releasePending = false;
        }

        /// <summary>
        /// 归还我们持有的 COM 引用。
        /// <para>★用 <see cref="Marshal.ReleaseComObject(object)"/>（减一格），
        /// **不用 FinalReleaseComObject**：后者把 RCW 与 COM 对象彻底断开（"分离"），
        /// 而运行时缓存里若还有这个 COM 身份，下次拿到的就是那个已经不能用的 RCW；
        /// 它还会把计数一次清零，连同一个 COM 对象上别人持有的引用也一起清掉。
        /// 我们只减自己拿的那几格 —— 计数归零时运行时自然会释放 COM 端的引用，
        /// WPS 照样退得掉。</para>
        /// </summary>
        private static void ReleaseRef(object o, int refs)
        {
            if (o == null || refs <= 0) return;
            for (int i = 0; i < refs; i++)
            {
                try
                {
                    if (!Marshal.IsComObject(o)) break;
                    Marshal.ReleaseComObject(o);
                }
                catch { break; }        // 计数已经归零：说明早就还过了
            }
        }

        /// <summary>把记账等着的那批引用真正还掉（栈干净之后才调）。</summary>
        private static void FlushPending()
        {
            if (!_releasePending) return;
            _releasePending = false;
            ReleaseRef(_pendVbe, _pendVbeRefs);
            ReleaseRef(_pendApp, _pendAppRefs);
            _pendVbe = null;
            _pendApp = null;
            _pendVbeRefs = 0;
            _pendAppRefs = 0;
        }

        private static bool IsWpsProgId(string progid) =>
            progid.StartsWith("KET.", StringComparison.OrdinalIgnoreCase) ||
            progid.StartsWith("KWPS.", StringComparison.OrdinalIgnoreCase) ||
            progid.StartsWith("KWPP.", StringComparison.OrdinalIgnoreCase);

        /// <summary>丢弃缓存（VBE 关掉了 / 报错之后必须调）。</summary>
        public static void Reset()
        {
            // ★只记账，不在这里真的释放 —— 见上面"记账式释放"的说明。
            if (_vbe != null) { _pendVbe = _vbe; _pendVbeRefs = _vbeRefs; }
            if (_app != null) { _pendApp = _app; _pendAppRefs = _appRefs; }
            _vbe = null;
            _app = null;
            _vbeRefs = 0;
            _appRefs = 0;
            _lastVerify = DateTime.MinValue;
            _releasePending = true;
        }

        /// <summary>
        /// 拿 VBE 对象。verify=true 时顺带探一次 ActiveCodePane（更慢但更准）。
        /// 返回 null 表示"现在拿不到"，调用方必须安静退出。
        /// </summary>
        public static dynamic Vbe(bool verify = true)
        {
            // 上一次 Reset 记账等着释放的引用，在这里还掉 —— 此刻调用栈上已经没有
            //   活着的子 RCW 了（Reset 的调用点都已经退栈），是最安全的时机。
            FlushPending();

            if (_vbe != null)
            {
                if (!verify) return _vbe;
                // 200ms 内的重复探活没有意义，直接给
                if ((DateTime.UtcNow - _lastVerify).TotalMilliseconds < 200) return _vbe;
                _lastVerify = DateTime.UtcNow;
                try
                {
                    object cp = ((dynamic)_vbe).ActiveCodePane;
                    if (cp != null) return _vbe;
                }
                catch { }
                Reset();
                // 探活失败时栈上没有活的子 RCW（cp 为 null 或取的时候抛了），
                //   此刻把记账的引用真正还掉，后面重连才不会拿到重复的 RCW。
                FlushPending();
            }

            string key = ForegroundProcess();
            uint fgPid = Native.PidOf(Native.GetForegroundWindow());
            bool fgIsHost = IsHostProcess(key);
            long now = Environment.TickCount64;
            if (key == _failKey && now - _failAt < FailBackoffMs) return null;

            bool anyHost = false;
            string lastProgid = "";
            Exception lastErr = null;

            foreach (var progid in HostCandidates(key))
            {
                object app = GetActive(progid);
                if (app == null) continue;
                // 前台确实是某个宿主、而这个实例不是它 ⇒ 是另一个宿主，跳过
                if (fgIsHost && !HostPidMatches(app, fgPid)) { ReleaseRef(app, 1); continue; }
                anyHost = true;
                try
                {
                    dynamic dapp = app;
                    dynamic vbe = dapp.VBE;
                    if (ReferenceEquals(vbe, null))
                    {
                        lastProgid = progid;
                        ReleaseRef(app, 1);      // 这份引用是我们拿的，不要白拿
                        continue;
                    }

                    _app = app;
                    _appRefs = 1;             // GetActive 给的一份
                    _vbe = vbe;
                    _vbeRefs = 1;             // `app.VBE` 属性取出来的一份
                    _lastVerify = DateTime.UtcNow;
                    _failKey = null;
                    VbeAccessDenied = false;
                    _wpsHost = IsWpsProgId(progid);
                    NoteHost(progid);
                    return _vbe;
                }
                catch (Exception e)
                {
                    // 有实例、但 VBE 拿不到：多半是"信任对 VBA 工程对象模型的访问"没开
                    lastErr = e;
                    lastProgid = progid;
                    // 这一份引用是我们拿的（还没被 _app 接管就）要还回去，
                    //   不然每换一个候选宿主就漏一份引用 —— WPS 上会攒成"退不掉"。
                    if (!ReferenceEquals(_app, app)) ReleaseRef(app, 1);
                }
            }

            if (anyHost && lastErr != null && Native.VbeFrameExists())
            {
                // VBE 窗口在、VBE 对象却拿不到 ⇒ 就是"信任对 VBA 工程对象模型的访问"没开
                // （WPS 默认 AccessVBOM=0）。VBE 压根没打开时不是错误，安静等下一次。
                VbeAccessDenied = true;
            }

            _failKey = key;
            _failAt = now;
            return null;
        }

        public static bool Available => _vbe != null;
    }
}
