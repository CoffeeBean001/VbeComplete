// 直接调 IDispatch::Invoke，只为了那几个带 ByRef 出参的 VBA 方法
// （`CodePane.GetSelection` 四个 ByRef Long，dynamic 后期绑定调不了）。
// 只支持本项目用到的形状（全 byref Long 出参、无入参），不做通用 COM 框架。

using System;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

namespace VbeComplete
{
    internal static class ComCall
    {
        private const ushort VT_BYREF = 0x4000;
        private const ushort VT_I4 = 0x0003;
        private const ushort DISPATCH_METHOD = 0x01;

        // x64 上 VARIANT 是 24 字节（vt 2 + 保留 6 + union 16）。
        // 本项目只发布 win-x64；x86 下这里会是错的，所以进程位数不对就整体放弃。
        [StructLayout(LayoutKind.Explicit, Size = 24)]
        private struct VARIANT
        {
            [FieldOffset(0)] public ushort vt;
            [FieldOffset(8)] public IntPtr byref;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct DISPPARAMS
        {
            public IntPtr rgvarg;
            public IntPtr rgdispidNamedArgs;
            public int cArgs;
            public int cNamedArgs;
        }

        [ComImport]
        [Guid("00020400-0000-0000-C000-000000000046")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IDispatchRaw
        {
            [PreserveSig] int GetTypeInfoCount(out uint pctinfo);
            [PreserveSig] int GetTypeInfo(uint iTInfo, int lcid, out IntPtr ppTInfo);
            [PreserveSig] int GetIDsOfNames(ref Guid riid,
                [MarshalAs(UnmanagedType.LPArray, ArraySubType = UnmanagedType.LPWStr)] string[] rgszNames,
                uint cNames, int lcid,
                [MarshalAs(UnmanagedType.LPArray)] int[] rgDispId);
            [PreserveSig] int Invoke(int dispIdMember, ref Guid riid, int lcid, ushort wFlags,
                ref DISPPARAMS pDispParams, IntPtr pVarResult, IntPtr pExcepInfo, IntPtr puArgErr);
        }

        private static readonly bool _ok = Environment.Is64BitProcess;

        /// <summary>
        /// 每个 COM 对象 + 方法名 → dispId。`GetIDsOfNames` 是一次真正的跨进程
        /// COM 往返（不是纯算术），而 GetSelection 在打字时每 50ms 就要调一次。
        /// 用 ConditionalWeakTable：键是 RCW（弱引用），宿主关掉 / 换工程时自然回收，
        /// 不会把旧对象的引用一直吊着。
        /// </summary>
        private static readonly ConditionalWeakTable<object, DispIdEntry> _dispIds =
            new ConditionalWeakTable<object, DispIdEntry>();

        private sealed class DispIdEntry
        {
            public string Method;
            public int Id;
        }

        private static int DispIdOf(object target, IDispatchRaw disp, string method)
        {
            DispIdEntry e;
            if (_dispIds.TryGetValue(target, out e) &&
                string.Equals(e.Method, method, StringComparison.Ordinal))
                return e.Id;

            int[] ids = new int[1];
            Guid iid = Guid.Empty;
            int hr = disp.GetIDsOfNames(ref iid, new[] { method }, 1, 0, ids);
            if (hr != 0 || ids[0] < 0) return -1;

            _dispIds.Remove(target);
            _dispIds.Add(target, new DispIdEntry { Method = method, Id = ids[0] });
            return ids[0];
        }

        /// <summary>
        /// 调一个"四个 ByRef Long 出参"的方法（目前只有 GetSelection 是这个形状）。
        /// 顺序按源码参数顺序给出；内部按 COM 规矩逆序摆放。
        /// </summary>
        public static bool CallFourOut(object target, string method,
            out int a, out int b, out int c, out int d)
        {
            a = b = c = d = 0;
            if (!_ok || target == null || string.IsNullOrEmpty(method)) return false;

            IntPtr pDisp = IntPtr.Zero;
            IntPtr args = IntPtr.Zero;
            IntPtr ints = IntPtr.Zero;
            IDispatchRaw disp = null;
            try
            {
                pDisp = Marshal.GetIDispatchForObject(target);
                disp = (IDispatchRaw)Marshal.GetObjectForIUnknown(pDisp);
                if (disp == null) return false;

                int id = DispIdOf(target, disp, method);
                if (id < 0) return false;

                const int n = 4;
                int varSize = Marshal.SizeOf(typeof(VARIANT));
                args = Marshal.AllocHGlobal(varSize * n);
                ints = Marshal.AllocHGlobal(sizeof(int) * n);
                for (int i = 0; i < n; i++) Marshal.WriteInt32(ints, i * sizeof(int), 0);
                for (int i = 0; i < varSize * n; i++) Marshal.WriteByte(args, i, 0);

                // rgvarg 是【逆序】的：最后一个参数在最前面
                for (int i = 0; i < n; i++)
                {
                    int paramIndex = n - 1 - i;
                    IntPtr slot = IntPtr.Add(args, i * varSize);
                    Marshal.WriteInt16(slot, 0, unchecked((short)(VT_BYREF | VT_I4)));
                    Marshal.WriteIntPtr(slot, 8, IntPtr.Add(ints, paramIndex * sizeof(int)));
                }

                DISPPARAMS dp = new DISPPARAMS
                {
                    rgvarg = args,
                    rgdispidNamedArgs = IntPtr.Zero,
                    cArgs = n,
                    cNamedArgs = 0,
                };

                Guid iid = Guid.Empty;
                int hr = disp.Invoke(id, ref iid, 0, DISPATCH_METHOD, ref dp,
                    IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
                if (hr != 0) return false;

                a = Marshal.ReadInt32(ints, 0);
                b = Marshal.ReadInt32(ints, 1 * sizeof(int));
                c = Marshal.ReadInt32(ints, 2 * sizeof(int));
                d = Marshal.ReadInt32(ints, 3 * sizeof(int));
                return true;
            }
            catch { return false; }
            finally
            {
                // ★`GetObjectForIUnknown` 又 AddRef 了一次，必须配对释放。
                //   这条路径在打字时每 50ms 走一次（每次读选区都调 GetSelection），
                //   漏掉的话 RCW 的引用计数只增不减 —— 宿主（Excel）永远关不掉，
                //   进程也会一直挂着。只 Release 原始指针会漏掉这一处。
                if (disp != null) { try { Marshal.ReleaseComObject(disp); } catch { } }
                if (ints != IntPtr.Zero) Marshal.FreeHGlobal(ints);
                if (args != IntPtr.Zero) Marshal.FreeHGlobal(args);
                if (pDisp != IntPtr.Zero) Marshal.Release(pDisp);
            }
        }
    }
}
