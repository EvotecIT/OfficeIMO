using System.Runtime.InteropServices;
#if NET8_0_OR_GREATER
using System.Runtime.Versioning;
#endif

namespace OfficeIMO.Workflows;

#if NET8_0_OR_GREATER
[SupportedOSPlatform("windows")]
#endif
internal static partial class WindowsPdfPrinter {
    // IPrintDocumentPackageStatusEvent inherits IDispatch. The package target calls its typed
    // PackageStatusUpdated slot. Keep this sink alive until the last COM reference is released.
    private sealed class PackageEvents : IDisposable {
        internal static readonly Guid EventId = new("ed90c8ad-5c34-4d05-a1ec-0e8a9b3ad7af");
        private static readonly Guid DispatchId = new("00020400-0000-0000-C000-000000000046");
        private static readonly Guid UnknownId = new("00000000-0000-0000-C000-000000000046");
        private delegate int Query(IntPtr self, ref Guid id, out IntPtr result);
        private delegate int Reference(IntPtr self);
        private delegate int Count(IntPtr self, out uint count);
        private delegate int TypeInfo(IntPtr self, int index, int locale, IntPtr info);
        private delegate int Names(IntPtr self, IntPtr iid, IntPtr names, int count, int locale, IntPtr ids);
        private delegate int Invoke(IntPtr self, int id, IntPtr iid, int locale, ushort flags, IntPtr args, IntPtr result, IntPtr error, IntPtr arg);
        private delegate int Updated(IntPtr self, IntPtr status);

        private const int NotImplemented = unchecked((int)0x80004001);
        private readonly Delegate[] _methods;
        private GCHandle _root;
        private int _references = 1;
        private int _released;
        private readonly object _gate = new();
        private int _completion;
        private int _error;
        private volatile int _job;
        internal string? JobId => _job > 0 ? _job.ToString(System.Globalization.CultureInfo.InvariantCulture) : null;
        internal IntPtr Pointer { get; }

        internal PackageEvents() {
            _methods = [
                new Query(QueryInterface), new Reference(AddRef), new Reference(Release),
                new Count((IntPtr self, out uint count) => { count = 0; return 0; }),
                new TypeInfo((_, _, _, _) => NotImplemented), new Names((_, _, _, _, _, _) => NotImplemented),
                new Invoke((_, _, _, _, _, _, _, _, _) => NotImplemented), new Updated(Status)
            ];
            Pointer = Marshal.AllocHGlobal((_methods.Length + 1) * IntPtr.Size);
            try {
                Marshal.WriteIntPtr(Pointer, IntPtr.Add(Pointer, IntPtr.Size));
                void Bind<T>(int slot) where T : Delegate =>
                    Marshal.WriteIntPtr(Pointer, (slot + 1) * IntPtr.Size, Marshal.GetFunctionPointerForDelegate<T>((T)_methods[slot]));
                Bind<Query>(0);
                Bind<Reference>(1);
                Bind<Reference>(2);
                Bind<Count>(3);
                Bind<TypeInfo>(4);
                Bind<Names>(5);
                Bind<Invoke>(6);
                Bind<Updated>(7);
                _root = GCHandle.Alloc(this);
            } catch {
                Marshal.FreeHGlobal(Pointer);
                throw;
            }
        }

        private int QueryInterface(IntPtr self, ref Guid id, out IntPtr result) {
            if (id == UnknownId || id == DispatchId || id == EventId) {
                result = self;
                AddRef(self);
                return 0;
            }
            result = IntPtr.Zero;
            return unchecked((int)0x80004002);
        }

        private int AddRef(IntPtr self) => Interlocked.Increment(ref _references);
        private int Release(IntPtr self) {
            int remaining = Interlocked.Decrement(ref _references);
            if (remaining == 0) {
                Marshal.FreeHGlobal(Pointer);
                _root.Free();
            }
            return remaining;
        }

        private int Status(IntPtr self, IntPtr status) {
            lock (_gate) {
                int job = Marshal.ReadInt32(status);
                if (job > 0) _job = job;
                _completion = Marshal.ReadInt32(status, 16);
                _error = Marshal.ReadInt32(status, 20);
                Monitor.PulseAll(_gate);
            }
            return 0;
        }

        internal string Wait(bool requireOutput, CancellationToken token) {
            var clock = System.Diagnostics.Stopwatch.StartNew();
            lock (_gate) {
                while (_completion == 0 && (requireOutput || JobId == null)) {
                    token.ThrowIfCancellationRequested();
                    if (clock.Elapsed > TimeSpan.FromSeconds(60)) throw new TimeoutException("The Windows XPS target did not acknowledge the job.");
                    Monitor.Wait(_gate, 100);
                }
                Marshal.ThrowExceptionForHR(_error);
                if (_completion > 1) throw new IOException("Windows canceled or failed the XPS job.");
                return JobId ?? throw new IOException("Windows did not report the XPS job identifier.");
            }
        }

        public void Dispose() {
            if (Interlocked.Exchange(ref _released, 1) == 0) Release(Pointer);
        }
    }
}
