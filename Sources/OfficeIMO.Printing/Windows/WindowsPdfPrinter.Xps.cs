using System.Runtime.InteropServices;
#if NET8_0_OR_GREATER
using System.Runtime.Versioning;
#endif

namespace OfficeIMO.Printing;

#if NET8_0_OR_GREATER
[SupportedOSPlatform("windows")]
#endif
internal static partial class WindowsPdfPrinter {
    // Slots follow DocumentTarget.h, XpsObjectModel.h and XpsObjectModel_1.h. All COM calls
    // except the status sink stay on the worker that opened the PrintTicket provider.
    private sealed class XpsTarget : IDisposable {
        private delegate int Get(IntPtr self, out IntPtr value);
        private delegate int At(IntPtr self, uint index, out IntPtr value);
        private delegate int SubTarget(IntPtr self, ref Guid type, ref Guid iid, out IntPtr target);
        private delegate int Start(IntPtr self, [MarshalAs(UnmanagedType.LPWStr)] string printer,
            [MarshalAs(UnmanagedType.LPWStr)] string name, IntPtr output, IntPtr ticket, out IntPtr target);
        private delegate int Find(IntPtr self, ref Guid iid, out IntPtr point);
        private delegate int Advise(IntPtr self, IntPtr sink, out uint cookie);
        private delegate int Unadvise(IntPtr self, uint cookie);
        private delegate int ReadPackage(IntPtr self, IntPtr stream, int reuse, out IntPtr package);
        private delegate int PartUri(IntPtr self, [MarshalAs(UnmanagedType.LPWStr)] string path, out IntPtr uri);
        private delegate int Writer(IntPtr self, IntPtr sequence, IntPtr discard, out IntPtr writer);
        private delegate int Document(IntPtr self, IntPtr name, IntPtr ticket, IntPtr structure, IntPtr signatures, IntPtr fonts);
        private delegate int Dimensions(IntPtr self, out PageSize size);
        private delegate int Page(IntPtr self, IntPtr page, ref PageSize size, IntPtr discard, IntPtr fragments, IntPtr ticket, IntPtr thumbnail);
        private delegate int Finish(IntPtr self);

        [StructLayout(LayoutKind.Sequential)]
        private struct PageSize { internal float Width, Height; }

        [DllImport("ole32.dll")]
        private static extern int CoCreateInstance(ref Guid clsid, IntPtr outer, uint context, ref Guid iid, out IntPtr instance);

        private readonly Stack<IntPtr> _owned = new();

        private static T Method<T>(IntPtr self, int slot) where T : Delegate =>
            Marshal.GetDelegateForFunctionPointer<T>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(self), slot * IntPtr.Size));

        private IntPtr Own(IntPtr value) {
            if (value == IntPtr.Zero) throw new COMException("The print target returned an empty interface.");
            _owned.Push(value);
            return value;
        }

        private IntPtr Read(IntPtr self, int slot) {
            Marshal.ThrowExceptionForHR(Method<Get>(self, slot)(self, out var value));
            return Own(value);
        }

        private IntPtr Item(IntPtr collection, int index) {
            Marshal.ThrowExceptionForHR(Method<At>(collection, 4)(collection, (uint)index, out var item));
            return Own(item);
        }

        internal PrintSubmission? Send(PrintJob job, PrintDeliveryOptions options, byte[] package, byte[] ticket, string? output, CancellationToken token) {
            var clsid = new Guid("348ef17d-6c81-4982-92b4-ee188a43867a");
            var iid = new Guid("d2959bf7-b31b-4a3d-9600-712eb1335ba4");
            if (CoCreateInstance(ref clsid, IntPtr.Zero, 1, ref iid, out var factory) < 0) return null;
            Own(factory);
            // The object model loads markup lazily. Read every page before the spooler can
            // accept any pages, releasing geometry between reads.
            try {
                using var validation = new XpsTarget();
                validation.Validate(package, job.Plan.Sheets.Count, token);
            } catch (COMException) {
                return null;
            }
            var input = Own(Ticket.CreateStream(package));
            var settings = Own(Ticket.CreateStream(ticket));
            using var spool = output == null ? null : new FileSpool(output);
            var file = spool?.Stream ?? IntPtr.Zero;
            using var events = new PackageEvents();
            token.ThrowIfCancellationRequested();
            int hr = Method<Start>(factory, 3)(factory, options.Printer, options.JobName, file, settings, out var target);
            if (hr < 0 && target == IntPtr.Zero) return null;
            Own(target);
            uint cookie = 0;
            IntPtr point = IntPtr.Zero;
            try {
                Marshal.ThrowExceptionForHR(hr);
                var containerId = new Guid("B196B284-BAB4-101A-B69C-00AA00341D07");
#if NET8_0_OR_GREATER
                Marshal.ThrowExceptionForHR(Marshal.QueryInterface(target, in containerId, out var container));
#else
                Marshal.ThrowExceptionForHR(Marshal.QueryInterface(target, ref containerId, out var container));
#endif
                Own(container);
                Guid eventId = PackageEvents.EventId;
                Marshal.ThrowExceptionForHR(Method<Find>(container, 4)(container, ref eventId, out point));
                Own(point);
                Marshal.ThrowExceptionForHR(Method<Advise>(point, 5)(point, events.Pointer, out cookie));
                var xpsType = new Guid("9cae40a8-ded1-41c9-a9fd-d735ef33aeda");
                var xpsId = new Guid("3b0b6d38-53ad-41da-b212-d37637a6714e");
                Marshal.ThrowExceptionForHR(Method<SubTarget>(target, 4)(target, ref xpsType, ref xpsId, out var xps));
                Own(xps);
                WritePages(xps, input, job.Plan.Sheets.Count, token);
                string id = events.Wait(output != null, token);
                if (spool != null) {
                    _ = Method<Unadvise>(point, 6)(point, cookie);
                    cookie = 0;
                    Dispose();
                    target = IntPtr.Zero;
                    spool.Publish(output!);
                }
                return new PrintSubmission(options.Printer, id, job.Plan.Sheets.Count, options.Copies, output) { DeliveryFormat = PrintDeliveryFormat.Xps };
            } catch (Exception error) {
                if (target != IntPtr.Zero) _ = Method<Finish>(target, 5)(target);
                throw PrinterException.Uncertain(events.JobId, error);
            } finally {
                if (cookie != 0) _ = Method<Unadvise>(point, 6)(point, cookie);
            }
        }

        private sealed class FileSpool : IDisposable {
            [DllImport("shlwapi.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
            private static extern int SHCreateStreamOnFileEx(string path, uint mode, uint attributes,
                int create, IntPtr template, out IntPtr stream);

            private readonly string _path;
            private bool _published;
            internal IntPtr Stream { get; private set; }

            internal FileSpool(string destination) {
                _path = Path.Combine(Path.GetDirectoryName(destination)!, Path.GetRandomFileName());
                // STGM_READWRITE | STGM_SHARE_EXCLUSIVE | STGM_FAILIFTHERE
                Marshal.ThrowExceptionForHR(SHCreateStreamOnFileEx(_path, 0x12, 0x80, 1, IntPtr.Zero, out var stream));
                Stream = stream;
            }

            internal void Publish(string destination) {
                Close();
                if (new FileInfo(_path).Length == 0) throw new IOException("The XPS printer returned no output.");
                File.Move(_path, destination);
                _published = true;
            }

            private void Close() {
                if (Stream != IntPtr.Zero) Marshal.Release(Stream);
                Stream = IntPtr.Zero;
            }

            public void Dispose() {
                Close();
                if (_published) return;
                try { File.Delete(_path); }
                catch (Exception error) when (error is IOException or UnauthorizedAccessException) { }
            }
        }

        private void Validate(byte[] bytes, int count, CancellationToken token) {
            var clsid = new Guid("E974D26D-3D9B-4D47-88CC-3872F2DC3585");
            var iid = new Guid("f9b2a685-a50d-4fc2-b764-b56e093ea0ca");
            Marshal.ThrowExceptionForHR(CoCreateInstance(ref clsid, IntPtr.Zero, 1, ref iid, out var factory));
            Own(factory);
            var input = Own(Ticket.CreateStream(bytes));
            Marshal.ThrowExceptionForHR(Method<ReadPackage>(factory, 5)(factory, input, 1, out var package));
            Own(package);
            var pages = Read(Item(Read(Read(package, 3), 6), 0), 6);
            for (int i = 0; i < count; i++) {
                token.ThrowIfCancellationRequested();
                var reference = Item(pages, i);
                Read(reference, 4);
                Marshal.Release(_owned.Pop());
                Marshal.ThrowExceptionForHR(Method<Finish>(reference, 6)(reference));
                Marshal.Release(_owned.Pop());
            }
        }

        private void WritePages(IntPtr xps, IntPtr input, int count, CancellationToken token) {
            var factory = Read(xps, 4);
            Marshal.ThrowExceptionForHR(Method<ReadPackage>(factory, 5)(factory, input, 1, out var package));
            Own(package);
            var sequence = Read(package, 3);
            var document = Item(Read(sequence, 6), 0);
            var pages = Read(document, 6);
            Marshal.ThrowExceptionForHR(Method<PartUri>(factory, 38)(factory, "/DiscardControl.xml", out var discard));
            Own(discard);
            Marshal.ThrowExceptionForHR(Method<Writer>(xps, 3)(xps, Read(sequence, 3), discard, out var writer));
            Own(writer);
            Marshal.ThrowExceptionForHR(Method<Document>(writer, 3)(writer, Read(document, 3), default, default, default, default));
            for (int i = 0; i < count; i++) {
                token.ThrowIfCancellationRequested();
                int depth = _owned.Count;
                var reference = Item(pages, i);
                var page = Read(reference, 4);
                Marshal.ThrowExceptionForHR(Method<Dimensions>(page, 7)(page, out var size));
                Marshal.ThrowExceptionForHR(Method<Page>(writer, 4)(writer, page, ref size, default, default, default, default));
                Marshal.ThrowExceptionForHR(Method<Finish>(reference, 6)(reference));
                while (_owned.Count > depth) Marshal.Release(_owned.Pop());
            }
            token.ThrowIfCancellationRequested();
            Marshal.ThrowExceptionForHR(Method<Finish>(writer, 6)(writer));
        }

        public void Dispose() {
            while (_owned.Count > 0) Marshal.Release(_owned.Pop());
        }
    }
}
