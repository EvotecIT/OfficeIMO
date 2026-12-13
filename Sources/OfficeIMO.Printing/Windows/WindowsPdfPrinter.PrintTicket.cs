using System.ComponentModel;
using System.Runtime.InteropServices;
#if NET8_0_OR_GREATER
using System.Runtime.Versioning;
#endif

namespace OfficeIMO.Printing;

#if NET8_0_OR_GREATER
[SupportedOSPlatform("windows")]
#endif
internal static partial class WindowsPdfPrinter {
    /// <summary>Reads what the queue's PrintCapabilities offer; a driver without a PrintTicket provider offers nothing.</summary>
    private static WindowsPrintTicket.Support ReadTicketSupport(string printerName) {
        using PrintTicketProvider? provider = PrintTicketProvider.TryOpen(printerName);
        if (provider is null) return WindowsPrintTicket.Support.None;
        try {
            return WindowsPrintTicket.ReadSupport(provider.GetCapabilities());
        } catch (Exception error) when (error is COMException or InvalidOperationException or System.Xml.XmlException) {
            return WindowsPrintTicket.Support.None;
        }
    }

    /// <summary>
    /// Returns the driver defaults with the selected Print Schema features merged in by the driver, as a DEVMODE of the same size. Selections
    /// the driver leaves out while merging are removed from <paramref name="selections"/> and returned in <paramref name="dropped"/>.
    /// </summary>
    private static byte[] ApplyTicket(PrintTicketProvider provider, byte[] driverDefaults, ref IReadOnlyList<WindowsPrintTicket.Selection> selections,
        out IReadOnlyList<WindowsPrintTicket.Selection> dropped) {
        var left = new List<WindowsPrintTicket.Selection>();
        dropped = left;
        while (selections.Count > 0) {
            byte[] merged = provider.Merge(provider.DevModeToTicket(driverDefaults), WindowsPrintTicket.BuildDelta(selections));
            if (WindowsPrintTicket.FindDropped(selections, merged) is { } refused) {
                // Merged again without it, because the driver may have resolved a conflict by dropping this one.
                left.Add(refused);
                selections = selections.Where(selection => selection != refused).ToArray();
                continue;
            }
            byte[] mode = provider.TicketToDevMode(merged);
            if (mode.Length != driverDefaults.Length) throw new InvalidOperationException("The printer driver returned settings of an unexpected size.");
            return mode;
        }
        return driverDefaults;
    }

    /// <summary>Drops selections the DEVMODE the job will use no longer carries after the driver merged the other settings.</summary>
    private static void VerifyTicket(PrintTicketProvider provider, IntPtr mode, int modeBytes, ref IReadOnlyList<WindowsPrintTicket.Selection> selections,
        WindowsJobSettings settings) {
        if (selections.Count == 0) return;
        var current = new byte[modeBytes];
        Marshal.Copy(mode, current, 0, modeBytes);
        byte[] ticket = provider.DevModeToTicket(current);
        while (WindowsPrintTicket.FindDropped(selections, ticket) is { } refused) {
            settings.Drop(refused);
            selections = selections.Where(selection => selection != refused).ToArray();
        }
    }

    /// <summary>Applies Print Schema selections to a queue's default settings and returns the resulting DEVMODE; used by the Windows qualification.</summary>
    internal static byte[] ApplyTicketToDefaults(string printerName, IReadOnlyList<WindowsPrintTicket.Selection> selections) {
        using PrintTicketProvider provider = PrintTicketProvider.TryOpen(printerName) ?? throw new NotSupportedException("The printer driver has no PrintTicket provider.");
        byte[] mode = ApplyTicket(provider, ReadDefaultDevMode(printerName), ref selections, out IReadOnlyList<WindowsPrintTicket.Selection> dropped);
        return dropped.Count == 0 ? mode : throw new InvalidOperationException($"The printer did not accept {dropped[0].Feature}={dropped[0].Option}.");
    }

    private static byte[] ReadDefaultDevMode(string printerName) {
        if (!Native.OpenPrinter(printerName, out IntPtr handle, IntPtr.Zero)) throw new Win32Exception();
        IntPtr mode = IntPtr.Zero;
        try {
            int bytes = Native.DocumentProperties(IntPtr.Zero, handle, printerName, IntPtr.Zero, IntPtr.Zero, 0);
            if (bytes < 102 || bytes > 1024 * 1024) throw new InvalidOperationException("The printer did not return valid settings.");
            mode = Marshal.AllocHGlobal(bytes);
            if (Native.DocumentProperties(IntPtr.Zero, handle, printerName, mode, IntPtr.Zero, 2) != 1) throw new Win32Exception();
            var result = new byte[bytes];
            Marshal.Copy(mode, result, 0, bytes);
            return result;
        } finally {
            if (mode != IntPtr.Zero) Marshal.FreeHGlobal(mode);
            _ = Native.ClosePrinter(handle);
        }
    }

    /// <summary>
    /// A PrintTicket provider (prntvpt.dll) for one queue. Its calls must stay on the opening thread, which is initialized for COM
    /// here when the runtime has not done so already.
    /// </summary>
    private sealed class PrintTicketProvider : IDisposable {
        private const int JobScope = 2, UserDefaultDevMode = 0, ChangedMode = unchecked((int)0x80010106);
        private const int MaximumBytes = 16 * 1024 * 1024;
        private IntPtr _handle;
        private readonly bool _uninitialize;

        private PrintTicketProvider(IntPtr handle, bool uninitialize) {
            _handle = handle;
            _uninitialize = uninitialize;
        }

        internal static PrintTicketProvider? TryOpen(string printerName) {
            int initialized = Ticket.CoInitializeEx(IntPtr.Zero, 0);
            bool uninitialize = initialized >= 0;
            if (initialized < 0 && initialized != ChangedMode) return null;
            int result;
            IntPtr handle;
            try {
                result = Ticket.PTOpenProvider(printerName, 1, out handle);
            } catch (Exception error) when (error is DllNotFoundException or EntryPointNotFoundException) {
                result = -1;
                handle = IntPtr.Zero;
            }
            if (result < 0 || handle == IntPtr.Zero) {
                if (uninitialize) Ticket.CoUninitialize();
                return null;
            }
            return new PrintTicketProvider(handle, uninitialize);
        }

        internal byte[] GetCapabilities() {
            IntPtr output = Ticket.CreateStream(null);
            try {
                Check(Ticket.PTGetPrintCapabilities(_handle, IntPtr.Zero, output, out IntPtr message), message, "read the printer's capabilities");
                return Ticket.ReadStream(output, MaximumBytes);
            } finally { Marshal.Release(output); }
        }

        internal byte[] DevModeToTicket(byte[] mode) {
            IntPtr output = Ticket.CreateStream(null);
            IntPtr buffer = Marshal.AllocHGlobal(mode.Length);
            try {
                Marshal.Copy(mode, 0, buffer, mode.Length);
                int result = Ticket.PTConvertDevModeToPrintTicket(_handle, (uint)mode.Length, buffer, JobScope, output);
                if (result < 0) throw new COMException("The printer driver could not describe its settings as a print ticket.", result);
                return Ticket.ReadStream(output, MaximumBytes);
            } finally {
                Marshal.FreeHGlobal(buffer);
                Marshal.Release(output);
            }
        }

        internal byte[] Merge(byte[] baseTicket, byte[] delta) {
            IntPtr first = Ticket.CreateStream(baseTicket), second = Ticket.CreateStream(delta), output = Ticket.CreateStream(null);
            try {
                Check(Ticket.PTMergeAndValidatePrintTicket(_handle, first, second, JobScope, output, out IntPtr message), message, "merge the print ticket");
                return Ticket.ReadStream(output, MaximumBytes);
            } finally {
                Marshal.Release(first);
                Marshal.Release(second);
                Marshal.Release(output);
            }
        }

        internal byte[] TicketToDevMode(byte[] ticket) {
            IntPtr input = Ticket.CreateStream(ticket);
            IntPtr mode = IntPtr.Zero;
            try {
                Check(Ticket.PTConvertPrintTicketToDevMode(_handle, input, UserDefaultDevMode, JobScope, out uint bytes, out mode, out IntPtr message),
                    message, "turn the print ticket into printer settings");
                if (mode == IntPtr.Zero || bytes < 102 || bytes > 1024 * 1024) throw new InvalidOperationException("The printer driver returned invalid settings.");
                var result = new byte[bytes];
                Marshal.Copy(mode, result, 0, (int)bytes);
                return result;
            } finally {
                if (mode != IntPtr.Zero) _ = Ticket.PTReleaseMemory(mode);
                Marshal.Release(input);
            }
        }

        public void Dispose() {
            if (_handle == IntPtr.Zero) return;
            _ = Ticket.PTCloseProvider(_handle);
            _handle = IntPtr.Zero;
            if (_uninitialize) Ticket.CoUninitialize();
        }

        private static void Check(int result, IntPtr message, string action) {
            string? text = null;
            if (message != IntPtr.Zero) {
                text = Marshal.PtrToStringBSTR(message);
                Marshal.FreeBSTR(message);
            }
            if (result < 0) throw new COMException($"The printer driver could not {action}" + (string.IsNullOrWhiteSpace(text) ? "." : ": " + text), result);
        }
    }

    private static class Ticket {
        [DllImport("prntvpt.dll", CharSet = CharSet.Unicode)]
        internal static extern int PTOpenProvider(string printerName, uint version, out IntPtr provider);
        [DllImport("prntvpt.dll")]
        internal static extern int PTCloseProvider(IntPtr provider);
        [DllImport("prntvpt.dll")]
        internal static extern int PTGetPrintCapabilities(IntPtr provider, IntPtr ticket, IntPtr capabilities, out IntPtr errorMessage);
        [DllImport("prntvpt.dll")]
        internal static extern int PTConvertDevModeToPrintTicket(IntPtr provider, uint devModeBytes, IntPtr devMode, int scope, IntPtr ticket);
        [DllImport("prntvpt.dll")]
        internal static extern int PTConvertPrintTicketToDevMode(IntPtr provider, IntPtr ticket, int baseType, int scope, out uint devModeBytes,
            out IntPtr devMode, out IntPtr errorMessage);
        [DllImport("prntvpt.dll")]
        internal static extern int PTMergeAndValidatePrintTicket(IntPtr provider, IntPtr baseTicket, IntPtr deltaTicket, int scope, IntPtr result,
            out IntPtr errorMessage);
        [DllImport("prntvpt.dll")]
        internal static extern int PTReleaseMemory(IntPtr buffer);
        [DllImport("ole32.dll")]
        internal static extern int CoInitializeEx(IntPtr reserved, uint model);
        [DllImport("ole32.dll")]
        internal static extern void CoUninitialize();
        [DllImport("shlwapi.dll", EntryPoint = "SHCreateMemStream")]
        private static extern IntPtr SHCreateMemStream(byte[]? initial, uint bytes);

        // IStream methods by vtable slot: IUnknown takes 0-2, ISequentialStream::Read is 3, IStream::Seek is 5.
        [UnmanagedFunctionPointer(CallingConvention.StdCall)]
        private delegate int ReadMethod(IntPtr stream, IntPtr buffer, uint bytes, out uint read);
        [UnmanagedFunctionPointer(CallingConvention.StdCall)]
        private delegate int SeekMethod(IntPtr stream, long move, uint origin, out ulong position);

        /// <summary>A memory IStream holding <paramref name="content"/>, positioned at its start; the caller releases it.</summary>
        internal static IntPtr CreateStream(byte[]? content) {
            IntPtr stream = SHCreateMemStream(content, content is null ? 0u : (uint)content.Length);
            if (stream == IntPtr.Zero) throw new OutOfMemoryException("A print ticket stream could not be created.");
            return stream;
        }

        internal static byte[] ReadStream(IntPtr stream, int maximumBytes) {
            IntPtr table = Marshal.ReadIntPtr(stream);
            var seek = Marshal.GetDelegateForFunctionPointer<SeekMethod>(Marshal.ReadIntPtr(table, 5 * IntPtr.Size));
            var read = Marshal.GetDelegateForFunctionPointer<ReadMethod>(Marshal.ReadIntPtr(table, 3 * IntPtr.Size));
            Marshal.ThrowExceptionForHR(seek(stream, 0, 2, out ulong length));
            if (length > (ulong)maximumBytes) throw new InvalidOperationException("The printer returned a print ticket document that is too large.");
            Marshal.ThrowExceptionForHR(seek(stream, 0, 0, out _));
            var content = new byte[(int)length];
            IntPtr buffer = Marshal.AllocHGlobal(Math.Max(1, content.Length));
            try {
                int total = 0;
                while (total < content.Length) {
                    Marshal.ThrowExceptionForHR(read(stream, IntPtr.Add(buffer, total), (uint)(content.Length - total), out uint count));
                    if (count == 0) break;
                    total += (int)count;
                }
                if (total != content.Length) throw new InvalidOperationException("A print ticket stream ended early.");
                Marshal.Copy(buffer, content, 0, total);
                return content;
            } finally { Marshal.FreeHGlobal(buffer); }
        }
    }
}
