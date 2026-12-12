using System.ComponentModel;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;

namespace OfficeIMO.Workflows;

#if NET8_0_OR_GREATER
[SupportedOSPlatform("windows")]
#endif
internal static partial class WindowsPdfPrinter {
    private const int ErrorInvalidParameter = 87, ErrorInsufficientBuffer = 122;
    private const uint JobControlDelete = 5;

    internal static Task<PdfPrintJobStatus> GetJobAsync(string printerName, string jobId, CancellationToken token) =>
        Task.Run(() => ReadJob(printerName, ParseJobId(jobId), token), token);

    /// <summary>Deletes the job from the spooler (JOB_CONTROL_DELETE; JOB_CONTROL_CANCEL is documented as not to be used).</summary>
    internal static Task<PdfPrintJobStatus> CancelJobAsync(string printerName, string jobId, CancellationToken token) => Task.Run(() => {
        uint id = ParseJobId(jobId);
        token.ThrowIfCancellationRequested();
        IntPtr printer = Open(printerName);
        try {
            if (!Native.SetJob(printer, id, 0, IntPtr.Zero, JobControlDelete)) {
                int error = Marshal.GetLastWin32Error();
                if (error != ErrorInvalidParameter) throw new Win32Exception(error);
            }
        } finally { _ = Native.ClosePrinter(printer); }
        return ReadJob(printerName, id, token);
    }, token);

    internal static Task<PdfPrinterStatus> GetPrinterStatusAsync(string printerName, CancellationToken token) => Task.Run(() => {
        token.ThrowIfCancellationRequested();
        IntPtr printer = Open(printerName);
        IntPtr buffer = IntPtr.Zero;
        try {
            _ = Native.GetPrinter(printer, 2, IntPtr.Zero, 0, out uint needed);
            if (needed < Marshal.SizeOf<Native.PrinterInfo2>() || needed > 16 * 1024 * 1024) throw new Win32Exception();
            buffer = Marshal.AllocHGlobal((int)needed);
            if (!Native.GetPrinter(printer, 2, buffer, needed, out _)) throw new Win32Exception();
            var info = Marshal.PtrToStructure<Native.PrinterInfo2>(buffer);
            (PdfPrinterState state, IReadOnlyList<string> reasons, bool accepting) = WindowsPrinterStatus.Map(info.Status, info.Attributes);
            return new PdfPrinterStatus(printerName, state) { StateReasons = reasons, IsAcceptingJobs = accepting };
        } finally {
            if (buffer != IntPtr.Zero) Marshal.FreeHGlobal(buffer);
            _ = Native.ClosePrinter(printer);
        }
    }, token);

    private static PdfPrintJobStatus ReadJob(string printerName, uint id, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        string jobId = id.ToString(CultureInfo.InvariantCulture);
        IntPtr printer = Open(printerName);
        IntPtr buffer = IntPtr.Zero;
        try {
            if (!Native.GetJob(printer, id, 1, IntPtr.Zero, 0, out uint needed)) {
                int error = Marshal.GetLastWin32Error();
                // The spooler forgets a job once it has printed (unless the queue keeps printed documents) or was deleted.
                if (error == ErrorInvalidParameter) return new PdfPrintJobStatus(printerName, jobId, PdfPrintJobState.Removed);
                if (error != ErrorInsufficientBuffer) throw new Win32Exception(error);
            }
            if (needed < Marshal.SizeOf<Native.JobInfo1>() || needed > 1024 * 1024) throw new InvalidOperationException("The spooler returned invalid job information.");
            buffer = Marshal.AllocHGlobal((int)needed);
            if (!Native.GetJob(printer, id, 1, buffer, needed, out _)) {
                int error = Marshal.GetLastWin32Error();
                if (error == ErrorInvalidParameter) return new PdfPrintJobStatus(printerName, jobId, PdfPrintJobState.Removed);
                throw new Win32Exception(error);
            }
            var info = Marshal.PtrToStructure<Native.JobInfo1>(buffer);
            (PdfPrintJobState state, IReadOnlyList<string> reasons) = WindowsJobStatus.Map(info.Status);
            return new PdfPrintJobStatus(printerName, jobId, state) { StateReasons = reasons, StateMessage = Marshal.PtrToStringUni(info.StatusText) };
        } finally {
            if (buffer != IntPtr.Zero) Marshal.FreeHGlobal(buffer);
            _ = Native.ClosePrinter(printer);
        }
    }

    private static IntPtr Open(string printerName) {
        if (!Native.OpenPrinter(printerName, out IntPtr printer, IntPtr.Zero)) throw new Win32Exception();
        return printer;
    }

    private static uint ParseJobId(string jobId) =>
        uint.TryParse(jobId, NumberStyles.None, CultureInfo.InvariantCulture, out uint id) && id > 0
            ? id : throw new ArgumentException($"'{jobId}' is not a Windows spooler job identifier.", nameof(jobId));
}

/// <summary>Spooler job status mapping, kept free of Windows calls so it can be checked on every platform.</summary>
internal static class WindowsJobStatus {
    // JOB_INFO_1 status bits (winspool.h).
    private const uint Paused = 0x1, Error = 0x2, Deleting = 0x4, Spooling = 0x8, Printing = 0x10, Offline = 0x20, PaperOut = 0x40,
        Printed = 0x80, Deleted = 0x100, BlockedDevQueue = 0x200, UserIntervention = 0x400, Restart = 0x800, Complete = 0x1000,
        Retained = 0x2000, RenderingLocally = 0x4000;

    /// <summary>Maps JOB_INFO_1 status bits to the shared job states, keeping each set bit as a reason.</summary>
    internal static (PdfPrintJobState State, IReadOnlyList<string> Reasons) Map(uint status) {
        var reasons = new List<string>();
        void Reason(uint bit, string name) { if ((status & bit) != 0) reasons.Add(name); }
        Reason(Paused, "paused"); Reason(Error, "error"); Reason(Deleting, "deleting"); Reason(Spooling, "spooling");
        Reason(Printing, "printing"); Reason(Offline, "offline"); Reason(PaperOut, "paper-out"); Reason(Printed, "printed");
        Reason(Deleted, "deleted"); Reason(BlockedDevQueue, "blocked"); Reason(UserIntervention, "user-intervention");
        Reason(Restart, "restart"); Reason(Complete, "sent-to-printer"); Reason(Retained, "retained"); Reason(RenderingLocally, "rendering-locally");
        for (uint bit = 0x8000; bit != 0; bit <<= 1)
            if ((status & bit) != 0) reasons.Add($"unknown-0x{bit:X8}");
        PdfPrintJobState state =
            (status & (Deleted | Deleting)) != 0 ? PdfPrintJobState.Canceled
            : (status & (Printed | Complete)) != 0 ? PdfPrintJobState.Completed
            : (status & (Error | Offline | PaperOut | UserIntervention | BlockedDevQueue)) != 0 ? PdfPrintJobState.Stopped
            : (status & Paused) != 0 ? PdfPrintJobState.Held
            : (status & (Printing | Spooling | RenderingLocally | Restart)) != 0 ? PdfPrintJobState.Processing
            : (status & ~0x7fffu) != 0 ? PdfPrintJobState.Unknown : PdfPrintJobState.Pending;
        return (state, reasons);
    }
}

/// <summary>Spooler printer status mapping, kept free of Windows calls so it can be checked on every platform.</summary>
internal static class WindowsPrinterStatus {
    // PRINTER_INFO_2 status bits and the work-offline attribute (winspool.h).
    private const uint Paused = 0x1, Error = 0x2, PendingDeletion = 0x4, PaperJam = 0x8, PaperOut = 0x10, ManualFeed = 0x20, PaperProblem = 0x40,
        Offline = 0x80, Busy = 0x200, Printing = 0x400, OutputBinFull = 0x800, NotAvailable = 0x1000, Processing = 0x4000,
        Initializing = 0x8000, WarmingUp = 0x10000, TonerLow = 0x20000, NoToner = 0x40000, PagePunt = 0x80000, UserIntervention = 0x100000,
        OutOfMemory = 0x200000, DoorOpen = 0x400000, PowerSave = 0x1000000, AttributeWorkOffline = 0x400;

    /// <summary>Maps the spooler's printer status to the shared state, naming each condition with its IPP printer-state-reasons keyword.</summary>
    internal static (PdfPrinterState State, IReadOnlyList<string> Reasons, bool AcceptingJobs) Map(uint status, uint attributes) {
        var reasons = new List<string>();
        void Reason(uint bit, string name) { if ((status & bit) != 0) reasons.Add(name); }
        Reason(Paused, "paused"); Reason(Error, "other-error"); Reason(PendingDeletion, "deactivated"); Reason(PaperJam, "media-jam");
        Reason(PaperOut, "media-empty"); Reason(ManualFeed, "media-needed"); Reason(PaperProblem, "media-needed-warning");
        Reason(Offline, "offline"); Reason(OutputBinFull, "output-area-full"); Reason(NotAvailable, "shutdown");
        Reason(WarmingUp, "warming-up"); Reason(TonerLow, "toner-low"); Reason(NoToner, "toner-empty"); Reason(PagePunt, "other-warning");
        Reason(UserIntervention, "other-error"); Reason(OutOfMemory, "printer-out-of-memory"); Reason(DoorOpen, "door-open");
        Reason(PowerSave, "sleep"); Reason(Initializing, "warming-up");
        if ((attributes & AttributeWorkOffline) != 0 && !reasons.Contains("offline")) reasons.Add("offline");
        const uint Blocking = Paused | Error | PaperJam | PaperOut | ManualFeed | Offline | OutputBinFull | NotAvailable | NoToner | UserIntervention
            | OutOfMemory | DoorOpen | PendingDeletion;
        PdfPrinterState state = (status & Blocking) != 0 || (attributes & AttributeWorkOffline) != 0 ? PdfPrinterState.Stopped
            : (status & (Busy | Printing | Processing | Initializing | WarmingUp)) != 0 ? PdfPrinterState.Processing
            : (status & ~0x1ffffffu) != 0 ? PdfPrinterState.Unknown : PdfPrinterState.Idle;
        return (state, reasons.Distinct().ToArray(), (status & PendingDeletion) == 0);
    }
}
